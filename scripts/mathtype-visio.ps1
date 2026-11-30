# Visio-specific automation. Loaded by the Office bridge.
$script:Visio = $null
$script:VisioDocument = $null
$script:VisioOwned = $false
$script:VisioOpenHidden = 0x40 -bor 0x80 -bor 0x08 # Hidden, macros disabled, omit from recent files.
$script:VisioEmbeddedOle = 0x8200
$script:VisioPasteOle = 65536
$script:VisioSourceHashes = @{}

function Connect-Visio {
    if ($null -ne $script:Visio) { return }
    $previous = @(Get-Process VISIO -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
    $script:Visio = New-Object -ComObject Visio.InvisibleApp
    $created = @(Get-Process VISIO -ErrorAction SilentlyContinue | Where-Object { $_.Id -notin $previous })
    if ($created.Count -ne 1 -or $script:Visio.Documents.Count -ne 0) {
        throw 'Could not verify an isolated hidden Visio instance.'
    }
    $script:VisioOwned = $true
    Write-Log -Level INFO -Message "VISIO_PID=$($created[0].Id)"
    Add-LaunchedOffice $created[0]
    $script:Visio.EventsEnabled = 0
}

function Open-VisioDrawing {
    param([Parameter(Mandatory)][string]$Path, [switch]$ReadOnly)
    if ([IO.Path]::GetExtension($Path) -ine '.vsdx') { throw 'Visio input must use .vsdx.' }
    Connect-Visio
    $flags = $script:VisioOpenHidden
    if ($ReadOnly) { $flags = $flags -bor 1 }
    $script:VisioDocument = $script:Visio.Documents.OpenEx($Path, [int16]$flags)
}

function Close-VisioDrawing {
    if ($null -eq $script:VisioDocument) { return }
    # Never save implicitly: the write path saves a temporary copy explicitly.
    $script:VisioDocument.Saved = $true
    $script:VisioDocument.Close()
    Release-ComObject $script:VisioDocument
    $script:VisioDocument = $null
}

function Stop-Visio {
    try { Close-VisioDrawing }
    catch { Write-Log -Level WARN -Message "Could not close the Visio drawing: $($_.Exception.Message)" }
    if ($null -ne $script:Visio) {
        try { if ($script:VisioOwned) { $script:Visio.Quit() } }
        catch { Write-Log -Level WARN -Message "Could not quit hidden Visio: $($_.Exception.Message)" }
        finally { Release-ComObject $script:Visio; $script:Visio = $null; $script:VisioOwned = $false }
    }
}

function Test-VisioMathType {
    param([Parameter(Mandatory)]$Ole)
    return ($Ole.ProgID -eq 'Equation.DSMT4' -and
        ([int]$Ole.ForeignType -band $script:VisioEmbeddedOle) -eq $script:VisioEmbeddedOle -and
        ([int]$Ole.ForeignType -band 0x100) -eq 0)
}

function Get-VisioTargets {
    param([Parameter(Mandatory)]$Manifest)
    $targets = [System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    $wanted = [System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    $reservedNames = @{}
    foreach ($equation in $Manifest.equations) {
        $wanted.Add([string]$equation.marker, $equation)
        $reservedNames["MathType_$($equation.id)"] = $true
    }
    foreach ($page in $script:VisioDocument.Pages) {
        try {
            foreach ($shape in $page.Shapes) {
                try {
                    if ($reservedNames.ContainsKey([string]$shape.NameU)) {
                        throw "Visio shape name already exists: $($shape.NameU)"
                    }
                    $txt = ([string]$shape.Text).Trim()
                    if (-not $wanted.ContainsKey($txt)) { continue }
                    if ($page.Background -ne 0 -or $shape.Type -ne 3 -or $shape.OneD -ne 0 -or
                        $shape.Connects.Count -ne 0 -or $shape.FromConnects.Count -ne 0) {
                        throw "Marker $txt must be a standalone two-dimensional text shape on a foreground page."
                    }
                    if ($targets.ContainsKey($txt)) { throw "Duplicate Visio marker: $txt" }
                    $targets[$txt] = [pscustomobject]@{
                        PageId = [int]$page.ID
                        ShapeId = [int]$shape.ID
                        X = [double]$shape.CellsU('PinX').ResultIU
                        Y = [double]$shape.CellsU('PinY').ResultIU
                    }
                }
                finally { Release-ComObject $shape }
            }
        }
        finally { Release-ComObject $page }
    }
    foreach ($equation in $Manifest.equations) {
        if (-not $targets.ContainsKey([string]$equation.marker)) { throw "Missing Visio marker: $($equation.marker)" }
    }
    return ,$targets
}

function Add-VisioEquation {
    param([Parameter(Mandatory)]$Equation, [Parameter(Mandatory)]$Target)
    $page = $null; $wordShape = $null; $inserted = $null; $insertedShape = $null; $marker = $null
    try {
        $page = $script:VisioDocument.Pages.ItemFromID($Target.PageId)
        $marker = $page.Shapes.ItemFromID($Target.ShapeId)
        if ($script:BackendUsed -eq 'native') {
            Start-MathTypeNative 'visio'
            $insertedShape = $page.InsertObject('Equation.DSMT4',0x1000)
            Assert-MathTypeNativeSilent
            $nativeObject = $insertedShape.Object
            try { $null = Set-MathTypeNativeEquation -Object $nativeObject -Tex ([string]$Equation.tex) }
            finally { Release-ComObject $nativeObject }
            # Visio's initial extent belongs to the empty object. Closing MathType commits the
            # layout and disconnects that interface; reacquire it before asking for natural size.
            $nativeObject = $insertedShape.Object
            try { $size = [MathTypeNativeApi]::NaturalSize($nativeObject) }
            finally { Release-ComObject $nativeObject }
            Assert-MathTypeNativeSilent
            $insertedShape.CellsU('Width').ResultIU = $size[0] / 72
            $insertedShape.CellsU('Height').ResultIU = $size[1] / 72
        } else {
            $tex = '\[' + [string]$Equation.tex + '\]'
            $script:Document.Content.Text = $tex
            $range = $script:Document.Range(0, $tex.Length)
            try {
                $range.Select()
                $before = $script:Document.InlineShapes.Count
                $null = $script:Word.Run('MTCommand_TeXToggle')
                if ($script:Document.InlineShapes.Count -ne ($before + 1)) {
                    throw 'Word did not create exactly one native MathType equation.'
                }
            }
            finally { Release-ComObject $range }
            $wordShape = $script:Document.InlineShapes.Item($script:Document.InlineShapes.Count)
            if ($wordShape.OLEFormat.ProgID -ne 'Equation.DSMT4') { throw 'Word returned an unexpected equation type.' }
            $existingShapeCount = $page.Shapes.Count
            $existingIds = [System.Collections.Generic.HashSet[int]]::new()
            foreach ($ole in $page.OLEObjects) {
                try { $null = $existingIds.Add([int]$ole.Shape.ID) }
                finally { Release-ComObject $ole }
            }
            for ($attempt = 1; ; $attempt++) {
                try {
                    $wordShape.Range.Copy()
                    Start-Sleep -Milliseconds 450
                    $page.PasteSpecial($script:VisioPasteOle, 0)
                    break
                }
                catch {
                    if ($attempt -ge $script:ClipboardAttempts -or $page.Shapes.Count -ne $existingShapeCount) { throw }
                    Write-Log -Level WARN -Message "Visio clipboard transfer attempt $attempt failed; retrying."
                    Start-Sleep -Milliseconds $script:ClipboardRetryMilliseconds
                }
            }
            if ($page.Shapes.Count -ne ($existingShapeCount + 1)) { throw 'Visio paste did not insert exactly one shape.' }
            foreach ($ole in $page.OLEObjects) {
                if (-not $existingIds.Contains([int]$ole.Shape.ID)) {
                    if ($null -ne $inserted) {
                        Release-ComObject $ole
                        throw 'Visio paste inserted more than one OLE object.'
                    }
                    $inserted = $ole
                } else { Release-ComObject $ole }
            }
            if ($null -eq $inserted -or -not (Test-VisioMathType $inserted)) {
                throw 'Visio paste did not create an editable embedded Equation.DSMT4 object.'
            }
            $insertedShape = $inserted.Shape
        }
        $insertedShape.NameU = "MathType_$($Equation.id)"
        $insertedShape.CellsU('PinX').ResultIU = $Target.X
        $insertedShape.CellsU('PinY').ResultIU = $Target.Y
        $nativeData = [MathTypeOleData]::InspectEmbeddedEquation([byte[]]$insertedShape.ForeignData)
        if ($null -eq $nativeData) { throw 'Inserted Visio equation has no readable native data.' }
        $script:VisioSourceHashes[[string]$Equation.id] = $nativeData.NativeSha256
        Save-MathTypeReference -Application 'visio' -Shape $insertedShape -Id ([string]$Equation.id)
        $marker.Delete()
    }
    finally {
        foreach ($obj in @($marker,$insertedShape,$inserted,$wordShape,$page)) { Release-ComObject $obj }
        if ($null -ne $script:Document) { $script:Document.Content.Text = '' }
    }
}

function Get-VisioValidation {
    param([Parameter(Mandatory)]$Manifest, [Parameter(Mandatory)][string]$Path, $Targets, $SourceHashes)
    $errors = [System.Collections.Generic.List[string]]::new()
    $expected = @{}
    $seen = @{}
    $verified = 0
    $markers = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($eq in $Manifest.equations) {
        $expected["MathType_$($eq.id)"] = $eq
        $null = $markers.Add([string]$eq.marker)
    }

    Open-VisioDrawing -Path $Path -ReadOnly
    try {
        foreach ($page in $script:VisioDocument.Pages) {
            try {
                foreach ($shape in $page.Shapes) {
                    try {
                        if ($markers.Contains(([string]$shape.Text).Trim())) {
                            $errors.Add("Unresolved Visio marker: $($shape.Text)")
                        }
                        $name = [string]$shape.NameU
                        if (-not $expected.ContainsKey($name)) { continue }
                        if ($seen.ContainsKey($name)) { throw "Duplicate equation object: $name" }
                        $seen[$name] = $true
                        if (-not (Test-VisioMathType $shape)) { throw "$name is not an embedded Equation.DSMT4 object." }
                        # Read the persisted Equation Native stream without activating the OLE server.
                        # Activating multiple embedded MathType objects can block older MathType on readback.
                        $data = [MathTypeOleData]::InspectEmbeddedEquation([byte[]]$shape.ForeignData)
                        $eq = $expected[$name]
                        if ($null -eq $data -or [string]::IsNullOrWhiteSpace($data.Tex) -or
                            $data.Tex.Trim() -cne ([string]$eq.tex).Trim()) {
                            throw "$name has no readable native equation with the requested TeX."
                        }
                        if ($data.Untranslated.Length -ne 0 -or $data.ReplacementCharacters -ne 0) {
                            throw "$name contains untranslated TeX or unmapped characters."
                        }
                        if ($shape.CellsU('Width').ResultIU -le 0 -or $shape.CellsU('Height').ResultIU -le 0) {
                            throw "$name has invalid dimensions."
                        }
                        if ($null -ne $SourceHashes -and $SourceHashes.ContainsKey([string]$eq.id) -and
                            $data.NativeSha256 -ne $SourceHashes[[string]$eq.id]) { throw "$name native equation data changed on save/reopen." }
                        if ($null -ne $Targets) {
                            $target = $Targets[[string]$eq.marker]
                            if ($page.ID -ne $target.PageId -or
                                [Math]::Abs([double]$shape.CellsU('PinX').ResultIU - $target.X) -gt 0.001 -or
                                [Math]::Abs([double]$shape.CellsU('PinY').ResultIU - $target.Y) -gt 0.001) {
                                throw "$name did not retain the marker's page and position."
                            }
                        }
                        $verified++
                    }
                    catch { $errors.Add($_.Exception.Message) }
                    finally { Release-ComObject $shape }
                }
            }
            finally { Release-ComObject $page }
        }
    }
    finally { Close-VisioDrawing }

    foreach ($name in $expected.Keys) {
        if (-not $seen.ContainsKey($name)) { $errors.Add("Missing Visio equation: $name") }
    }
    return [ordered]@{ ok = $errors.Count -eq 0; equations = $verified; verified_native_tex = $verified; errors = @($errors) }
}

function Invoke-Visio {
    param([switch]$ValidateOnly)
    $input = Resolve-ExistingFile -Path $InputPath -Label 'InputPath'
    if ([IO.Path]::GetExtension($input) -ine '.vsdx') { throw 'Visio input must use .vsdx.' }
    $manifest = Read-PresentationManifest -Path $ManifestPath
    Assert-PresentationManifest $manifest -TexOnly
    if ($manifest.equations.Count -lt 1) { throw 'Visio requires at least one equation.' }
    foreach ($eq in $manifest.equations) {
        if ($eq.marker -cne ('{{MATH:' + $eq.id + '}}')) { throw "Visio marker does not match the equation id: $($eq.id)" }
        if ($null -ne $eq.height_points) { throw "Visio equations keep their native size. Omit height_points for '$($eq.id)'." }
    }
    if ($ValidateOnly) {
        $validation = Get-VisioValidation -Manifest $manifest -Path $input
        $validation.action = 'validate-vsdx'
        Write-JsonResult $validation
        if (-not $validation.ok) { exit 3 }
        return
    }
    $output = Resolve-OutputFile -Path $OutputPath -Extension '.vsdx'
    if ($input -ieq $output -or ((Test-Path -LiteralPath $output) -and
        ((Get-Item -LiteralPath $output).Attributes -band [IO.FileAttributes]::ReparsePoint))) {
        throw 'Visio render requires a distinct output file, without a reparse point.'
    }
    $temp = Get-OfficeTemporaryPath -Destination $output
    $ownsTemporaryDrawing = $false
    try {
        # Visio edits a separate sibling copy, then closes and opens that saved file read-only.
        [IO.File]::Copy($input, $temp, $false)
        $ownsTemporaryDrawing = $true
        Open-VisioDrawing -Path $temp
        $targets = Get-VisioTargets $manifest
        $capability = Select-MathTypeBackend 'visio'
        if ($script:BackendUsed -eq 'word_bridge') { Start-Word }
        foreach ($eq in $manifest.equations) { Add-VisioEquation $eq $targets[[string]$eq.marker] }
        $script:VisioDocument.Save() | Out-Null
        Close-VisioDrawing
        Write-Log -Level INFO -Message 'Visio saved the temporary drawing; reopening read-only.'
        $validation = Get-VisioValidation -Manifest $manifest -Path $temp -Targets $targets -SourceHashes $script:VisioSourceHashes
        if (-not $validation.ok) { throw "Generated VSDX validation failed: $($validation.errors -join '; ')" }
        [IO.File]::Move($temp, $output, [bool]$Overwrite)
        Write-JsonResult ([ordered]@{ ok = $true; action = 'render-vsdx'; output_path = $output; validation = $validation
            source_sha256=(Get-FileHash -LiteralPath $output -Algorithm SHA256).Hash.ToLowerInvariant()
            manifest_sha256=(Get-FileHash -LiteralPath $ManifestPath -Algorithm SHA256).Hash.ToLowerInvariant()
            backend_used=$script:BackendUsed; backend_fallback_reason=$script:BackendFallbackReason; native_capability=$capability; visual_review='pending'
            reference_assets=@($script:ReferenceAssets) })
    }
    finally {
        try { Close-VisioDrawing; Stop-MathTypeNative }
        finally { if ($ownsTemporaryDrawing -and (Test-Path -LiteralPath $temp)) { Remove-Item -LiteralPath $temp -Force } }
    }
}
