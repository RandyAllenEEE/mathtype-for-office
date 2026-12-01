# Shared SDK operations and native-host checks for selected package replacements.
function Read-ConversionManifest {
    $path = Resolve-ExistingFile -Path $ManifestPath -Label 'ManifestPath'
    return (Get-Content -Raw -LiteralPath $path | ConvertFrom-Json -NoEnumerate)
}

function Get-EquationStylesheet {
    $locations = @()
    $registration = Get-Item -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE' -ErrorAction SilentlyContinue
    if ($null -ne $registration -and $registration.GetValue('')) {
        $locations += Split-Path -Parent $registration.GetValue('')
    }
    foreach ($directory in @($env:ProgramFiles, [Environment]::GetEnvironmentVariable('ProgramFiles(x86)'))) {
        if ($directory) {
            $locations += Join-Path $directory 'Microsoft Office/root/Office16'
            $locations += Join-Path $directory 'Microsoft Office/Office16'
        }
    }
    foreach ($directory in $locations) {
        $path = Join-Path $directory 'MML2OMML.XSL'
        if (Test-Path -LiteralPath $path -PathType Leaf) { return $path }
    }
    throw 'The local Office MML2OMML.XSL stylesheet was not found.'
}

function Convert-PresentationMathMLToOmml($StyleSheet, [string]$MathML) {
    $settings = [Xml.XmlReaderSettings]::new()
    $settings.DtdProcessing = [Xml.DtdProcessing]::Prohibit
    $reader = [Xml.XmlReader]::Create([IO.StringReader]::new($MathML), $settings)
    $writer = [IO.StringWriter]::new()
    try {
        $StyleSheet.Transform($reader, $null, $writer)
        return $writer.ToString()
    } finally {
        $reader.Dispose()
        $writer.Dispose()
    }
}

function Invoke-TranslateMtef {
    $manifest = Read-ConversionManifest
    $bits = if ([Environment]::Is64BitProcess) { 64 } else { 32 }
    $dll = Join-Path (Split-Path -Parent (Get-MathTypeExecutablePath)) "System/$bits/MT6.dll"
    if (-not ('MathTypeNativeApi' -as [type])) { Add-Type -Path (Join-Path $PSScriptRoot 'MathTypeNative.cs') }
    $script:NativeWindowsBefore = @([MathTypeNativeWindows]::VisibleWindows())
    $script:NativeApi = [MathTypeNativeApi]::new($dll)
    $style = $null
    if ($manifest.target_format -eq 'omml') {
        $style = [Xml.Xsl.XslCompiledTransform]::new()
        $style.Load((Get-EquationStylesheet))
    }
    $results = foreach ($item in @($manifest.items)) {
        try {
            $source = [IO.File]::ReadAllBytes([string]$item.asset)
            $data = [MathTypeOleData]::InspectEmbeddedEquation($source)
            if ($null -eq $data -or $data.NativeSha256 -ne [string]$item.native_sha256) {
                throw 'Missing or mismatched MathType native content.'
            }
            if ($data.Untranslated.Length -or $data.ReplacementCharacters) {
                throw 'The native content holds untranslated commands or unmapped symbols.'
            }
            $mathml = $script:NativeApi.ExportMathML([MathTypeOleData]::ExtractMtef($source))
            $omml = if ($null -ne $style) { Convert-PresentationMathMLToOmml $style $mathml } else { $null }
            @{id=$item.id; mathml=$mathml; omml=$omml}
        } catch {
            @{id=$item.id; error=$_.Exception.Message}
        }
        Assert-MathTypeNativeSilent
    }
    Write-JsonResult @{ok=$true; items=@($results); translation_backend='mathtype_sdk'}
}

function Invoke-CreateEquationAssets {
    $manifest = Read-ConversionManifest
    $equations = @($manifest.equations)
    if ($equations.Count -eq 0) { throw 'The equation asset list is empty.' }
    switch ($manifest.host) {
        'word' {
            Start-Word
            $script:Document.Content.Text = ($equations.marker -join [char]13)
            foreach ($equation in $equations) {
                $null = Convert-Equation -Equation $equation
            }
            $script:Document.SaveAs2($OutputPath, 16)
            Stop-Word
        }
        'powerpoint' {
            $null = Select-MathTypeBackend 'powerpoint'
            if ($script:BackendUsed -eq 'word_bridge') { Start-Word }
            Connect-PowerPoint
            $script:Presentation = $script:PowerPoint.Presentations.Add(0)
            $slide = $script:Presentation.Slides.Add(1, 12)
            try {
                foreach ($equation in $equations) {
                    $shape = Add-MathTypeEquationToSlide -Equation $equation -Slide $slide -Top 0 -AssetOnly
                    Release-ComObject $shape
                }
                $script:Presentation.SaveAs($OutputPath, 24)
            } finally { Release-ComObject $slide }
            Close-Presentation
        }
        'visio' {
            $null = Select-MathTypeBackend 'visio'
            if ($script:BackendUsed -eq 'word_bridge') { Start-Word }
            Connect-Visio
            $script:VisioDocument = $script:Visio.Documents.Add('')
            $page = $script:VisioDocument.Pages.Item(1)
            try {
                foreach ($equation in $equations) {
                    $box = $page.DrawRectangle(1,1,3,2)
                    try { $target = @{PageId=[int]$page.ID; ShapeId=[int]$box.ID; X=[double]2; Y=[double]1.5} }
                    finally { Release-ComObject $box }
                    Add-VisioEquation $equation $target
                }
                $script:VisioDocument.SaveAs($OutputPath)
            } finally { Release-ComObject $page }
            Close-VisioDrawing
        }
        default { throw 'Unsupported equation asset host.' }
    }
    $problems = if ($manifest.host -eq 'word') { Get-TexTranslationProblems $OutputPath } else { $null }
    if ($null -ne $problems -and ($problems.Unreadable -ne 0 -or $problems.Problems.Count)) {
        throw 'Generated MathType assets contain unreadable data or untranslated TeX.'
    }
    Write-JsonResult @{ok=$true; output_path=$OutputPath; backend_used=$(if($manifest.host -eq 'word'){'word_toggle_tex'}else{$script:BackendUsed})}
}

function Get-ConversionShape($Collection, $Path, [bool]$IsVisio) {
    $selected = $null
    for ($depth = 0; $depth -lt $Path.Count; $depth++) {
        $id = $Path[$depth]
        $shape = $null
        foreach ($candidate in $Collection) {
            if ([int]$candidate.Id -eq [int]$id) { $shape = $candidate; break }
            Release-ComObject $candidate
        }
        if ($null -eq $shape) {
            Release-ComObject $selected
            throw "The saved hierarchy lacks shape ID $id."
        }
        Release-ComObject $selected
        $selected = $shape
        if ($depth -lt $Path.Count - 1) {
            if ($IsVisio) { $Collection = $shape.Shapes }
            else { $Collection = $shape.GroupItems }
        }
    }
    return $selected
}

function Test-ConversionPowerPoint($Manifest) {
    $originals = @{}
    $animations = @{}
    $animationAliases = @{}
    foreach ($item in @($Manifest.items)) {
        $pageID = [int]$item.page_id
        if (-not $animationAliases.ContainsKey($pageID)) { $animationAliases[$pageID] = @{} }
        $animationAliases[$pageID][[int]$item.shape_path[-1]] = [int]$item.original_shape_path[-1]
    }
    Start-PowerPoint -PresentationPath $Manifest.source_path -ReadOnly
    foreach ($item in @($Manifest.items)) {
        $slide = $script:Presentation.Slides.FindBySlideID([int]$item.page_id)
        $shape = $null
        try {
            $shape = Get-ConversionShape $slide.Shapes $item.original_shape_path $false
            $originals[$item.id] = Get-PowerPointConversionFrame $shape
            if (-not $animations.ContainsKey([int]$item.page_id)) {
                $animations[[int]$item.page_id] = Get-PowerPointConversionAnimations $slide
            }
        } finally { Release-ComObject $shape; Release-ComObject $slide }
    }
    Close-Presentation
    Start-PowerPoint -PresentationPath $InputPath -ReadOnly
    foreach ($item in @($Manifest.items)) {
        $slide = $script:Presentation.Slides.FindBySlideID([int]$item.page_id)
        $shape = $null
        $outer = $null
        try {
            if ((Get-PowerPointConversionAnimations $slide $animationAliases[[int]$item.page_id]) -cne $animations[[int]$item.page_id]) {
                throw 'The PowerPoint animation targets changed after reopening.'
            }
            $outer = Get-ConversionShape $slide.Shapes $item.original_shape_path $false
            $frame = Get-PowerPointConversionFrame $outer
            if ($Manifest.target_format -eq 'mathtype') {
                $parent = Get-ConversionParentKey $item.original_shape_path
                $insertions = 0
                foreach ($sibling in $Manifest.items) {
                    if ($sibling.page_id -eq $item.page_id -and $sibling.id -ne $item.id -and
                        (Get-ConversionParentKey $sibling.original_shape_path) -eq $parent -and
                        $originals[$sibling.id].z_order -lt $originals[$item.id].z_order) { $insertions++ }
                }
                $frame.z_order -= $insertions
            }
            Assert-ConversionFrame $originals[$item.id] $frame 0.05
            Release-ComObject $outer
            $outer = $null
            $shape = Get-ConversionShape $slide.Shapes $item.shape_path $false
            if ($Manifest.target_format -eq 'mathtype') {
                if ($shape.OLEFormat.ProgID -ne 'Equation.DSMT4') { throw 'The saved shape is not an editable MathType object.' }
                $anchors = Get-PowerPointConversionFrame $shape
                Assert-ConversionFrame @{x=($frame.left + $frame.width / 2); y=($frame.top + $frame.height / 2); rotation=$frame.rotation} `
                    @{x=($anchors.left + $anchors.width / 2); y=($anchors.top + $anchors.height / 2); rotation=$anchors.rotation} 0.05
                continue
            }
            if ($shape.HasTextFrame -ne -1) { throw 'The saved equation does not have an editable PowerPoint text frame.' }
            $range = $shape.TextFrame2.TextRange
            try {
                if ($Manifest.target_format -eq 'formatted_text' -and [string]$range.Text -cne [string]$item.expected_text) {
                    throw 'The saved PowerPoint equation text changed.'
                }
                if ($range.BoundWidth -le 0 -or $range.BoundHeight -le 0) {
                    throw 'PowerPoint rendered an empty formula frame.'
                }
                if ($range.BoundWidth -gt $shape.Width + 0.75 -or $range.BoundHeight -gt $shape.Height + 0.75) {
                    throw 'The PowerPoint formula exceeds the original frame.'
                }
            } finally { Release-ComObject $range }
        } catch {
            Write-Log -Level WARN -Message "PowerPoint replacement validation: $($_.ScriptStackTrace)"
            throw "$($item.id): $($_.Exception.Message)"
        }
        finally { Release-ComObject $outer; Release-ComObject $shape; Release-ComObject $slide }
    }
}

function Test-ConversionVisio($Manifest) {
    $originals = @{}
    Open-VisioDrawing -Path $Manifest.source_path -ReadOnly
    foreach ($item in @($Manifest.items)) {
        $page = $script:VisioDocument.Pages.ItemFromID([int]$item.page_id)
        $shape = $null
        try {
            $shape = Get-ConversionShape $page.Shapes $item.shape_path $true
            $originals[$item.id] = @{frame=(Get-VisioConversionFrame $shape); connections=(Get-VisioConversionConnections $page)}
        } finally { Release-ComObject $shape; Release-ComObject $page }
    }
    Close-VisioDrawing
    Open-VisioDrawing -Path $InputPath -ReadOnly
    foreach ($item in @($Manifest.items)) {
        $page = $script:VisioDocument.Pages.ItemFromID([int]$item.page_id)
        $shape = $null
        try {
            $shape = Get-ConversionShape $page.Shapes $item.shape_path $true
            Assert-ConversionFrame $originals[$item.id].frame (Get-VisioConversionFrame $shape) 0.0005
            if ($originals[$item.id].connections -cne (Get-VisioConversionConnections $page)) {
                throw 'The Visio page connections changed after reopening.'
            }
            if ($Manifest.target_format -eq 'mathtype') {
                if ([int]$shape.Type -ne 4 -or $null -eq [MathTypeOleData]::InspectEmbeddedEquation([byte[]]$shape.ForeignData)) {
                    throw 'The saved shape does not expose embedded MathType data.'
                }
                continue
            }
            if ([string]$shape.Text -cne [string]$item.expected_text) { throw 'The saved Visio formula text changed.' }
            # Evaluate the native text metric in memory. This document is opened read-only.
            $metric = 'MathTypeConversionTextFit'
            if ($shape.CellExistsU("User.$metric", 0)) { throw 'A text metric cell already exists on this shape.' }
            $null = $shape.AddNamedRow(242, $metric, 0)
            $cell = $shape.CellsU("User.$metric")
            try {
                $cell.FormulaU = 'TEXTWIDTH(TheText)'
                $width = $cell.ResultIU
                $cell.FormulaU = 'TEXTHEIGHT(TheText, TxtWidth)'
                $height = $cell.ResultIU
                if ($width -gt $shape.CellsU('TxtWidth').ResultIU + 0.0105 -or
                    $height -gt $shape.CellsU('TxtHeight').ResultIU + 0.0105) {
                    throw 'The Visio formula exceeds the original frame.'
                }
            } finally { Release-ComObject $cell }
        } catch { throw "$($item.id): $($_.Exception.Message)" }
        finally { Release-ComObject $shape; Release-ComObject $page }
    }
}

function Assert-ConversionFrame($Before, $After, [double]$Tolerance) {
    foreach ($key in $Before.Keys) {
        if ([Math]::Abs([double]$Before[$key] - [double]$After[$key]) -gt $Tolerance) {
            throw "The saved shape changed $key ($($Before[$key]) to $($After[$key]))."
        }
    }
}

function Get-ConversionParentKey($Path) {
    if ($Path.Count -lt 2) { return '' }
    return ($Path[0..($Path.Count-2)] -join '/')
}

function Get-PowerPointConversionFrame($Shape) {
    return @{left=$Shape.Left;top=$Shape.Top;width=$Shape.Width;height=$Shape.Height;
             rotation=$Shape.Rotation;z_order=$Shape.ZOrderPosition}
}

function Get-PowerPointConversionAnimations($Slide, $Aliases=@{}) {
    $items = foreach ($effect in $Slide.TimeLine.MainSequence) {
        $shape = $effect.Shape
        try {
            if ($null -eq $shape) { throw 'PowerPoint could not resolve a saved animation target.' }
            $id = [int]$shape.Id
            if ($Aliases.ContainsKey($id)) { $id = $Aliases[$id] }
            "${id}:$($effect.EffectType)"
        }
        finally { Release-ComObject $shape; Release-ComObject $effect }
    }
    return (@($items) -join '|')
}

function Get-VisioConversionFrame($Shape) {
    $frame = @{}
    foreach ($name in @('Width','Height','PinX','PinY','LocPinX','LocPinY','Angle','FlipX','FlipY')) {
        $cell = $Shape.CellsU($name)
        try { $frame[$name] = [double]$cell.ResultIU } finally { Release-ComObject $cell }
    }
    return $frame
}

function Get-VisioConversionConnections($Page) {
    $items = foreach ($connect in $Page.Connects) {
        $from = $connect.FromSheet; $to = $connect.ToSheet
        try { "$($from.ID):$($connect.FromPart)->$($to.ID):$($connect.ToPart)" }
        finally { foreach ($object in @($from,$to,$connect)) { Release-ComObject $object } }
    }
    return (@($items | Sort-Object) -join '|')
}

function Invoke-VerifyEquationReplacement {
    $manifest = Read-ConversionManifest
    switch ($manifest.host) {
        'word' {
            Start-Word -ReadOnly -DocumentPath $InputPath
            if ([int]$script:Document.OMaths.Count -lt [int]$manifest.main_omml) {
                throw 'Word did not recognize the saved native formulas.'
            }
            $mathType = 0
            foreach ($shape in $script:Document.InlineShapes) {
                try {
                    if ($shape.OLEFormat.ProgID -eq 'Equation.DSMT4') { $mathType++ }
                } catch { } finally { Release-ComObject $shape }
            }
            if ($mathType -ne $manifest.main_mathtype) {
                throw 'Word did not recognize the expected embedded MathType objects.'
            }
            if ($manifest.migrated_fields) {
                Update-WordNativeFields
                if ($OutputPath) { $script:Document.SaveAs2($OutputPath, 16) }
            }
            Stop-Word
        }
        'powerpoint' { Test-ConversionPowerPoint $manifest }
        'visio' { Test-ConversionVisio $manifest }
        default { throw 'Unsupported equation validation host.' }
    }
    Write-JsonResult @{ok=$true; native_reopen=$true; visual_review='pending'}
}




function Get-WordOmmlSnapshot([string]$Path) {
    $snapshot = [Collections.Generic.List[object]]::new()
    $mathNamespace = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
    $wordNamespace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    $zip = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $mathFont = 'Cambria Math'
        $settings = $zip.GetEntry('word/settings.xml')
        if ($null -ne $settings) {
            $stream = $settings.Open()
            try {
                $xml = [Xml.XmlDocument]::new()
                $xml.XmlResolver = $null
                $xml.Load($stream)
                $font = $xml.GetElementsByTagName('mathFont', $mathNamespace).Item(0)
                if ($null -ne $font -and $font.GetAttribute('val', $mathNamespace)) {
                    $mathFont = $font.GetAttribute('val', $mathNamespace)
                }
            } finally { $stream.Dispose() }
        }
        foreach ($entry in @($zip.Entries | Sort-Object FullName)) {
            if ($entry.FullName -notmatch '^word/(document|header\d+|footer\d+|footnotes|endnotes)\.xml$') { continue }
            $stream = $entry.Open()
            try {
                $xml = [Xml.XmlDocument]::new()
                $xml.XmlResolver = $null
                $xml.Load($stream)
                $ns = [Xml.XmlNamespaceManager]::new($xml.NameTable)
                $ns.AddNamespace('m', $mathNamespace)
                $ns.AddNamespace('w', $wordNamespace)
                $nodes = foreach ($node in $xml.SelectNodes('//m:oMath', $ns)) {
                    # Word writes the document math font and removes the explicit default bar on SaveAs.
                    foreach ($fonts in @($node.SelectNodes('.//w:rFonts', $ns))) {
                        if ($fonts.Attributes.Count -eq 2 -and
                            $fonts.GetAttribute('ascii', $wordNamespace) -ceq $mathFont -and
                            $fonts.GetAttribute('hAnsi', $wordNamespace) -ceq $mathFont) {
                            $null = $fonts.ParentNode.RemoveChild($fonts)
                        }
                    }
                    foreach ($type in @($node.SelectNodes('.//m:fPr/m:type[@m:val="bar"]', $ns))) {
                        $null = $type.ParentNode.RemoveChild($type)
                    }
                    foreach ($properties in @('.//w:rPr', './/m:ctrlPr', './/m:fPr')) {
                        foreach ($property in @($node.SelectNodes($properties, $ns))) {
                            if (-not $property.HasChildNodes -and $property.Attributes.Count -eq 0) {
                                $null = $property.ParentNode.RemoveChild($property)
                            }
                        }
                    }
                    $node.OuterXml
                }
                if (@($nodes).Count) { $snapshot.Add([ordered]@{part=$entry.FullName; equations=@($nodes)}) }
            } finally { $stream.Dispose() }
        }
    } finally { $zip.Dispose() }
    return (ConvertTo-Json -InputObject $snapshot.ToArray() -Depth 6 -Compress)
}
