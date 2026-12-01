# Native host exports only. These are rendering evidence, not desktop screenshots.
$script:ReferenceAssets = [System.Collections.Generic.List[object]]::new()

function Convert-MathTypeMetafile {
    param([Parameter(Mandatory)][byte[]]$Bytes, [Parameter(Mandatory)][string]$Destination, [int]$Dpi=300)
    Add-Type -AssemblyName System.Drawing.Common
    $stream=[IO.MemoryStream]::new($Bytes)
    $image=$null; $bitmap=$null; $graphics=$null
    try {
        $image=[Drawing.Imaging.Metafile]::new($stream)
        if ($Bytes.Length -lt 44 -or [BitConverter]::ToUInt32($Bytes,40) -ne 0x464D4520) {throw 'Expected an enhanced metafile with a physical frame.'}
        # ENHMETAHEADER.rclFrame is in .01 mm. Pixel bounds depend on the display device
        # and cannot define physical DPI reliably (especially for small Visio formulas).
        $frameWidth=[BitConverter]::ToInt32($Bytes,32)-[BitConverter]::ToInt32($Bytes,24)
        $frameHeight=[BitConverter]::ToInt32($Bytes,36)-[BitConverter]::ToInt32($Bytes,28)
        if ($frameWidth -le 0 -or $frameHeight -le 0) {throw 'Metafile has invalid physical bounds.'}
        $width=[Math]::Max(1,[int][Math]::Ceiling($frameWidth*$Dpi/2540.0))
        $height=[Math]::Max(1,[int][Math]::Ceiling($frameHeight*$Dpi/2540.0))
        if ([Math]::Max($width,$height) -gt 10000) {throw 'Metafile preview exceeds 10000 pixels at the requested physical resolution.'}
        $bitmap=[Drawing.Bitmap]::new($width,$height)
        $bitmap.SetResolution([single]$Dpi,[single]$Dpi)
        $graphics=[Drawing.Graphics]::FromImage($bitmap)
        $graphics.Clear([Drawing.Color]::White)
        $graphics.DrawImage($image,[Drawing.Rectangle]::new(0,0,$width,$height))
        $bitmap.Save($Destination,[Drawing.Imaging.ImageFormat]::Png)
    } finally {
        foreach ($resource in @($graphics,$bitmap,$image,$stream)) { if ($null -ne $resource) {$resource.Dispose()} }
    }
}

function Export-MathTypeEquationImage {
    param([string]$Application,$Shape,[string]$Destination,[double]$SlideWidth=0,[double]$SlideHeight=0)
    if ($Application -eq 'word') {
        Convert-MathTypeMetafile -Bytes ([byte[]]$Shape.Range.EnhMetaFileBits) -Destination $Destination
    } elseif ($Application -eq 'powerpoint') {
        # Shape.Export scale dimensions are points, with 96 DPI at scale 1 (unlike Slide.Export pixels).
        # Keep a uniform factor and let the host preserve the complete object frame.
        $Shape.Export($Destination,2,[int][Math]::Round($SlideWidth*300/96),[int][Math]::Round($SlideHeight*300/96),1)
    } else {
        $emf=[IO.Path]::ChangeExtension($Destination,'.emf')
        $Shape.Export($emf)
        Convert-MathTypeMetafile -Bytes ([IO.File]::ReadAllBytes($emf)) -Destination $Destination
    }
}

function Save-MathTypeReference {
    param([string]$Application,$Shape,[string]$Id,[double]$SlideWidth=0,[double]$SlideHeight=0)
    if ($Action -eq 'create-equation-assets') { return }
    if ($Id -notmatch '^[A-Za-z0-9_.-]+$') { throw 'Unsafe equation ID for reference export.' }
    $directory=Join-Path $script:UserConfigDirectory "references/$($script:RunToken)"
    [void][IO.Directory]::CreateDirectory($directory)
    $path=Join-Path $directory ($Id+'.png')
    Export-MathTypeEquationImage -Application $Application -Shape $Shape -Destination $path -SlideWidth $SlideWidth -SlideHeight $SlideHeight
    $script:ReferenceAssets.Add([ordered]@{id=$Id;path=$path;application=$Application;dpi=300
        sha256=(Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash.ToLowerInvariant()})
}

function Get-PreviewEquationId {
    param($Shape,[string]$Fallback)
    $id=$Fallback
    try {if ([string]$Shape.Name -match '^MathType_(.+)$') {$id=$Matches[1]}} catch { }
    try {if ([string]$Shape.AlternativeText -match '^MathType equation: (.+)$') {$id=$Matches[1]}} catch { }
    if ($id -notmatch '^[A-Za-z0-9_.-]+$') {return $Fallback}
    return $id
}

function Get-OfficeNativeRecords {
    param([Parameter(Mandatory)][string]$Path)
    $records=[System.Collections.Generic.List[object]]::new()
    $zip=[IO.Compression.ZipFile]::OpenRead($Path)
    try {
        foreach ($entry in $zip.Entries) {
            if ($entry.FullName -notmatch '^(word|ppt|visio)/embeddings/[^/]+\.bin$') {continue}
            $stream=$entry.Open();$buffer=[IO.MemoryStream]::new()
            try {
                $stream.CopyTo($buffer)
                try {$data=[MathTypeOleData]::InspectEmbeddedEquation($buffer.ToArray())}
                catch {$records.Add(@{entry=$entry.FullName;parse_error=$_.Exception.Message});continue}
                if ($null -ne $data) {
                    $records.Add([ordered]@{entry=$entry.FullName;tex=$data.Tex;native_sha256=$data.NativeSha256;native_stream_sha256=$data.NativeStreamSha256
                        untranslated=$data.Untranslated;replacement_characters=$data.ReplacementCharacters})
                }
            } finally {$stream.Dispose();$buffer.Dispose()}
        }
    } finally {$zip.Dispose()}
    return ,@($records)
}

function Add-VisioPreviewShapes($Shapes,$Result,[string]$Directory,[int]$PageIndex,[int]$PageId,[int[]]$Ancestors=@()) {
    foreach($shape in $Shapes) {
        try {
            $shapePath=@($Ancestors)+@([int]$shape.ID)
            if ($shape.Type -eq 2) {
                Add-VisioPreviewShapes $shape.Shapes $Result $Directory $PageIndex $PageId $shapePath
                continue
            }
            if (-not (Test-VisioMathType $shape)) {continue}
            $locator="visio_$PageId`_"+($shapePath -join '_')
            $id=Get-PreviewEquationId $shape $locator
            $path=Join-Path $Directory ($locator+'.png')
            Export-MathTypeEquationImage 'visio' $shape $path
            $native=[MathTypeOleData]::InspectEmbeddedEquation([byte[]]$shape.ForeignData)
            $Result.equations+=@{id=$id;locator_id=$locator;shape_path=$shapePath;page_id=$PageId;path=$path;page=$PageIndex
                width_points=[double]$shape.CellsU('Width').ResultIU*72;height_points=[double]$shape.CellsU('Height').ResultIU*72
                dpi=300;native_sha256=$native.NativeSha256;tex=$native.Tex;embedded=$true}
        } catch {$Result.warnings+="Could not export Visio shape $($shape.ID): $($_.Exception.Message)"}
        finally {Release-ComObject $shape}
    }
}

function Invoke-OfficePreview {
    $source=Resolve-ExistingFile -Path $InputPath -Label 'InputPath'
    $extension=[IO.Path]::GetExtension($source).ToLowerInvariant()
    if ($extension -notin @('.docx','.pptx','.vsdx')) {throw 'Preview supports DOCX, PPTX and VSDX.'}
    if (-not [IO.Path]::IsPathFullyQualified($OutputPath)) {throw 'Preview directory must be absolute.'}
    $directory=[IO.Path]::GetFullPath($OutputPath)
    [void][IO.Directory]::CreateDirectory($directory)
    $application=@{'.docx'='word';'.pptx'='powerpoint';'.vsdx'='visio'}[$extension]
    $sourceHash=(Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash.ToLowerInvariant()
    $result=[ordered]@{ok=$true;application=$application;source_path=$source;source_sha256=$sourceHash
        capture_kind='native_host_export';pages=@();equations=@();warnings=@();native_records=(Get-OfficeNativeRecords $source)}
    $appName=@{word='WINWORD.EXE';powerpoint='POWERPNT.EXE';visio='VISIO.EXE'}[$application]
    $key=Get-Item -LiteralPath "Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\$appName" -ErrorAction SilentlyContinue
    $result.office_build=if ($null -ne $key -and (Test-Path -LiteralPath $key.GetValue(''))) {(Get-Item -LiteralPath $key.GetValue('')).VersionInfo.ProductVersion} else {'unknown'}
    try {
        if ($application -eq 'word') {
            Start-Word -ReadOnly -DocumentPath $source
            $script:Document.Repaginate()
            $pdf=Join-Path $directory 'pages.pdf'
            $script:Document.ExportAsFixedFormat($pdf,17,$false)
            $result.pdf_path=$pdf
            $result.office_version=$script:Word.Version
            for ($index=1;$index -le $script:Document.InlineShapes.Count;$index++) {
                $shape=$script:Document.InlineShapes.Item($index)
                try {
                    $progId=$null;try {$progId=$shape.OLEFormat.ProgID} catch {}
                    if ($progId -ne 'Equation.DSMT4') {continue}
                    $id=Get-PreviewEquationId $shape "word_$index"
                    $path=Join-Path $directory "equation-$index.png"
                    Export-MathTypeEquationImage 'word' $shape $path
                    $result.equations+=@{id=$id;path=$path;page=[int]$shape.Range.Information(3);width_points=[double]$shape.Width;height_points=[double]$shape.Height;dpi=300}
                } finally {Release-ComObject $shape}
            }
        } elseif ($application -eq 'powerpoint') {
            Start-PowerPoint -PresentationPath $source -ReadOnly
            $result.office_version=$script:PowerPoint.Version
            $width=[double]$script:Presentation.PageSetup.SlideWidth
            $height=[double]$script:Presentation.PageSetup.SlideHeight
            for ($index=1;$index -le $script:Presentation.Slides.Count;$index++) {
                $slide=$script:Presentation.Slides.Item($index)
                try {
                    $pagePath=Join-Path $directory "page-$index.png"
                    $slide.Export($pagePath,'PNG',[int][Math]::Ceiling($width*180/72),[int][Math]::Ceiling($height*180/72))
                    $result.pages+=@{page=$index;path=$pagePath;dpi=180}
                    foreach ($shape in $slide.Shapes) {
                        try {
                            $progId=$null;try {$progId=$shape.OLEFormat.ProgID} catch {}
                            if ($progId -ne 'Equation.DSMT4') {continue}
                            $id=Get-PreviewEquationId $shape "ppt_$index`_$($shape.Id)"
                            $path=Join-Path $directory "equation-$index-$($shape.Id).png"
                            Export-MathTypeEquationImage 'powerpoint' $shape $path $width $height
                            $result.equations+=@{id=$id;path=$path;page=$index;width_points=[double]$shape.Width;height_points=[double]$shape.Height;dpi=300;embedded=($shape.Type -eq 7)}
                        } finally {Release-ComObject $shape}
                    }
                } finally {Release-ComObject $slide}
            }
        } else {
            Open-VisioDrawing -Path $source -ReadOnly
            $result.office_version=$script:Visio.Version
            foreach ($page in $script:VisioDocument.Pages) {
                try {
                    if ($page.Background) {continue}
                    $index=[int]$page.Index
                    $emf=Join-Path $directory "page-$index.emf"
                    $pagePath=Join-Path $directory "page-$index.png"
                    $page.Export($emf)
                    Convert-MathTypeMetafile -Bytes ([IO.File]::ReadAllBytes($emf)) -Destination $pagePath -Dpi 180
                    $result.pages+=@{page=$index;path=$pagePath;dpi=180}
                    Add-VisioPreviewShapes $page.Shapes $result $directory $index ([int]$page.ID)
                } finally {Release-ComObject $page}
            }
            try {
                $pdf=Join-Path $directory 'pages.pdf'
                $script:VisioDocument.ExportAsFixedFormat(1,$pdf,1,0)
                $result.pdf_path=$pdf
            } catch {$result.warnings+= "Visio PDF cross-check unavailable: $($_.Exception.Message)"}
        }
    } finally {
        if ($application -eq 'visio') {Close-VisioDrawing}
        Stop-PowerPoint;Stop-Word
    }
    if ((Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash.ToLowerInvariant() -ne $sourceHash) {throw 'The document changed during preview.'}
    $result.mathtype_version=(Get-Item -LiteralPath (Get-MathTypeExecutablePath)).VersionInfo.ProductVersion
    Write-JsonResult $result
}
