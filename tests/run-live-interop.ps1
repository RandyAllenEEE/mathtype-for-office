[CmdletBinding()]
param([Parameter(Mandatory)][string]$WordPath,[Parameter(Mandatory)][string]$PowerPointPath,
      [Parameter(Mandatory)][string]$VisioPath,[Parameter(Mandatory)][string]$WorkDirectory)
$ErrorActionPreference='Stop'
$root=Split-Path -Parent $PSScriptRoot
. (Join-Path $root 'scripts/mathtype-word.ps1') -Action probe-visio -LoadOnly
[void][IO.Directory]::CreateDirectory($WorkDirectory)
Enter-BridgeLock
$cases=[System.Collections.Generic.List[object]]::new()
$sourcePaths=@{word=$WordPath;powerpoint=$PowerPointPath;visio=$VisioPath}
try {
    foreach ($source in @('word','powerpoint','visio')) {
        foreach ($target in @('word','powerpoint','visio')) {
            if ($source -eq $target) {continue}
            $variants=if ($source -eq 'visio') {@('formula','diagram')} else {@('formula')}
            foreach ($variant in $variants) {
                $id="$source-to-$target-$variant"
                $case=[ordered]@{id=$id;source=$source;target=$target;variant=$variant;ok=$false}
                $sourceShape=$null;$pasted=$null;$page=$null;$slide=$null;$selection=$null
                try {
                    if ($source -eq 'word') {
                        Start-Word -ReadOnly -DocumentPath $sourcePaths[$source]
                        $sourceShape=$script:Document.InlineShapes.Item([Math]::Min(3,$script:Document.InlineShapes.Count))
                        Export-MathTypeEquationImage 'word' $sourceShape (Join-Path $WorkDirectory "$id-source.png")
                        $sourceShape.Range.Copy()
                    } elseif ($source -eq 'powerpoint') {
                        Start-PowerPoint -ReadOnly -PresentationPath $sourcePaths[$source]
                        $slide=$script:Presentation.Slides.Item(3)
                        $sourceShape=$slide.Shapes.Item(1)
                        Export-MathTypeEquationImage 'powerpoint' $sourceShape (Join-Path $WorkDirectory "$id-source.png") $script:Presentation.PageSetup.SlideWidth $script:Presentation.PageSetup.SlideHeight
                        $sourceShape.Copy()
                    } else {
                        if ($variant -eq 'diagram') {
                            $drawing=Join-Path $WorkDirectory "$id-source.vsdx"
                            Copy-Item -LiteralPath $sourcePaths[$source] -Destination $drawing
                            Open-VisioDrawing $drawing
                        } else {Open-VisioDrawing $sourcePaths[$source] -ReadOnly}
                        $page=$script:VisioDocument.Pages.Item(3)
                        $sourceShape=$page.Shapes.Item(1)
                        if ($variant -eq 'diagram') {
                            $rectangle=$page.DrawRectangle(4,6,5,7)
                            $rectangle.Text='diagram'
                            Release-ComObject $rectangle
                            $selection=$page.CreateSelection(1,0)
                            $selection.Export((Join-Path $WorkDirectory "$id-source.emf"))
                            Convert-MathTypeMetafile ([IO.File]::ReadAllBytes((Join-Path $WorkDirectory "$id-source.emf"))) (Join-Path $WorkDirectory "$id-source.png")
                            $selection.Copy()
                        } else {
                            Export-MathTypeEquationImage 'visio' $sourceShape (Join-Path $WorkDirectory "$id-source.png")
                            $sourceShape.Copy()
                        }
                    }
                    if ($target -eq 'word') {
                        Start-Word
                        $range=$script:Document.Range(0,0)
                        $range.PasteSpecial(0,$false,0,$false,0)
                        Release-ComObject $range
                        $pasted=$script:Document.InlineShapes.Item(1)
                        $case.progid=$pasted.OLEFormat.ProgID
                        $case.output=Join-Path $WorkDirectory "$id.docx"
                        Export-MathTypeEquationImage 'word' $pasted (Join-Path $WorkDirectory "$id-target.png")
                        $script:Document.SaveAs2($case.output,16)
                    } elseif ($target -eq 'powerpoint') {
                        Connect-PowerPoint
                        $script:Presentation=$script:PowerPoint.Presentations.Add($false)
                        $targetSlide=$script:Presentation.Slides.Add(1,12)
                        try {$range=$targetSlide.Shapes.PasteSpecial(10,0,'',0,'',0);$pasted=$range.Item(1);Release-ComObject $range}
                        finally {Release-ComObject $targetSlide}
                        $pasted.Left=72;$pasted.Top=72
                        $case.progid=$pasted.OLEFormat.ProgID
                        $case.output=Join-Path $WorkDirectory "$id.pptx"
                        Export-MathTypeEquationImage 'powerpoint' $pasted (Join-Path $WorkDirectory "$id-target.png") $script:Presentation.PageSetup.SlideWidth $script:Presentation.PageSetup.SlideHeight
                        $script:Presentation.SaveAs($case.output,24)
                    } else {
                        Connect-Visio
                        $script:VisioDocument=$script:Visio.Documents.Add('')
                        $targetPage=$script:VisioDocument.Pages.Item(1)
                        try {$targetPage.PasteSpecial(65536,$false,$false);$pasted=$targetPage.Shapes.Item(1)} finally {Release-ComObject $targetPage}
                        $pasted.CellsU('PinX').ResultIU=3;$pasted.CellsU('PinY').ResultIU=6.5
                        $case.progid=$pasted.ProgID
                        $case.output=Join-Path $WorkDirectory "$id.vsdx"
                        Export-MathTypeEquationImage 'visio' $pasted (Join-Path $WorkDirectory "$id-target.png")
                        [void]$script:VisioDocument.SaveAs($case.output)
                    }
                    $case.source_image=Join-Path $WorkDirectory "$id-source.png"
                    $case.target_image=Join-Path $WorkDirectory "$id-target.png"
                    $case.direct_mathtype_object=$case.progid -eq 'Equation.DSMT4'
                    $case.ok=$true
                } catch {$case.error=$_.Exception.Message}
                finally {
                    foreach ($obj in @($selection,$sourceShape,$pasted,$page,$slide)) {Release-ComObject $obj}
                    Stop-Visio;Stop-PowerPoint;Stop-Word
                }
                # Read the saved object in a fresh host session, including Visio.Drawing containers.
                # The runtime formula preview intentionally does not label those containers MathType.
                if ($case.ok) {
                    $reopened=$null;$container=$null
                    try {
                        $digest=(Get-FileHash -LiteralPath $case.output).Hash
                        if ($target -eq 'word') {
                            Start-Word -ReadOnly -DocumentPath $case.output
                            $reopened=$script:Document.InlineShapes.Item(1)
                            $case.reopened_progid=$reopened.OLEFormat.ProgID
                        } elseif ($target -eq 'powerpoint') {
                            Start-PowerPoint -ReadOnly -PresentationPath $case.output
                            $container=$script:Presentation.Slides.Item(1)
                            $reopened=$container.Shapes.Item(1)
                            $case.reopened_progid=$reopened.OLEFormat.ProgID
                        } else {
                            Open-VisioDrawing $case.output -ReadOnly
                            $container=$script:VisioDocument.Pages.Item(1)
                            $reopened=$container.Shapes.Item(1)
                            $case.reopened_progid=$reopened.ProgID
                        }
                        $case.reopened_image=Join-Path $WorkDirectory "$id-reopened.png"
                        if ($target -eq 'powerpoint') {
                            Export-MathTypeEquationImage $target $reopened $case.reopened_image $script:Presentation.PageSetup.SlideWidth $script:Presentation.PageSetup.SlideHeight
                        } else {Export-MathTypeEquationImage $target $reopened $case.reopened_image}
                        $case.native_records=Get-OfficeNativeRecords $case.output
                        if ($case.reopened_progid -ne $case.progid) {throw 'Saved OLE object type changed.'}
                        if ((Get-FileHash -LiteralPath $case.output).Hash -ne $digest) {throw 'Readback changed the saved file.'}
                        $case.source_sha256=$digest.ToLowerInvariant()
                    } catch {$case.ok=$false;$case.error=$_.Exception.Message}
                    finally {
                        Release-ComObject $reopened;Release-ComObject $container
                        Stop-Visio;Stop-PowerPoint;Stop-Word
                    }
                }
                $cases.Add($case)
            }
        }
    }
} finally {Exit-BridgeLock}
$report=[ordered]@{ok=(@($cases | Where-Object {-not $_.ok}).Count -eq 0);cases=@($cases);clipboard_used=$true;development_only=$true}
[IO.File]::WriteAllText((Join-Path $WorkDirectory 'interop.json'),($report | ConvertTo-Json -Depth 10))
Write-JsonResult $report
if (-not $report.ok) {exit 3}
