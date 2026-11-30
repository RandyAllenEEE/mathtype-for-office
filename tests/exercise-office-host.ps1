#Requires -Version 7.0
param([string]$Action,[string]$InputPath,[string]$OutputPath,[string]$RunToken,[switch]$Overwrite)
# Development helper, invoked through the same runtime watchdog as production CLI/MCP.
$testAction=$Action;$testInput=$InputPath;$testOutput=$OutputPath;$testToken=$RunToken
. (Join-Path $PSScriptRoot '../scripts/mathtype-word.ps1') -Action probe-visio -LoadOnly -RunToken $testToken
Enter-BridgeLock
try {
    switch($testAction) {
        'render-vsdx' {
            Open-VisioDrawing -Path $testInput -ReadOnly
            $null=$script:VisioDocument.SaveAs($testOutput)
            Write-JsonResult @{ok=$true;output_path=$testOutput}
        }
        'native-append' {
            Set-TemporaryMathTypePreferences
            Start-Word -DocumentPath $testInput -ReadOnly
            $null=$script:Selection.EndKey(6);$script:Selection.TypeParagraph()
            $start=$script:Selection.Start;$tex='\[z=w\]'
            $script:Selection.TypeText($tex);$script:Selection.SetRange($start,$start+$tex.Length)
            $null=$script:Word.Run('MTCommand_TeXToggle')
            $shape=$script:Document.InlineShapes.Item($script:Document.InlineShapes.Count)
            $paragraph=$shape.Range.Paragraphs.Item(1);$end=$paragraph.Range.End-1
            $script:Selection.SetRange($end,$end);$script:Selection.TypeText("`t")
            $null=$script:Word.Run('MTCommand_InsertEqnNum')
            Release-ComObject $paragraph;Release-ComObject $shape
            Update-WordNativeFields
            $null=$script:Document.SaveAs2($testOutput,16)
            Write-JsonResult @{ok=$true;output_path=$testOutput;native_format=(Get-WordDocProperty 'MTEquationNumber2')}
        }
        'table-fixture' {
            Start-Word
            $script:Document.Content.Text="A numbered equation in a narrow table cell:`r`r"
            $range=$script:Document.Range($script:Document.Content.End-1,$script:Document.Content.End-1)
            $table=$script:Document.Tables.Add($range,1,2)
            $table.Columns.Item(1).Width=70;$table.Columns.Item(2).Width=200
            $table.Cell(1,1).Range.Text='Balance'
            $table.Cell(1,2).Range.Text='{{MATH:t}}'
            $null=$script:Document.SaveAs2($testOutput,16)
            Release-ComObject $table;Release-ComObject $range
            Write-JsonResult @{ok=$true;output_path=$testOutput}
        }
        'ppt-fixture' {
            Connect-PowerPoint
            $script:Presentation=$script:PowerPoint.Presentations.Add($false)
            $slide=$script:Presentation.Slides.Add(1,12)
            $box=$slide.Shapes.AddTextbox(1,72,100,500,50)
            $box.TextFrame.TextRange.Text='{{MATH:smoke}}'
            $script:Presentation.SaveAs($testOutput,24)
            Release-ComObject $box;Release-ComObject $slide
            Write-JsonResult @{ok=$true;output_path=$testOutput}
        }
        default {throw 'Unknown development scenario.'}
    }
} catch {Write-JsonResult @{ok=$false;error=$_.Exception.Message};exit 1}
finally {Stop-MathTypeNative;Stop-Word;Stop-PowerPoint;Stop-Visio;Restore-MathTypePreferences;Exit-BridgeLock}
