#Requires -Version 7.0
param([string]$Action,[string]$InputPath,[string]$OutputPath,[string]$ManifestPath,[string]$RunToken)
$testAction=$Action;$testInput=$InputPath;$testOutput=$OutputPath;$testManifest=$ManifestPath;$testToken=$RunToken
. (Join-Path $PSScriptRoot '../scripts/mathtype-word.ps1') -Action probe -LoadOnly -RunToken $testToken
Enter-BridgeLock
try {
    Start-Word -DocumentPath $testInput -ReadOnly
    if($testAction -eq 'field-fixture') {
        if(Test-Path -LiteralPath $testOutput){throw 'Use a new fixture output path.'}
        $mode=(Get-Content -LiteralPath $testManifest -Raw|ConvertFrom-Json).mode
        $code=switch($mode){'page'{'PAGE'} 'missing_reference'{'REF MathType181_MissingBookmark'} default{throw 'Unknown test field mode.'}}
        $section=$script:Document.Sections.Item(1);$header=$section.Headers.Item(1);$range=$header.Range.Duplicate
        try {
            $range.End=$range.End-1;$range.Collapse(0)
            $field=$script:Document.Fields.Add($range,-1,$code,$false)
            Release-ComObject $field
        } finally {Release-ComObject $range;Release-ComObject $header;Release-ComObject $section}
        Update-WordNativeFields
        $null=$script:Document.SaveAs2($testOutput,16)
    } elseif($testAction -eq 'field-report') {
        Update-WordNativeFields
    } else {throw 'Unknown field regression action.'}
    $section=$script:Document.Sections.Item(1);$header=$section.Headers.Item(1)
    try {$headerText=[string]$header.Range.Text} finally {Release-ComObject $header;Release-ComObject $section}
    Write-JsonResult @{ok=$true;output_path=$testOutput;field_update=$script:WordFieldUpdateReport;header_text=$headerText}
} catch {Write-JsonResult @{ok=$false;error=$_.Exception.Message};exit 1}
finally {Stop-Word;Restore-MathTypePreferences;Exit-BridgeLock}
