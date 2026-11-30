#Requires -Version 7.0
param([Parameter(Mandatory)][string]$OutputDirectory)
$ErrorActionPreference='Stop'
if(-not [IO.Path]::IsPathFullyQualified($OutputDirectory)){throw 'Use an absolute fixture directory.'}
$null=[IO.Directory]::CreateDirectory($OutputDirectory)
. (Join-Path $PSScriptRoot '../scripts/mathtype-word.ps1') -Action probe-visio -LoadOnly
Enter-BridgeLock
try {
    Start-Word
    $script:Document.Content.Text="Forward reference {{EQREF:fwd}}.`rChapter two`r{{MATH:a}}`r{{MATH:b}}`rChapter three`r{{MATH:c}}`rReferences {{EQREF:a}} and {{EQREF:c}}.`r"
    $null=$script:Document.SaveAs2((Join-Path $OutputDirectory 'word-input.docx'),16)
    Stop-Word
    Connect-Visio
    $script:VisioDocument=$script:Visio.Documents.Add('')
    $page=$script:VisioDocument.Pages.Item(1)
    Start-MathTypeNative 'visio'
    foreach($item in @(@{tex='\frac{a+b}{c+d}';name='repair_target';x=2.5},@{tex='x^2';name='leave_unchanged';x=3.5})) {
        $shape=$page.InsertObject('Equation.DSMT4',0x1000)
        $ole=$shape.Object
        try {$null=Set-MathTypeNativeEquation -Object $ole -Tex $item.tex} finally {Release-ComObject $ole}
        $ole=$shape.Object
        try {$size=[MathTypeNativeApi]::NaturalSize($ole)} finally {Release-ComObject $ole}
        $shape.NameU=$item.name
        $shape.CellsU('Width').ResultIU=$size[0]/72;$shape.CellsU('Height').ResultIU=$size[1]/72
        $shape.CellsU('PinX').ResultIU=$item.x;$shape.CellsU('PinY').ResultIU=5
        Release-ComObject $shape
    }
    Write-Log INFO 'Native formula fixture objects created.'
    $line=$page.DrawLine(1,1,2,4)
    Write-Log INFO 'Saving ungrouped seed; the Python fixture builder creates groups offline.'
    $null=$script:VisioDocument.SaveAs((Join-Path $OutputDirectory 'visio-seed.vsdx'))
    foreach($obj in @($line,$page)){Release-ComObject $obj}
} finally {Stop-MathTypeNative;Stop-Word;Stop-Visio;Exit-BridgeLock}
