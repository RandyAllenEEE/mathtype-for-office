[CmdletBinding()]
param([Parameter(Mandatory)][ValidateSet('powerpoint','visio')][string]$Application,
      [Parameter(Mandatory)][Alias('ManifestPath')][string]$FixtureManifestPath,
      [Parameter(Mandatory)][Alias('OutputPath')][string]$FixtureOutputPath)
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot '../scripts/mathtype-word.ps1') -Action probe-visio -LoadOnly
if (Test-Path -LiteralPath $FixtureOutputPath) {throw 'Fixture output already exists.'}
$manifest=Read-PresentationManifest $FixtureManifestPath
Enter-BridgeLock
try {
    if ($Application -eq 'powerpoint') {
        Connect-PowerPoint
        $script:Presentation=$script:PowerPoint.Presentations.Add($false)
        foreach ($equation in $manifest.equations) {
            $slide=$script:Presentation.Slides.Add($script:Presentation.Slides.Count+1,12)
            try {$marker=$slide.Shapes.AddTextbox(1,72,72,500,50);$marker.TextFrame.TextRange.Text=$equation.marker;Release-ComObject $marker}
            finally {Release-ComObject $slide}
        }
        $script:Presentation.SaveAs($FixtureOutputPath,24)
    } else {
        Connect-Visio
        $script:VisioDocument=$script:Visio.Documents.Add('')
        foreach ($equation in $manifest.equations) {
            $page=if ($script:VisioDocument.Pages.Item(1).Shapes.Count -eq 0) {$script:VisioDocument.Pages.Item(1)} else {$script:VisioDocument.Pages.Add()}
            try {$marker=$page.DrawRectangle(2,6,4,7);$marker.Text=$equation.marker;Release-ComObject $marker}
            finally {Release-ComObject $page}
        }
        $script:VisioDocument.SaveAs($FixtureOutputPath)
    }
} finally {Stop-PowerPoint;Stop-Visio;Exit-BridgeLock}
