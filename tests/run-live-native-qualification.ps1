[CmdletBinding()]
param([Parameter(Mandatory)][ValidateSet('powerpoint','visio')][string]$Application,
      [Parameter(Mandatory)][string]$WorkDirectory)
$ErrorActionPreference='Stop'
$root=Split-Path -Parent $PSScriptRoot
. (Join-Path $root 'scripts/mathtype-word.ps1') -Action probe-visio -LoadOnly
if ($Application -eq 'powerpoint' -and @(Get-Process POWERPNT -ErrorAction SilentlyContinue).Count) {throw 'PowerPoint cold-start qualification requires no existing PowerPoint session; it is left untouched.'}
$manifest=Read-PresentationManifest -Path (Join-Path $PSScriptRoot 'fixtures/visual-manifest.json')
[void][IO.Directory]::CreateDirectory($WorkDirectory)
Enter-BridgeLock
$capability=Get-MathTypeNativeCapability $Application
Add-Type -Path (Join-Path $root 'scripts/MathTypeNative.cs')
$script:NativeWindowsBefore=@([MathTypeNativeWindows]::VisibleWindows())
# Test-only dependency injection: qualification must exercise the backend before it is allowlisted.
$script:NativeApi=[MathTypeNativeApi]::new($capability.dll_path)
$script:BackendUsed='native'
$output=Join-Path $WorkDirectory $(if ($Application -eq 'visio') {'native.vsdx'} else {'native.pptx'})
try {
    if ($Application -eq 'powerpoint') {
        Connect-PowerPoint
        $script:Presentation=$script:PowerPoint.Presentations.Add($false)
        foreach ($equation in $manifest.equations) {
            $slide=$script:Presentation.Slides.Add($script:Presentation.Slides.Count+1,12)
            try {$shape=Add-MathTypeEquationToSlide -Equation $equation -Slide $slide -Top 72;Release-ComObject $shape}
            finally {Release-ComObject $slide}
        }
        [void]$script:Presentation.SaveAs($output,24)
    } else {
        Connect-Visio
        $script:VisioDocument=$script:Visio.Documents.Add('')
        for ($index=0;$index -lt $manifest.equations.Count;$index++) {
            $page=if ($index -eq 0) {$script:VisioDocument.Pages.Item(1)} else {$script:VisioDocument.Pages.Add()}
            $marker=$page.DrawRectangle(2,6,4,7)
            $equation=$manifest.equations[$index]
            $marker.Text=$equation.marker
            $target=@{PageId=$page.ID;ShapeId=$marker.ID;X=3.0;Y=6.5}
            Release-ComObject $marker;Release-ComObject $page
            Add-VisioEquation $equation $target
        }
        [void]$script:VisioDocument.SaveAs($output)
    }
    Assert-MathTypeNativeSilent
    $generation=[ordered]@{ok=$true;output_path=$output;backend_used='native';native_capability=$capability
        reference_assets=@($script:ReferenceAssets);source_native_hashes=$(if ($Application -eq 'visio') {$script:VisioSourceHashes} else {@{}})}
    [IO.File]::WriteAllText((Join-Path $WorkDirectory 'generation.json'),($generation | ConvertTo-Json -Depth 10))
    Write-JsonResult $generation
} finally {Stop-Visio;Stop-PowerPoint;Stop-MathTypeNative;Exit-BridgeLock}
