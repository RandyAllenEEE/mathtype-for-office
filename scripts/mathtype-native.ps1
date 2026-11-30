# Direct native OLE creation, qualified independently for each Office host/version.
$script:NativeApi = $null
$script:NativeWindowsBefore = @()
$script:BackendUsed = 'word_bridge'
$script:BackendFallbackReason = $null

function Get-MathTypeNativeCapability {
    param([Parameter(Mandatory)][ValidateSet('powerpoint','visio')][string]$Application)
    $exe = Get-MathTypeExecutablePath
    $version = if (Test-Path -LiteralPath $exe) { (Get-Item -LiteralPath $exe).VersionInfo.ProductVersion } else { '' }
    $bits = if ([Environment]::Is64BitProcess) { 64 } else { 32 }
    $dll = Join-Path (Split-Path -Parent $exe) "System/$bits/MT6.dll"
    $available = Test-Path -LiteralPath $dll -PathType Leaf
    $libraryHash = if ($available) {(Get-FileHash -LiteralPath $dll -Algorithm SHA256).Hash.ToLowerInvariant()} else {''}
    $build = ''
    $appName = if ($Application -eq 'visio') { 'visio.exe' } else { 'POWERPNT.EXE' }
    $pathKey = Get-Item -LiteralPath "Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\$appName" -ErrorAction SilentlyContinue
    if ($null -ne $pathKey) {
        $appPath = [string]$pathKey.GetValue('')
        if ($appPath -and (Test-Path -LiteralPath $appPath)) { $build = (Get-Item -LiteralPath $appPath).VersionInfo.ProductVersion }
    }
    if (-not $build) {
        $configuration = Get-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction SilentlyContinue
        if ($null -ne $configuration) { $build = [string]$configuration.VersionToReport }
    }
    $qualified = $false
    $repairQualified = $false
    $profiles = Get-Content -LiteralPath (Join-Path $PSScriptRoot '../config/native-backends.json') -Raw | ConvertFrom-Json
    foreach ($profile in $profiles.qualified_environments) {
        if ($profile.application -eq $Application -and $profile.mathtype_version -eq $version -and
            $profile.office_build -eq $build -and $profile.process_bits -eq $bits -and
            $profile.qualified -is [bool] -and $profile.qualified -and $profile.library_sha256 -eq $libraryHash) {
            $qualified = $true
            if ($profile.PSObject.Properties['mtef_repair_qualified'] -and $profile.mtef_repair_qualified -eq $true) { $repairQualified = $true }
        }
    }
    return [ordered]@{
        application=$Application; mathtype_version=$version; office_build=$build; process_bits=$bits
        dll_path=$dll; library_sha256=$libraryHash; api_library_available=$available; qualified=($qualified -and $available)
        mtef_repair_qualified=($qualified -and $available -and $repairQualified)
        reason=$(if (-not $available) { 'The matching MathType API library is missing.' }
                 elseif (-not $qualified) { 'This host/MathType/Office build has not passed silent native creation and three cold-reopen visual checks.' }
                 else { $null })
    }
}

function Select-MathTypeBackend {
    param([Parameter(Mandatory)][string]$Application)
    $capability = Get-MathTypeNativeCapability $Application
    $script:BackendUsed = 'word_bridge'
    $script:BackendFallbackReason = $null
    if ($Backend -eq 'word_bridge') { return $capability }
    if ($capability.qualified) { $script:BackendUsed = 'native' }
    elseif ($Backend -eq 'native') { throw "Native $Application backend is unavailable: $($capability.reason)" }
    else { $script:BackendFallbackReason = $capability.reason; Write-Log -Level WARN -Message "Using word_bridge: $($capability.reason)" }
    return $capability
}

function Start-MathTypeNative {
    param([Parameter(Mandatory)][string]$Application)
    if ($null -ne $script:NativeApi) { return }
    if (-not ('MathTypeNativeApi' -as [type])) { Add-Type -Path (Join-Path $PSScriptRoot 'MathTypeNative.cs') }
    $capability = Get-MathTypeNativeCapability $Application
    if (-not $capability.qualified) { throw "Native backend is not qualified: $($capability.reason)" }
    $script:NativeWindowsBefore = @([MathTypeNativeWindows]::VisibleWindows())
    $script:NativeApi = [MathTypeNativeApi]::new($capability.dll_path)
}

function Assert-MathTypeNativeSilent {
    if (@([MathTypeNativeWindows]::VisibleWindows() | Where-Object { $_ -notin $script:NativeWindowsBefore }).Count) {
        throw 'The native API displayed a MathType editor. This run is stopped; no editor window is automated.'
    }
}

function Set-MathTypeNativeEquation {
    param([Parameter(Mandatory)]$Object, [Parameter(Mandatory)][string]$Tex)
    Assert-MathTypeNativeSilent
    # Display delimiters make single symbols valid TeX without changing their mathematical style.
    $code = $script:NativeApi.Write($Object, ('\[' + $Tex + '\]'))
    Assert-MathTypeNativeSilent
    if ($code -ne 0) { throw "MTSetEqnFromLangStr returned $code. No fallback is attempted after writing an object." }
    $size = [MathTypeNativeApi]::NaturalSize($Object)
    $code = $script:NativeApi.Save($Object)
    Assert-MathTypeNativeSilent
    if ($code -ne 0) { throw "MTCloseOleObject returned $code." }
    return ,$size
}

function Stop-MathTypeNative {
    if ($null -ne $script:NativeApi) { $script:NativeApi.Dispose(); $script:NativeApi=$null }
}
