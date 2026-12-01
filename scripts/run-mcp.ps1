# Shared Windows launcher. Keep stdout reserved for the Python server's JSON-RPC.
[CmdletBinding()]
param()

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Get-PythonCandidates {
    Get-Command python.exe, python3.exe -CommandType Application -All -ErrorAction SilentlyContinue |
        Where-Object { $_.Source -notmatch '\\Microsoft\\WindowsApps\\' } |
        Select-Object -ExpandProperty Source
    foreach ($root in @('HKCU:\Software\Python\PythonCore', 'HKLM:\Software\Python\PythonCore',
                       'HKLM:\Software\WOW6432Node\Python\PythonCore')) {
        $versions = Get-ChildItem -LiteralPath $root -ErrorAction SilentlyContinue |
            Sort-Object { if ($_.PSChildName -match '^\d+\.\d+') { [version]$Matches[0] } else { [version]'0.0' } } -Descending
        foreach ($version in $versions) {
            $install = Get-Item -LiteralPath ($version.PSPath + '\InstallPath') -ErrorAction SilentlyContinue
            if ($null -eq $install) { continue }
            $program = $install.GetValue('ExecutablePath')
            $folder = $install.GetValue('')
            if ($program) { $program }
            elseif ($folder) { Join-Path $folder 'python.exe' }
        }
    }
}

$server = Join-Path $PSScriptRoot 'mcp_server.py'
$override = $env:MATHTYPE_OFFICE_PYTHON
$candidates = if ($override) { @($override) } else { @(Get-PythonCandidates) }
$python = $null
foreach ($candidate in ($candidates | Select-Object -Unique)) {
    if (-not [IO.Path]::IsPathRooted($candidate) -or -not (Test-Path -LiteralPath $candidate -PathType Leaf)) { continue }
    try {
        $reported = & $candidate -c 'import sys; sys.exit(1) if sys.version_info < (3,8) else print(sys.executable)' 2>$null
        if ($LASTEXITCODE -eq 0 -and $reported -is [string] -and (Test-Path -LiteralPath $reported -PathType Leaf)) {
            $python = $reported
            break
        }
    } catch { continue }
}
if (-not $python) {
    $message = if ($override) { 'MATHTYPE_OFFICE_PYTHON must point to a working Python 3.8+ executable.' }
               else { 'Python 3.8+ was not found on PATH or in the Windows Python registry. Set MATHTYPE_OFFICE_PYTHON to its absolute executable path.' }
    [Console]::Error.WriteLine("[mathtype-for-office] $message")
    exit 1
}

# Release the installation directory so the host can replace the plugin while this server is running.
$tempDirectory = [IO.Path]::GetTempPath()
Set-Location -LiteralPath $tempDirectory
[IO.Directory]::SetCurrentDirectory($tempDirectory)
& $python $server
exit $LASTEXITCODE
