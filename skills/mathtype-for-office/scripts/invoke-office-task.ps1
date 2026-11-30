[CmdletBinding(PositionalBinding=$false)]
param([Parameter(ValueFromRemainingArguments)][string[]]$TaskArguments)
$ErrorActionPreference='Stop'
$roots=@()
if($env:MATHTYPE_WORD_PLUGIN_ROOT){$roots+=$env:MATHTYPE_WORD_PLUGIN_ROOT}
$roots+=[IO.Path]::GetFullPath((Join-Path $PSScriptRoot '../../..'))
$entry=$roots | ForEach-Object {Join-Path $_ 'scripts/mathtype_office.py'} | Where-Object {Test-Path -LiteralPath $_ -PathType Leaf} | Select-Object -First 1
if(-not $entry){throw 'Install the full MathType for Office plugin or set MATHTYPE_WORD_PLUGIN_ROOT to its root.'}
$python=Get-Command python.exe -ErrorAction SilentlyContinue | Select-Object -First 1
if(-not $python){throw 'Python is required by the full MathType for Office plugin.'}
& $python.Source $entry @TaskArguments
exit $LASTEXITCODE
