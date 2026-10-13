# Forward options as plain arguments; advanced PowerShell parameters reserve --out.
$rateArguments=@($args)
$ErrorActionPreference='Stop'
$projectRoot=[IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$ratePython=Join-Path $projectRoot '.venv/Scripts/python.exe'
if (-not (Test-Path -LiteralPath $ratePython)) { throw 'Run scripts/install.ps1 to install the project environment first.' }
Push-Location $projectRoot
try { & $ratePython -X utf8 -m market_rates @rateArguments; $result=$LASTEXITCODE }
finally { Pop-Location }
exit $result
