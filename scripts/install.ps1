param([string]$Python='python',[switch]$SkipBrowser)
$ErrorActionPreference='Stop'
$project=[IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
Set-Location -LiteralPath $project
& $Python -c "import sys; assert sys.version_info >= (3,11), 'Python 3.11+ required'"
if ($LASTEXITCODE -ne 0) { throw 'Install Python 3.11+ first.' }
$ratePython=Join-Path $project '.venv/Scripts/python.exe'
if (-not (Test-Path -LiteralPath $ratePython)) {
 & $Python -m venv .venv
 if ($LASTEXITCODE -ne 0) { throw 'Could not create virtual environment.' }
}
& $ratePython -m pip install --index-url https://pypi.org/simple -r requirements.lock
if ($LASTEXITCODE -ne 0) { throw 'Dependency installation failed.' }
& $ratePython -m pip install --no-build-isolation --no-deps -e .
if ($LASTEXITCODE -ne 0) { throw 'Project installation failed.' }
if (-not $SkipBrowser) {
 & $ratePython -m playwright install chromium
 if ($LASTEXITCODE -ne 0) { throw 'Browser installation failed.' }
}
& $ratePython -c "from market_rates.runtime import ensure_configuration; ensure_configuration()"
if ($LASTEXITCODE -ne 0) { throw 'Configuration initialization failed.' }
Write-Output 'Installed. Install desktop Excel and Ollama separately, download the text model, then run the environment check.'
