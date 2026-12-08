param([string]$Python,[switch]$SkipBrowser)
$ErrorActionPreference='Stop'
$project=[IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
Set-Location -LiteralPath $project
function Test-PythonVersion([string]$Executable,[string[]]$Flags=@()) {
    $oldPreference=$ErrorActionPreference
    try {
        $ErrorActionPreference='SilentlyContinue'
        & $Executable @Flags -c "import sys; sys.exit(sys.version_info < (3,11))" 2>$null | Out-Null
        return ($LASTEXITCODE -eq 0)
    } catch {
        return $false
    } finally {
        $ErrorActionPreference=$oldPreference
    }
}
$ratePython=Join-Path $project '.venv/Scripts/python.exe'
if (Test-Path -LiteralPath $ratePython) {
    if (-not (Test-PythonVersion $ratePython)) {
        throw 'The existing .venv cannot run Python 3.11+. Rename .venv and run First Install again. Keep the project data and settings.'
    }
} else {
    $pythonFlags=@()
    if ($Python) {
        $explicit=Get-Command -Name $Python -CommandType Application -ErrorAction SilentlyContinue
        if (-not $explicit -or -not (Test-PythonVersion $explicit.Source)) {
            throw 'The specified Python must be an installed Python 3.11+ executable.'
        }
        $Python=$explicit.Source
    } else {
        $launcher=Get-Command py.exe -CommandType Application -ErrorAction SilentlyContinue
        if ($launcher -and (Test-PythonVersion $launcher.Source @('-3'))) {
            $Python=$launcher.Source
            $pythonFlags=@('-3')
        } else {
            foreach ($candidate in (Get-Command python.exe -CommandType Application -All -ErrorAction SilentlyContinue)) {
                if ($candidate.Source -notlike '*\Microsoft\WindowsApps\*' -and (Test-PythonVersion $candidate.Source)) {
                    $Python=$candidate.Source
                    break
                }
            }
        }
        if (-not $Python) { throw 'Install Python 3.11+ and enable the Python launcher or Add Python to PATH, then run First Install again.' }
    }
    Write-Output "Creating .venv using $Python $pythonFlags"
    & $Python @pythonFlags -m venv .venv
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
