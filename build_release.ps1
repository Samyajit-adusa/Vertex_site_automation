param([string]$Python = ".venv\Scripts\python.exe")

$ErrorActionPreference = "Stop"
Set-StrictMode -Version Latest
Push-Location $PSScriptRoot
try {
    $Python = (Resolve-Path $Python).Path
    $Version = & $Python scripts\release.py version
    if ($LASTEXITCODE -ne 0) { throw "Invalid release version." }
    $Output = Join-Path $PSScriptRoot "dist\releases\$Version"
    if (Test-Path $Output) { throw "Release output already exists: $Output. Archive it elsewhere before rebuilding." }
    & $Python scripts\release.py check
    if ($LASTEXITCODE -ne 0) { throw "Tracked-file policy check failed." }
    & $Python -m playwright install chromium
    if ($LASTEXITCODE -ne 0) { throw "Test browser installation failed." }
    & $Python -m pytest -q
    if ($LASTEXITCODE -ne 0) { throw "Tests failed; release stopped." }
    & $Python -m pip check
    if ($LASTEXITCODE -ne 0) { throw "Dependency compatibility check failed." }
    New-Item artifacts -ItemType Directory -Force | Out-Null
    & $Python -m pip_audit --local --format json --output artifacts\security-dependencies.json
    if ($LASTEXITCODE -ne 0) { throw "Dependency security audit failed." }
    & $Python -m bandit -r automation run.py scripts -ll -f json -o artifacts\security-release-bandit.json
    if ($LASTEXITCODE -ne 0) { throw "Medium/high static security findings block release." }

    # Keep fresh staging paths short for Windows installations without long-path support.
    $Stage = Join-Path $PSScriptRoot "build\r-$([Guid]::NewGuid().ToString('N').Substring(0, 8))"
    & $Python scripts\release.py stage $Stage
    if ($LASTEXITCODE -ne 0) { throw "Source staging failed." }
    & $Python -m PyInstaller --noconfirm --clean --distpath "$Stage\windows" --workpath "$Stage\pyinstaller" VertexBCI.spec
    if ($LASTEXITCODE -ne 0) { throw "PyInstaller build failed." }

    $Release = Join-Path $Stage "windows\VertexBCI"
    $PreviousBrowserPath = $env:PLAYWRIGHT_BROWSERS_PATH
    try {
        # A previously used browser cache can contain debug logs or other local data.
        $env:PLAYWRIGHT_BROWSERS_PATH = Join-Path $Release "browsers"
        & $Python -m playwright install chromium
        if ($LASTEXITCODE -ne 0) { throw "Chromium installation failed." }
    } finally {
        $env:PLAYWRIGHT_BROWSERS_PATH = $PreviousBrowserPath
    }

    $Dependencies = & $Python -m pip list --format json
    if ($LASTEXITCODE -ne 0) { throw "Could not record build dependency versions." }
    $Dependencies | Out-File (Join-Path $Release "BUILD-DEPENDENCIES.json") -Encoding utf8
    & $Python scripts\release.py package $Stage $Output
    if ($LASTEXITCODE -ne 0) { throw "Release packaging or integrity check failed." }
    Write-Output "Data-free release ready in $Output. Supply approved workbooks separately; complete IT signing and acceptance testing before distribution."
} finally {
    Pop-Location
}
