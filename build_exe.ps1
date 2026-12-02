#requires -Version 5.1
$ErrorActionPreference = "Stop"
$Root = $PSScriptRoot
$Py = Join-Path $Root ".venv\Scripts\python.exe"
if (-not (Test-Path $Py)) {
    Write-Host "Virtual environment not found at $Py" -ForegroundColor Red
    Write-Host "Follow README.md setup first (py -3.12 -m venv .venv)."
    exit 1
}

$Temp = Join-Path $Root "build\temp"
$Cache = Join-Path $Root "build\cache"
$PipCache = Join-Path $Root ".pip-cache"
New-Item -ItemType Directory -Force -Path $Temp, $Cache, $PipCache | Out-Null
$env:TEMP = $Temp
$env:TMP = $Temp
$env:MPLCONFIGDIR = $Cache
$env:PYINSTALLER_CONFIG_DIR = $PipCache

Write-Host "Gridsmith Studio build" -ForegroundColor Cyan
Write-Host "Python : $Py"
Write-Host "Temp   : $Temp"
Write-Host ""

$OutLog = Join-Path $Root "build_log.txt"
$ErrLog = Join-Path $Root "build_error.txt"
$Proc = Start-Process -FilePath $Py `
    -ArgumentList @("-m", "PyInstaller", "--noconfirm", "--clean", "Gridsmith_Studio.spec") `
    -WorkingDirectory $Root -NoNewWindow -Wait -PassThru `
    -RedirectStandardOutput $OutLog -RedirectStandardError $ErrLog
if ($Proc.ExitCode -ne 0) {
    if (Test-Path $ErrLog) { Get-Content $ErrLog -Tail 30 }
    throw "PyInstaller failed with exit code $($Proc.ExitCode). See $ErrLog"
}
if (Test-Path $OutLog) { Get-Content $OutLog -Tail 8 }

$Exe = Join-Path $Root "dist\Gridsmith_Studio.exe"
if (-not (Test-Path $Exe)) { throw "Build finished but $Exe is missing." }
$Size = [math]::Round((Get-Item $Exe).Length / 1MB, 1)
Write-Host ""
Write-Host "BUILD OK: $Exe ($Size MB)" -ForegroundColor Green
Write-Host "Double-click the EXE to launch Gridsmith Studio."
