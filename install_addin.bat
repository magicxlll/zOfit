@echo off
setlocal enabledelayedexpansion
chcp 65001 >nul
set "SILENT=0"
set "DRYRUN=0"
for %%A in (%*) do (
  if /I "%%~A"=="--silent" set "SILENT=1"
  if /I "%%~A"=="--dry-run" set "DRYRUN=1"
)

echo ============================================================
echo   zOfit QS Pro - Cai dat tu dong Excel Add-in (.xlam)
echo ============================================================

set "SRC_XLAM=%~dp0dist\zOfit_QS_Pro.xlam"
if not exist "%SRC_XLAM%" (
  echo [FAIL] Khong tim thay "%SRC_XLAM%"
  if "%SILENT%"=="0" pause
  exit /b 1
)

if "%DRYRUN%"=="1" (
  echo [DRY-RUN] Source XLAM OK: "%SRC_XLAM%"
  echo [DRY-RUN] Target AddIns dir: "%APPDATA%\Microsoft\AddIns\zOfit_QS_Pro.xlam"
  if "%SILENT%"=="0" pause
  exit /b 0
)

powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "$src = '%SRC_XLAM%';" ^
  "$addinsDir = Join-Path $env:APPDATA 'Microsoft\AddIns';" ^
  "if (-not (Test-Path $addinsDir)) { New-Item -ItemType Directory -Path $addinsDir | Out-Null };" ^
  "$dst = Join-Path $addinsDir 'zOfit_QS_Pro.xlam';" ^
  "Copy-Item $src $dst -Force;" ^
  "$xl = New-Object -ComObject Excel.Application;" ^
  "$xl.Visible = $false;" ^
  "$xl.Workbooks.Add() | Out-Null;" ^
  "$addin = $xl.AddIns.Add($dst, $true);" ^
  "$addin.Installed = $true;" ^
  "$xl.Quit();" ^
  "[System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null;" ^
  "Write-Host 'Da cai dat va kich hoat thanh cong:' $dst"
if errorlevel 1 exit /b 1
if "%SILENT%"=="0" pause
exit /b 0
