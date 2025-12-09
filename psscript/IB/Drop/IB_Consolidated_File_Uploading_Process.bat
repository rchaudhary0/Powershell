@echo on
setlocal enableextensions enabledelayedexpansion

echo =====================================================
echo === IB BATCH RUN STARTING... %date% %time%
echo =====================================================

REM ========= CONFIG (edit these 3 lines) =========
set "DIR=C:\psscript\IB\Drop"
set "EXT=*.xlsx"
set "PSRUN=C:\psscript\IB\IB_ConsolidatedScript.ps1"
REM ===============================================

echo Checking directory...
if not exist "%DIR%" (
  echo ERROR: Directory not found: %DIR%
  exit /b 2
)

echo Checking PowerShell runner exists...
if not exist "%PSRUN%" (
  echo ERROR: PowerShell runner not found: %PSRUN%
  exit /b 3
)

echo Searching TODAY'S %EXT% file in %DIR% ...
set "LATEST="

for /f "usebackq delims=" %%F in (`
  powershell -NoProfile -ExecutionPolicy Bypass -Command ^
    "$d='%DIR%'; $ext='%EXT%'; $today=(Get-Date).Date; " ^
    "if(-not (Test-Path $d)){ exit 2 }; " ^
    "$f=Get-ChildItem -Path $d -File -Filter $ext -ErrorAction SilentlyContinue | " ^
    "Where-Object { $_.LastWriteTime.Date -eq $today } | " ^
    "Sort-Object LastWriteTime -Descending | Select-Object -First 1; " ^
    "if($null -eq $f){ exit 13 }; $f.FullName"
`) do (
  set "LATEST=%%F"
)

if not defined LATEST (
  echo ERROR: No %EXT% files from TODAY found in: %DIR%
  exit /b 13
)

echo Latest file selected: "%LATEST%"
echo Checking if latest file is locked...

powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "try{ $fs=[IO.File]::Open('%LATEST%',[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]::None); $fs.Close(); exit 0 }catch{ exit 12 }"
if errorlevel 12 (
  echo ERROR: Latest file is locked or in use: "%LATEST%"
  exit /b 12
)

echo Launching PowerShell ETL runner...
set "PSEXE=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if not exist "%PSEXE%" set "PSEXE=powershell.exe"

echo Running: "%PSRUN%" -filePath "%LATEST%"
"%PSEXE%" -NoProfile -ExecutionPolicy Bypass -File "%PSRUN%" -filePath "%LATEST%"
set "RC=%ERRORLEVEL%"

echo ===============================================
echo PROCESS COMPLETED. Exit code returned: %RC%
echo Timestamp: %date% %time%
echo ===============================================
PAUSE
exit /b %RC%
REM PAUSE
