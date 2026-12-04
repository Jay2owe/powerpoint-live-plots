@echo off
rem Installs (or with /uninstall removes) the Live plot add-in for PowerPoint on this computer.
rem One-time per computer. Restart PowerPoint afterwards.
setlocal
set "ID=12f3af85-e953-495d-8d32-a4850afd8b2c"
set "KEY=HKCU\Software\Microsoft\Office\16.0\WEF\Developer"
set "DEST=%LOCALAPPDATA%\PowerPoint Live Plots"
if /i "%~1"=="/uninstall" (
  reg delete "%KEY%" /v %ID% /f >nul 2>&1
  echo Live plot add-in removed. Restart PowerPoint.
  goto :end
)
if not exist "%~dp0manifest.xml" (
  echo manifest.xml must sit next to this file.
  goto :end
)
mkdir "%DEST%" 2>nul
copy /y "%~dp0manifest.xml" "%DEST%\manifest.xml" >nul
reg add "%KEY%" /v %ID% /t REG_SZ /d "%DEST%\manifest.xml" /f >nul
echo Live plot add-in installed. Quit and reopen PowerPoint, then live plots in any deck will load.
echo To add one to a slide: Insert ^> My Add-ins (Get Add-ins) ^> Developer Add-ins ^> Live plot.
:end
if /i not "%~2"=="/quiet" if /i not "%~1"=="/quiet" pause
endlocal
