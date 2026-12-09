@echo off
setlocal
cd /d "%~dp0.."

set "CSC=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if not exist "%CSC%" set "CSC=%WINDIR%\Microsoft.NET\Framework\v4.0.30319\csc.exe"

set "OUT=%TEMP%\lens_preview.exe"

"%CSC%" /nologo /target:exe /out:"%OUT%" /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll src\MagnifierOverlay.cs src\Logger.cs tools\LensPreview.cs
if errorlevel 1 (
  echo Preview build failed.
  exit /b 1
)

"%OUT%" "%TEMP%"
endlocal
