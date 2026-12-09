@echo off
setlocal
cd /d "%~dp0"

set "REGASM32=%WINDIR%\Microsoft.NET\Framework\v4.0.30319\RegAsm.exe"
set "REGASM64=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe"

reg delete "HKCU\Software\Microsoft\Office\Word\Addins\ImageLens.WordAddin" /f >nul 2>&1
reg delete "HKCU\Software\Microsoft\Office\Excel\Addins\ImageLens.ExcelAddin" /f >nul 2>&1
reg delete "HKCU\Software\Microsoft\Office\PowerPoint\Addins\ImageLens.PowerPointAddin" /f >nul 2>&1

if exist "%REGASM32%" "%REGASM32%" /nologo /unregister "%CD%\OfficeImageLens.dll" >nul 2>&1
if exist "%REGASM64%" "%REGASM64%" /nologo /unregister "%CD%\OfficeImageLens.dll" >nul 2>&1

echo Uninstalled. Restart Office to take effect.
endlocal
