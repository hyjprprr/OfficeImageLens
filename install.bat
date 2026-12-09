@echo off
setlocal
cd /d "%~dp0"

set "FAILED="

if not exist "%CD%\OfficeImageLens.dll" (
  echo OfficeImageLens.dll not found. Run build.bat first.
  exit /b 1
)

set "REGASM32=%WINDIR%\Microsoft.NET\Framework\v4.0.30319\RegAsm.exe"
set "REGASM64=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe"

if exist "%REGASM32%" (
  "%REGASM32%" /nologo /codebase "%CD%\OfficeImageLens.dll" >nul
  if errorlevel 1 set "FAILED=1"
)
if exist "%REGASM64%" (
  "%REGASM64%" /nologo /codebase "%CD%\OfficeImageLens.dll" >nul
  if errorlevel 1 set "FAILED=1"
)

reg add "HKCU\Software\Microsoft\Office\Word\Addins\ImageLens.WordAddin" /v FriendlyName /t REG_SZ /d "Picture Lens" /f >nul
if errorlevel 1 set "FAILED=1"
reg add "HKCU\Software\Microsoft\Office\Word\Addins\ImageLens.WordAddin" /v Description /t REG_SZ /d "Magnifier for selected pictures" /f >nul
if errorlevel 1 set "FAILED=1"
reg add "HKCU\Software\Microsoft\Office\Word\Addins\ImageLens.WordAddin" /v LoadBehavior /t REG_DWORD /d 3 /f >nul
if errorlevel 1 set "FAILED=1"

reg add "HKCU\Software\Microsoft\Office\Excel\Addins\ImageLens.ExcelAddin" /v FriendlyName /t REG_SZ /d "Picture Lens" /f >nul
if errorlevel 1 set "FAILED=1"
reg add "HKCU\Software\Microsoft\Office\Excel\Addins\ImageLens.ExcelAddin" /v Description /t REG_SZ /d "Magnifier for selected pictures" /f >nul
if errorlevel 1 set "FAILED=1"
reg add "HKCU\Software\Microsoft\Office\Excel\Addins\ImageLens.ExcelAddin" /v LoadBehavior /t REG_DWORD /d 3 /f >nul
if errorlevel 1 set "FAILED=1"

reg add "HKCU\Software\Microsoft\Office\PowerPoint\Addins\ImageLens.PowerPointAddin" /v FriendlyName /t REG_SZ /d "Picture Lens" /f >nul
if errorlevel 1 set "FAILED=1"
reg add "HKCU\Software\Microsoft\Office\PowerPoint\Addins\ImageLens.PowerPointAddin" /v Description /t REG_SZ /d "Magnifier for selected pictures" /f >nul
if errorlevel 1 set "FAILED=1"
reg add "HKCU\Software\Microsoft\Office\PowerPoint\Addins\ImageLens.PowerPointAddin" /v LoadBehavior /t REG_DWORD /d 3 /f >nul
if errorlevel 1 set "FAILED=1"

if defined FAILED (
  echo INSTALL FAILED. Right-click install.bat and choose "Run as administrator".
  echo If reg.exe is blocked by endpoint security, ask IT to allow it.
  exit /b 1
)

echo Installed. Restart Word / Excel / PowerPoint to load the add-in.
endlocal
