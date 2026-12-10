@echo off
setlocal
cd /d "%~dp0"

set "DLL=%CD%\OfficeImageLens.dll"
if not exist "%DLL%" (
  echo OfficeImageLens.dll not found. Run build.bat first.
  exit /b 1
)

rem Derive the file:/// URL from this script's own folder. No hard-coded path.
set "CODEBASE=file:///%DLL:\=/%"

set "FAILED="
call :regclsid "{D7A9C3E1-4F62-4B1A-9E88-2C6F1A3B7D10}" "ImageLens.WordAddin"
call :regclsid "{D7A9C3E1-4F62-4B1A-9E88-2C6F1A3B7D11}" "ImageLens.ExcelAddin"
call :regclsid "{D7A9C3E1-4F62-4B1A-9E88-2C6F1A3B7D12}" "ImageLens.PowerPointAddin"

call :regaddin "Word"
call :regaddin "Excel"
call :regaddin "PowerPoint"

if defined FAILED (
  echo INSTALL FAILED. Make sure reg.exe is allowed on this machine.
  exit /b 1
)

echo Installed for current user. Restart Word / Excel / PowerPoint to load the add-in.
echo Registered CodeBase: %CODEBASE%
endlocal
exit /b 0

:regclsid
set "CLSID=%~1"
set "PROGID=%~2"
set "BASE=HKCU\Software\Classes\CLSID\%CLSID%"
call :add "%BASE%" /ve /t REG_SZ /d "%PROGID%" /f
call :add "%BASE%\InprocServer32" /ve /t REG_SZ /d mscoree.dll /f
call :add "%BASE%\InprocServer32" /v ThreadingModel /t REG_SZ /d Both /f
call :add "%BASE%\InprocServer32" /v Class /t REG_SZ /d "%PROGID%" /f
call :add "%BASE%\InprocServer32" /v Assembly /t REG_SZ /d "OfficeImageLens, Version=0.0.0.0, Culture=neutral, PublicKeyToken=null" /f
call :add "%BASE%\InprocServer32" /v RuntimeVersion /t REG_SZ /d v4.0.30319 /f
call :add "%BASE%\InprocServer32" /v CodeBase /t REG_SZ /d "%CODEBASE%" /f
call :add "%BASE%\ProgID" /ve /t REG_SZ /d "%PROGID%" /f
call :add "HKCU\Software\Classes\%PROGID%" /ve /t REG_SZ /d "%PROGID%" /f
call :add "HKCU\Software\Classes\%PROGID%\CLSID" /ve /t REG_SZ /d "%CLSID%" /f
goto :eof

:regaddin
set "APP=%~1"
set "PID=ImageLens.%APP%Addin"
set "KEY=HKCU\Software\Microsoft\Office\%APP%\Addins\%PID%"
call :add "%KEY%" /v FriendlyName /t REG_SZ /d "Picture Lens" /f
call :add "%KEY%" /v Description /t REG_SZ /d "Magnifier for selected pictures" /f
call :add "%KEY%" /v LoadBehavior /t REG_DWORD /d 3 /f
goto :eof

:add
reg add %* >nul 2>&1
if errorlevel 1 set "FAILED=1"
goto :eof
