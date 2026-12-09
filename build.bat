@echo off
setlocal
cd /d "%~dp0"

set "CSC=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if not exist "%CSC%" set "CSC=%WINDIR%\Microsoft.NET\Framework\v4.0.30319\csc.exe"
if not exist "%CSC%" (
  echo .NET Framework 4.x compiler not found. Install .NET Framework 4.8 SDK.
  exit /b 1
)

set "EXT="
for /d %%D in ("%WINDIR%\assembly\GAC\Extensibility\*") do set "EXT=%%D\Extensibility.dll"
if not defined EXT (
  for /d %%D in ("%WINDIR%\Microsoft.NET\assembly\GAC_MSIL\Extensibility\*") do set "EXT=%%D\Extensibility.dll"
)
if not defined EXT (
  echo Office Extensibility.dll not found. Install Office primary interop assemblies.
  exit /b 1
)

set "COMPRESS=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\System.IO.Compression.dll"
if not exist "%COMPRESS%" set "COMPRESS=%WINDIR%\Microsoft.NET\Framework\v4.0.30319\System.IO.Compression.dll"
if not exist "%COMPRESS%" (
  echo System.IO.Compression.dll not found.
  exit /b 1
)

"%CSC%" /nologo /target:library /platform:anycpu /optimize+ /out:OfficeImageLens.dll /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.IO.Compression.dll /r:Microsoft.CSharp.dll /r:Microsoft.VisualBasic.dll /r:"%COMPRESS%" /r:"%EXT%" src\*.cs
if errorlevel 1 (
  echo Build failed.
  exit /b 1
)

echo Build OK: %CD%\OfficeImageLens.dll
endlocal
