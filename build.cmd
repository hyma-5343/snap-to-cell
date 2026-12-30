@echo off
setlocal EnableExtensions
cd /d "%~dp0"
set "NET=%SystemRoot%\Microsoft.NET\Framework64\v4.0.30319"
set "META=%SystemRoot%\System32\WinMetadata"
set "GAC=%SystemRoot%\Microsoft.NET\assembly\GAC_MSIL"
if not exist "%NET%\csc.exe" goto missing
if not exist "%META%\Windows.Media.winmd" goto missing
for %%N in (System.Runtime System.Threading.Tasks System.Collections) do (
  for /d %%D in ("%GAC%\%%N\v4.*") do if exist "%%D\%%N.dll" set "%%N=%%D\%%N.dll"
)
if not exist "bin" mkdir "bin"
"%NET%\csc.exe" /nologo /utf8output /codepage:65001 /target:exe /out:bin\MakeExamples.exe ^
 /r:System.IO.Compression.dll /r:System.Drawing.dll examples\MakeExamples.cs
if errorlevel 1 exit /b 1
bin\MakeExamples.exe
if errorlevel 1 exit /b 1
set "MODE=/target:winexe /out:bin\SnapToCell.exe /main:SnapToCell.App"
set "EXTRA="
if /i "%~1"=="test" (
  set "MODE=/target:exe /out:bin\Tests.exe /main:SnapToCell.Tests"
  set "EXTRA=tests\Tests.cs"
)
"%NET%\csc.exe" /nologo /utf8output /codepage:65001 /platform:x64 /optimize+ %MODE% ^
 /r:System.Xml.Linq.dll /r:System.IO.Compression.dll /r:System.IO.Compression.FileSystem.dll ^
 /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:Microsoft.CSharp.dll ^
 /r:"%System.Runtime%" /r:"%System.Threading.Tasks%" /r:"%System.Collections%" ^
 /r:System.Runtime.WindowsRuntime.dll /r:System.Runtime.InteropServices.WindowsRuntime.dll ^
 /r:"%META%\Windows.Foundation.winmd" /r:"%META%\Windows.Globalization.winmd" ^
 /r:"%META%\Windows.Graphics.winmd" /r:"%META%\Windows.Media.winmd" /r:"%META%\Windows.Storage.winmd" ^
 src\*.cs %EXTRA%
if errorlevel 1 exit /b 1
if /i "%~1"=="test" goto run_tests
echo Built bin\SnapToCell.exe
exit /b 0
:run_tests
bin\Tests.exe %2
exit /b %errorlevel%
:missing
echo Requires 64-bit Windows 10 or 11 with .NET Framework 4.8.
exit /b 1
