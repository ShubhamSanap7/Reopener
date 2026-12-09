@echo off
setlocal
set "ROOT=%~dp0"
if not exist "%ROOT%bin" mkdir "%ROOT%bin"

set "FX=%SystemRoot%\Microsoft.NET\Framework64\v4.0.30319"
set "PLAT=/platform:x64"
if not exist "%FX%\csc.exe" (
    set "FX=%SystemRoot%\Microsoft.NET\Framework\v4.0.30319"
    set "PLAT="
)
if not exist "%FX%\csc.exe" (
    echo Error: .NET Framework 4.x csc.exe was not found.
    exit /b 1
)

"%FX%\csc.exe" /nologo /optimize+ %PLAT% /target:exe ^
  /reference:System.dll ^
  /reference:System.Core.dll ^
  /reference:System.Management.dll ^
  /reference:System.Web.Extensions.dll ^
  /reference:"%FX%\WPF\UIAutomationClient.dll" ^
  /reference:"%FX%\WPF\UIAutomationTypes.dll" ^
  /out:"%ROOT%bin\Reopener.exe" ^
  "%ROOT%src\*.cs"

if errorlevel 1 (
    echo Build failed.
    exit /b 1
)
echo Built "%ROOT%bin\Reopener.exe"
