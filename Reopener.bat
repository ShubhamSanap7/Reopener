@echo off
setlocal
set "ROOT=%~dp0"
set "EXE=%ROOT%bin\Reopener.exe"

if not exist "%EXE%" (
    call "%ROOT%build.bat"
    if errorlevel 1 (
        echo Failed to build Reopener.exe.
        pause
        exit /b 1
    )
)

"%EXE%" %*
