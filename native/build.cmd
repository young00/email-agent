@echo off
setlocal
cd /d "%~dp0.."
if not exist ".venv\Scripts\python.exe" (
    echo Install email-agent into .venv first.
    exit /b 1
)
if not exist build mkdir build
if exist "build\tools\cargo\bin\rustc.exe" (
    set "RUSTUP_HOME=%CD%\build\tools\rustup"
    set "CARGO_HOME=%CD%\build\tools\cargo"
    set "PATH=%CD%\build\tools\cargo\bin;%PATH%"
)
rustc --edition=2021 -O -C strip=symbols -o .venv\Scripts\email-agent-text-rust.exe native\read_text.rs || exit /b 1
where cl.exe >nul 2>nul
if errorlevel 1 call :compiler
if errorlevel 1 exit /b 1
cl.exe /nologo /EHsc /std:c++17 /MT /W4 /O2 /utf-8 /Fo:build\read_text.obj /Fe:.venv\Scripts\email-agent-text-cpp.exe native\read_text.cpp || exit /b 1
exit /b 0

:compiler
set "VSWHERE=%ProgramFiles(x86)%\Microsoft Visual Studio\Installer\vswhere.exe"
if not exist "%VSWHERE%" goto missing
for /f "usebackq tokens=*" %%i in (`"%VSWHERE%" -latest -products * -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath`) do set "VSROOT=%%i"
if not exist "%VSROOT%\VC\Auxiliary\Build\vcvars64.bat" goto missing
call "%VSROOT%\VC\Auxiliary\Build\vcvars64.bat"
exit /b %errorlevel%

:missing
echo Run from an x64 Developer Command Prompt with the Visual Studio C++ build tools.
exit /b 1
