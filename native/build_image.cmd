@echo off
setlocal
cd /d "%~dp0.."
if not exist ".venv\Scripts\python.exe" (
    echo Install email-agent into .venv first.
    exit /b 1
)
if not exist build mkdir build
if /i not "%VSCMD_ARG_TGT_ARCH%"=="x64" call :compiler
if errorlevel 1 exit /b 1
rem Older Windows SDKs require experimental coroutines. Probe the selected
rem compiler and C++/WinRT headers together, independently of the reader code.
set "CPP_STD=c++20"
cl.exe /nologo /EHsc /std:c++20 /MT /utf-8 /Zs native\probe_winrt.cpp >build\probe_winrt.log 2>&1
if errorlevel 1 set "CPP_STD=c++17"
echo Building image reader with /std:%CPP_STD% and Windows SDK %WindowsSDKVersion%
cl.exe /nologo /EHsc /std:%CPP_STD% /MT /W4 /O2 /utf-8 /LD ^
    /Fo:build\image_reader.obj /Fe:.venv\Scripts\email-agent-image.dll ^
    native\image_reader.cpp windowscodecs.lib ole32.lib windowsapp.lib ^
    /link /MACHINE:X64 /IMPLIB:build\email-agent-image.lib
exit /b %errorlevel%

:compiler
set "VSWHERE=%ProgramFiles(x86)%\Microsoft Visual Studio\Installer\vswhere.exe"
if not exist "%VSWHERE%" goto missing
for /f "usebackq tokens=*" %%i in (`"%VSWHERE%" -latest -products * -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath`) do set "VSROOT=%%i"
if not exist "%VSROOT%\VC\Auxiliary\Build\vcvars64.bat" goto missing
call "%VSROOT%\VC\Auxiliary\Build\vcvars64.bat"
exit /b %errorlevel%

:missing
echo Install the Visual Studio C++ x64 build tools and a Windows SDK with C++/WinRT.
exit /b 1
