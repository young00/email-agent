@echo off
setlocal
cd /d "%~dp0"
echo Email Agent - Classic Outlook for Windows
echo Open Classic Outlook and keep it running as the same Windows user.
echo This installs into .venv, tests local read access, and registers Codex.
echo No test email will be sent.
echo.
if exist ".venv\Scripts\python.exe" goto install
where py >nul 2>nul
if errorlevel 1 goto python
py -3 -m venv .venv || goto failed
goto install

:python
python -m venv .venv || goto failed

:install
".venv\Scripts\python.exe" -c "import sys; sys.exit(sys.version_info < (3,11))" || goto version
".venv\Scripts\python.exe" -m pip install --disable-pip-version-check -c constraints.txt . || goto failed
".venv\Scripts\python.exe" -I -m email_agent.install_image
if errorlevel 2 goto register
if not errorlevel 1 goto register
if exist ".venv\Scripts\email-agent-image.dll" (
    echo Existing image reader left unchanged. Close Email Agent before retrying.
    goto register
)
echo Trying a local build of the optional image reader.
call native\build_image.cmd
if errorlevel 1 echo Optional image support unavailable. You can run native\build_image.cmd later.
:register
".venv\Scripts\python.exe" -I -m email_agent setup --register %* || goto failed
echo.
echo Setup completed. Follow any Codex instructions above.
pause
exit /b 0

:version
echo Python 3.11 or newer is required. See README.md for setup instructions.
:failed
echo Setup stopped. Check the error above and see README.md.
pause
exit /b 1
