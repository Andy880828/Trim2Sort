@echo off
REM ---------------------------------------------------------------------------
REM Trim2Sort launcher: update -> install packages -> download tools -> start.
REM
REM KEEP THIS FILE PURE ASCII WITH CRLF LINE ENDINGS.
REM cmd.exe reads batch files in the console code page (CP950 on Traditional
REM Chinese Windows). UTF-8 Chinese text - even inside REM comments - can swallow
REM the following line break, and with LF-only endings whole commands get cut
REM into pieces. That once made the "where uv" check fail and reinstalled uv.
REM tests/test_launcher.py enforces both rules; .gitattributes forces CRLF.
REM Messages that must be in Chinese live in app\scripts\req_git.ps1.
REM ---------------------------------------------------------------------------
cd /d "%~dp0"

REM Clear virtualenv variables left over from other projects.
set VIRTUAL_ENV=
set VENV_DIR=

echo Checking network connection...
ping -n 1 8.8.8.8 >nul 2>nul
IF %ERRORLEVEL% NEQ 0 (
    echo Warning: Network connection check failed. Git pull may not work.
    echo Continuing anyway...
) ELSE (
    echo Network connection OK.
)

REM Git is required for updates. Without it, stop and guide the user through
REM installing it instead of silently starting a version that can never update.
echo Checking if Git is installed...
where git >nul 2>nul
IF %ERRORLEVEL% NEQ 0 (
    powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0app\scripts\req_git.ps1"
    echo.
    pause
    exit /b 1
)

REM If the update fails the program still starts, but it is an OLD version.
REM Say so here; the program also shows a Chinese dialog with the reason.
echo Updating repository with git pull...
git pull
IF %ERRORLEVEL% NEQ 0 (
    echo.
    echo ============================================================
    echo  WARNING: UPDATE FAILED - an OLD version will be started.
    echo  The reason is in the git message above. Common causes:
    echo    - no network connection
    echo    - files in this folder were edited locally
    echo  Trim2Sort will show the details after it starts.
    echo ============================================================
    echo.
)

REM Old (pre-5.0) layout: downloaded tools, settings and logs lived next to the
REM program files. Move them into app\ once. The script is safe to run again.
set NEED_MIGRATE=
IF EXIST "%~dp0.venv" set NEED_MIGRATE=1
IF EXIST "%~dp0src" set NEED_MIGRATE=1
IF EXIST "%~dp0dependencies\blast+" set NEED_MIGRATE=1
IF EXIST "%~dp0logs" set NEED_MIGRATE=1
IF DEFINED NEED_MIGRATE (
    echo Moving files from the old folder layout into app...
    powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0app\scripts\migrate_layout.ps1"
    IF ERRORLEVEL 1 echo Warning: some files could not be moved. Details are shown above.
)

REM Hide the developer dot files so the folder only shows what users need.
REM git can still update them (it replaces the file), so this is safe to repeat.
attrib +h "%~dp0.gitignore" >nul 2>nul
attrib +h "%~dp0.gitattributes" >nul 2>nul

cd /d "%~dp0app"

echo Checking if uv is installed...
where uv >nul 2>nul
IF %ERRORLEVEL% NEQ 0 (
    echo uv not found. Installing uv...
    powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"
)

echo Installing Python packages...
uv sync

REM Download missing external tools (vsearch, BLAST+) and verify their sha256.
REM When everything is already present this only checks them.
echo Checking external tools...
uv run python -m src.utils.tools
IF %ERRORLEVEL% NEQ 0 (
    echo Warning: some external tools are not ready. Trim2Sort will show the details after it starts.
)

echo Starting Trim2Sort...
uv run python -m src.main

pause
