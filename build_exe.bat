@echo off
setlocal
cd /d "%~dp0"

uv run --group build pyinstaller --clean --noconfirm TakeoffHelper_0_5.spec
exit /b %errorlevel%
