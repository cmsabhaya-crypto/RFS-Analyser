@echo off
REM Rudra Finserve - first-time install, or update after new changes are merged.
REM Double-click this file. It takes a few minutes the first time.
cd /d "%~dp0.."
echo Getting the latest version...
git pull
echo Installing / updating the app...
uv sync || goto :fail
call npx --yes pnpm --dir frontend install || goto :fail
call npx --yes pnpm --dir frontend build || goto :fail
echo.
echo Done. Now double-click Start-RFS-Analyser.bat
pause
exit /b 0
:fail
echo.
echo Something went wrong. Take a screenshot of this window and share it.
pause
exit /b 1
