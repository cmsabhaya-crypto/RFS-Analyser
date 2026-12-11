@echo off
REM Rudra Finserve - start the RFS Analyser (Folioman) desktop app.
REM Double-click this file. Keep this window open while you use the app.
cd /d "%~dp0.."
uv run python -m folioman_desktop
if errorlevel 1 pause
