@echo off
setlocal
pwsh -NoProfile -ExecutionPolicy Bypass -File "%~dp0run.ps1" -Mode standard %*
exit /b %errorlevel%
