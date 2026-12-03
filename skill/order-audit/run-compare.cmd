@echo off
setlocal
pwsh -NoProfile -ExecutionPolicy Bypass -File "%~dp0run.ps1" -Mode compare %*
exit /b %errorlevel%
