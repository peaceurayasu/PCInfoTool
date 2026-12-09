@echo off
rem PCInfoTool build (runs build.ps1 without changing the execution policy)
rem usage: build.cmd   or   build.cmd -GasUrl "https://script.google.com/macros/s/.../exec"
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -Command "Get-ChildItem -LiteralPath '%~dp0' -Filter *.ps1 | Unblock-File"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0build.ps1" %*
pause
