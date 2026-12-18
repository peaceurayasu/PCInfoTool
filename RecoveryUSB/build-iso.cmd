@echo off
rem =====================================================
rem PC Recovery: make ONLY the boot ISO (for Ventoy, Hyper-V, etc.)
rem Just double-click this file. It asks for administrator rights,
rem builds PCRecovery_yyyymmdd.iso and copies it to your Desktop.
rem Needs: Windows ADK (Deployment Tools) + WinPE add-on. No Windows ISO needed.
rem =====================================================
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -Command "Get-ChildItem -LiteralPath '%~dp0' -Recurse -Filter *.ps1 | Unblock-File"
powershell -NoProfile -ExecutionPolicy Bypass -Command "Start-Process powershell -Verb RunAs -ArgumentList @('-NoProfile','-ExecutionPolicy','Bypass','-NoExit','-File',('\"' + '%~dp0Build-RecoveryUsb.ps1' + '\"'),'-IsoOnly','-SkipInstallWim','-SkipWinRE','-CopyToDesktop')"
exit /b
