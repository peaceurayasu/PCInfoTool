@echo off
rem =====================================================
rem PC Recovery: make ONLY the boot ISO (for Ventoy, Hyper-V, etc.)
rem Just double-click this file. It asks for administrator rights,
rem builds PCRecovery_yyyymmdd.iso and puts it on your Desktop.
rem Needs: Windows ADK (Deployment Tools) + WinPE add-on.
rem If a Windows 11 ISO is placed in THIS folder, it is used automatically:
rem install.wim (repair source) and WinRE go INSIDE the recovery ISO.
rem Without a Windows ISO, the recovery ISO is built without them.
rem =====================================================
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -Command "Get-ChildItem -LiteralPath '%~dp0' -Recurse -Filter *.ps1 | Unblock-File"
powershell -NoProfile -ExecutionPolicy Bypass -Command "Start-Process powershell -Verb RunAs -ArgumentList @('-NoProfile','-ExecutionPolicy','Bypass','-NoExit','-File',('\"' + '%~dp0Build-RecoveryUsb.ps1' + '\"'),'-IsoOnly','-AutoIso','-CopyToDesktop')"
exit /b
