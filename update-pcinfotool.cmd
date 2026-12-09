@echo off
rem =====================================================
rem PCInfoTool one-click updater (for PCs still on an old version, e.g. v1.8.x)
rem
rem Put this file and the NEW PCInfoTool.exe in the same folder (USB stick is fine),
rem then double-click this file on the client PC.
rem It finds the installed tool from the startup task "PCInfoTool_Startup",
rem stops it, keeps a backup (.bak) and replaces it with the new exe.
rem Settings in C:\ProgramData\PCInfoTool are kept.
rem =====================================================
set "SELF=%~f0"
powershell -NoProfile -ExecutionPolicy Bypass -Command "$s = [IO.File]::ReadAllText($env:SELF); iex $s.Substring($s.IndexOf('#PS' + 'START'))"
pause
exit /b

#PSSTART
$ErrorActionPreference = 'Stop'
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $isAdmin) {
    Write-Host 'Asking for administrator rights...'
    Start-Process -FilePath "$env:SystemRoot\System32\cmd.exe" -ArgumentList ('/c "' + $env:SELF + '"') -Verb RunAs
    return
}
try {
    $dir = Split-Path -Parent $env:SELF
    $new = Join-Path $dir 'PCInfoTool.exe'
    if (-not (Test-Path -LiteralPath $new)) { throw "New PCInfoTool.exe not found next to this file: $new" }
    $newVer = (Get-Item -LiteralPath $new).VersionInfo.FileVersion

    $target = $null
    $task = Get-ScheduledTask -TaskName 'PCInfoTool_Startup' -ErrorAction SilentlyContinue
    if ($task -and $task.Actions -and $task.Actions[0].Execute) { $target = [string]$task.Actions[0].Execute }
    if (-not $target) {
        $p = Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.Path -and $_.Path -like '*PCInfoTool*.exe' } | Select-Object -First 1
        if ($p) { $target = $p.Path }
    }
    if (-not $target) { throw 'Installed PCInfoTool not found (no startup task "PCInfoTool_Startup"). Copy the new exe over the old one by hand.' }
    $target = $target.Trim('"')
    if (-not (Test-Path -LiteralPath (Split-Path -Parent $target))) { throw "Folder of the installed tool does not exist: $target" }
    if ((Test-Path -LiteralPath $target) -and ((Resolve-Path -LiteralPath $target).Path -eq (Resolve-Path -LiteralPath $new).Path)) {
        Write-Host 'This is already the installed file. Nothing to do.'
        return
    }
    $oldVer = if (Test-Path -LiteralPath $target) { (Get-Item -LiteralPath $target).VersionInfo.FileVersion } else { '(none)' }

    Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.Path -eq $target } | ForEach-Object { try { $_.Kill(); $_.WaitForExit(5000) } catch {} }
    if (Test-Path -LiteralPath $target) { Copy-Item -LiteralPath $target -Destination ($target + '.bak') -Force }
    $ok = $false
    for ($i = 0; $i -lt 10 -and -not $ok; $i++) {
        try { Copy-Item -LiteralPath $new -Destination $target -Force; $ok = $true } catch { Start-Sleep -Seconds 1 }
    }
    if (-not $ok) { throw "Could not overwrite $target (file in use?). Close the tool and try again." }

    Write-Host ''
    Write-Host 'Updated:'
    Write-Host "  $target"
    Write-Host "  $oldVer  ->  $newVer"
    Write-Host 'From now on the tool updates itself automatically (no API token needed).'
} catch {
    Write-Host ''
    Write-Host ('ERROR: ' + $_.Exception.Message) -ForegroundColor Red
}
