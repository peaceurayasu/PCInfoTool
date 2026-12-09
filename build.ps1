#requires -Version 5.1
# =====================================================
# PCInfoTool build script (v1.10.1)
#
# This file is ASCII only on purpose: it works even if the file loses its
# UTF-8 BOM when downloaded/copied (PowerShell 5.1 would read it as Shift-JIS).
#
# Usage (in this folder):
#   build.cmd                                   (easiest; no execution policy change)
#   .\build.ps1 -GasUrl "https://script.google.com/macros/s/.../exec"
#   .\build.ps1                                 (reads GasUrl from build.local.json)
#
# build.local.json (do not commit; in .gitignore):
#   { "GasUrl": "https://script.google.com/macros/s/.../exec", "ApiToken": "" }
#
# - Stops if no real URL is given.
# - Does not modify PCInfoTool.ps1 (writes a temp copy with the URL, then runs ps2exe).
# - Builds with -requireAdmin (no second launch for elevation = faster start).
# - Needs ps2exe:  Install-Module ps2exe -Scope CurrentUser
# =====================================================
param(
    [string]$GasUrl,
    [string]$ApiToken,
    [string]$OutFile,
    [string]$IconFile,
    [switch]$Console
)
$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$src  = Join-Path $here 'PCInfoTool.ps1'
if (-not (Test-Path $src)) { throw "PCInfoTool.ps1 not found next to build.ps1: $src" }

$local = Join-Path $here 'build.local.json'
if (Test-Path $local) {
    $j = Get-Content $local -Raw -Encoding UTF8 | ConvertFrom-Json
    if (-not $GasUrl -and $j.GasUrl) { $GasUrl = [string]$j.GasUrl }
    if (-not $ApiToken -and $j.ApiToken) { $ApiToken = [string]$j.ApiToken }
}
$GasUrl = ([string]$GasUrl).Trim().Trim('"', "'", ' ')
# Accept the full URL, a doubled URL (".../macros/s/https://.../exec"), a /a/macros/<domain>/s/ URL,
# or the deployment ID alone. Always rebuild the standard form from the deployment ID.
$ids = [regex]::Matches($GasUrl, '/s/([A-Za-z0-9_-]{20,})/(exec|dev)')
if ($ids.Count -gt 0) {
    $GasUrl = 'https://script.google.com/macros/s/' + $ids[$ids.Count - 1].Groups[1].Value + '/exec'
} elseif ($GasUrl -match '^[A-Za-z0-9_-]{20,}$') {
    $GasUrl = 'https://script.google.com/macros/s/' + $GasUrl + '/exec'
}
$ApiToken = ([string]$ApiToken).Trim()

if ($GasUrl -notmatch '^https://script\.google\.com/macros/s/[A-Za-z0-9_-]+/exec$') {
    throw "GasUrl is missing or wrong. Pass the PC-kanri web app URL (https://script.google.com/macros/s/.../exec) with -GasUrl or in build.local.json. Now: '$GasUrl'"
}
if ($ApiToken -and $ApiToken -notmatch '^[0-9a-f]{64}$') {
    throw "ApiToken must be 64 hex characters (leave it empty for token-less provisional receiving)."
}

# Read the tool as UTF-8 (with or without BOM)
$text = [System.IO.File]::ReadAllText($src, (New-Object System.Text.UTF8Encoding $false))
if ($text.IndexOf([char]0xFFFD) -ge 0) {
    throw "PCInfoTool.ps1 is not UTF-8 (it was probably re-saved in another encoding). Download it again from GitHub (Download raw file)."
}
$ver = [regex]::Match($text, '\$script:AppVersion\s*=\s*"([\d.]+)"').Groups[1].Value
if (-not $ver) { throw "Cannot read AppVersion from PCInfoTool.ps1" }

$urlPattern = '(?m)^\$script:BuiltInGasUrl\s*=\s*"[^"]*"'
$tokPattern = '(?m)^\$script:BuiltInApiToken\s*=\s*"[^"]*"'
if (-not [regex]::IsMatch($text, $urlPattern)) { throw "Line `$script:BuiltInGasUrl not found in PCInfoTool.ps1" }
$text = [regex]::Replace($text, $urlPattern, { param($m) '$script:BuiltInGasUrl   = "' + $GasUrl + '"' }, 'None')
$text = [regex]::Replace($text, $tokPattern, { param($m) '$script:BuiltInApiToken = "' + $ApiToken + '"' }, 'None')
if ($text.IndexOf('$script:BuiltInGasUrl   = "' + $GasUrl + '"') -lt 0) { throw "Failed to put the URL into the script" }

if (-not $OutFile) { $OutFile = Join-Path $here 'PCInfoTool.exe' }
$tmp = Join-Path $env:TEMP ("PCInfoTool_build_{0}.ps1" -f [guid]::NewGuid().ToString('N'))
# Temp copy is written WITH BOM so ps2exe / PowerShell 5.1 read Japanese correctly
[System.IO.File]::WriteAllText($tmp, $text, (New-Object System.Text.UTF8Encoding $true))
try {
    if (-not (Get-Command Invoke-ps2exe -ErrorAction SilentlyContinue)) {
        try { Import-Module ps2exe -ErrorAction Stop } catch { throw "ps2exe is not installed. Run first:  Install-Module ps2exe -Scope CurrentUser" }
    }
    # Title "PC jouhou shutoku tool" in Japanese, kept as Base64 so this file stays ASCII
    $title = [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String('UEPmg4XloLHlj5blvpfjg4Tjg7zjg6s='))
    $p = @{
        inputFile    = $tmp
        outputFile   = $OutFile
        requireAdmin = $true
        title        = $title
        product      = 'PCInfoTool'
        version      = $ver
    }
    if (-not $Console) { $p.noConsole = $true }
    if ($IconFile) { $p.iconFile = $IconFile }
    Invoke-ps2exe @p
} finally {
    Remove-Item $tmp -Force -ErrorAction SilentlyContinue
}

if (-not (Test-Path $OutFile)) { throw "ps2exe did not create $OutFile" }
$hash = (Get-FileHash -Path $OutFile -Algorithm SHA256).Hash
Write-Host ""
Write-Host "Done: $OutFile (v$ver)"
Write-Host "URL : $GasUrl"
Write-Host "SHA-256: $hash"
Write-Host "Register this exe in PC-kanri > Settings > distribution of the collection tool; PCs update automatically."
