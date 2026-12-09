#requires -Version 5.1
# =====================================================
# PCInfoTool の exe を作る（v1.10.0）
#
#   使い方（Windows の PowerShell で、このフォルダーにて）：
#     .\build.ps1                       … build.local.json の GasUrl を入れて作る
#     .\build.ps1 -GasUrl "https://script.google.com/macros/s/…/exec"
#
#   build.local.json（コミットしない。.gitignore 済み）の例：
#     { "GasUrl": "https://script.google.com/macros/s/…/exec", "ApiToken": "" }
#
#   ・送信先URLが入っていない（ダミーのまま）なら、作らずに止まる
#   ・リポジトリの PCInfoTool.ps1 は書き換えない（一時ファイルに入れてから exe にする）
#   ・管理者で動く exe にする（-requireAdmin）。起動し直し（昇格のための2回起動）が要らなくなり、起動が速い
#   ・ps2exe が無ければ：Install-Module ps2exe -Scope CurrentUser
# =====================================================
param(
    [string]$GasUrl,
    [string]$ApiToken,
    [string]$OutFile,
    [string]$IconFile,
    [switch]$Console      # 黒い画面つきで作りたいときだけ（ふだんは付けない）
)
$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$src  = Join-Path $here 'PCInfoTool.ps1'

$local = Join-Path $here 'build.local.json'
if (Test-Path $local) {
    $j = Get-Content $local -Raw -Encoding UTF8 | ConvertFrom-Json
    if (-not $GasUrl -and $j.GasUrl) { $GasUrl = [string]$j.GasUrl }
    if ($null -eq $ApiToken -or $ApiToken -eq '') { if ($j.ApiToken) { $ApiToken = [string]$j.ApiToken } }
}
$GasUrl = ([string]$GasUrl).Trim()
$ApiToken = ([string]$ApiToken).Trim()

if ($GasUrl -notmatch '^https://script\.google\.com/macros/s/[A-Za-z0-9_-]+/exec$') {
    throw "送信先URLが正しくありません。PC管理パッケージのウェブアプリURL（https://script.google.com/macros/s/…/exec）を -GasUrl か build.local.json に入れてください。いま：「$GasUrl」"
}
if ($ApiToken -and $ApiToken -notmatch '^[0-9a-f]{64}$') {
    throw "APIトークンの形が違います（64文字の英数字）。仮受付で使うなら空にしてください。"
}

$text = [System.IO.File]::ReadAllText($src, [System.Text.Encoding]::UTF8)
$ver = [regex]::Match($text, '\$script:AppVersion\s*=\s*"([\d.]+)"').Groups[1].Value
if (-not $ver) { throw "PCInfoTool.ps1 からバージョンが読めません" }

$urlPattern = '(?m)^\$script:BuiltInGasUrl\s*=\s*"[^"]*"'
$tokPattern = '(?m)^\$script:BuiltInApiToken\s*=\s*"[^"]*"'
if (-not [regex]::IsMatch($text, $urlPattern)) { throw "PCInfoTool.ps1 に `$script:BuiltInGasUrl の行が見つかりません" }
$text = [regex]::Replace($text, $urlPattern, { param($m) '$script:BuiltInGasUrl   = "' + $GasUrl + '"' }, 'None')
$text = [regex]::Replace($text, $tokPattern, { param($m) '$script:BuiltInApiToken = "' + $ApiToken + '"' }, 'None')
if ($text -match 'ここにデプロイIDを入れる/exec"') { throw "送信先URLを入れられませんでした" }

if (-not $OutFile) { $OutFile = Join-Path $here 'PCInfoTool.exe' }
$tmp = Join-Path $env:TEMP ("PCInfoTool_build_{0}.ps1" -f [guid]::NewGuid().ToString('N'))
[System.IO.File]::WriteAllText($tmp, $text, (New-Object System.Text.UTF8Encoding $true))
try {
    if (-not (Get-Command Invoke-ps2exe -ErrorAction SilentlyContinue)) {
        try { Import-Module ps2exe -ErrorAction Stop } catch { throw "ps2exe がありません。先に：Install-Module ps2exe -Scope CurrentUser" }
    }
    $args2 = @{
        inputFile    = $tmp
        outputFile   = $OutFile
        requireAdmin = $true
        title        = 'PC情報取得ツール'
        product      = 'PCInfoTool'
        version      = $ver
    }
    if (-not $Console) { $args2.noConsole = $true }
    if ($IconFile) { $args2.iconFile = $IconFile }
    Invoke-ps2exe @args2
} finally {
    Remove-Item $tmp -Force -ErrorAction SilentlyContinue
}

$hash = (Get-FileHash -Path $OutFile -Algorithm SHA256).Hash
Write-Host ""
Write-Host "できました：$OutFile（v$ver）"
Write-Host "送信先：$GasUrl"
Write-Host "SHA-256：$hash"
Write-Host "PC管理の「収集ツールの配布」から、この exe を登録すると、各PCが自動で更新します。"
