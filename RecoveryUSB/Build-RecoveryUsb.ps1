# =====================================================
# PC 回復 USB を作る（技術者の PC で、管理者として実行）
# =====================================================
# Windows ADK と WinPE アドオンで WinPE を作り、回復メニュー（WinPE\RecoveryMenu.ps1）を入れて
# USB メモリに書き込む。Windows 11 の ISO を渡すと、次も一緒に入れる。
#   ・install.wim（システムファイル修復の材料。データ用パーティションに置く）
#   ・純正の回復環境 winre.wim（USB の起動メニューから選べる。スタートアップ修復・システムの復元）
#
# USB は 2 つのパーティションに分ける（USB の中身はすべて消える）
#   1. PCRECBOOT（FAT32・4GB）… 起動用。UEFI・BIOS どちらでも起動できる
#   2. PCRECOVERY（NTFS・残り）… install.wim、ログ、データの退避先
#
# 使い方（PowerShell を管理者で開いて）
#   .\Build-RecoveryUsb.ps1 -IsoPath D:\ISO\Win11_24H2_Japanese_x64.iso
#   .\Build-RecoveryUsb.ps1 -IsoPath ... -UsbDiskNumber 2 -Edition "Pro" -Lang ja
#   .\Build-RecoveryUsb.ps1 -IsoPath ... -IsoOnly          # USB に書かず、起動用 ISO だけ作る（install.wim も ISO の中に入れる）
#   build-iso.cmd をダブルクリック                         # いちばん簡単：ISO だけ作ってデスクトップに置く
#                                                          # （同じフォルダーに Windows の ISO を置くと、それを自動で使う）
#   .\Build-RecoveryUsb.ps1 -IsoPath ... -Ventoy           # Ventoy の USB に ISO と PCRecovery フォルダー（install.wim など）を置く
#   .\Build-RecoveryUsb.ps1 -IsoPath ... -Ventoy -VentoyDrive E:   # Ventoy の USB のドライブを指定（省くとラベル Ventoy を探す）
#
# 用意するもの
#   ・Windows ADK と「Windows PE アドオン」（同じ版。Windows 11 24H2 用など）
#     https://learn.microsoft.com/windows-hardware/get-started/adk-install
#   ・Windows 11 の ISO（直す PC と同じ版ほど修復の材料として合う）
#   ・16GB 以上の USB メモリ（install.wim を入れるなら 32GB 以上がおすすめ）
# =====================================================
#Requires -RunAsAdministrator
[CmdletBinding()]
param(
    [string]$IsoPath = '',
    [int]$UsbDiskNumber = -1,
    [string]$Edition = 'Pro',
    [ValidateSet('ja', 'ko')][string]$Lang = 'ja',
    [string]$WorkDir = 'C:\PCRecoveryBuild',
    [switch]$IsoOnly,
    [switch]$Ventoy,          # v1.3.0：Ventoy の USB に置く（USB は消さない）
    [string]$VentoyDrive = '',
    [switch]$CopyToDesktop,   # v1.3.1：できた ISO をデスクトップにもコピーして開く（build-iso.cmd から）
    [switch]$SkipInstallWim,
    [switch]$SkipWinRE,
    [switch]$AutoIso,        # v2.0.2：-IsoPath が無いとき、このスクリプトと同じフォルダーの Windows の ISO を探して使う（build-iso.cmd から）
    [switch]$Force           # USB 以外のディスクでも書き込みを許す（ふつうは使わない）
)

$ErrorActionPreference = 'Stop'
$script:Here = Split-Path -Parent $MyInvocation.MyCommand.Path

function Step([string]$Text) { Write-Host ''; Write-Host "==== $Text ====" -ForegroundColor Cyan }
function Info([string]$Text) { Write-Host "  $Text" }
function Warn([string]$Text) { Write-Host "  [注意] $Text" -ForegroundColor Yellow }
function Fail([string]$Text) { Write-Host "  [エラー] $Text" -ForegroundColor Red; exit 1 }

function Invoke-Exe([string]$File, [string[]]$Arguments, [switch]$AllowFail) {
    Write-Host ("  > {0} {1}" -f (Split-Path $File -Leaf), ($Arguments -join ' ')) -ForegroundColor DarkGray
    & $File @Arguments | Out-Host
    $code = $LASTEXITCODE
    if ($code -ne 0 -and -not $AllowFail) { Fail ("{0} が失敗しました（コード {1}）" -f (Split-Path $File -Leaf), $code) }
    return $code
}

# -----------------------------------------------------
# 1. ADK と WinPE アドオンを探す
# -----------------------------------------------------
Step '1. Windows ADK を確認'
$adkRoot = Join-Path ${env:ProgramFiles(x86)} 'Windows Kits\10\Assessment and Deployment Kit'
$peRoot = Join-Path $adkRoot 'Windows Preinstallation Environment\amd64'
$dtRoot = Join-Path $adkRoot 'Deployment Tools\amd64'
if (-not (Test-Path (Join-Path $dtRoot 'DISM\dism.exe'))) { Fail "Windows ADK（展開ツール）が見つかりません：$dtRoot" }
if (-not (Test-Path (Join-Path $peRoot 'en-us\winpe.wim'))) { Fail "WinPE アドオンが見つかりません：$peRoot（ADK と同じ版の「Windows PE アドオン」を入れてください）" }
$dism = Join-Path $dtRoot 'DISM\dism.exe'
$oscdimg = Join-Path $dtRoot 'Oscdimg\oscdimg.exe'
$bootsect = Join-Path $dtRoot 'BCDBoot\bootsect.exe'
$ocs = Join-Path $peRoot 'WinPE_OCs'
Info "ADK：$adkRoot"

if (-not $IsoPath -and $AutoIso) {
    # できあがりの PCRecovery_*.iso は除く。複数あれば、いちばん新しいもの
    $found = @(Get-ChildItem -LiteralPath $script:Here -Filter '*.iso' -File -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -notlike 'PCRecovery_*' } | Sort-Object LastWriteTime -Descending)
    if ($found.Count -gt 0) {
        $IsoPath = $found[0].FullName
        Info "Windows の ISO：$($found[0].Name)"
        if ($found.Count -gt 1) { Warn ('ISO が複数あるので、いちばん新しいものを使います（ほか：' + (($found | Select-Object -Skip 1 | ForEach-Object { $_.Name }) -join '、') + '）') }
    } else {
        Warn "このフォルダーに Windows の ISO がありません：$script:Here"
        Warn '修復の材料（install.wim）無しで作ります。入れたいときは、Windows 11 の ISO をこのフォルダーに置いて、もう一度実行してください。'
    }
}
if ($IsoPath -and -not (Test-Path -LiteralPath $IsoPath)) { Fail "ISO が見つかりません：$IsoPath" }
if (-not $IsoPath) { Warn 'ISO を指定していないので、install.wim（修復の材料）と純正の回復環境は入りません。'; $SkipInstallWim = $true; $SkipWinRE = $true }

# -----------------------------------------------------
# 2. 書き込む USB を決める（先に決めて、間違いを防ぐ）
# -----------------------------------------------------
$disk = $null
# v1.3.0：Ventoy の USB を先に探しておく（消さずに ISO とフォルダーを置くだけ）
$vDrive = $null
if ($Ventoy) {
    Step '2. Ventoy の USB を探す'
    if ($VentoyDrive) {
        $vDrive = $VentoyDrive.TrimEnd('\').Substring(0, 2).ToUpper()
        if (-not (Test-Path "$vDrive\")) { Fail "ドライブ $vDrive が見つかりません。" }
    } else {
        $vv = @(Get-Volume | Where-Object { $_.FileSystemLabel -eq 'Ventoy' -and $_.DriveLetter })
        if ($vv.Count -eq 1) { $vDrive = "$($vv[0].DriveLetter):" }
        elseif ($vv.Count -gt 1) { Fail ('Ventoy の USB が複数あります。-VentoyDrive E: のように指定してください：' + (($vv | ForEach-Object { "$($_.DriveLetter):" }) -join ' ')) }
        else { Warn 'Ventoy の USB が見つかりません。ISO だけ作るので、あとで手で Ventoy の USB にコピーしてください。' }
    }
    if ($vDrive) { Info "Ventoy の USB：$vDrive（中身は消しません）" }
}
if (-not $IsoOnly -and -not $Ventoy) {
    Step '2. USB メモリを選ぶ'
    $cands = @(Get-Disk | Where-Object { $_.BusType -eq 'USB' -and -not $_.IsBoot -and -not $_.IsSystem })
    if ($UsbDiskNumber -lt 0) {
        if ($cands.Count -eq 0) { Fail 'USB メモリが見つかりません。差してからもう一度実行してください。' }
        Write-Host ''
        foreach ($c in $cands) { Write-Host ("  ディスク {0}：{1}  {2} GB" -f $c.Number, $c.FriendlyName, [Math]::Round($c.Size / 1GB, 1)) }
        $ans = Read-Host '  書き込むディスクの番号を入れてください（中身はすべて消えます）'
        if ($ans -notmatch '^\d+$') { Fail '番号が正しくありません。' }
        $UsbDiskNumber = [int]$ans
    }
    $disk = Get-Disk -Number $UsbDiskNumber -ErrorAction SilentlyContinue
    if (-not $disk) { Fail "ディスク $UsbDiskNumber が見つかりません。" }
    if ($disk.IsBoot -or $disk.IsSystem) { Fail "ディスク $UsbDiskNumber は、この PC の Windows が入っているディスクです。" }
    if ($disk.BusType -ne 'USB' -and -not $Force) { Fail "ディスク $UsbDiskNumber は USB ではありません（$($disk.BusType)）。本当に使うなら -Force を付けてください。" }
    $sizeGB = [Math]::Round($disk.Size / 1GB, 1)
    if ($sizeGB -lt 7) { Fail "USB が小さすぎます（$sizeGB GB）。8GB 以上（install.wim を入れるなら 16GB 以上）を使ってください。" }
    Write-Host ''
    Write-Host ("  ディスク {0}：{1}  {2} GB を使います。中身はすべて消えます。" -f $disk.Number, $disk.FriendlyName, $sizeGB) -ForegroundColor Yellow
    if ((Read-Host '  よければ YES と入れてください') -ne 'YES') { Fail 'やめました。' }
}

# -----------------------------------------------------
# 3. WinPE の作業フォルダーを作る（copype と同じことを、環境変数なしで行う）
# -----------------------------------------------------
Step '3. WinPE の作業フォルダーを用意'
$media = Join-Path $WorkDir 'media'
$mount = Join-Path $WorkDir 'mount'
$osMount = Join-Path $WorkDir 'mount_os'
# マウント用のフォルダーを空にする。前回の作業を途中で止めると、イメージがマウントされたまま残り、
# 次の /Mount-Image が「空でないディレクトリ」（0xc1420114）で失敗するため。
function Clear-MountDir([string]$Dir) {
    if (-not (Test-Path -LiteralPath $Dir)) { New-Item -ItemType Directory -Path $Dir -Force | Out-Null; return }
    if (-not (Get-ChildItem -LiteralPath $Dir -Force -ErrorAction SilentlyContinue | Select-Object -First 1)) { return }
    Warn "前回の作業のマウントが残っているので、破棄して外します：$Dir"
    & $dism /Unmount-Image "/MountDir:$Dir" /Discard | Out-Null
    & $dism /Cleanup-Mountpoints | Out-Null
    if (-not (Get-ChildItem -LiteralPath $Dir -Force -ErrorAction SilentlyContinue | Select-Object -First 1)) { return }
    # まだマウント中なら消さない（イメージを壊さないため）
    $info = (& $dism /Get-MountedWimInfo | Out-String)
    if ($info -match [regex]::Escape($Dir)) {
        Fail "$Dir のマウントを外せませんでした。PC を再起動してから、もう一度実行してください。"
    }
    try { Remove-Item -LiteralPath $Dir -Recurse -Force -ErrorAction Stop }
    catch { Fail "$Dir を空にできませんでした。PC を再起動してから、このフォルダーを消して、もう一度実行してください。" }
    New-Item -ItemType Directory -Path $Dir -Force | Out-Null
}
Clear-MountDir $mount
Clear-MountDir $osMount
if (Test-Path $media) { Remove-Item $media -Recurse -Force }
New-Item -ItemType Directory -Path $media -Force | Out-Null
Copy-Item -Path (Join-Path $peRoot 'Media\*') -Destination $media -Recurse -Force
New-Item -ItemType Directory -Path (Join-Path $media 'sources') -Force | Out-Null
Copy-Item -Path (Join-Path $peRoot 'en-us\winpe.wim') -Destination (Join-Path $media 'sources\boot.wim') -Force
Info "作業フォルダー：$WorkDir"

# -----------------------------------------------------
# 4. WinPE に部品（PowerShell・.NET・BitLocker・日本語/韓国語フォント等）を入れる
# -----------------------------------------------------
Step '4. WinPE に部品を追加（10〜20分）'
$bootWim = Join-Path $media 'sources\boot.wim'
Invoke-Exe $dism @('/Mount-Image', "/ImageFile:$bootWim", '/Index:1', "/MountDir:$mount") | Out-Null
$ok = $false
try {
    # 順番に意味がある（後ろの部品は前の部品を前提にしている）
    $pkgs = @('WinPE-WMI', 'WinPE-NetFX', 'WinPE-Scripting', 'WinPE-PowerShell', 'WinPE-StorageWMI', 'WinPE-DismCmdlets',
        'WinPE-SecureStartup', 'WinPE-EnhancedStorage', 'WinPE-FMAPI')
    foreach ($p in $pkgs) {
        $cab = Join-Path $ocs "$p.cab"
        if (-not (Test-Path $cab)) { Warn "$p が見つからないので飛ばします"; continue }
        Invoke-Exe $dism @("/Image:$mount", '/Add-Package', "/PackagePath:$cab") | Out-Null
        $lcab = Join-Path $ocs "en-us\$($p)_en-us.cab"
        if (Test-Path $lcab) { Invoke-Exe $dism @("/Image:$mount", '/Add-Package', "/PackagePath:$lcab") | Out-Null }
    }
    foreach ($fp in @('WinPE-FontSupport-JA-JP', 'WinPE-FontSupport-KO-KR')) {
        $cab = Join-Path $ocs "$fp.cab"
        if (Test-Path $cab) { Invoke-Exe $dism @("/Image:$mount", '/Add-Package', "/PackagePath:$cab") | Out-Null } else { Warn "$fp が見つかりません（文字が化けることがあります）" }
    }

    # 回復メニューを入れる
    $rec = Join-Path $mount 'Recovery'
    New-Item -ItemType Directory -Path (Join-Path $rec 'bin') -Force | Out-Null
    $menuSrc = Join-Path $script:Here 'WinPE\RecoveryMenu.ps1'
    if (-not (Test-Path $menuSrc)) { Fail "回復メニューが見つかりません：$menuSrc" }
    Copy-Item $menuSrc -Destination $rec -Force
    [System.IO.File]::WriteAllText((Join-Path $rec 'lang.txt'), $Lang)
    if (Test-Path $bootsect) { Copy-Item $bootsect -Destination (Join-Path $rec 'bin') -Force }
    # v2.3.0：Tools フォルダー（PhotoRec など、自分で入れた道具）があれば一緒に入れる
    $toolsSrc = Join-Path $script:Here 'Tools'
    if (Test-Path $toolsSrc) {
        Copy-Item $toolsSrc -Destination $rec -Recurse -Force
        Info "Tools フォルダーを入れました（$toolsSrc）"
    }

    # 起動したらメニューを開く（閉じても、menu と打てばもう一度開ける）
    $kbd = if ($Lang -eq 'ko') { '0412:00000412' } else { '0411:00000411' }
    $startnet = @(
        '@echo off',
        'wpeinit',
        'powercfg /s 8c5e7fda-e8bf-4a96-9a85-a6e23a8c635c >nul 2>&1',
        "wpeutil SetKeyboardLayout $kbd >nul 2>&1",
        'title PC Recovery Tool',
        'echo Starting PC Recovery Tool...',
        'call X:\Windows\System32\menu.cmd',
        'echo.',
        'echo Type "menu" to open the recovery menu again, or "wpeutil reboot" to restart.'
    )
    [System.IO.File]::WriteAllText((Join-Path $mount 'Windows\System32\startnet.cmd'), ($startnet -join "`r`n") + "`r`n", (New-Object System.Text.ASCIIEncoding))
    $menuCmd = 'powershell.exe -NoProfile -ExecutionPolicy Bypass -File X:\Recovery\RecoveryMenu.ps1'
    [System.IO.File]::WriteAllText((Join-Path $mount 'Windows\System32\menu.cmd'), "@echo off`r`n$menuCmd`r`n", (New-Object System.Text.ASCIIEncoding))

    # 作業用のメモリ・時刻・言語
    $tz = if ($Lang -eq 'ko') { 'Korea Standard Time' } else { 'Tokyo Standard Time' }
    Invoke-Exe $dism @("/Image:$mount", '/Set-ScratchSpace:512') -AllowFail | Out-Null
    Invoke-Exe $dism @("/Image:$mount", "/Set-TimeZone:$tz") -AllowFail | Out-Null
    $ok = $true
} finally {
    if ($ok) { Invoke-Exe $dism @('/Unmount-Image', "/MountDir:$mount", '/Commit') | Out-Null }
    else { & $dism /Unmount-Image /MountDir:$mount /Discard | Out-Null }
}
# 消した部品のぶんを詰めて小さくする
$tmpWim = Join-Path $WorkDir 'boot_export.wim'
if (Test-Path $tmpWim) { Remove-Item $tmpWim -Force }
Invoke-Exe $dism @('/Export-Image', "/SourceImageFile:$bootWim", '/SourceIndex:1', "/DestinationImageFile:$tmpWim", '/Compress:max') | Out-Null
Move-Item $tmpWim $bootWim -Force
Info ('boot.wim：{0} MB' -f [Math]::Round((Get-Item $bootWim).Length / 1MB))

# -----------------------------------------------------
# 5. ISO から install.wim（修復の材料）と winre.wim（純正の回復環境）を取り出す
# -----------------------------------------------------
$installWim = Join-Path $WorkDir 'install.wim'
# 今回取り出したときだけ使う（前回の作業フォルダーに残った古い install.wim を使わない）
$haveInstallWim = $false
$winre = Join-Path $media 'sources\winre.wim'
if ($IsoPath -and (-not $SkipInstallWim -or -not $SkipWinRE)) {
    Step '5. ISO から修復の材料を取り出す（10〜30分）'
    $iso = Mount-DiskImage -ImagePath (Resolve-Path $IsoPath).Path -PassThru
    try {
        $isoLetter = ($iso | Get-Volume).DriveLetter
        $src = $null
        foreach ($n in @('sources\install.wim', 'sources\install.esd')) { $p = "$($isoLetter):\$n"; if (Test-Path $p) { $src = $p; break } }
        if (-not $src) { Fail 'ISO の中に install.wim / install.esd が見つかりません（Windows の ISO ですか？）' }
        $images = @(Get-WindowsImage -ImagePath $src)
        $pick = $images | Where-Object { $_.ImageName -match [regex]::Escape($Edition) -and $_.ImageName -notmatch 'N$| N |Education|Workstation' } | Select-Object -First 1
        if (-not $pick) { $pick = $images | Where-Object { $_.ImageName -match [regex]::Escape($Edition) } | Select-Object -First 1 }
        if (-not $pick) {
            Write-Host ''
            foreach ($im in $images) { Write-Host ("  {0}：{1}" -f $im.ImageIndex, $im.ImageName) }
            $ans = Read-Host '  使うエディションの番号を入れてください'
            $pick = $images | Where-Object { $_.ImageIndex -eq [int]$ans } | Select-Object -First 1
            if (-not $pick) { Fail 'エディションが正しくありません。' }
        }
        Info ("エディション：{0}（番号 {1}）" -f $pick.ImageName, $pick.ImageIndex)
        if (Test-Path $installWim) { Remove-Item $installWim -Force }
        # 1 つのエディションだけを取り出して小さくする（ESD でも WIM にする。DISM の修復の材料に使えるように）
        Invoke-Exe $dism @('/Export-Image', "/SourceImageFile:$src", "/SourceIndex:$($pick.ImageIndex)", "/DestinationImageFile:$installWim", '/Compress:max', '/CheckIntegrity') | Out-Null
        $ver = (Get-WindowsImage -ImagePath $installWim -Index 1).Version
        Info ("install.wim：{0} MB（ビルド {1}）" -f [Math]::Round((Get-Item $installWim).Length / 1MB), $ver)
        $haveInstallWim = -not $SkipInstallWim
    } finally {
        Dismount-DiskImage -ImagePath (Resolve-Path $IsoPath).Path | Out-Null
    }
    if (-not $SkipWinRE) {
        Info '純正の回復環境（winre.wim）を取り出しています…'
        Clear-MountDir $osMount
        Invoke-Exe $dism @('/Mount-Image', "/ImageFile:$installWim", '/Index:1', "/MountDir:$osMount", '/ReadOnly') | Out-Null
        try {
            $re = Join-Path $osMount 'Windows\System32\Recovery\Winre.wim'
            if (Test-Path -LiteralPath $re) {
                Copy-Item -LiteralPath $re -Destination $winre -Force
                (Get-Item $winre -Force).Attributes = 'Normal'
                Info ('winre.wim：{0} MB' -f [Math]::Round((Get-Item $winre).Length / 1MB))
            } else { Warn 'install.wim の中に Winre.wim がありませんでした。純正の回復環境は入れません。' }
        } finally {
            & $dism /Unmount-Image /MountDir:$osMount /Discard | Out-Null
        }
    }
}

# -----------------------------------------------------
# 6. 起動メニューに「純正の回復環境」を足す（UEFI 用と BIOS 用の両方の BCD）
# -----------------------------------------------------
$ids = @{}
if (Test-Path $winre) {
    Step '6. 起動メニューに純正の回復環境を追加'
    foreach ($kind in @('UEFI', 'BIOS')) {
        $store = if ($kind -eq 'UEFI') { Join-Path $media 'EFI\Microsoft\Boot\BCD' } else { Join-Path $media 'Boot\BCD' }
        if (-not (Test-Path $store)) { Warn "$kind 用の BCD がありません：$store"; continue }
        $enum = (& bcdedit.exe /store $store /enum '{default}') -join "`n"
        if ($enum -notmatch 'ramdisk=\[boot\]\\sources\\boot\.wim,(\{[^}]+\})') { Warn "$kind 用の BCD の形が想定と違うので飛ばします"; continue }
        $rdOpt = $Matches[1]
        $copy = (& bcdedit.exe /store $store /copy '{default}' /d 'Windows RE (Microsoft standard)') -join ' '
        if ($copy -notmatch '(\{[0-9a-fA-F-]{36}\})') { Warn "$kind 用のエントリを作れませんでした"; continue }
        $id = $Matches[1]
        $dev = "ramdisk=[boot]\sources\winre.wim,$rdOpt"
        & bcdedit.exe /store $store /set $id device $dev | Out-Null
        & bcdedit.exe /store $store /set $id osdevice $dev | Out-Null
        & bcdedit.exe /store $store /set '{default}' description 'PC Recovery Tool' | Out-Null
        & bcdedit.exe /store $store /displayorder $id /addlast | Out-Null
        & bcdedit.exe /store $store /timeout 10 | Out-Null
        $ids[$kind] = $id
        Info "$kind：$id"
    }
}
# 回復メニューが見分けるための目印
[System.IO.File]::WriteAllText((Join-Path $media 'PCRecoveryBoot.tag'), 'PC Recovery boot partition')
if ($ids.Count) {
    $lines = @(); foreach ($k in $ids.Keys) { $lines += "$k=$($ids[$k])" }
    [System.IO.File]::WriteAllText((Join-Path $media 'PCRecoveryWinRE.txt'), ($lines -join "`r`n"))
}

# -----------------------------------------------------
# 7a. ISO だけ作る
# -----------------------------------------------------
if ($IsoOnly -or $Ventoy) {
    Step '7. 起動用 ISO を作る'
    $out = Join-Path $WorkDir ('PCRecovery_{0}.iso' -f (Get-Date -Format 'yyyyMMdd'))
    # v2.0.2：ISO だけ作るときは、install.wim を ISO の中（sources）に入れて、ISO 1つで修復の材料まで持てるようにする。
    # 回復メニューは PCRecoveryMedia.tag のあるドライブの sources\install.wim も探す。
    $embedded = $false
    if ($IsoOnly -and -not $Ventoy -and $haveInstallWim) {
        Info 'install.wim を ISO の中に入れています…'
        # コピーすると数 GB を2つ持つので移す（このあと作業フォルダーの install.wim は使わない）
        Move-Item $installWim (Join-Path $media 'sources\install.wim') -Force
        [System.IO.File]::WriteAllText((Join-Path $media 'PCRecoveryMedia.tag'), 'PC Recovery boot media (install.wim inside)')
        $embedded = $true
    }
    $etfs = Join-Path $dtRoot 'Oscdimg\etfsboot.com'
    $efis = Join-Path $dtRoot 'Oscdimg\efisys.bin'
    Invoke-Exe $oscdimg @('-m', '-o', '-u2', '-udfver102', "-bootdata:2#p0,e,b$etfs#pEF,e,b$efis", $media, $out) | Out-Null
    Write-Host ''
    if ($Ventoy) {
        if (-not $vDrive) {
            Write-Host "ISO を作りました：$out" -ForegroundColor Green
            Write-Host 'Ventoy の USB の好きなフォルダー（例：PCRecovery）にコピーしてください。最初に起動したとき、回復メニューが PCRecovery フォルダーを作ります。'
            if ($haveInstallWim) { Write-Host "修復の材料（$installWim）は、Ventoy の USB の PCRecovery\sources\install.wim にコピーしてください。" }
            exit 0
        }
        Step '8. Ventoy の USB に置く'
        $vd = Join-Path $vDrive 'PCRecovery'
        New-Item -ItemType Directory -Path $vd -Force | Out-Null
        # 前の版の ISO は消してから置く（Ventoy のメニューに2つ出ないように）
        Get-ChildItem -Path $vd -Filter 'PCRecovery_*.iso' -File -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue
        $isoName = Split-Path $out -Leaf
        $needGB = [Math]::Ceiling((Get-Item $out).Length / 1GB) + $(if ($haveInstallWim) { [Math]::Ceiling((Get-Item $installWim).Length / 1GB) } else { 0 }) + 1
        $freeGB = [Math]::Floor((Get-PSDrive -Name $vDrive.Substring(0, 1)).Free / 1GB)
        if ($freeGB -lt $needGB) { Fail ("Ventoy の USB の空きが足りません（{0} GB 必要、空き {1} GB）。" -f $needGB, $freeGB) }
        Info "ISO をコピーしています… → $vd\$isoName"
        Copy-Item $out (Join-Path $vd $isoName) -Force
        foreach ($sub in @('sources', 'PCRecoveryLogs', 'Backup', 'scratch')) {
            New-Item -ItemType Directory -Path (Join-Path $vd $sub) -Force | Out-Null
            # Ventoy は .wim・.iso もメニューに出すので、このフォルダーは見ないようにさせる
            [System.IO.File]::WriteAllText((Join-Path $vd "$sub\.ventoyignore"), '')
        }
        [System.IO.File]::WriteAllText((Join-Path $vd 'PCRecoveryData.tag'), 'PC Recovery data folder (Ventoy)')
        # v2.4.0：「回復ツールをこの PC に入れる」用に、起動イメージも置く（Ventoy では ISO の中が見えないことがあるため）
        Copy-Item $bootWim (Join-Path $vd 'sources\boot.wim') -Force
        $sdiSrc = Join-Path $media 'boot\boot.sdi'
        if (Test-Path $sdiSrc) { Copy-Item $sdiSrc (Join-Path $vd 'sources\boot.sdi') -Force }
        if ($haveInstallWim) {
            Info 'install.wim をコピーしています…'
            Copy-Item $installWim (Join-Path $vd 'sources\install.wim') -Force
        }
        $readme = @(
            'PC 回復 USB（Ventoy 版）',
            '',
            "$isoName       … Ventoy のメニューでこれを選んで起動する",
            'sources\install.wim  … システムファイル修復の材料',
            'PCRecoveryLogs\      … 回復メニューの作業記録とログ（日時ごと）',
            'Backup\              … 「データを退避する」でコピーしたもの',
            '（イメージは保存先のドライブの PCImages フォルダー）',
            '',
            ('作成日：{0}' -f (Get-Date -Format 'yyyy/MM/dd HH:mm'))
        )
        [System.IO.File]::WriteAllText((Join-Path $vd 'README.txt'), ($readme -join "`r`n"), (New-Object System.Text.UTF8Encoding($true)))
        Write-Host ''
        Write-Host '完成しました。' -ForegroundColor Green
        Write-Host "Ventoy のメニューで「$isoName」を選ぶと回復メニューが開きます（起動のモードを聞かれたら「通常モード」）。"
        Write-Host '※「純正の回復環境で再起動」ボタンは Ventoy では使えません。Windows 11 のインストール ISO の「コンピューターを修復する」を使ってください。'
        exit 0
    }
    Write-Host "完成しました：$out" -ForegroundColor Green
    if ($CopyToDesktop) {
        try {
            $desk = [Environment]::GetFolderPath('Desktop')
            $copy = Join-Path $desk (Split-Path $out -Leaf)
            # 大きい ISO を2つ持たないよう、作業フォルダーから移す
            Move-Item $out $copy -Force
            Write-Host "デスクトップに置きました：$copy" -ForegroundColor Green
            Start-Process explorer.exe -ArgumentList "/select,`"$copy`""
        } catch { Warn ('デスクトップにコピーできませんでした：' + $_.Exception.Message) }
        Write-Host ''
        Write-Host 'Ventoy の USB の好きなフォルダー（例：PCRecovery）にこの ISO をコピーすれば、Ventoy のメニューから起動できます。'
        Write-Host '最初に起動したとき、回復メニューが Ventoy の USB に PCRecovery フォルダー（ログ・退避先）を作ります。'
        if ($embedded) { Write-Host 'この ISO には修復の材料（install.wim）も入っています。ISO 1つをコピーするだけで使えます。' -ForegroundColor Green }
        else { Write-Host 'この ISO には修復の材料（install.wim）が入らないので、システムファイルの修復は PC の中の部品だけで行います。' }
        Write-Host 'このウィンドウは閉じてかまいません。'
    } else {
        if ($embedded) { Write-Host '（ISO の中に修復の材料 install.wim も入れました）' }
        else { Write-Host '（ISO には install.wim が入らないので、システムファイルの修復は PC の中の部品だけで行います）' }
    }
    exit 0
}

# -----------------------------------------------------
# 7b. USB に書き込む
# -----------------------------------------------------
Step '7. USB メモリに書き込む'
$needGB = 4.5
if ($haveInstallWim) { $needGB += [Math]::Ceiling((Get-Item $installWim).Length / 1GB) + 1 }
if ($disk.Size / 1GB -lt $needGB) { Fail ("USB の容量が足りません（{0} GB 必要）。-SkipInstallWim を付けるか、大きい USB を使ってください。" -f $needGB) }

$dp = Join-Path $WorkDir 'diskpart.txt'
@(
    "select disk $($disk.Number)",
    'clean',
    'convert mbr',
    'create partition primary size=4096',
    'format fs=fat32 quick label=PCRECBOOT',
    'active',
    'assign',
    'create partition primary',
    'format fs=ntfs quick label=PCRECOVERY',
    'assign',
    'exit'
) | Set-Content -Path $dp -Encoding ASCII
Invoke-Exe 'diskpart.exe' @('/s', $dp) | Out-Null
Start-Sleep -Seconds 3
$bootVol = Get-Partition -DiskNumber $disk.Number -PartitionNumber 1 | Get-Volume
$dataVol = Get-Partition -DiskNumber $disk.Number -PartitionNumber 2 | Get-Volume
if (-not $bootVol.DriveLetter -or -not $dataVol.DriveLetter) { Fail 'USB のパーティションにドライブ文字が付きませんでした。抜き差ししてからもう一度実行してください。' }
$B = "$($bootVol.DriveLetter):"
$Dd = "$($dataVol.DriveLetter):"
Info "起動用：$B　データ用：$Dd"

$rc = Invoke-Exe 'robocopy.exe' @($media, "$B\", '/E', '/R:1', '/W:1', '/NFL', '/NDL', '/NP') -AllowFail
if ($rc -ge 8) { Fail '起動用パーティションへのコピーに失敗しました。' }
if (Test-Path $bootsect) { Invoke-Exe $bootsect @('/nt60', $B, '/force', '/mbr') -AllowFail | Out-Null }

New-Item -ItemType Directory -Path "$Dd\sources", "$Dd\PCRecoveryLogs", "$Dd\Backup", "$Dd\scratch" -Force | Out-Null
[System.IO.File]::WriteAllText("$Dd\PCRecoveryData.tag", 'PC Recovery data partition')
if ($haveInstallWim) {
    Info 'install.wim をコピーしています…'
    Copy-Item $installWim "$Dd\sources\install.wim" -Force
}
$readme = @(
    'PC 回復 USB',
    '',
    'sources\install.wim  … システムファイル修復の材料',
    'PCRecoveryLogs\      … 回復メニューの作業記録とログ（日時ごと）',
    'Backup\              … 「データを退避する」でコピーしたもの',
    '',
    ('作成日：{0}' -f (Get-Date -Format 'yyyy/MM/dd HH:mm'))
)
[System.IO.File]::WriteAllText("$Dd\README.txt", ($readme -join "`r`n"), (New-Object System.Text.UTF8Encoding($true)))

Write-Host ''
Write-Host '完成しました。' -ForegroundColor Green
Write-Host '直したい PC にこの USB を差し、起動メニュー（F12・F11・Esc など）から USB を選んで起動してください。'
Write-Host '起動メニューで「PC Recovery Tool」を選ぶと回復メニューが開きます（「Windows RE」は純正の回復環境）。'
Write-Host '※ セキュアブートで起動できないときは、ADK と ISO の版を新しくして作り直してください。'
