#requires -Version 5.0
param(
    [switch]$Settings,
    [switch]$Silent,
    [switch]$Installed,  # v1.19.0：USB からインストールした直後の起動（「インストールできました」を出す）
    [switch]$UsbOnce,    # v1.20.0：USB のまま使うと選んだあとの、管理者での起動し直し（確認画面を出さない）
    [switch]$UsbInstall  # v1.20.0：管理者でないと入れられなかったときの起動し直し（確認画面なしで入れる）
)

# =====================================================
# PC情報取得ツール
# v1.21.0
#
# 主な機能：
#   ・基本情報／イベントログ（重大・エラー、除外Event ID・上位N件指定可）／
#     ディスク使用率・S.M.A.R.T.情報（内蔵ドライブのみ、★OS表示）／
#     BitLocker暗号化状況の自動取得
#   ・ウイルス対策ソフトの状態検出、バッテリー劣化状況（3段構えのフォールバック
#     取得）、システム稼働時間チェック、クラッシュダンプ検出、前回メンテナンス
#     実行日時サマリー、ツールバージョンの送信
#   ・ディスク関連の異常イベント検出（不良ブロック・I/Oエラー・ファイルシステム
#     破損等、対象10種のEvent ID。通常のイベント要約と完全に同じ集計範囲を
#     共有し、内蔵/外付け・ドライブレターの判定つき）と、検出時のバックアップ
#     推奨確認（データ保護のため、この確認はタイムアウトでの自動スキップなし）
#   ・システム修復チェック（SFC / DISM）
#   ・ディスククリーンアップ（Windows標準、cleanmgr /sagerun。ごみ箱を含む）
#   ・メモリ最適化、ディスク最適化（デフラグ）
#   ・Windows標準メモリ診断（mdsched.exe）の起動
#   ・Windows Update状況の確認、Windows Updateの無効化（一時対処用）
#   ・OneDriveの確認（サインイン済み＝同期設定済みの場合は自動で手を出さず、
#     サインアウトを促すのみ。未サインインの場合のみ確認の上で無効化）
#   ・SMB1.0/CIFSの有効化（一方向、自動無効化なし）
#   ・空き容量の比較レポート（ディスククリーンアップ／デフラグの前後）
#   ・実行順序：情報収集 → サーバー送信 → メンテナンス処理（データを
#     先に確保してから、時間のかかる処理に入る設計）
#   ・実行タイミングの分散（ジッター）でスケジュール実行時のサーバー混雑を回避
#   ・実行日時マーカーを1つのJSONファイルに集約
#   ・ログのローテーション（既定30日で自動削除）
#   ・各機能は設定画面でON/OFF・自動実行の可否を個別に設定可能
#   ・表示モードではメイン画面から各機能を手動実行するボタンも利用可能
#   ・設定画面（-Settings）／バックグラウンド実行（-Silent）に対応
#   ・起動時にShiftキーを押しっぱなしにすると、バックグラウンド設定に
#     関わらず設定画面を開ける
#   ・Windowsログオン時の自動実行（スタートアップ登録）に対応
#   ・ログは実行ファイルと同じフォルダ内のLogsフォルダに保存
#   ・多言語対応（日本語／韓国語）。メイン画面・設定画面・確認ダイアログ・
#     ヘルプ本文・処理中の詳細ログまで含めて対応
#   ・LockService・任意の認証トークン対応（受信側GAS）、行一括読み書き・
#     TextFinderによる高速化（受信側GAS）
#   ・バージョン表示、右下にコピーライト表記
#   ・設定画面はAutoScroll対応、保存済み値が範囲外でも自動的に丸めて
#     安全に読み込む
#   ・【v1.2.0】自動更新機能：受信側GAS（v2.6.0以降）から最新バージョンを
#     確認し、SHA-256検証のうえ別プロセスでexeを差し替える（失敗時は旧版に
#     自動で戻す）。表示モードは確認のうえ更新→再起動、バックグラウンドは
#     収集・送信完了後に差し替えのみ（次回起動から新版）
#   ・【v1.3.0】SFC/DISM/デフラグをコマンドプロンプト画面で実行し、進捗を表示
#     （表示モードのみ。設定でOFF可）。処理完了後にカウントダウンで自動終了
#     （設定でOFF・秒数変更可）。更新用スクリプトをバッチ化（スマートアプリ
#     コントロール環境で未署名PowerShellスクリプトが制限される対策）
#   ・【v1.4.0】メイン画面のレイアウトを刷新：上部ヘッダー（PC名・OS・空き容量）、
#     左にGo！ボタンと13ステップの進行状況（✓／▶表示）、右に詳細ログ、
#     手動実行ボタンは自動で詰めて並ぶ配置に。ログフォルダーを開く・結果を
#     コピーするボタンを追加。確認パネルのボタン処理が呼ぶたびに重複登録
#     される不具合を修正
#   ・【v1.5.0】お客様向けの結果レポート（HTML）を自動作成。送信に失敗したら
#     3回まで送り直し、それでもだめなら保存して次回の起動時に送る。
#     フリーズ対策（Windows Update検索・ディスク/BitLocker/プリンター取得・
#     外部コマンドに上限時間、送信のタイムアウト、確認ダイアログを前面に、
#     実行中は閉じる・設定を押せないように）。説明の文章を簡潔に書き直し
#   ・【v1.6.0】メンテナンスの前にシステムの復元ポイントを作る（24時間以内に
#     あればそれを使う）。前回の結果との比較（空き容量・ディスク・イベント・
#     バッテリー・ブルースクリーン・スタートアップの変化を知らせる）。
#     スタートアップアプリの一覧（有効／無効）。どちらもレポートに載る。
#     システムの保護が無効なPCでは、その旨を表示して復元ポイントを飛ばす。
#     レポートに載せる項目を設定で選べるように
#   ・【v1.7.0】PC管理パッケージ v0.25.0 以降と連携強化：Cドライブの空き容量も
#     送る。作ったレポート（HTML）を、送信できたあとにサーバーへも送り、
#     PC管理の機器に自動で貼り付ける（届かなくても収集は失敗にしない）
#   ・【v1.8.0】PC管理パッケージ v0.54.0 以降の「トークンなしの仮受付」に対応：
#     APIトークンが空でも、レポートをサーバーへ送る。トークンが空のときは、
#     自動更新の問い合わせ（トークンが要る）をとばす
#   ・【v1.8.1】送信したあと、サーバーが返した内容（機器ID・新規／更新・登録先）を
#     ログに残す。送信先がPC管理パッケージでない（旧受信GASなど）ときは、
#     「サーバーの返事が想定と違う」と注意を出す（「送信成功」でも届いていない、を見分けるため）
#   ・【v1.8.2】画面を最前面に固定しない。exe と同じフォルダーの config.json を、
#     設定の見本として読む（このPCに設定が無いときだけ。USBで設定を持ち歩ける）
#   ・【v1.9.0】送信先URLを exe に埋め込む（$script:BuiltInGasUrl）。各PCに古いURLが
#     保存されていても、exe に入っているURLを使う（別のURLにしたいときだけ設定画面で上書き）。
#     ディスクの確認（S.M.A.R.T.・使用率・異常イベント）とデフラグを、既定で
#     Windows が入っている内蔵ドライブだけにする（設定で全内蔵ドライブに戻せる）。
#     不具合の修正：SFC/DISM/デフラグの終了コードが取れずに「エラー」と出ることがある、
#     ディスククリーンアップが「ダウンロード」フォルダーまで消すことがある、
#     メモリ最適化が実際には何もしていなかった、.ps1 で直接動かすとログが出ない、
#     IPアドレスに仮想アダプター（Hyper-V・VPN）のものが出ることがある、
#     Windows Update の保留件数が空になることがある。
#     高速化：イベントログを1回の読み込みで重大・エラーをまとめて取る、
#     ディスク一覧を使い回す、同じWMIの問い合わせを使い回す
#   ・【v1.9.1】APIトークンが空（仮受付で入ったPC）でも自動更新する。PC管理パッケージ
#     v0.109.0 以降はトークンなしでも配っているのに、ツール側が問い合わせをとばしていた。
#     サーバーが混んでいる（busy）ときは、次に起動したときにまた確かめる
#   ・【v1.10.0】基本の運用は PC管理の「トークンなしの仮受付」を開いた状態。
#     送信先・トークンが古いまま残って届かない問題をツール側で自動で直す：
#     設定画面で上書きしたURLが届かない・PC管理ではない（旧受信GASなど）ときは、
#     exe に入っているURLで送り直し、届いたら上書きを消す。APIトークンを断られた
#     （作り直された・古い）ときは、トークンなし（仮受付）で送り直し、届いたら
#     このPCのトークンを消す（登録済みのPCは、シリアルで元の顧客の機器に入る）。
#     送信先URLが入っていないときは、起動時に赤字で知らせる。exe は build.ps1 で
#     作る（URLを入れ忘れたら作らない・管理者で動く exe にする）。
#     起動の高速化：画面を先に出し、更新の確認は裏で行う（前は確認が終わるまで
#     画面が出なかった）。Shiftキーの判定でC#のコンパイルをやめる。
#     OS名・空き容量をWMIを使わずに取る。時間制限つきの処理を軽い形で動かす
#   ・【v1.11.0】処理が終わったら、すぐ自動で閉じる（カウントダウンなし。エラーで
#     中断したときは閉じずにログを残す）。OneDrive は、どのユーザーもサインイン
#     していなければ確認なしですぐ無効化（サインインして使っているPCは、これまでどおり
#     知らせるだけ）。システム修復（SFC/DISM）は確認なしで、いちばん最後に自動実行
#     （DISM → SFC の順。DISM で部品を直してから SFC で確かめるのが正しい順番）。
#     不具合の修正：v1.10.0 の起動後の処理（更新の確認・前回の未送信データ・URL未設定の
#     知らせ）が動いていなかった。設定を保存するたびに OneDrive が起動し直されていた／
#     Windows Update のサービスが触られていた（変えたときだけ反映する）。
#     OneDrive のサインイン判定が、管理者に昇格したユーザーしか見ていなかった
#   ・【v1.11.1】起動時の更新の確認が「サーバーに届きません」になる不具合を修正（裏のスレッドで
#     コマンドが読み込めていなかった。.NET だけで問い合わせる）。届かないときは理由もログに出す。
#     時間制限つきの処理の準備を、確実に動く元の形に戻す
#   ・【v1.11.2】それでも起動時の更新の確認が失敗していたため、裏で確かめられなかったときは
#     画面側でもう一度確かめる（理由はログに必ず出す）
#   ・【v1.11.3】更新の確認から裏のスレッド（ランスペース）をやめ、.NET の非同期ダウンロード（WebClient）を
#     画面のタイマーで見守る形にした。環境によって裏のスレッドの結果が返らず「確認できませんでした」になっていた
#   ・【v1.12.0】USBメモリ（USB接続のSSD/HDDも）から起動したら、C:\PCInfoTool にコピーして、そちらで
#     起動し直す。C の exe が同じか新しい版なら上書きしない。設定の見本（config.json）も一緒にコピーし、
#     自動起動のタスクが USB などを指していたら C の exe に向け直す
#   ・【v1.13.0】キーボードのショートカットキー（既定 Ctrl+Alt+P）で起動できるようにする。
#     C の exe で動いたときに、スタートメニュー（全ユーザー）にキーつきのショートカットを作る。
#     キーは設定画面で変えられる（空欄でキーなし）
#   ・【v1.14.0】設定画面をカテゴリごとのタブに分けた（基本／送信先／情報収集／メンテナンス／
#     レポート／自動実行／一時対処）。間隔などは、そのメンテナンスをオンにしたときだけ触れる。
#     自動実行のタスクは、チェックを変えたときだけ登録し直す（保存のたびに作り直していた）
#   ・【v1.15.0】「ネットワーク診断」を追加。ネットワークテスト（ルーター・DNS・インターネット・名前解決・
#     Web・PC管理まで届くかを調べ、どこで止まっているかを一言で示す）、機器スキャン（ルーター／UTM・NAS・
#     プリンター・アクセスポイント・PC などを一覧にし、管理画面を開ける。CSV 保存・コピー）、ping（回数指定・連続）
#   ・【v1.16.0】機器スキャンの結果を PC管理（v0.163.0〜）の「ネットワーク機器台帳」へ送る（スキャンが終わったら
#     自動。手動の「PC管理へ送る」ボタンも）。顧客は、このPCのシリアルからサーバーが決める。
#     設定画面を開くとエラー（null 値の式ではメソッドを呼び出せません）になっていたのを直した
#     （PowerShell は変数名の大文字・小文字を区別しないため、配置用の $L と部品用の $l がぶつかっていた）
#   ・【v1.17.0】機器スキャンを強化・高速化。ping・ポート確認を同時にたくさん走らせ、1回のスキャンが
#     だいたい 10〜20 秒で終わるようにした（前は数十秒〜）。PC名（NetBIOS）、NAS・プリンター・カメラの
#     名前と機種（mDNS／UPnP／WSD／SNMP）、MAC アドレスからメーカーを調べ、種類の見分けを細かくした
#     （ネットワークカメラを追加）。一覧は種類ごとの色分け・絞り込み・列の並べ替え・詳細表示つき。
#     「ネットワーク図」タブを追加：インターネット → ルーター → スイッチ → 各機器 の幹線図を自動で描く
#     （PNG 保存・コピー。配線そのものは分からないので種類ごとの推定）。台帳にメーカーも送る
#   ・【v1.18.0】ネットワーク診断に追加：「空いているIP・重複」（固定 IP に使える番号のまとまり、IP の重複の疑い、
#     このPCの IP 競合の記録）、「セキュリティ簡易チェック」（Telnet・http だけの管理画面・SNMP public・
#     ルーターの UPnP・リモートデスクトップ・Wi-Fi の暗号。注意の要る機器は行の色を変え、台帳にも送る）、
#     「Wi-Fi」タブ（電波の強さ・チャネルの混み具合とおすすめのチャネル・まわりの Wi-Fi・暗号）、
#     「途切れの記録」タブ（1秒ごとにルーターとインターネットへ ping。どちら側で切れたかと時刻を記録・図・CSV）。
#     PC管理の台帳で付けた名前・直した種類を、一覧と図に出す。設定「週に1回ネットワークをスキャンして台帳へ送る」
#     （バックグラウンド実行のとき。新しい機器・見つからなくなった機器は PC管理の要対応に出る。PC管理 v0.165.0〜）。
#     ネットワーク診断の関数を、バックグラウンド実行からも使えるようにファイルの前のほうへ移した
#   【v1.19.0】USB メモリから起動したときは、黙ってコピーせず確認画面を出す（インストールして起動／
#     USB のまま使う／やめる。入っている版との比較も出す）。インストール中は進み具合を見せ、終わったら
#     「完了」を出してから C:\PCInfoTool のツールを起動し、そちらでも「インストールできました」と知らせる。
#     失敗したときは理由を出して、USB のまま続けるか選べる。USB 接続のSSDの見分けを CIM で直接引くようにして速くした。
#     ログの書き込みを .NET の追記にして軽くした
#   【v1.20.0】Go！の最後のシステム修復（DISM・SFC）は、別の画面で始めるだけにして終わるのを待たない
#     （ツールはすぐ終わる。修復は続き、結果は Logs\repair_日時.log に残る。手動の修復ボタンは今までどおり待つ）。
#     USB からのインストールを速くした：管理者に上げる前に確認画面を出して、USB の exe を2回読まないようにした
#     （管理者の許可は C のツールを起動するときに1回だけ）。古い版を探すのを名前で絞り、自動起動のタスクの
#     向け直しはタスクスケジューラを直接使い（モジュールの読み込みをやめた）、わざと入れていた待ち時間を減らした
#   【v1.21.0】ショートカットキーの既定を Ctrl+Alt+T に（前の既定 Ctrl+Alt+P のままのPCは一度だけ切り替える）。
#     ディスクの故障の確認（S.M.A.R.T.・故障イベント）を、Windows の入っていない内蔵ドライブ（D: など）にも広げた
#     （設定「Windows の入ったドライブだけ」はデフラグだけに効く）。メンテナンスを止めるのは Windows のドライブの異常のときだけ。
#     不具合の修正：イベントの除外リストに 7 があり、ディスクの不良ブロック（Disk 7）を見落としていた。
#     故障イベントは出どころ（Disk・Ntfs・ストレージのドライバー）も確かめて、別の仕組みの同じ番号を拾わないようにした
# =====================================================

$script:AppVersion = "1.21.0"

# -----------------------------------------------------
# exe に埋め込む送信先（v1.9.0）
# -----------------------------------------------------
# exe を作る前に、ここを本物のウェブアプリURLに差し替える（リポジトリにはダミーのまま置く）。
# 各PCの設定にURLが保存されていても、ここに本物のURLが入っていれば、こちらを使う。
# 別のサーバーに送りたいPCだけ、設定画面の「送信先URL（上書き）」に入れる。
$script:BuiltInGasUrl   = "https://script.google.com/macros/s/ここにデプロイIDを入れる/exec"
# 顧客ごとに exe を作るなら、ここにその顧客の受信トークンを入れてもよい（各PCの設定が空のときに使う）
$script:BuiltInApiToken = ""

# -----------------------------------------------------
# 実行ファイル（exe）の場所を特定
# -----------------------------------------------------
# ログの保存先やスタートアップ登録時の実行パスに使用する。
# .ps1で直接実行した場合は $MyInvocation.MyCommand.Path が
# スクリプトのパスを返し、ps2exeでコンパイルされたexeの場合は
# 実行中プロセスのパス（=exe自身のパス）を返す。
$script:AppExePath = $MyInvocation.MyCommand.Path
if (-not $script:AppExePath -or -not (Test-Path $script:AppExePath)) {
    try { $script:AppExePath = [System.Diagnostics.Process]::GetCurrentProcess().MainModule.FileName } catch {}
}
$script:AppDir = Split-Path $script:AppExePath -Parent

# -----------------------------------------------------
# キー押下検出（起動時にShiftキーが押されているか）
# -----------------------------------------------------
# GetAsyncKeyStateは現在のグローバルなキー状態を返すWin32 APIで、
# ウィンドウが無い（フォーカスが無い）起動直後の段階でも呼び出せる。
# ここで検出しておき、管理者昇格の再起動が発生する場合は
# -Settings スイッチとして引き継ぐことで、判定のタイミングずれを防ぐ。
# v1.10.0：Add-Type で C# をその場でコンパイルすると起動が1秒ほど遅くなるので、
#   コンパイルなしで Win32 API を呼べる形（動的アセンブリ）にする。うまくいかないときだけ従来の Add-Type
$script:VK_SHIFT = 0x10
function Get-ShiftKeyHeld {
    try {
        $an = New-Object System.Reflection.AssemblyName 'EngrowKeyState'
        $ab = [System.Reflection.Emit.AssemblyBuilder]::DefineDynamicAssembly($an, [System.Reflection.Emit.AssemblyBuilderAccess]::Run)
        $mb = $ab.DefineDynamicModule('EngrowKeyState')
        $tb = $mb.DefineType('EngrowKeyStateNative', [System.Reflection.TypeAttributes]'Public, Class')
        $m = $tb.DefinePInvokeMethod('GetAsyncKeyState', 'user32.dll',
            [System.Reflection.MethodAttributes]'Public, Static, PinvokeImpl',
            [System.Reflection.CallingConventions]::Standard, [int16], [type[]]@([int]),
            [System.Runtime.InteropServices.CallingConvention]::Winapi, [System.Runtime.InteropServices.CharSet]::Auto)
        $m.SetImplementationFlags([System.Reflection.MethodImplAttributes]::PreserveSig)
        $t = $tb.CreateType()
        $v = $t::GetAsyncKeyState($script:VK_SHIFT)
        return (([int]$v) -band 0x8000) -ne 0
    } catch {}
    try {
        Add-Type @"
using System;
using System.Runtime.InteropServices;
public class EngrowKeyState {
    [DllImport("user32.dll")]
    public static extern short GetAsyncKeyState(int vKey);
}
"@
        $v2 = [EngrowKeyState]::GetAsyncKeyState($script:VK_SHIFT)
        return (([int]$v2) -band 0x8000) -ne 0
    } catch {}
    return $false
}
$script:OverrideKeyHeld = Get-ShiftKeyHeld

[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

# -----------------------------------------------------
# USBメモリから起動したときは C:\PCInfoTool にコピーして、そちらで起動し直す（v1.12.0）
# -----------------------------------------------------
# USB のまま動かすと、ログ・自動起動のタスク・自動更新がUSBの場所を指してしまい、
# USB を抜くと次から動かなくなる。C ドライブに置いた exe で動かせば、その後は自動で更新される。
#   ・C:\PCInfoTool の exe が同じか新しい版なら、上書きせずにそれを起動する（古い版に戻さない）
#   ・USB に config.json（設定の見本）があれば一緒にコピーする
#   ・自動起動のタスクが別の場所（USBなど）を指していたら、C の exe に向け直す
$script:InstallDir = Join-Path $env:SystemDrive 'PCInfoTool'
function Test-RunningFromUsb {
    try {
        if ($script:AppExePath -notmatch '\.exe$' -or $script:AppExePath -match '\\powershell(_ise)?\.exe$|\\pwsh\.exe$') { return $false }
        $root = [System.IO.Path]::GetPathRoot($script:AppExePath)
        if (-not $root -or $root -like '\\*') { return $false }                       # ネットワークの場所は対象外
        if ($root.TrimEnd('\') -ieq $env:SystemDrive) { return $false }               # もう C ドライブ
        $drive = New-Object System.IO.DriveInfo ($root)
        if ($drive.DriveType -eq [System.IO.DriveType]::Removable) { return $true }  # USBメモリ・SDカード
        if ($drive.DriveType -eq [System.IO.DriveType]::Fixed) {
            # USB接続のSSD/HDD は「固定ドライブ」と見えるので、つながり方で見分ける（内蔵の D: などはコピーしない）
            #   v1.19.0：Get-Partition / Get-Disk は Storage モジュールの読み込みで遅いので、CIM を直接引く
            try {
                $ns = 'root/Microsoft/Windows/Storage'
                $part = Get-CimInstance -Namespace $ns -ClassName MSFT_Partition -Filter ("DriveLetter='" + $root.Substring(0, 1) + "'") -OperationTimeoutSec 5 -ErrorAction Stop | Select-Object -First 1
                if (-not $part) { return $false }
                $disk = Get-CimInstance -Namespace $ns -ClassName MSFT_Disk -Filter ("Number=" + [int]$part.DiskNumber) -OperationTimeoutSec 5 -ErrorAction Stop | Select-Object -First 1
                return ([int]$disk.BusType -eq 7)   # 7 = USB
            } catch { return $false }
        }
    } catch {}
    return $false
}

# v1.19.0：WinForms を先に読み込む（USB から起動したときの確認画面で使う）
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# C:\PCInfoTool に入れる（コピー・古い版の停止・設定の見本・自動起動の向け直し）。$Step は進み具合の表示用
function Install-ToolFromUsb {
    param([scriptblock]$Step)
    if (-not $Step) { $Step = { param($n, $t) } }
    $destExe = Join-Path $script:InstallDir 'PCInfoTool.exe'
    & $Step 1 'フォルダーを用意しています（C:\PCInfoTool）'
    if (-not (Test-Path $script:InstallDir)) { New-Item -ItemType Directory -Path $script:InstallDir -Force -ErrorAction Stop | Out-Null }
    $destVer = Get-InstalledToolVersion
    if ($destVer -lt [version]$script:AppVersion) {
        & $Step 2 '動いている古い版があれば止めています'
        # v1.20.0：全部のプロセスの場所を調べると遅いので、名前で絞ってから見る
        Get-Process -Name 'PCInfoTool' -ErrorAction SilentlyContinue | Where-Object { $_.Id -ne $PID -and $_.Path -eq $destExe } | ForEach-Object { try { $_.Kill(); $_.WaitForExit(5000) | Out-Null } catch {} }
        & $Step 3 ('ツールをコピーしています（v' + $script:AppVersion + '）')
        [System.IO.File]::Copy($script:AppExePath, $destExe, $true)
        # コピーできたか確かめる（大きさが同じか）
        $a = (New-Object System.IO.FileInfo $script:AppExePath).Length
        $b = (New-Object System.IO.FileInfo $destExe).Length
        if ($a -ne $b) { throw "コピーした exe の大きさが合いません（USB：$a バイト / C：$b バイト）" }
    } else {
        & $Step 3 ('同じか新しい版（v' + $destVer + '）が入っているので、上書きしません')
    }
    $seed = Join-Path $script:AppDir 'config.json'
    if (Test-Path -LiteralPath $seed) {
        & $Step 4 '設定の見本（config.json）をコピーしています'
        [System.IO.File]::Copy($seed, (Join-Path $script:InstallDir 'config.json'), $true)
    }
    & $Step 5 '自動起動の設定を C:\PCInfoTool に向けています'
    Set-StartupTaskTarget -Exe $destExe   # 管理者でないと直せないことがある。そのときは起動した C のほうで直す
    return $destExe
}

# 自動起動のタスクが別の場所（USB など）を指していたら、この exe に向け直す。
#   v1.20.0：ScheduledTasks モジュールは読み込みが遅いので、タスクスケジューラの COM を直接使う
function Set-StartupTaskTarget {
    param([string]$Exe)
    try {
        $svc = New-Object -ComObject Schedule.Service
        $svc.Connect()
        $folder = $svc.GetFolder('\')
        $t = $null
        try { $t = $folder.GetTask('PCInfoTool_Startup') } catch { return }   # タスクが無い
        $def = $t.Definition
        $act = $def.Actions.Item(1)
        if (([string]$act.Path).Trim('"') -ieq $Exe) { return }
        $act.Path = $Exe
        $act.Arguments = '-Silent'
        [void]$folder.RegisterTaskDefinition('PCInfoTool_Startup', $def, 4, $def.Principal.UserId, $null, $def.Principal.LogonType)
        return
    } catch {}
    try {
        $task = Get-ScheduledTask -TaskName 'PCInfoTool_Startup' -ErrorAction SilentlyContinue
        if ($task -and $task.Actions -and ([string]$task.Actions[0].Execute).Trim('"') -ne $Exe) {
            Set-ScheduledTask -TaskName 'PCInfoTool_Startup' -Action (New-ScheduledTaskAction -Execute $Exe -Argument '-Silent') | Out-Null
        }
    } catch {}
}

# C:\PCInfoTool に入っている版（無ければ 0.0）
function Get-InstalledToolVersion {
    $destExe = Join-Path $script:InstallDir 'PCInfoTool.exe'
    $v = [version]'0.0'
    if (Test-Path -LiteralPath $destExe) {
        try { $v = [version]([System.Diagnostics.FileVersionInfo]::GetVersionInfo($destExe).FileVersion) } catch { $v = [version]'0.0.1' }
    }
    return $v
}

# C の exe を起動する（-Installed を付けて、起動した側で「インストールできました」を出す）
function Start-InstalledTool {
    param([string]$DestExe)
    $relaunch = @('-Installed')
    if ($Settings -or $script:OverrideKeyHeld) { $relaunch += '-Settings' }
    if ($Silent) { $relaunch = @('-Silent') }
    if ($isAdmin) {
        return (Start-Process -FilePath $DestExe -ArgumentList ($relaunch -join ' ') -WorkingDirectory $script:InstallDir -PassThru -ErrorAction Stop)
    }
    # v1.20.0：管理者でないまま入れたときは、ここで1回だけ管理者の許可を求めて C のほうを起動する
    return (Start-Process -FilePath $DestExe -ArgumentList ($relaunch -join ' ') -WorkingDirectory $script:InstallDir -Verb RunAs -PassThru -ErrorAction Stop)
}

# USB から起動したときの確認画面。戻り値：'install' / 'usb' / 'cancel'
function Show-UsbInstallDialog {
    $cur = [version]$script:AppVersion
    $inst = Get-InstalledToolVersion
    $f = New-Object System.Windows.Forms.Form
    $f.Text = 'PC情報取得ツール のインストール'
    $f.ClientSize = New-Object System.Drawing.Size(520, 330)
    $f.StartPosition = 'CenterScreen'
    $f.FormBorderStyle = 'FixedDialog'
    $f.MaximizeBox = $false; $f.MinimizeBox = $false
    $f.TopMost = $true
    $f.BackColor = [System.Drawing.Color]::White
    $f.Font = New-Object System.Drawing.Font('Yu Gothic UI', 10)

    $hd = New-Object System.Windows.Forms.Label
    $hd.Text = '  USBメモリから起動しています（v' + $script:AppVersion + '）'
    $hd.Font = New-Object System.Drawing.Font('Yu Gothic UI', 12, [System.Drawing.FontStyle]::Bold)
    $hd.ForeColor = [System.Drawing.Color]::White
    $hd.BackColor = [System.Drawing.Color]::FromArgb(33, 47, 61)
    $hd.TextAlign = 'MiddleLeft'
    $hd.SetBounds(0, 0, 520, 46)
    $f.Controls.Add($hd)

    if ($inst -eq [version]'0.0') {
        $state = 'このPCにはまだ入っていません。'
        $btnText = 'インストールして起動'
    } elseif ($inst -lt $cur) {
        $state = ('このPCには古い版（v' + $inst + '）が入っています。v' + $script:AppVersion + ' に更新します。')
        $btnText = '更新して起動'
    } elseif ($inst -eq $cur) {
        $state = ('このPCには同じ版（v' + $inst + '）がもう入っています。')
        $btnText = '入っているほうで起動'
    } else {
        $state = ('このPCにはもっと新しい版（v' + $inst + '）が入っています。上書きはしません。')
        $btnText = '入っているほうで起動'
    }
    $msg = New-Object System.Windows.Forms.Label
    $msg.Text = "このPCの C:\PCInfoTool にインストールして、そちらで動かします。`n`n" +
        "・USBメモリを抜いても使えます（スタートメニュー「PC情報取得ツール」から起動）`n" +
        "・自動実行・自動更新は C:\PCInfoTool のほうで動きます`n" +
        "・USB に設定の見本（config.json）があれば一緒にコピーします"
    $msg.SetBounds(20, 60, 480, 120)
    $f.Controls.Add($msg)

    $st = New-Object System.Windows.Forms.Label
    $st.Text = $state
    $st.Font = New-Object System.Drawing.Font('Yu Gothic UI', 10, [System.Drawing.FontStyle]::Bold)
    $st.ForeColor = [System.Drawing.Color]::FromArgb(30, 110, 200)
    $st.SetBounds(20, 185, 480, 44)
    $f.Controls.Add($st)

    $f.Tag = 'cancel'
    $b1 = New-Object System.Windows.Forms.Button
    $b1.Text = $btnText
    $b1.SetBounds(20, 250, 190, 52)
    $b1.BackColor = [System.Drawing.Color]::FromArgb(67, 160, 71)
    $b1.ForeColor = [System.Drawing.Color]::White
    $b1.FlatStyle = 'Flat'
    $b1.Font = New-Object System.Drawing.Font('Yu Gothic UI', 10, [System.Drawing.FontStyle]::Bold)
    $b1.Add_Click({ $f.Tag = 'install'; $f.Close() })
    $f.Controls.Add($b1)

    $b2 = New-Object System.Windows.Forms.Button
    $b2.Text = "インストールせず`nUSBのまま使う"
    $b2.SetBounds(222, 250, 160, 52)
    $b2.Add_Click({ $f.Tag = 'usb'; $f.Close() })
    $f.Controls.Add($b2)

    $b3 = New-Object System.Windows.Forms.Button
    $b3.Text = 'やめる'
    $b3.SetBounds(394, 250, 106, 52)
    $b3.Add_Click({ $f.Tag = 'cancel'; $f.Close() })
    $f.Controls.Add($b3)

    $f.AcceptButton = $b1
    $f.CancelButton = $b3
    $f.Add_Shown({ $f.Activate(); $b1.Focus() })
    [void]$f.ShowDialog()
    $r = [string]$f.Tag
    $f.Dispose()
    return $r
}

# インストール中の進み具合を見せる小さな画面（終わったら「完了」を出して C のツールを起動する）
function Invoke-UsbInstallWithProgress {
    $f = New-Object System.Windows.Forms.Form
    $f.Text = 'PC情報取得ツール のインストール'
    $f.ClientSize = New-Object System.Drawing.Size(460, 150)
    $f.StartPosition = 'CenterScreen'
    $f.FormBorderStyle = 'FixedDialog'
    $f.MaximizeBox = $false; $f.MinimizeBox = $false; $f.ControlBox = $false
    $f.TopMost = $true
    $f.BackColor = [System.Drawing.Color]::White
    $f.Font = New-Object System.Drawing.Font('Yu Gothic UI', 10)
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.SetBounds(20, 20, 420, 50)
    $lbl.Text = 'インストールを始めます…'
    $f.Controls.Add($lbl)
    $bar = New-Object System.Windows.Forms.ProgressBar
    $bar.SetBounds(20, 80, 420, 22)
    $bar.Maximum = 6
    $f.Controls.Add($bar)
    $f.Show()
    [System.Windows.Forms.Application]::DoEvents()
    $step = {
        param($n, $t)
        $lbl.Text = $t
        $bar.Value = [Math]::Min([int]$n, $bar.Maximum)
        [System.Windows.Forms.Application]::DoEvents()
    }
    try {
        $destExe = Install-ToolFromUsb -Step $step
        & $step 6 'C:\PCInfoTool のツールを起動しています…'
        $p = Start-InstalledTool -DestExe $destExe
        $lbl.ForeColor = [System.Drawing.Color]::FromArgb(46, 125, 50)
        $lbl.Font = New-Object System.Drawing.Font('Yu Gothic UI', 10, [System.Drawing.FontStyle]::Bold)
        $lbl.Text = "完了しました。C:\PCInfoTool のツールを起動しました。`nUSBメモリは抜いて大丈夫です。"
        [System.Windows.Forms.Application]::DoEvents()
        Start-Sleep -Milliseconds 600   # v1.20.0：1.5秒→0.6秒（起動した C のほうでも「できました」を出すので）
        $f.Close(); $f.Dispose()
        return 'done'
    } catch {
        $ex = $_.Exception
        $err = $ex.Message
        $f.Close(); $f.Dispose()
        $w = $ex
        while ($w -and -not ($w -is [System.ComponentModel.Win32Exception])) { $w = $w.InnerException }
        if (($w -and $w.NativeErrorCode -eq 1223) -or $err -match 'canceled by the user|キャンセル|取り消') {
            # 管理者の許可（UAC）で「いいえ」を押された
            [System.Windows.Forms.MessageBox]::Show("C:\PCInfoTool に入れましたが、管理者の許可が無いので起動しませんでした。`n次からはスタートメニューの「PC情報取得ツール」から起動できます。", 'PC情報取得ツール', 'OK', 'Information') | Out-Null
            exit
        }
        # 管理者でないと書けなかった（古い版が管理者で動いている・フォルダーの権限など）→ 管理者で入れ直す
        if (-not $isAdmin) { return 'elevate' }
        $ans = [System.Windows.Forms.MessageBox]::Show(
            "インストールできませんでした。`n`n理由：$err`n`nこのまま USB のツールで続けますか？（「いいえ」で終了）",
            'PC情報取得ツール', 'YesNo', 'Warning')
        if ($ans -eq [System.Windows.Forms.DialogResult]::Yes) { return 'usb' }
        exit
    }
}

# v1.20.0：USB から起動したときは、管理者に上げる前に確認画面を出してそのまま入れる。
#   前は「管理者で USB の exe を起動し直す → 確認画面 → C を起動」で、遅い USB から exe を2回読んでいた。
#   いまは「確認画面 → C にコピー → 管理者の許可を1回だけ求めて C を起動」。
#   管理者でないとコピーできなかったときだけ、USB の exe を管理者で起動し直して（確認画面なしで）入れる
$script:RunningFromUsbOnce = [bool]$UsbOnce
$script:ElevateUsbInstall = $false
$isAdmin = ([Security.Principal.WindowsPrincipal] [Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $UsbOnce -and -not $Silent -and (Test-RunningFromUsb)) {
    $choice = if ($UsbInstall) { 'install' } else { Show-UsbInstallDialog }
    if ($choice -eq 'cancel') { exit }
    if ($choice -eq 'install') {
        $r = Invoke-UsbInstallWithProgress
        if ($r -eq 'done') { exit }
        if ($r -eq 'elevate') { $script:ElevateUsbInstall = $true }
        else { $script:RunningFromUsbOnce = $true }
    } else {
        $script:RunningFromUsbOnce = $true
    }
}

# -----------------------------------------------------
# 管理者自動昇格（スイッチも引き継いで再起動）
# -----------------------------------------------------
$isAdmin = ([Security.Principal.WindowsPrincipal] `
    [Security.Principal.WindowsIdentity]::GetCurrent()
).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)

if (-not $isAdmin) {
    $argList = "-ExecutionPolicy Bypass -WindowStyle Hidden -File `"$($MyInvocation.MyCommand.Path)`""
    if ($Settings) { $argList += " -Settings" }
    if ($Silent)   { $argList += " -Silent" }
    if ($Installed) { $argList += " -Installed" }
    if ($script:RunningFromUsbOnce) { $argList += " -UsbOnce" }
    if ($script:ElevateUsbInstall) { $argList += " -UsbInstall" }
    if ($script:OverrideKeyHeld) { $argList += " -Settings" }

    if ($script:AppExePath -and $script:AppExePath -match '\.exe$' -and $script:AppExePath -notmatch '\\powershell(_ise)?\.exe$|\\pwsh\.exe$') {
        # v1.8.2：exe（ps2exe）として動いているときは、exe 自身を管理者で起動し直す（-File に空のパスを渡さない）
        $exeArgs = @()
        if ($Settings -or $script:OverrideKeyHeld) { $exeArgs += "-Settings" }
        if ($Silent) { $exeArgs += "-Silent" }
        if ($Installed) { $exeArgs += "-Installed" }
        if ($script:RunningFromUsbOnce) { $exeArgs += "-UsbOnce" }
        if ($script:ElevateUsbInstall) { $exeArgs += "-UsbInstall" }
        if ($exeArgs.Count) {
            Start-Process -FilePath $script:AppExePath -ArgumentList ($exeArgs -join " ") -Verb RunAs
        } else {
            Start-Process -FilePath $script:AppExePath -Verb RunAs
        }
    } else {
        Start-Process -FilePath "$PSHOME\powershell.exe" `
            -ArgumentList $argList `
            -Verb RunAs `
            -WindowStyle Hidden
    }
    exit
}

# バックグラウンド実行を USB から始めたときは、画面を出さずに入れて C のほうで動かす（従来どおり）
if ($Silent -and -not $UsbOnce -and (Test-RunningFromUsb)) {
    try { $d = Install-ToolFromUsb; Start-InstalledTool -DestExe $d | Out-Null; exit } catch {}
}
# USB から入れた直後：自動起動のタスクがまだ USB を指していたら、ここ（管理者）で C に向け直す
if ($Installed -and $script:AppExePath -match '\.exe$') { Set-StartupTaskTarget -Exe $script:AppExePath }




# =====================================================
# 設定の読み書き
# =====================================================

$script:ConfigDir  = Join-Path $env:ProgramData "PCInfoTool"
$script:ConfigPath = Join-Path $script:ConfigDir "config.json"
$script:LogDir     = Join-Path $script:AppDir "Logs"

function Get-EngrowConfig {
    $default = [ordered]@{
        GasUrl              = ""    # 実際に使う送信先（読み込み時に決める。保存はしない）
        GasUrlOverride      = ""    # 設定画面で上書きしたときだけ入る
        ApiToken            = ""
        DaysAgo             = 7
        EventLogCriticalEnabled = $true
        EventLogExcludedIds = "10016,4321,4319,10001,10010,10005,1801,1802,1796,1797,8020,8019,8009,36882,36871,3502,3509,3503,10317,20,7023,7"
        EventLogTopN        = 10
        DiskAlertThreshold  = 80
        UptimeWarnDays      = 30
        DiskEventLogIncludeExternal = $false
        DiskSystemDriveOnly = $true     # v1.9.0：デフラグは Windows の入った内蔵ドライブだけ（v1.21.0〜 ディスクの確認は内蔵ドライブ全部）
        DiskEventRetryThreshold = 5
        ScheduledJitterMaxMinutes = 10
        EnableBeep          = $true
        SilentMode          = $false
        SfcRepairEnabled    = $true
        DismRepairEnabled   = $true
        DiskCleanupEnabled  = $false
        DiskCleanupIntervalDays = 7
        MemoryOptimizeEnabled = $true
        DefragEnabled       = $false
        DefragIntervalDays  = 7
        WindowsUpdateCheckEnabled = $false
        SilentCompletionPopupEnabled = $true
        SilentCompletionPopupTimeoutSeconds = 10
        LogRetentionDays = 30
        AutoUpdateEnabled = $true
        ShowCommandWindow = $true
        AutoCloseAfterRun = $true
        ReportEnabled     = $true
        ReportHiddenItems = ""
        CreateRestorePoint = $true
        Language = "ja"
        ShortcutHotkey = "Ctrl+Alt+T"   # v1.13.0：スタートメニューのショートカットに割り当てるキー（空ならキーなし）。v1.21.0 で既定を P → T に
        HotkeyDefaultT = $false         # v1.21.0：前の既定（Ctrl+Alt+P）のままのPCを、一度だけ Ctrl+Alt+T に変えたか
        NetScanAutoSend = $true         # v1.16.0：機器スキャンが終わったら、結果を PC管理の「ネットワーク機器台帳」へ送る
        NetScanWeekly   = $false        # v1.18.0：バックグラウンド実行のときに、週1回ネットワークをスキャンして台帳へ送る（顧客ごとに1台だけオンにする想定）
        NetScanLastAuto = ""            # v1.18.0：前回の自動スキャンの日時
    }

    # v1.8.2：このPCに設定がまだ無いときは、exe と同じフォルダーの config.json（USBで持ち歩く設定の見本）を読む
    $cfgFile = $script:ConfigPath
    $fromSeed = $false
    if (-not (Test-Path $cfgFile)) {
        $seed = Join-Path $script:AppDir "config.json"
        if (Test-Path $seed) { $cfgFile = $seed; $fromSeed = $true }
    }
    $legacyUrl = ""
    if (Test-Path $cfgFile) {
        try {
            $loaded = Get-Content $cfgFile -Raw -Encoding UTF8 | ConvertFrom-Json
            foreach ($key in @($default.Keys)) {
                if ($key -eq 'GasUrl') { continue }
                if ($null -ne $loaded.$key) { $default[$key] = $loaded.$key }
            }
            if ($loaded.GasUrl) { $legacyUrl = ([string]$loaded.GasUrl).Trim() }
        } catch {}
    }
    # v1.21.0：ショートカットキーの既定を Ctrl+Alt+P → Ctrl+Alt+T に変えた。前の既定のままのPCだけ一度切り替える
    #   （設定画面でわざと P にしたあとは HotkeyDefaultT が保存されるので、もう変えない）
    if (-not [bool]$default.HotkeyDefaultT) {
        if ([string]$default.ShortcutHotkey -ieq 'Ctrl+Alt+P') { $default.ShortcutHotkey = 'Ctrl+Alt+T' }
        $default.HotkeyDefaultT = $true
    }

    # v1.9.0：送信先は exe に埋め込んだURLを優先する（各PCに残った古いURLで届かなくなるのを防ぐ）
    #   1) 設定画面で上書きしたURL（GasUrlOverride）
    #   2) exe に埋め込んだURL（$script:BuiltInGasUrl。ダミーのままでなければ）
    #   3) 古い設定の GasUrl（埋め込みがダミーのとき＝.ps1 をそのまま動かすとき）。
    #      USB の config.json に書いた GasUrl は、その場で持ち込んだ指定なので上書きとして扱う
    $builtIn = [string]$script:BuiltInGasUrl
    $builtInOk = $builtIn -and ($builtIn -notmatch 'ここに')
    $override = ([string]$default.GasUrlOverride).Trim()
    if (-not $override -and $legacyUrl -and $legacyUrl -notmatch 'ここに' -and ($fromSeed -or -not $builtInOk)) {
        if ($legacyUrl -ne $builtIn) { $override = $legacyUrl }
    }
    $default.GasUrlOverride = $override
    $default.GasUrl = if ($override) { $override } elseif ($builtInOk) { $builtIn } else { "" }

    if ([string]::IsNullOrWhiteSpace([string]$default.ApiToken) -and $script:BuiltInApiToken) {
        $default.ApiToken = [string]$script:BuiltInApiToken
    }
    return $default
}

function Save-EngrowConfig {
    param([Parameter(Mandatory)]$Config)
    if (-not (Test-Path $script:ConfigDir)) {
        New-Item -ItemType Directory -Path $script:ConfigDir -Force | Out-Null
    }
    # 実際に使う送信先（GasUrl）は毎回決め直すので保存しない（古いURLが残らないように）
    $toSave = [ordered]@{}
    foreach ($k in @($Config.Keys)) { if ($k -ne 'GasUrl') { $toSave[$k] = $Config[$k] } }
    $toSave | ConvertTo-Json -Depth 4 | Out-File -FilePath $script:ConfigPath -Encoding UTF8 -Force
}

# =====================================================
# 多言語対応（日本語／韓国語）
# =====================================================
# 言語の切り替えは設定画面から行い、反映は次回起動時から。
# キーを追加するときは ja / ko の両方に必ず追加すること。
$script:I18N = @{
    ja = @{
        app_title           = "PC情報取得ツール"
        go_hint             = "「Go！」を押すとPC情報の取得を開始します"
        btn_go              = "Go！"
        btn_settings        = "設定"
        btn_help            = "説明"
        btn_close           = "閉じる"
        manual_run_label    = "個別に手動実行:"
        btn_repair          = "修復(SFC/DISM)"
        btn_diskcleanup     = "ディスククリーンアップ"
        btn_memopt          = "メモリ最適化"
        btn_memdiag         = "メモリ診断"
        btn_defrag          = "デフラグ"
        btn_winupdate       = "Windows Update確認"
        btn_smb             = "SMB有効化"
        btn_network         = "ネットワーク診断"
        confirm_run         = "実行する"
        confirm_skip        = "スキップ"
        copyright           = "作成者：Peaceurayasu"
        settings_title      = "PC情報取得ツール - 設定"
        settings_language   = "表示言語"
        settings_lang_note  = "※ 言語の変更は次回起動時から反映されます。"
        settings_gas_url    = "送信先URL（上書き）：ふだんは空欄（exe に入っているURLを使う）"
        settings_gas_url_builtin = "exe に入っているURL: {0}"
        settings_gas_url_none = "（exe にURLが入っていません。上の欄に入れてください）"
        settings_disk_system_only = "デフラグは、Windows が入っている内蔵ドライブだけにする（既定。故障の確認は内蔵ドライブ全部）"
        settings_api_token  = "APIトークン（顧客の受信トークン。空欄だと、PC管理の「トークンなしの仮受付」が開いているときだけ届きます。自動更新はトークンなしでも動きます）"
        settings_days_ago   = "イベントログ取得日数"
        settings_event_critical = "イベントログの「重大」レベルも確認する"
        settings_event_excluded = "イベントログ：除外するEvent ID（カンマ区切り。例: 10016,1014）"
        settings_event_topn = "イベントログ：詳細を表示する上位件数（種類数）"
        settings_disk_alert = "ディスク使用率アラートしきい値（%）"
        settings_uptime_warn = "再起動を推奨する連続稼働日数（日）"
        settings_jitter    = "スケジュール実行時のランダム待機時間の上限（分。0で待機なし）"
        settings_diskevent_external = "ディスク異常イベントの検出対象に外付けドライブも含める（既定は内蔵ドライブのみ）"
        settings_diskevent_retry = "リセット/再試行イベント（129,153）を警告扱いにする最小発生件数"
        settings_beep       = "ディスク使用率アラート時にビープ音を鳴らす"
        settings_sfc        = "SFC（システムファイルチェック）を行う"
        settings_dism       = "DISM（イメージ修復 /RestoreHealth）を行う"
        settings_auto_repair = "SFC/DISMは確認せず自動実行する（バックグラウンド運用向け）"
        settings_repair_timeout = "表示モードでの修復確認タイムアウト（秒。0で無制限に待機）"
        settings_diskcleanup = "ディスククリーンアップ（Windows標準・ごみ箱を含む）を自動実行する"
        settings_diskcleanup_interval = "ディスククリーンアップの実行間隔（日）※前回実行からこの日数以内はスキップ"
        settings_memopt     = "メモリの最適化を行う"
        settings_defrag     = "ディスク最適化（デフラグ）を自動実行する"
        settings_defrag_interval = "デフラグの実行間隔（日）※前回実行からこの日数以内はスキップ"
        settings_winupdate_check = "Windows Update状況を確認する（保留中の更新確認に時間がかかる場合あり）"
        settings_winupdate_disable = "Windows Updateを無効にする（自動更新を停止）"
        settings_winupdate_warn = "無効にすると更新プログラムが一切適用されなくなり、セキュリティ上のリスクが高まります。トラブル時の一時的な対処として使い、解決後は必ずOFFに戻してください。"
        settings_onedrive_disable = "OneDriveを無効にする（同期・自動起動を停止）"
        settings_onedrive_warn = "無効にするとファイルのクラウド同期・バックアップが行われなくなります。OneDriveでバックアップ運用しているPCでは、無効化前に必ずお客様へ確認してください。"
        settings_autoupdate = "起動時に新しいバージョンを確認し、自動で更新する"
        settings_silent     = "常にバックグラウンドで実行する（ウィンドウを表示しない）"
        settings_startup    = "Windowsログオン時に自動実行する（スタートアップ登録）"
        settings_popup      = "バックグラウンド完了時にOKポップアップを表示する（自動で閉じます）"
        sec_netscan         = "ネットワークの定期スキャン"
        settings_netweekly  = "週に1回、ネットワークの機器をスキャンして PC管理の台帳へ送る（バックグラウンド実行のとき）"
        note_netweekly      = "新しい機器・見つからなくなった機器（NAS・カメラなど）は、PC管理の「要対応」に出ます。お客様ごとに、ずっと事務所にある PC（サーバー・受付の PC など）1台だけオンにしてください。台帳にまだ無いネットワーク（持ち出したノートPCなど）の結果は入りません。"
        settings_popup_timeout = "ポップアップの自動クローズまでの秒数"
        settings_log_retention = "ログの保持日数（これより古いログファイルは自動削除。0で削除しない）"
        btn_save            = "保存"
        btn_cancel          = "キャンセル"
        msg_saved           = "設定を保存しました。"
        msg_saved_title     = "PC情報取得ツール"
        help_title          = "PC情報取得ツール - 機能の説明"
        # ---- 詳細ログ（処理中に流れるステータスメッセージ） ----
        log_start           = "=== PC情報取得ツール 開始 ==="
        log_done            = "=== すべての処理が完了しました ==="
        log_basic_ok        = "基本情報を取得しました"
        log_event_ok        = "イベントログを取得しました"
        log_smart_section   = "--- ディスク・S.M.A.R.T. 情報確認 ---"
        log_smart_fail      = "ディスク・S.M.A.R.T.情報の取得に失敗しました（このWindowsバージョンでは非対応の可能性があります）"
        log_smart_notfound  = "ディスク情報：対象となる内蔵ディスクが見つかりませんでした（外付けドライブのみの場合は対象外です）"
        log_smart_warn      = "ディスク：使用率が高い、または異常の可能性があるディスクを検出しました"
        log_smart_ok        = "ディスク：状態は正常です"
        log_diskevent_found = "ディスク関連の異常イベント（不良ブロック・I/Oエラー・ファイルシステム破損等、対象10種のEvent IDのみ）を検出しました（上記「重大/エラー」件数の内訳の一部です）"
        log_diskevent_none  = "ディスク関連の異常イベントは検出されませんでした"
        log_bitlocker_section = "--- BitLocker暗号化状況確認 ---"
        log_bitlocker_unavail = "BitLocker：このPCでは機能が利用できません（Home Editionなどの可能性）"
        log_bitlocker_fail  = "BitLocker情報の取得に失敗しました"
        log_bitlocker_none  = "BitLocker：対象ボリュームがありませんでした"
        log_bitlocker_unencrypted = "BitLocker：システムドライブが暗号化されていません"
        log_bitlocker_ok    = "BitLocker情報を取得しました"
        log_winupdate_section = "--- Windows Update状況確認 ---"
        log_winupdate_searching = "保留中の更新プログラムを確認中...（数十秒〜数分かかる場合があります）"
        log_winupdate_reboot = "Windows Update：再起動待ちの状態です"
        log_winupdate_disabled_skip = "Windows Update状況確認は設定で無効になっています"
        log_repair_section  = "--- システム修復チェック ---"
        log_repair_disabled = "システム修復チェックは設定で無効になっています"
        log_repair_skip_both = "SFC/DISMともに24時間以内に実行済みのためスキップします"
        log_repair_skip     = "システム修復チェックをスキップしました"
        log_sfc_running     = "SFCスキャンを実行中...（完了までしばらくお待ちください）"
        log_sfc_ok          = "SFC完了：問題は検出されませんでした"
        log_sfc_fixed       = "SFC完了：破損を検出し修復しました"
        log_dism_running    = "DISMによるイメージ修復を実行中...（sfcより時間がかかる場合があります）"
        log_dism_ok         = "DISM完了：正常に処理されました"
        log_cleanup_section = "--- ディスククリーンアップ（Windows標準） ---"
        log_cleanup_skip    = "ディスククリーンアップは直近"
        log_cleanup_skip2   = "日以内に実行済みのためスキップします"
        log_cleanup_setfail = "ディスククリーンアップの対象項目設定に失敗しました"
        log_cleanup_running = "ディスククリーンアップを実行中...（Windows Updateの残骸などが多いと時間がかかる場合があります）"
        log_cleanup_ok      = "ディスククリーンアップが完了しました"
        log_cleanup_fail    = "ディスククリーンアップの実行に失敗しました"
        log_cleanup_disabled = "ディスククリーンアップは設定で無効になっています"
        log_memopt_section  = "--- メモリの最適化 ---"
        log_memopt_disabled = "メモリの最適化は設定で無効になっています"
        log_memdiag_section = "--- Windows メモリ診断 ---"
        log_memdiag_started = "Windowsメモリ診断を起動しました。画面の案内に従って「今すぐ再起動」または「次回起動時に確認」を選択してください。"
        log_memdiag_fail    = "メモリ診断の起動に失敗しました"
        log_smb_section     = "--- SMB有効化 ---"
        log_smb_enabling    = "SMB1.0/CIFSを有効化中...（反映には再起動が必要な場合があります）"
        log_smb_ok          = "SMB1.0/CIFSを有効化しました"
        log_smb_already     = "SMB1.0/CIFSは既に有効です"
        log_smb_fail        = "SMB1.0/CIFSの有効化に失敗しました"
        log_smb_svc_ok      = "ファイル共有関連サービス（LanmanServer/LanmanWorkstation）を有効化しました"
        log_smb_svc_warn    = "共有サービスの有効化に一部失敗しました"
        log_smb_reboot      = "SMBを完全に有効化するには再起動が必要です"
        log_defrag_section  = "--- ディスク最適化（デフラグ）---"
        log_defrag_disabled = "ディスク最適化は設定で無効になっています"
        log_defrag_skip     = "ディスク最適化は直近"
        log_defrag_skip2    = "日以内に実行済みのためスキップします"
        log_defrag_running  = "ディスク最適化を実行中...（ドライブの状態によっては時間がかかる場合があります）"
        log_defrag_ok       = "ディスク最適化完了：問題ありませんでした"
        log_defrag_fail     = "ディスク最適化の実行に失敗しました"
        log_printer_ok      = "プリンター情報を取得しました"
        log_extra_ok        = "ウイルス対策・バッテリー・前回メンテナンス情報を取得しました"
        log_battery_prefix  = "バッテリー："
        log_send            = "サーバーへ送信中..."
        log_send_ok         = "送信成功"
        log_send_fail       = "送信失敗"
        log_freespace       = "空き容量:"
        log_sfc_error       = "SFC完了：修復できない問題があります（終了コード"
        log_dism_warn       = "DISM完了：終了コード"
        log_dism_warn2      = "（要確認）"
        log_defrag_warn     = "ディスク最適化完了（終了コード"
        log_memopt_ok       = "メモリの最適化完了"
        log_memopt_proc     = "個のプロセスを対象、約"
        log_memopt_proc2    = "個のプロセスを対象"
        log_freed_mb        = "MB 解放"
        log_wu_summary      = "Windows Update：直近の適用"
        log_wu_pending      = "保留中"
        log_wu_count        = "件"
        sep_repair          = "── システム修復 ──"
        sep_cleanup         = "── クリーンアップ ──"
        sep_diag            = "── 診断情報 ──"
        diag_note           = "S.M.A.R.T.情報・BitLocker暗号化状況は毎回自動で確認されます（高速なため）。"
        sep_run             = "── 実行方法 ──"
        settings_note       = "※ バックグラウンド実行時、完了ポップアップ以外の確認ダイアログは表示されません。`n　　結果は本体exeと同じフォルダ内の Logs フォルダにログファイルとして記録されます。`n　　スタートアップ登録は「タスクスケジューラ」に「$($script:StartupTaskName)」という名前で登録されます。"
        go_hint_click       = "クリックしてPC情報の取得を開始します"
        confirm_repair_msg  = "システム修復チェック（SFC/DISM）を実行しますか？（数十分かかる場合があります）"
        collecting_title    = "PC情報を取得しています..."
        confirm_skip_countdown = "秒後に自動的にスキップされます）"
        err_startup         = "スタートアップ登録の変更に失敗しました。"
        err_wu              = "Windows Updateの無効/有効化の変更に失敗しました。"
        err_od              = "OneDriveの無効/有効化の変更に失敗しました。"
        err_partial_save    = "設定は保存しましたが、以下の変更に失敗しました："
        err_check_admin     = "管理者権限で実行されているかご確認ください。"
        onedrive_confirm_msg = "OneDriveが有効になっています。無効化しますか？（一時的な対処用）"
        log_disk_health_warning = "ディスクに故障・劣化・I/Oエラーの兆候が検出されました。メンテナンス処理の前に重要なデータのバックアップを強くおすすめします。"
        disk_health_confirm_msg = "このPCのディスクに故障・劣化・I/Oエラーの兆候が検出されました。`nディスクへの負荷が大きい処理（修復チェック・ディスククリーンアップ・デフラグ）を続行する前に、`n重要なデータのバックアップを強くおすすめします。`n`nこのままメンテナンス処理を続行しますか？`n（「いいえ」を選んだ場合、これらの処理はスキップされます）"
        log_disk_maintenance_skipped = "ディスクの異常兆候により、ディスク負荷の高いメンテナンス処理（修復・クリーンアップ・デフラグ）をスキップします"
        log_repair_skip_diskhealth = "ディスクの異常兆候によりシステム修復チェックをスキップしました"
        log_cleanup_skip_diskhealth = "ディスクの異常兆候によりディスククリーンアップをスキップしました"
        log_defrag_skip_diskhealth = "ディスクの異常兆候によりディスク最適化をスキップしました"
        log_onedrive_section = "--- OneDriveの確認 ---"
        log_onedrive_already_disabled = "OneDriveは既に無効です"
        log_onedrive_signedin_warn = "OneDriveにサインイン済みで同期設定が行われているため、自動無効化はスキップしました。無効化する場合は、先にOneDriveからサインアウトしてから再度実行してください。"
        log_onedrive_disabled_now = "OneDriveを無効化しました"
        log_onedrive_disable_fail = "OneDriveの無効化に失敗しました"
        log_onedrive_skip   = "OneDriveの無効化をスキップしました"
        # ---- 自動更新（v1.2.0） ----
        update_available_msg = "新しいバージョンがあります。`n`n現在: {0}`n最新: {1}`n{2}`n`n今すぐ更新しますか？（ツールは一度終了し、更新後に自動で再起動します）"
        log_update_check    = "新しいバージョンを確認中..."
        log_update_latest   = "最新バージョンです"
        log_update_found    = "新しいバージョンがあります:"
        log_update_download = "更新ファイルをダウンロード中..."
        log_update_hash_ng  = "更新ファイルの検証（SHA-256）に失敗したため、更新を中止しました"
        log_update_fail     = "更新に失敗しました"
        log_update_ps1      = "スクリプト(.ps1)で実行中のため、自動更新の対象外です"
        log_update_applying = "更新を適用します。ツールを終了します"
        # ---- コマンド画面・自動終了（v1.3.0） ----
        settings_showconsole = "SFC/DISM/デフラグ実行時にコマンドプロンプト画面で進捗を表示する"
        settings_autoclose  = "処理が終わったら、すぐにツールを閉じる（エラーで中断したときは閉じない）"
        settings_hotkey     = "起動のショートカットキー（スタートメニューに登録。空欄でキーなし）"
        settings_hotkey_note = "例：Ctrl+Alt+T（Ctrl か Alt ＋ 英数字・F1〜F12）"
        err_hotkey          = "・ショートカットキーの形が違うので、変えませんでした（例：Ctrl+Alt+T）"
        err_hotkey_save     = "・ショートカットを作れませんでした："
        settings_autoclose_sec = "自動で閉じるまでの秒数"
        tab_general         = "基本"
        tab_connection      = "送信先"
        tab_collect         = "情報収集"
        tab_maint           = "メンテナンス"
        tab_report          = "レポート"
        tab_background      = "自動実行"
        tab_tempfix         = "一時対処"
        sec_display         = "表示"
        sec_launch          = "起動と終了"
        sec_update          = "更新とログ"
        sec_destination     = "送信先URL"
        sec_token           = "APIトークン"
        settings_api_token_short = "APIトークン（ふだんは空欄）"
        note_api_token      = "空欄なら、PC管理の「トークンなしの仮受付」に届きます（登録済みのPCは、シリアルで元の機器に入ります）。古いトークンを断られたときは、自動でトークンなしに切り替えます。自動更新はトークンなしでも動きます。"
        note_gas_fallback   = "上書きしたURLに届かない・PC管理ではないときは、exe に入っているURLで送り直し、届いたら上書きを自動で消します。"
        sec_eventlog        = "イベントログ"
        sec_disk            = "ディスク"
        sec_other_checks    = "そのほかの確認"
        note_maint_order    = "Go！の順番：情報の収集 → 送信 → 復元ポイント → クリーンアップ → メモリ → デフラグ → OneDrive → システム修復（いちばん最後）"
        sec_safety          = "安全のために"
        sec_cleanup         = "クリーンアップ・最適化"
        sec_repair          = "システム修復（SFC/DISM）"
        note_repair         = "確認なしで、Go！の最後に DISM → SFC の順で裏で始めます（終わるのを待たずにツールは閉じます。結果は Logs の repair_～.log）。24時間以内に行っていれば飛ばします（手動のボタンはいつでも実行でき、終わるまで待ちます）。"
        sec_report          = "お客様向けレポート"
        sec_startup         = "自動実行"
        sec_popup           = "完了のお知らせ"
        note_background     = "バックグラウンド実行では、完了ポップアップ以外の確認は出ません。ログは exe と同じフォルダーの Logs に残ります。自動実行はタスクスケジューラに「{0}」の名前で登録されます。"
        note_tempfix        = "トラブルのときの一時的な対処です。解決したら元に戻してください。"
        note_onedrive_auto  = "Go！では、どのユーザーもサインインしていなければ自動で無効にします（使っているPCは知らせるだけ）。"
        console_note        = "処理中です。このウィンドウは閉じないでください（閉じると処理が中断されます）"
        console_done        = "完了しました。このウィンドウは数秒後に自動で閉じます"
        autoclose_countdown = "すべての処理が完了しました。{0}秒後に自動で閉じます"
        autoclose_stopped   = "すべての処理が完了しました"
        btn_stop_autoclose  = "自動で閉じない"
        # ---- メイン画面（v1.4.0） ----
        steps_title         = "進行状況"
        log_title           = "詳細ログ"
        tools_title         = "個別に手動実行（押すとすぐ実行します）"
        pc_summary          = "PC名: {0}　／　{1}　／　C: 空き {2}"
        btn_open_logs       = "ログフォルダー"
        btn_copy_log        = "結果をコピー"
        msg_copied          = "ログをクリップボードにコピーしました"
        go_running          = "実行中…"
        go_done             = "✓ 完了"
        step_1  = "基本情報"
        step_2  = "イベントログ"
        step_3  = "ディスク・S.M.A.R.T."
        step_4  = "BitLocker"
        step_5  = "Windows Update"
        step_6  = "プリンター"
        step_7  = "セキュリティ・バッテリー等"
        step_8  = "サーバーへ送信"
        step_9  = "ディスククリーンアップ"
        step_10 = "メモリの最適化"
        step_11 = "デフラグ"
        step_12 = "OneDrive確認"
        step_13 = "システム修復（SFC/DISM）"
        # ---- レポート・再送・タイムアウト（v1.5.0） ----
        settings_report     = "処理が終わったら、お客様向けの結果レポート（HTML）を作る"
        btn_open_report     = "レポートを開く"
        log_report_ok       = "結果レポートを作成しました:"
        log_report_fail     = "結果レポートの作成に失敗しました"
        log_send_retry      = "送信に失敗したため、{0}秒後にもう一度送ります（{1}/{2}）"
        log_send_saved      = "送信できなかったデータを保存しました。次に起動したときに自動で送ります"
        log_send_rejected   = "サーバーが受け付けませんでした（設定のURL・APIトークンを確認してください）:"
        log_pending_sending = "前回送れなかったデータを送信しています..."
        log_pending_ok      = "前回送れなかったデータを送信しました"
        log_pending_fail    = "前回送れなかったデータは、まだ送信できませんでした（次回また送ります）"
        log_pending_obsolete = "新しいデータを送信できたため、前回送れなかったデータは破棄しました"
        log_timeout         = "時間がかかりすぎたため中断しました:"
        msg_busy_close      = "処理中です。終わるまでお待ちください。"
        rpt_title           = "PC点検レポート"
        rpt_run_at          = "実施日時"
        rpt_attention       = "確認が必要な項目"
        rpt_no_attention    = "確認が必要な項目はありませんでした。"
        rpt_basic           = "PCの基本情報"
        rpt_checks          = "診断結果"
        rpt_maint           = "実施したメンテナンス"
        rpt_no_maint        = "メンテナンス処理は行いませんでした。"
        rpt_freespace       = "Cドライブの空き容量"
        rpt_disk            = "ディスク"
        rpt_battery         = "バッテリー"
        rpt_uptime          = "稼働時間"
        rpt_crash           = "強制終了（ブルースクリーン）の記録"
        rpt_diskevents      = "ディスクの異常イベント"
        rpt_events          = "イベントログ（重大／エラー）"
        rpt_bitlocker       = "BitLocker（暗号化）"
        rpt_av              = "ウイルス対策ソフト"
        rpt_wu              = "Windows Update"
        rpt_printer         = "プリンター"
        rpt_ok              = "良好"
        rpt_warn            = "注意"
        rpt_error           = "要対応"
        rpt_info            = "情報"
        rpt_footer          = "このレポートは PC情報取得ツールで自動作成しました。"
        # ---- 復元ポイント・前回との比較・スタートアップ（v1.6.0） ----
        settings_restorepoint = "メンテナンスの前にシステムの復元ポイントを作る（24時間以内にあれば作らない）"
        log_rp_section      = "--- システムの復元ポイント ---"
        log_rp_creating     = "復元ポイントを作成しています...（数分かかる場合があります）"
        log_rp_ok           = "復元ポイントを作成しました（問題があれば、この時点に戻せます）"
        log_rp_recent       = "24時間以内に作られた復元ポイント（{0}）があるため、新しくは作りません"
        log_rp_fail         = "復元ポイントを作成できませんでした（システムの保護が無効の可能性があります）。メンテナンスはこのまま続けます"
        log_rp_disabled     = "このPCは「システムの保護」が無効のため、復元ポイントを作らずに進みます（有効にするには：コントロールパネル →「システム」→「システムの保護」でCドライブを「オン」）"
        settings_report_items = "レポートに載せる項目（チェックを外すと載せません）"
        rpt_sec_attention   = "確認が必要な項目"
        rpt_sec_compare     = "前回との比較"
        rpt_sec_maint       = "実施したメンテナンス"
        rpt_sec_basic       = "PCの基本情報"
        log_startup_ok      = "スタートアップアプリ: {0}件（有効 {1}件）"
        log_startup_fail    = "スタートアップアプリの一覧を取得できませんでした"
        cmp_header          = "前回（{0}）との比較"
        cmp_none            = "前回のデータがありません。今回の結果を次回の比較に使います"
        cmp_nochange        = "前回（{0}）から大きな変化はありません"
        cmp_free_down       = "Cドライブの空き容量が前回より {0} GB 減りました（{1} GB → {2} GB）"
        cmp_health          = "ディスク「{0}」の健康状態が変わりました（{1} → {2}）"
        cmp_wear            = "ディスク「{0}」の消耗度が上がりました（{1}% → {2}%）"
        cmp_used            = "ディスク「{0}」の使用率が上がりました（{1}% → {2}%）"
        cmp_err             = "イベントログのエラーが増えました（{0} 件 → {1} 件）"
        cmp_crit            = "イベントログの重大なエラーが増えました（{0} 件 → {1} 件）"
        cmp_battery         = "バッテリーの劣化が進みました（設計容量比 {0}% → {1}%）"
        cmp_crash           = "ブルースクリーンの記録が増えました（{0} 件 → {1} 件）"
        cmp_diskev          = "ディスクの異常イベントが増えました（{0} 件 → {1} 件）"
        cmp_startup_new     = "スタートアップに新しく追加されたアプリ: {0}"
        rpt_compare         = "前回との比較"
        rpt_startup         = "スタートアップアプリ"
    }
    ko = @{
        app_title           = "PC 정보 수집 도구"
        go_hint             = "「Go！」 버튼을 누르면 PC 정보 수집을 시작합니다"
        btn_go              = "Go！"
        btn_settings        = "설정"
        btn_help            = "설명"
        btn_close           = "닫기"
        manual_run_label    = "개별 수동 실행:"
        btn_repair          = "복구(SFC/DISM)"
        btn_diskcleanup     = "디스크 정리"
        btn_memopt          = "메모리 최적화"
        btn_memdiag         = "메모리 진단"
        btn_defrag          = "디스크 조각 모음"
        btn_winupdate       = "Windows Update 확인"
        btn_smb             = "SMB 활성화"
        btn_network         = "네트워크 진단"
        confirm_run         = "실행"
        confirm_skip        = "건너뛰기"
        copyright           = "제작자：Peaceurayasu"
        settings_title      = "PC 정보 수집 도구 - 설정"
        settings_language   = "표시 언어"
        settings_lang_note  = "※ 언어 변경은 다음 실행부터 적용됩니다."
        settings_gas_url    = "전송할 URL（덮어쓰기）：보통은 비워 둠（exe에 들어 있는 URL을 사용）"
        settings_gas_url_builtin = "exe에 들어 있는 URL: {0}"
        settings_gas_url_none = "（exe에 URL이 없습니다. 위 칸에 입력하세요）"
        settings_disk_system_only = "조각 모음은 Windows가 설치된 내장 드라이브만（기본값. 고장 확인은 내장 드라이브 전체）"
        settings_api_token  = "API 토큰（고객의 수신 토큰. 비워 두면 PC관리의 「토큰 없는 임시 접수」가 열려 있을 때만 전송됨. 자동 업데이트는 토큰 없이도 동작）"
        settings_days_ago   = "이벤트 로그 수집 기간(일)"
        settings_event_critical = "이벤트 로그의 「심각」 수준도 확인"
        settings_event_excluded = "이벤트 로그：제외할 Event ID（쉼표로 구분. 예: 10016,1014）"
        settings_event_topn = "이벤트 로그：상세 표시할 상위 항목 수（종류 수）"
        settings_disk_alert = "디스크 사용률 경고 기준（%）"
        settings_uptime_warn = "재시작을 권장하는 연속 가동 일수（일）"
        settings_jitter    = "예약 실행 시 무작위 대기 시간 상한（분. 0이면 대기 없음）"
        settings_diskevent_external = "디스크 이상 이벤트 감지 대상에 외장 드라이브도 포함（기본값은 내장 드라이브만）"
        settings_diskevent_retry = "리셋/재시도 이벤트（129,153）를 경고로 취급할 최소 발생 건수"
        settings_beep       = "디스크 사용률 경고 시 알림음 재생"
        settings_sfc        = "SFC（시스템 파일 검사）실행"
        settings_dism       = "DISM（이미지 복구 /RestoreHealth）실행"
        settings_auto_repair = "SFC/DISM을 확인 없이 자동 실행（백그라운드 운영용）"
        settings_repair_timeout = "화면 표시 모드에서 복구 확인 대기 시간（초. 0이면 무제한 대기）"
        settings_diskcleanup = "디스크 정리（Windows 표준・휴지통 포함）자동 실행"
        settings_diskcleanup_interval = "디스크 정리 실행 간격（일）※마지막 실행 후 이 일수 이내면 건너뜀"
        settings_memopt     = "메모리 최적화 실행"
        settings_defrag     = "디스크 조각 모음 자동 실행"
        settings_defrag_interval = "디스크 조각 모음 실행 간격（일）※마지막 실행 후 이 일수 이내면 건너뜀"
        settings_winupdate_check = "Windows Update 상태 확인（보류 중인 업데이트 확인에 시간이 걸릴 수 있음）"
        settings_winupdate_disable = "Windows Update 비활성화（자동 업데이트 중지）"
        settings_winupdate_warn = "비활성화하면 업데이트가 전혀 적용되지 않아 보안 위험이 높아집니다. 문제 발생 시 임시 조치로만 사용하고, 해결 후에는 반드시 다시 켜 주세요."
        settings_onedrive_disable = "OneDrive 비활성화（동기화・자동 시작 중지）"
        settings_onedrive_warn = "비활성화하면 파일의 클라우드 동기화・백업이 중단됩니다. OneDrive로 백업을 운영 중인 PC에서는 비활성화 전에 반드시 고객에게 확인하세요."
        settings_autoupdate = "시작 시 새 버전을 확인하고 자동으로 업데이트"
        settings_silent     = "항상 백그라운드에서 실행（창을 표시하지 않음）"
        settings_startup    = "Windows 로그온 시 자동 실행（시작프로그램 등록）"
        settings_popup      = "백그라운드 완료 시 OK 팝업 표시（자동으로 닫힘）"
        sec_netscan         = "네트워크 정기 스캔"
        settings_netweekly  = "주 1회 네트워크 기기를 스캔해서 PC 관리 대장으로 전송（백그라운드 실행 시）"
        note_netweekly      = "새 기기・찾을 수 없게 된 기기（NAS・카메라 등）는 PC 관리의 「요대응」에 표시됩니다. 고객별로 항상 사무실에 있는 PC 1대만 켜 주세요. 대장에 없는 네트워크（가지고 나간 노트북 등）의 결과는 들어가지 않습니다."
        settings_popup_timeout = "팝업이 자동으로 닫히기까지의 시간（초）"
        settings_log_retention = "로그 보관 일수（이보다 오래된 로그 파일은 자동 삭제. 0이면 삭제하지 않음）"
        btn_save            = "저장"
        btn_cancel          = "취소"
        msg_saved           = "설정을 저장했습니다."
        msg_saved_title     = "PC 정보 수집 도구"
        help_title          = "PC 정보 수집 도구 - 기능 설명"
        # ---- 상세 로그（처리 중에 흐르는 상태 메시지） ----
        log_start           = "=== PC 정보 수집 도구 시작 ==="
        log_done            = "=== 모든 처리가 완료되었습니다 ==="
        log_basic_ok        = "기본 정보를 가져왔습니다"
        log_event_ok        = "이벤트 로그를 가져왔습니다"
        log_smart_section   = "--- 디스크・S.M.A.R.T. 정보 확인 ---"
        log_smart_fail      = "디스크・S.M.A.R.T. 정보 가져오기 실패（이 Windows 버전에서는 지원되지 않을 수 있습니다）"
        log_smart_notfound  = "디스크 정보：대상 내장 디스크를 찾을 수 없습니다（외장 드라이브만 있는 경우 제외됩니다）"
        log_smart_warn      = "디스크：사용률이 높거나 이상이 있을 수 있는 디스크가 감지되었습니다"
        log_smart_ok        = "디스크：상태는 정상입니다"
        log_diskevent_found = "디스크 관련 이상 이벤트（불량 블록・I/O 오류・파일 시스템 손상 등, 대상 10종 Event ID만）가 감지되었습니다（위의 「심각/오류」 건수 중 일부입니다）"
        log_diskevent_none  = "디스크 관련 이상 이벤트는 감지되지 않았습니다"
        log_bitlocker_section = "--- BitLocker 암호화 상태 확인 ---"
        log_bitlocker_unavail = "BitLocker：이 PC에서는 기능을 사용할 수 없습니다（Home Edition 등의 가능성）"
        log_bitlocker_fail  = "BitLocker 정보 가져오기 실패"
        log_bitlocker_none  = "BitLocker：대상 볼륨이 없습니다"
        log_bitlocker_unencrypted = "BitLocker：시스템 드라이브가 암호화되어 있지 않습니다"
        log_bitlocker_ok    = "BitLocker 정보를 가져왔습니다"
        log_winupdate_section = "--- Windows Update 상태 확인 ---"
        log_winupdate_searching = "보류 중인 업데이트를 확인하는 중...（수십 초에서 수 분 정도 걸릴 수 있습니다）"
        log_winupdate_reboot = "Windows Update：재시작 대기 중인 상태입니다"
        log_winupdate_disabled_skip = "Windows Update 상태 확인은 설정에서 비활성화되어 있습니다"
        log_repair_section  = "--- 시스템 복구 검사 ---"
        log_repair_disabled = "시스템 복구 검사는 설정에서 비활성화되어 있습니다"
        log_repair_skip_both = "SFC/DISM 모두 24시간 이내에 실행됐으므로 건너뜁니다"
        log_repair_skip     = "시스템 복구 검사를 건너뛰었습니다"
        log_sfc_running     = "SFC 스캔을 실행 중...（완료될 때까지 잠시 기다려 주세요）"
        log_sfc_ok          = "SFC 완료：문제가 감지되지 않았습니다"
        log_sfc_fixed       = "SFC 완료：손상을 감지하여 복구했습니다"
        log_dism_running    = "DISM으로 이미지를 복구하는 중...（SFC보다 시간이 더 걸릴 수 있습니다）"
        log_dism_ok         = "DISM 완료：정상적으로 처리되었습니다"
        log_cleanup_section = "--- 디스크 정리（Windows 표준） ---"
        log_cleanup_skip    = "디스크 정리는 최근"
        log_cleanup_skip2   = "일 이내에 실행됐으므로 건너뜁니다"
        log_cleanup_setfail = "디스크 정리 대상 항목 설정 실패"
        log_cleanup_running = "디스크 정리를 실행 중...（Windows Update 찌꺼기가 많으면 시간이 걸릴 수 있습니다）"
        log_cleanup_ok      = "디스크 정리가 완료되었습니다"
        log_cleanup_fail    = "디스크 정리 실행 실패"
        log_cleanup_disabled = "디스크 정리는 설정에서 비활성화되어 있습니다"
        log_memopt_section  = "--- 메모리 최적화 ---"
        log_memopt_disabled = "메모리 최적화는 설정에서 비활성화되어 있습니다"
        log_memdiag_section = "--- Windows 메모리 진단 ---"
        log_memdiag_started = "Windows 메모리 진단을 시작했습니다. 화면의 안내에 따라 「지금 다시 시작」 또는 「다음 시작 시 확인」을 선택해 주세요."
        log_memdiag_fail    = "메모리 진단 시작 실패"
        log_smb_section     = "--- SMB 활성화 ---"
        log_smb_enabling    = "SMB1.0/CIFS를 활성화하는 중...（적용하려면 재시작이 필요할 수 있습니다）"
        log_smb_ok          = "SMB1.0/CIFS를 활성화했습니다"
        log_smb_already     = "SMB1.0/CIFS는 이미 활성화되어 있습니다"
        log_smb_fail        = "SMB1.0/CIFS 활성화 실패"
        log_smb_svc_ok      = "파일 공유 관련 서비스（LanmanServer/LanmanWorkstation）를 활성화했습니다"
        log_smb_svc_warn    = "공유 서비스 활성화가 일부 실패했습니다"
        log_smb_reboot      = "SMB를 완전히 활성화하려면 재시작이 필요합니다"
        log_defrag_section  = "--- 디스크 최적화（조각 모음）---"
        log_defrag_disabled = "디스크 최적화는 설정에서 비활성화되어 있습니다"
        log_defrag_skip     = "디스크 최적화는 최근"
        log_defrag_skip2    = "일 이내에 실행됐으므로 건너뜁니다"
        log_defrag_running  = "디스크를 최적화하는 중...（드라이브 상태에 따라 시간이 걸릴 수 있습니다）"
        log_defrag_ok       = "디스크 최적화 완료：문제가 없었습니다"
        log_defrag_fail     = "디스크 최적화 실행 실패"
        log_printer_ok      = "프린터 정보를 가져왔습니다"
        log_extra_ok        = "백신・배터리・최근 유지보수 정보를 가져왔습니다"
        log_battery_prefix  = "배터리："
        log_send            = "서버로 전송 중..."
        log_send_ok         = "전송 성공"
        log_send_fail       = "전송 실패"
        log_freespace       = "여유 공간:"
        log_sfc_error       = "SFC 완료：복구할 수 없는 문제가 있습니다（종료 코드"
        log_dism_warn       = "DISM 완료：종료 코드"
        log_dism_warn2      = "（확인 필요）"
        log_defrag_warn     = "디스크 최적화 완료（종료 코드"
        log_memopt_ok       = "메모리 최적화 완료"
        log_memopt_proc     = "개의 프로세스 대상, 약"
        log_memopt_proc2    = "개의 프로세스 대상"
        log_freed_mb        = "MB 확보"
        log_wu_summary      = "Windows Update：최근 적용"
        log_wu_pending      = "보류 중"
        log_wu_count        = "건"
        sep_repair          = "── 시스템 복구 ──"
        sep_cleanup         = "── 정리 ──"
        sep_diag            = "── 진단 정보 ──"
        diag_note           = "S.M.A.R.T. 정보・BitLocker 암호화 상태는 매번 자동으로 확인됩니다（빠르기 때문）。"
        sep_run             = "── 실행 방법 ──"
        settings_note       = "※ 백그라운드 실행 시, 완료 팝업 외의 확인 대화상자는 표시되지 않습니다.`n　　결과는 실행 파일과 같은 폴더의 Logs 폴더에 로그 파일로 기록됩니다.`n　　시작프로그램 등록은 「작업 스케줄러」에 「$($script:StartupTaskName)」이라는 이름으로 등록됩니다."
        go_hint_click       = "클릭하면 PC 정보 수집을 시작합니다"
        confirm_repair_msg  = "시스템 복구 검사（SFC/DISM）를 실행하시겠습니까？（수십 분 정도 걸릴 수 있습니다）"
        collecting_title    = "PC 정보를 수집하는 중..."
        confirm_skip_countdown = "초 후 자동으로 건너뜁니다）"
        err_startup         = "시작프로그램 등록 변경에 실패했습니다."
        err_wu              = "Windows Update 비활성화/활성화 변경에 실패했습니다."
        err_od              = "OneDrive 비활성화/활성화 변경에 실패했습니다."
        err_partial_save    = "설정은 저장했지만, 다음 변경에 실패했습니다："
        err_check_admin     = "관리자 권한으로 실행 중인지 확인해 주세요."
        onedrive_confirm_msg = "OneDrive가 활성화되어 있습니다. 비활성화하시겠습니까？（임시 조치용）"
        log_disk_health_warning = "디스크에서 고장・열화・I/O 오류의 징후가 감지되었습니다. 유지보수 작업 전에 중요한 데이터의 백업을 강력히 권장합니다."
        disk_health_confirm_msg = "이 PC의 디스크에서 고장・열화・I/O 오류의 징후가 감지되었습니다.`n디스크에 부하가 큰 작업（복구 검사・디스크 정리・조각 모음）을 진행하기 전에`n중요한 데이터의 백업을 강력히 권장합니다.`n`n이대로 유지보수 작업을 계속 진행하시겠습니까？`n（「아니요」를 선택하면 이 작업들은 건너뜁니다）"
        log_disk_maintenance_skipped = "디스크 이상 징후로 인해 디스크 부하가 큰 유지보수 작업（복구・정리・조각 모음）을 건너뜁니다"
        log_repair_skip_diskhealth = "디스크 이상 징후로 인해 시스템 복구 검사를 건너뛰었습니다"
        log_cleanup_skip_diskhealth = "디스크 이상 징후로 인해 디스크 정리를 건너뛰었습니다"
        log_defrag_skip_diskhealth = "디스크 이상 징후로 인해 디스크 최적화를 건너뛰었습니다"
        log_onedrive_section = "--- OneDrive 확인 ---"
        log_onedrive_already_disabled = "OneDrive는 이미 비활성화되어 있습니다"
        log_onedrive_signedin_warn = "OneDrive에 이미 로그인되어 동기화가 설정되어 있으므로 자동 비활성화를 건너뛰었습니다. 비활성화하려면 먼저 OneDrive에서 로그아웃한 후 다시 실행해 주세요."
        log_onedrive_disabled_now = "OneDrive를 비활성화했습니다"
        log_onedrive_disable_fail = "OneDrive 비활성화 실패"
        log_onedrive_skip   = "OneDrive 비활성화를 건너뛰었습니다"
        # ---- 자동 업데이트（v1.2.0） ----
        update_available_msg = "새 버전이 있습니다.`n`n현재: {0}`n최신: {1}`n{2}`n`n지금 업데이트하시겠습니까？（도구가 한 번 종료되고, 업데이트 후 자동으로 다시 시작됩니다）"
        log_update_check    = "새 버전을 확인하는 중..."
        log_update_latest   = "최신 버전입니다"
        log_update_found    = "새 버전이 있습니다:"
        log_update_download = "업데이트 파일을 다운로드하는 중..."
        log_update_hash_ng  = "업데이트 파일 검증（SHA-256）에 실패하여 업데이트를 중단했습니다"
        log_update_fail     = "업데이트 실패"
        log_update_ps1      = "스크립트(.ps1)로 실행 중이므로 자동 업데이트 대상이 아닙니다"
        log_update_applying = "업데이트를 적용합니다. 도구를 종료합니다"
        # ---- 명령 창・자동 종료（v1.3.0） ----
        settings_showconsole = "SFC/DISM/조각 모음 실행 시 명령 프롬프트 창에 진행 상황 표시"
        settings_autoclose  = "처리가 끝나면 바로 도구 닫기（오류로 중단된 경우 닫지 않음）"
        settings_hotkey     = "실행 단축키（시작 메뉴에 등록. 비워 두면 단축키 없음）"
        settings_hotkey_note = "예: Ctrl+Alt+T（Ctrl 또는 Alt ＋ 영문/숫자・F1〜F12）"
        err_hotkey          = "・단축키 형식이 올바르지 않아 변경하지 않았습니다（예: Ctrl+Alt+T）"
        err_hotkey_save     = "・바로 가기를 만들지 못했습니다:"
        settings_autoclose_sec = "자동으로 닫히기까지의 시간（초）"
        tab_general         = "기본"
        tab_connection      = "전송 대상"
        tab_collect         = "정보 수집"
        tab_maint           = "유지 관리"
        tab_report          = "리포트"
        tab_background      = "자동 실행"
        tab_tempfix         = "임시 조치"
        sec_display         = "표시"
        sec_launch          = "실행과 종료"
        sec_update          = "업데이트와 로그"
        sec_destination     = "전송 대상 URL"
        sec_token           = "API 토큰"
        settings_api_token_short = "API 토큰（보통은 비워 둠）"
        note_api_token      = "비워 두면 PC 관리의 「토큰 없는 임시 접수」로 전송됩니다（등록된 PC는 시리얼로 원래 기기에 들어갑니다）. 오래된 토큰이 거부되면 자동으로 토큰 없이 보냅니다. 자동 업데이트는 토큰 없이도 동작합니다."
        note_gas_fallback   = "덮어쓴 URL로 전송되지 않거나 PC 관리가 아닌 경우, exe에 들어 있는 URL로 다시 보내고 성공하면 덮어쓴 URL을 자동으로 지웁니다."
        sec_eventlog        = "이벤트 로그"
        sec_disk            = "디스크"
        sec_other_checks    = "기타 확인"
        note_maint_order    = "Go!의 순서: 정보 수집 → 전송 → 복원 지점 → 정리 → 메모리 → 조각 모음 → OneDrive → 시스템 복구（맨 마지막）"
        sec_safety          = "안전을 위해"
        sec_cleanup         = "정리・최적화"
        sec_repair          = "시스템 복구（SFC/DISM）"
        note_repair         = "확인 없이 Go!의 마지막에 DISM → SFC 순서로 백그라운드에서 시작합니다（끝날 때까지 기다리지 않고 도구는 닫힙니다. 결과는 Logs 의 repair_～.log）. 24시간 이내에 실행했다면 건너뜁니다（수동 버튼은 언제든 실행 가능）."
        sec_report          = "고객용 리포트"
        sec_startup         = "자동 실행"
        sec_popup           = "완료 알림"
        note_background     = "백그라운드 실행에서는 완료 팝업 외의 확인 창이 표시되지 않습니다. 로그는 exe와 같은 폴더의 Logs에 남습니다. 자동 실행은 작업 스케줄러에 「{0}」 이름으로 등록됩니다."
        note_tempfix        = "문제가 있을 때의 임시 조치입니다. 해결되면 원래대로 되돌려 주세요."
        note_onedrive_auto  = "Go!에서는 어떤 사용자도 로그인하지 않았다면 자동으로 비활성화합니다（사용 중인 PC는 알리기만 함）."
        console_note        = "처리 중입니다. 이 창을 닫지 마세요（닫으면 처리가 중단됩니다）"
        console_done        = "완료되었습니다. 이 창은 몇 초 후 자동으로 닫힙니다"
        autoclose_countdown = "모든 처리가 완료되었습니다. {0}초 후 자동으로 닫힙니다"
        autoclose_stopped   = "모든 처리가 완료되었습니다"
        btn_stop_autoclose  = "자동으로 닫지 않음"
        # ---- 메인 화면（v1.4.0） ----
        steps_title         = "진행 상황"
        log_title           = "상세 로그"
        tools_title         = "개별 수동 실행（누르면 바로 실행됩니다）"
        pc_summary          = "PC 이름: {0}　／　{1}　／　C: 여유 {2}"
        btn_open_logs       = "로그 폴더"
        btn_copy_log        = "결과 복사"
        msg_copied          = "로그를 클립보드에 복사했습니다"
        go_running          = "실행 중…"
        go_done             = "✓ 완료"
        step_1  = "기본 정보"
        step_2  = "이벤트 로그"
        step_3  = "디스크・S.M.A.R.T."
        step_4  = "BitLocker"
        step_5  = "Windows Update"
        step_6  = "프린터"
        step_7  = "보안・배터리 등"
        step_8  = "서버로 전송"
        step_9  = "디스크 정리"
        step_10 = "메모리 최적화"
        step_11 = "디스크 조각 모음"
        step_12 = "OneDrive 확인"
        step_13 = "시스템 복구（SFC/DISM）"
        # ---- 리포트・재전송・타임아웃（v1.5.0） ----
        settings_report     = "처리가 끝나면 고객용 결과 리포트（HTML）를 작성"
        btn_open_report     = "리포트 열기"
        log_report_ok       = "결과 리포트를 작성했습니다:"
        log_report_fail     = "결과 리포트 작성 실패"
        log_send_retry      = "전송에 실패하여 {0}초 후 다시 보냅니다（{1}/{2}）"
        log_send_saved      = "전송하지 못한 데이터를 저장했습니다. 다음 실행 시 자동으로 보냅니다"
        log_send_rejected   = "서버가 받아들이지 않았습니다（설정의 URL・API 토큰을 확인하세요）:"
        log_pending_sending = "지난번에 보내지 못한 데이터를 전송하는 중..."
        log_pending_ok      = "지난번에 보내지 못한 데이터를 전송했습니다"
        log_pending_fail    = "지난번에 보내지 못한 데이터는 아직 전송하지 못했습니다（다음에 다시 보냅니다）"
        log_pending_obsolete = "새 데이터를 전송했으므로, 지난번에 보내지 못한 데이터는 삭제했습니다"
        log_timeout         = "시간이 너무 오래 걸려 중단했습니다:"
        msg_busy_close      = "처리 중입니다. 끝날 때까지 기다려 주세요."
        rpt_title           = "PC 점검 리포트"
        rpt_run_at          = "실시 일시"
        rpt_attention       = "확인이 필요한 항목"
        rpt_no_attention    = "확인이 필요한 항목은 없었습니다."
        rpt_basic           = "PC 기본 정보"
        rpt_checks          = "진단 결과"
        rpt_maint           = "실시한 유지보수"
        rpt_no_maint        = "유지보수 작업은 하지 않았습니다."
        rpt_freespace       = "C 드라이브 여유 공간"
        rpt_disk            = "디스크"
        rpt_battery         = "배터리"
        rpt_uptime          = "가동 시간"
        rpt_crash           = "강제 종료（블루스크린）기록"
        rpt_diskevents      = "디스크 이상 이벤트"
        rpt_events          = "이벤트 로그（심각／오류）"
        rpt_bitlocker       = "BitLocker（암호화）"
        rpt_av              = "백신 프로그램"
        rpt_wu              = "Windows Update"
        rpt_printer         = "프린터"
        rpt_ok              = "양호"
        rpt_warn            = "주의"
        rpt_error           = "조치 필요"
        rpt_info            = "정보"
        rpt_footer          = "이 리포트는 PC 정보 수집 도구로 자동 작성되었습니다."
        # ---- 복원 지점・이전 비교・시작프로그램（v1.6.0） ----
        settings_restorepoint = "유지보수 전에 시스템 복원 지점 만들기（24시간 이내에 있으면 만들지 않음）"
        log_rp_section      = "--- 시스템 복원 지점 ---"
        log_rp_creating     = "복원 지점을 만드는 중...（몇 분 걸릴 수 있습니다）"
        log_rp_ok           = "복원 지점을 만들었습니다（문제가 생기면 이 시점으로 되돌릴 수 있습니다）"
        log_rp_recent       = "24시간 이내에 만든 복원 지점（{0}）이 있으므로 새로 만들지 않습니다"
        log_rp_fail         = "복원 지점을 만들지 못했습니다（시스템 보호가 꺼져 있을 수 있습니다）. 유지보수는 그대로 계속합니다"
        log_rp_disabled     = "이 PC는 「시스템 보호」가 꺼져 있어 복원 지점을 만들지 않고 진행합니다（켜려면：제어판 → 「시스템」 → 「시스템 보호」에서 C 드라이브를 「켜기」）"
        settings_report_items = "리포트에 넣을 항목（체크를 해제하면 넣지 않습니다）"
        rpt_sec_attention   = "확인이 필요한 항목"
        rpt_sec_compare     = "이전과의 비교"
        rpt_sec_maint       = "실시한 유지보수"
        rpt_sec_basic       = "PC 기본 정보"
        log_startup_ok      = "시작프로그램: {0}개（사용 {1}개）"
        log_startup_fail    = "시작프로그램 목록을 가져오지 못했습니다"
        cmp_header          = "이전（{0}）과의 비교"
        cmp_none            = "이전 데이터가 없습니다. 이번 결과를 다음 비교에 사용합니다"
        cmp_nochange        = "이전（{0}）과 비교해 큰 변화는 없습니다"
        cmp_free_down       = "C 드라이브 여유 공간이 이전보다 {0} GB 줄었습니다（{1} GB → {2} GB）"
        cmp_health          = "디스크 「{0}」의 건강 상태가 바뀌었습니다（{1} → {2}）"
        cmp_wear            = "디스크 「{0}」의 마모도가 올라갔습니다（{1}% → {2}%）"
        cmp_used            = "디스크 「{0}」의 사용률이 올라갔습니다（{1}% → {2}%）"
        cmp_err             = "이벤트 로그 오류가 늘었습니다（{0} 건 → {1} 건）"
        cmp_crit            = "이벤트 로그 심각 오류가 늘었습니다（{0} 건 → {1} 건）"
        cmp_battery         = "배터리 열화가 진행되었습니다（설계 용량 대비 {0}% → {1}%）"
        cmp_crash           = "블루스크린 기록이 늘었습니다（{0} 건 → {1} 건）"
        cmp_diskev          = "디스크 이상 이벤트가 늘었습니다（{0} 건 → {1} 건）"
        cmp_startup_new     = "시작프로그램에 새로 추가된 앱: {0}"
        rpt_compare         = "이전과의 비교"
        rpt_startup         = "시작프로그램"
    }
}

function T {
    param([string]$Key)
    $lang = $script:CurrentLang
    if ($script:I18N.ContainsKey($lang) -and $script:I18N[$lang].ContainsKey($Key)) {
        return $script:I18N[$lang][$Key]
    }
    if ($script:I18N.ja.ContainsKey($Key)) { return $script:I18N.ja[$Key] }
    return $Key
}

# レポートに載せられる項目（設定の並び順。キーは ReportHiddenItems に保存する）
$script:ReportItemKeys = @(
    @('attention', 'rpt_sec_attention'), @('compare', 'rpt_sec_compare'),
    @('disk', 'rpt_disk'), @('diskevents', 'rpt_diskevents'), @('battery', 'rpt_battery'), @('uptime', 'rpt_uptime'),
    @('crash', 'rpt_crash'), @('events', 'rpt_events'), @('bitlocker', 'rpt_bitlocker'), @('av', 'rpt_av'),
    @('wu', 'rpt_wu'), @('printer', 'rpt_printer'), @('startup', 'rpt_startup'),
    @('maint', 'rpt_sec_maint'), @('basic', 'rpt_sec_basic')
)

# 表示言語を早い段階で確定させる（-Settings 経由の設定画面表示より前）
$script:CurrentLang = (Get-EngrowConfig).Language
if ([string]::IsNullOrWhiteSpace($script:CurrentLang) -or -not $script:I18N.ContainsKey($script:CurrentLang)) {
    $script:CurrentLang = "ja"
}


# =====================================================
# スタートアップ登録（タスクスケジューラ）
# =====================================================
$script:StartupTaskName = "PCInfoTool_Startup"

function Test-EngrowStartupEnabled {
    try {
        return [bool](Get-ScheduledTask -TaskName $script:StartupTaskName -ErrorAction SilentlyContinue)
    } catch {
        return $false
    }
}

function Set-EngrowStartup {
    param([bool]$Enable)

    try {
        Unregister-ScheduledTask -TaskName $script:StartupTaskName -Confirm:$false -ErrorAction SilentlyContinue
    } catch {}

    if (-not $Enable) { return $true }

    try {
        $action    = New-ScheduledTaskAction -Execute $script:AppExePath -Argument "-Silent"
        $trigger   = New-ScheduledTaskTrigger -AtLogOn
        $principal = New-ScheduledTaskPrincipal -UserId $env:USERNAME -RunLevel Highest -LogonType Interactive
        $settings  = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable

        Register-ScheduledTask -TaskName $script:StartupTaskName `
            -Action $action -Trigger $trigger -Principal $principal -Settings $settings `
            -Description "PC情報取得ツールをログオン時にバックグラウンドで自動実行" `
            -Force | Out-Null
        return $true
    } catch {
        return $false
    }
}

# =====================================================
# ショートカットキー（v1.13.0）
# =====================================================
# スタートメニュー（全ユーザー）に「PC情報取得ツール」のショートカットを置き、キー（既定 Ctrl+Alt+P）を割り当てる。
# Windows のショートカットキーは、スタートメニューかデスクトップにあるショートカットだけ効く。
# C の exe（C:\PCInfoTool など。USB や .ps1 ではない）で動いているときに、起動のたび確かめて、ずれていれば直す。
$script:ShortcutPath = Join-Path $env:ProgramData 'Microsoft\Windows\Start Menu\Programs\PC情報取得ツール.lnk'

# 「ctrl + alt + p」などを「Ctrl+Alt+P」に整える。使えない形なら $null（空は「キーなし」で ""）
function ConvertTo-HotkeyText {
    param([string]$Text)
    $t = ([string]$Text).Trim()
    if (-not $t) { return "" }
    $parts = @($t -split '\s*\+\s*' | Where-Object { $_ })
    if ($parts.Count -lt 2) { return $null }
    $key = $parts[-1].ToUpper()
    if ($key -notmatch '^([A-Z0-9]|F([1-9]|1[0-2]))$') { return $null }
    $mods = @()
    foreach ($m in $parts[0..($parts.Count - 2)]) {
        switch -Regex ($m.ToLower()) {
            '^(ctrl|control|ctl)$' { if ($mods -notcontains 'Ctrl') { $mods += 'Ctrl' } }
            '^alt$'                { if ($mods -notcontains 'Alt') { $mods += 'Alt' } }
            '^shift$'              { if ($mods -notcontains 'Shift') { $mods += 'Shift' } }
            default                { return $null }
        }
    }
    if ($mods -notcontains 'Ctrl' -and $mods -notcontains 'Alt') { return $null }   # Ctrl か Alt は必ず要る
    $ordered = @('Ctrl', 'Alt', 'Shift') | Where-Object { $mods -contains $_ }
    return (($ordered + $key) -join '+')
}

# C ドライブの exe で動いているか（USB・ネットワーク・.ps1 ではショートカットを作らない）
function Test-InstalledExe {
    if ($script:AppExePath -notmatch '\.exe$' -or $script:AppExePath -match '\\powershell(_ise)?\.exe$|\\pwsh\.exe$') { return $false }
    $root = [System.IO.Path]::GetPathRoot($script:AppExePath)
    return ($root -and $root.TrimEnd('\') -ieq $env:SystemDrive)
}

# ショートカットを作る・直す。戻り値：@{ Ok; Changed; Hotkey; Message }
function Set-ToolShortcut {
    param([string]$Hotkey)
    $hk = ConvertTo-HotkeyText $Hotkey
    if ($null -eq $hk) { return @{ Ok = $false; Changed = $false; Hotkey = ""; Message = "ショートカットキーの形が違います（例：Ctrl+Alt+T）" } }
    if (-not (Test-InstalledExe)) { return @{ Ok = $false; Changed = $false; Hotkey = $hk; Message = "C ドライブの exe で動いていないので、ショートカットは作りません" } }
    try {
        $wsh = New-Object -ComObject WScript.Shell
        $lnk = $wsh.CreateShortcut($script:ShortcutPath)     # 既にあれば今の中身が読める
        $same = (Test-Path -LiteralPath $script:ShortcutPath) -and ([string]$lnk.TargetPath -ieq $script:AppExePath) -and ([string]$lnk.Hotkey -ieq $hk)
        if ($same) { return @{ Ok = $true; Changed = $false; Hotkey = $hk; Message = "" } }
        $lnk.TargetPath       = $script:AppExePath
        $lnk.WorkingDirectory = $script:AppDir
        $lnk.IconLocation     = $script:AppExePath + ',0'
        $lnk.Description      = 'PC情報取得ツール'
        $lnk.Hotkey           = $hk
        $lnk.Save()
        return @{ Ok = $true; Changed = $true; Hotkey = $hk; Message = "" }
    } catch {
        return @{ Ok = $false; Changed = $false; Hotkey = $hk; Message = $_.Exception.Message }
    }
}

# =====================================================
# Windows Update 無効化
# =====================================================
# グループポリシー相当のレジストリ設定（NoAutoUpdate）でWindows Updateの
# 自動更新を止める、業務PCでよく使われる標準的な方法。
# あわせてwuauserv（Windows Updateサービス）も無効化して念のため二重に止める。
$script:WuPolicyKeyPath = "HKLM:\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate\AU"

function Test-WindowsUpdateDisabled {
    try {
        if (-not (Test-Path $script:WuPolicyKeyPath)) { return $false }
        $val = Get-ItemProperty -Path $script:WuPolicyKeyPath -Name "NoAutoUpdate" -ErrorAction SilentlyContinue
        return [bool]($val -and $val.NoAutoUpdate -eq 1)
    } catch {
        return $false
    }
}

function Set-WindowsUpdateDisabled {
    param([bool]$Disable)

    try {
        if ($Disable) {
            if (-not (Test-Path $script:WuPolicyKeyPath)) {
                New-Item -Path $script:WuPolicyKeyPath -Force | Out-Null
            }
            Set-ItemProperty -Path $script:WuPolicyKeyPath -Name "NoAutoUpdate" -Value 1 -Type DWord -Force

            Set-Service -Name wuauserv -StartupType Disabled -ErrorAction SilentlyContinue
            Stop-Service -Name wuauserv -Force -ErrorAction SilentlyContinue
        } else {
            if (Test-Path $script:WuPolicyKeyPath) {
                Remove-ItemProperty -Path $script:WuPolicyKeyPath -Name "NoAutoUpdate" -ErrorAction SilentlyContinue
            }
            Set-Service -Name wuauserv -StartupType Manual -ErrorAction SilentlyContinue
            Start-Service -Name wuauserv -ErrorAction SilentlyContinue
        }
        return $true
    } catch {
        return $false
    }
}

# =====================================================
# OneDrive 無効化
# =====================================================
# グループポリシー相当のレジストリ設定（DisableFileSyncNGSC）でOneDriveの
# 利用自体を止める、Microsoft公式のグループポリシー「OneDriveをファイル
# 記憶域として使用不可にする」と同じ方式。アンインストールはせず、
# 現在の同期プロセス停止とサインイン時自動起動の無効化までにとどめ、
# 後から元に戻せるようにする。
$script:OneDrivePolicyKeyPath = "HKLM:\SOFTWARE\Policies\Microsoft\Windows\OneDrive"

function Test-OneDriveDisabled {
    try {
        if (-not (Test-Path $script:OneDrivePolicyKeyPath)) { return $false }
        $val = Get-ItemProperty -Path $script:OneDrivePolicyKeyPath -Name "DisableFileSyncNGSC" -ErrorAction SilentlyContinue
        return [bool]($val -and $val.DisableFileSyncNGSC -eq 1)
    } catch {
        return $false
    }
}

function Set-OneDriveDisabled {
    param([bool]$Disable)

    try {
        if ($Disable) {
            if (-not (Test-Path $script:OneDrivePolicyKeyPath)) {
                New-Item -Path $script:OneDrivePolicyKeyPath -Force | Out-Null
            }
            Set-ItemProperty -Path $script:OneDrivePolicyKeyPath -Name "DisableFileSyncNGSC" -Value 1 -Type DWord -Force

            # 現在起動中のOneDriveを停止
            Stop-Process -Name "OneDrive" -Force -ErrorAction SilentlyContinue

            # サインイン時の自動起動を無効化（現在ログオン中ユーザーのみ）
            Remove-ItemProperty -Path "HKCU:\Software\Microsoft\Windows\CurrentVersion\Run" -Name "OneDrive" -ErrorAction SilentlyContinue
        } else {
            if (Test-Path $script:OneDrivePolicyKeyPath) {
                Remove-ItemProperty -Path $script:OneDrivePolicyKeyPath -Name "DisableFileSyncNGSC" -ErrorAction SilentlyContinue
            }

            # 自動起動とプロセスを復元（実体exeが見つかった場合のみ）
            $oneDriveExe = "$env:LOCALAPPDATA\Microsoft\OneDrive\OneDrive.exe"
            if (Test-Path $oneDriveExe) {
                Set-ItemProperty -Path "HKCU:\Software\Microsoft\Windows\CurrentVersion\Run" `
                    -Name "OneDrive" -Value "`"$oneDriveExe`" /background" -Force
                Start-Process -FilePath $oneDriveExe -ArgumentList "/background" -ErrorAction SilentlyContinue
            }
        }
        return $true
    } catch {
        return $false
    }
}

# OneDriveにアカウントがサインインし、同期設定まで済んでいるかを確認する。
# レジストリのAccountsキー配下（Personal/Business1等）にUserEmailが
# 記録されていれば、サインイン済み＝同期が設定されていると判断する。
# v1.11.0：管理者に昇格したとき別のアカウントになると HKCU はそのアカウントのものになるので、
#   いまログオンしている全ユーザー（HKEY_USERS に読み込まれているもの）も見る。誰か1人でも使っていれば「使用中」
function Test-OneDriveSignedIn {
    $roots = @('HKCU:\Software\Microsoft\OneDrive\Accounts')
    try {
        foreach ($u in (Get-ChildItem -Path 'Registry::HKEY_USERS' -ErrorAction SilentlyContinue)) {
            if ($u.PSChildName -match '^S-1-5-21-[\d-]+$') { $roots += ('Registry::HKEY_USERS\' + $u.PSChildName + '\Software\Microsoft\OneDrive\Accounts') }
        }
    } catch {}
    foreach ($accountsPath in $roots) {
        try {
            if (-not (Test-Path $accountsPath)) { continue }
            foreach ($key in (Get-ChildItem -Path $accountsPath -ErrorAction SilentlyContinue)) {
                $props = Get-ItemProperty -Path $key.PSPath -ErrorAction SilentlyContinue
                if ($props -and $props.UserEmail) { return $true }
            }
        } catch {}
    }
    return $false
}

# =====================================================
# 自動更新（v1.2.0）
# =====================================================
# 受信側GAS（v2.6.0以降）の doGet が配信窓口になる。
#   ?action=version  … { version, sha256, notes, published }
#   ?action=download … { version, sha256, data(Base64) }
# 実行中のexeは自分自身を上書きできないため、一時フォルダに差し替え用の
# 小さなスクリプトを書き出して別プロセスで起動し、本体が終了してから
# exeを入れ替える。旧exeは「.bak」として残し、差し替えに失敗した場合は
# 自動で元に戻す。.ps1で直接実行している場合は対象外。

# v1.10.0：exe に入っているURL（ダミーのままなら空）
function Get-BuiltInGasUrl {
    $b = ([string]$script:BuiltInGasUrl).Trim()
    if ($b -and $b -notmatch 'ここに') { return $b }
    return ""
}

# v1.10.0：送る先の候補。1) いま使う送信先（上書きがあればそれ）2) exe に入っているURL（1と違うときだけ）
function Get-ServerUrls {
    param([hashtable]$Config)
    $list = New-Object System.Collections.ArrayList
    foreach ($u in @(([string]$Config.GasUrl).Trim(), (Get-BuiltInGasUrl))) {
        if ($u -and -not $list.Contains($u)) { [void]$list.Add($u) }
    }
    return $list.ToArray()
}

# 更新の問い合わせ先（見つかった先とトークンを覚えておき、ダウンロードも同じ先に聞く）
$script:UpdateBaseUrl = ""
$script:UpdateToken   = $null
function Get-UpdateUrl {
    param([hashtable]$Config, [string]$Action)
    $base = if ($script:UpdateBaseUrl) { $script:UpdateBaseUrl } else { [string]$Config.GasUrl }
    $raw  = if ($null -ne $script:UpdateToken) { [string]$script:UpdateToken } else { [string]$Config.ApiToken }
    $token = [uri]::EscapeDataString($raw)
    return "$($base)?action=$Action&token=$token"
}

# v1.10.0：更新の問い合わせ。URLの候補を順に、トークンを断られたらトークンなしでも聞く。
#   画面を止めないよう裏のスレッドでも動かすので、ほかの関数を呼ばない1つの処理にしてある。
#   v1.11.1：裏のスレッドではコマンド（Invoke-RestMethod など）の読み込みに失敗することがあり、
#   「サーバーに届きません」と出ていた。.NET だけで取りに行き、JSON の読み取りは画面側で行う。
#   戻り値：@{ Raw; Url; Token }（PC管理に届いた。Raw は返事の文字）／@{ Error }（どこにも届かない。理由）
$script:UpdateQueryScript = {
    param([string[]]$Urls, [string]$Token)
    $fetch = {
        param([string]$Address)
        $req = [System.Net.HttpWebRequest]::Create($Address)
        $req.Method = 'GET'
        $req.Timeout = 20000
        $req.ReadWriteTimeout = 20000
        $req.AllowAutoRedirect = $true
        $resp = $req.GetResponse()
        try {
            $sr = [System.IO.StreamReader]::new($resp.GetResponseStream(), [System.Text.Encoding]::UTF8)
            return $sr.ReadToEnd()
        } finally { $resp.Close() }
    }
    $lastError = ''
    foreach ($u in $Urls) {
        $toks = if ($Token) { @($Token, '') } else { @('') }
        foreach ($t in $toks) {
            $text = ''
            try {
                $text = [string](& $fetch ($u + '?action=version&token=' + [uri]::EscapeDataString($t)))
            } catch {
                $lastError = $_.Exception.Message
                if ($_.Exception.InnerException) { $lastError = $_.Exception.InnerException.Message }
                break                                                   # 届かない → 次のURL
            }
            $text = $text.Trim()
            if (-not $text.StartsWith('{') -or $text -notmatch '"ok"\s*:') {
                $lastError = 'PC管理パッケージではない返事でした'
                break                                                   # 旧受信GAS・ログイン画面など → 次のURL
            }
            if ($t -and $text -match '"error"\s*:\s*"unauthorized"') { continue }   # 古いトークン → なしで聞き直す
            return @{ Raw = $text; Url = $u; Token = $t }
        }
    }
    return @{ Error = $lastError }
}

# 問い合わせの結果から、新しいバージョンの情報を返す（無ければ $null）
function Resolve-UpdateResult {
    param($Result)
    if (-not $Result -or -not $Result.Url) { return $null }
    $script:UpdateBaseUrl = [string]$Result.Url
    $script:UpdateToken   = [string]$Result.Token
    $info = $null
    try { $info = [string]$Result.Raw | ConvertFrom-Json } catch {}
    if (-not $info -or [string]::IsNullOrWhiteSpace([string]$info.version)) { return $null }
    try { if ([version]$info.version -gt [version]$script:AppVersion) { return $info } } catch {}
    return $null
}

# 新しいバージョンがあればその情報を返す。無い・取得失敗なら $null
function Get-AvailableUpdate {
    param([hashtable]$Config)
    # v1.9.1：APIトークンが空でも問い合わせる（PC管理パッケージ v0.109.0 以降はトークンなしでも答える）。
    #   古いサーバーや混雑で断られたときは version が空で返るので、「更新なし」として扱う
    $urls = [string[]]@(Get-ServerUrls $Config)
    if ($urls.Count -eq 0) { return $null }
    $tok = if ($script:SkipToken) { "" } else { [string]$Config.ApiToken }
    $r = $null
    try { $r = & $script:UpdateQueryScript $urls $tok } catch {}
    return (Resolve-UpdateResult -Result $r)
}

# ダウンロード・SHA-256検証のうえ、差し替えスクリプトを起動する。
# 成功時 $true を返すので、呼び出し側は直後に本体を終了すること。
function Start-SelfUpdate {
    param(
        [hashtable]$Config,
        $Info,
        [scriptblock]$Status,
        [switch]$Restart
    )

    if ($script:AppExePath -notmatch '\.exe$') {
        & $Status (T "log_update_ps1") "Info"
        return $false
    }

    $workDir = Join-Path $env:TEMP "PCInfoTool_Update"
    try {
        if (-not (Test-Path $workDir)) { New-Item -ItemType Directory -Path $workDir -Force | Out-Null }
        $newExe = Join-Path $workDir "PCInfoTool_new.exe"

        & $Status (T "log_update_download") "Info"
        $res = Invoke-RestMethod -Uri (Get-UpdateUrl $Config "download") -Method Get -TimeoutSec 120
        if (-not $res -or -not $res.data) { throw "ダウンロード応答が空です（$($res.error)）" }

        [System.IO.File]::WriteAllBytes($newExe, [Convert]::FromBase64String([string]$res.data))

        $actual = (Get-FileHash -Path $newExe -Algorithm SHA256).Hash
        if ([string]::IsNullOrWhiteSpace([string]$Info.sha256) -or $actual -ne ([string]$Info.sha256).ToUpper()) {
            Remove-Item $newExe -Force -ErrorAction SilentlyContinue
            & $Status (T "log_update_hash_ng") "Error"
            return $false
        }

        # 差し替え用バッチ（本体プロセスの終了を待ってから入れ替える）
        # v1.3.0：PowerShellスクリプト(.ps1)だとスマートアプリコントロール等で
        # 未署名スクリプトとして制限される場合があるため、バッチ(.cmd)に変更。
        # 文字化け対策で中身はASCIIのみ（日本語パスは引数で渡す）
        $updater = Join-Path $workDir "apply_update.cmd"
        $batch = @'
@echo off
setlocal
set "TPID=%~1"
set "SRC=%~2"
set "DST=%~3"
set "RESTART=%~4"
set "LOG=%~dp0apply_update.log"
set /a W=0
:wait
tasklist /FI "PID eq %TPID%" 2>nul | find "%TPID%" >nul
if errorlevel 1 goto doit
set /a W+=1
if %W% GEQ 120 goto doit
ping -n 2 127.0.0.1 >nul
goto wait
:doit
copy /y "%DST%" "%DST%.bak" >nul 2>&1
set /a N=0
:retry
copy /y "%SRC%" "%DST%" >nul 2>&1
if not errorlevel 1 goto ok
set /a N+=1
if %N% GEQ 10 goto fail
ping -n 3 127.0.0.1 >nul
goto retry
:ok
del /q "%SRC%" >nul 2>&1
echo %date% %time% update ok: %DST%>>"%LOG%"
goto restart
:fail
echo %date% %time% update failed, restore backup>>"%LOG%"
copy /y "%DST%.bak" "%DST%" >nul 2>&1
:restart
if "%RESTART%"=="1" start "" "%DST%"
endlocal
'@
        [System.IO.File]::WriteAllText($updater, ($batch -replace "`r?`n", "`r`n"), [System.Text.Encoding]::ASCII)

        $restartFlag = if ($Restart) { "1" } else { "0" }
        $argList = "/c `"`"$updater`" $PID `"$newExe`" `"$($script:AppExePath)`" $restartFlag`""
        Start-Process -FilePath "$env:SystemRoot\System32\cmd.exe" -ArgumentList $argList -WindowStyle Hidden

        & $Status (T "log_update_applying") "Info"
        return $true
    } catch {
        & $Status ((T "log_update_fail") + ": $($_.Exception.Message)") "Error"
        return $false
    }
}

# =====================================================
# 設定画面
# =====================================================

function Show-HelpForm {

    $helpText_ja = @'
■ まずはここだけ
「Go！」を1回押すだけです。
　PCの状態を調べる → PC管理へ送る → メンテナンス → レポート
の順に自動で進み、終わったら画面は自動で閉じます。
（エラーで止まったときは、閉じずにログを残します。自動で閉じるかは設定で変えられます）

■ 「Go！」で進む順番
1. PCの状態を調べる（毎回）
　　基本情報（メーカー・機種・CPU・メモリ・IP）、イベントログのエラー、
　　ディスクの使用率と健康状態（S.M.A.R.T.）、ディスクの異常、BitLocker、
　　Windows Update、プリンター、ウイルス対策、バッテリーの劣化、連続稼働日数、
　　ブルースクリーンの記録、スタートアップアプリ、前回との比較
2. PC管理へ送る
　　メンテナンスより先に送るので、途中で止まってもデータは届きます。
　　届かないときは3回まで送り直し、だめなら保存して次の起動で送ります。
3. メンテナンス（設定でオンにしたものだけ）
　　① 復元ポイントを作る（何かあっても、この時点に戻せます）
　　② ディスククリーンアップ　③ メモリの最適化　④ デフラグ
　　⑤ OneDrive の確認（下で説明）
　　⑥ システム修復（DISM → SFC）… 確認なしで、いちばん最後に別の画面で始めます。
　　　 ツールは終わるのを待たずに閉じます（修復は30分〜1時間ほど続くので、電源は切らない）。
　　　 結果は Logs フォルダーの repair_～.log。24時間以内に済ませていれば飛ばします。
　　※ ディスクに異常があると、先にバックアップをすすめる確認が出ます。
　　※ 画面を出さない自動実行では、ディスクに負担のかかる処理は飛ばします。
4. 結果レポート（HTML）
　　お客様にそのまま見せられる形です。「レポートを開く」で表示・印刷・PDF保存。
　　PC管理にも送られ、機器の画面から見られます。

■ OneDrive の確認
・だれもサインインしていない → その場で無効にします（確認は出ません）。
・サインインして使っている → 止めずに、メッセージで知らせるだけです。

■ ネットワーク診断（青い「ネットワーク診断」ボタン）
・ネットワークテスト … 開くとすぐ始まります。ルーター → DNS → インターネット →
　名前解決 → Web → PC管理 の順に届くかを調べ、どこで止まっているかを一言で出します。
　電話サポートでは「このボタンを押してください」だけで切り分けできます。
・ping … 好きな相手へ。回数 0 で止めるまで連続（ときどき切れる調査に）。
・機器スキャン … 同じネットワークのルーター・UTM・NAS・プリンター・カメラ・
　アクセスポイント・PC などを 10〜20 秒で一覧にします。PC名・機種・メーカーも出ます。
　種類ごとに色分け。上の選択で「ネットワーク機器だけ」「PC・Mac だけ」に絞れます。
　列の見出しをクリックで並べ替え、行を選ぶと下に詳しい情報が出ます。
　行のダブルクリック（または「管理画面を開く」）で、その機器の設定画面を開けます。
・ネットワーク図 … スキャンが終わると、インターネット → ルーター → スイッチ → 各機器
　の幹線図を自動で描きます。PNG 保存・コピーで、見積もりや報告書に貼れます。
　※ どの機器がどのスイッチにつながっているか（配線）までは分かりません。種類ごとの推定です。
・空いているIP・重複 … 固定 IP に使える番号のまとまりと、IP の重複の疑いを出します。
・セキュリティ簡易チェック … Telnet・http だけの管理画面・SNMP（public）・
　ルーターの UPnP などを一覧にします（注意の要る機器は、一覧の行がオレンジ色）。
　お客様への報告や提案に、そのままコピー・保存できます。
・Wi-Fi … 電波の強さ・チャネルの混み具合・おすすめのチャネル・暗号を調べます。
　「10秒ごとに調べ直す」にして歩くと、電波の弱い場所が分かります。
　※ Windows 11 は「位置情報」をオンにしないと、まわりの Wi-Fi が出ません。
・途切れの記録 … 1秒ごとにルーターとインターネットへ ping を送り、切れた時刻と
　「LAN 側か回線側か」を記録します。「ときどき切れる」の証拠集めに。
・PC管理の台帳で付けた名前（例：1階 複合機）が、一覧と図に出ます。
・設定 →「自動実行」で、週に1回の自動スキャンをオンにできます
　（新しい機器・見つからなくなった NAS やカメラは、PC管理の「要対応」に出ます）。
・終わったら結果を PC管理の「ネットワーク機器台帳」へ自動で送ります（チェックで切り替え）。
　台帳は、PC管理の顧客の画面「その他 → ネットワーク機器」で見られます。
　※ どの顧客の台帳かは、このPCから決まります。先に「Go！」で一度送っておいてください。
　※ ウイルス対策・UTM がポートの確認に反応することがあります。お客様に一言伝えてから使ってください。

■ 起動のしかた
・USBメモリから起動すると、確認画面が出ます。「インストールして起動」を押すと
　C:\PCInfoTool に入れて、そちらで動きます（終わると「インストールできました」と出ます。
　USB を抜いても、自動実行・自動更新はそのまま動きます）。入れずに USB のまま使うこともできます。
・キーボードの Ctrl + Alt + T で起動できます（キーは 設定 →「基本」で変更）。
・Shift キーを押したまま起動すると、設定画面が開きます。

■ 画面のボタン
・Go！ …………… 全部を順番に実行
・進行状況 ……… 終わった項目に ✓、実行中の項目に ▶
・個別に手動実行 … 1つの処理だけをすぐ実行（修復は24時間以内でも実行できます）
・ログフォルダー … ログとレポートの保存場所を開く
・結果をコピー …… 画面のログをコピー（チャットやメールに貼れます）
・設定 …………… 下のタブで分かれています

■ 設定画面のタブ
・基本 ……… 表示言語、ショートカットキー、終わったら閉じる、自動更新、ログの保存日数
・送信先 …… 送信先URL（ふつうは空のまま。exe に入っています）、APIトークン（ふつうは空）
・情報収集 … イベントログの日数・除外ID、ディスクの警告ライン、連続稼働の警告日数
・メンテナンス … 復元ポイント、クリーンアップ・デフラグ（と間隔）、メモリ、DISM・SFC
・レポート … レポートを作るか、載せる項目
・自動実行 … ログオン時に画面を出さずに実行するか、終わったときの通知
・一時対処 … Windows Update・OneDrive を止める（お客様に確認してから）

■ そのほか
・自動更新：起動のたびに新しい版を確かめ、あれば入れ替えます。
・ログは30日たつと自動で消えます（設定で変更）。
・SFC・DISM・デフラグは、黒いコマンド画面に進み具合が出ます。閉じないでください。
・表示言語：日本語／韓国語（設定で切り替え。次の起動から）
'@

    $helpText_ko = @'
■ 먼저 이것만
「Go！」를 한 번 누르면 됩니다.
　PC 상태 확인 → PC 관리로 전송 → 유지보수 → 리포트
순서로 자동 진행되고, 끝나면 화면이 자동으로 닫힙니다.
（오류로 멈추면 닫지 않고 로그를 남깁니다. 자동으로 닫을지는 설정에서 바꿀 수 있습니다）

■ 「Go！」 진행 순서
1. PC 상태 확인（매번）
　　기본 정보（제조사・모델・CPU・메모리・IP）, 이벤트 로그 오류,
　　디스크 사용률과 건강 상태（S.M.A.R.T.）, 디스크 이상, BitLocker,
　　Windows Update, 프린터, 백신, 배터리 열화, 연속 가동 일수,
　　블루스크린 기록, 시작프로그램, 이전과의 비교
2. PC 관리로 전송
　　유지보수보다 먼저 보내므로, 도중에 멈춰도 데이터는 전달됩니다.
　　실패하면 3번까지 다시 보내고, 그래도 안 되면 저장해 두었다가 다음 실행 시 보냅니다.
3. 유지보수（설정에서 켠 것만）
　　① 복원 지점 만들기（문제가 생겨도 이 시점으로 되돌릴 수 있습니다）
　　② 디스크 정리　③ 메모리 최적화　④ 디스크 조각 모음
　　⑤ OneDrive 확인（아래 설명）
　　⑥ 시스템 복구（DISM → SFC）… 확인 없이 맨 마지막에 별도 창에서 시작합니다（도구는 기다리지 않고 닫힙니다. 결과는 Logs 의 repair_～.log）.
　　　 24시간 이내에 실행했다면 건너뜁니다.
　　※ 디스크 이상이 있으면 먼저 백업을 권장하는 확인이 나옵니다.
　　※ 화면 없이 자동 실행할 때는 디스크에 부담이 큰 작업을 건너뜁니다.
4. 결과 리포트（HTML）
　　고객에게 그대로 보여줄 수 있는 형태입니다. 「리포트 열기」로 표시・인쇄・PDF 저장.
　　PC 관리에도 전송되어 기기 화면에서 볼 수 있습니다.

■ OneDrive 확인
・아무도 로그인하지 않음 → 바로 비활성화합니다（확인 창 없음）.
・로그인해서 사용 중 → 멈추지 않고 메시지로 알리기만 합니다.

■ 네트워크 진단（파란 「네트워크 진단」 버튼）
・네트워크 테스트 … 열면 바로 시작됩니다. 라우터 → DNS → 인터넷 →
　이름 확인 → Web → PC 관리 순서로 닿는지 확인하고, 어디서 막혔는지 한 줄로 알려줍니다.
・ping … 원하는 대상으로. 횟수 0이면 멈출 때까지 계속（가끔 끊기는 문제 조사용）.
・기기 스캔 … 같은 네트워크의 라우터・UTM・NAS・프린터・카메라・액세스 포인트・PC 등을
　10〜20초 만에 목록으로 보여줍니다. PC 이름・모델・제조사도 표시됩니다.
　종류별로 색이 다르고, 위의 선택으로 「네트워크 기기만」「PC・Mac만」으로 좁힐 수 있습니다.
　행을 더블클릭하면（또는 「관리 화면 열기」）그 기기의 설정 화면이 열립니다.
・네트워크 그림 … 스캔이 끝나면 인터넷 → 라우터 → 스위치 → 각 기기의 간선도를
　자동으로 그립니다. PNG 저장・복사 가능. ※ 실제 배선까지는 알 수 없습니다（종류별 추정）.
・빈 IP・중복 … 고정 IP로 쓸 수 있는 번호와 IP 중복 의심을 표시합니다.
・보안 간이 점검 … Telnet・http 전용 관리 화면・SNMP（public）・라우터 UPnP 등을 표시합니다.
・Wi-Fi … 신호 세기・채널 혼잡도・추천 채널・암호화를 확인합니다.
　※ Windows 11은 「위치」를 켜야 주변 Wi-Fi가 표시됩니다.
・끊김 기록 … 1초마다 라우터와 인터넷에 ping을 보내 끊긴 시각과 원인 쪽（LAN／회선）을 기록합니다.
・설정 →「자동 실행」에서 주 1회 자동 스캔을 켤 수 있습니다.
・끝나면 결과를 PC 관리의 「네트워크 기기 대장」으로 자동 전송합니다（체크로 전환）.
　※ 어느 고객의 대장인지는 이 PC로 결정됩니다. 먼저 「Go！」로 한 번 보내 두세요.
　※ 백신・UTM이 포트 확인에 반응할 수 있습니다. 고객에게 미리 알리고 사용하세요.
　※ 이 화면은 일본어로만 표시됩니다.

■ 실행 방법
・USB 메모리에서 실행하면 확인 화면이 나옵니다.「インストールして起動」을 누르면
　C:\PCInfoTool 에 설치해서 그쪽에서 실행됩니다（끝나면 완료 메시지가 나옵니다）. USB 그대로 쓸 수도 있습니다.
・키보드 Ctrl + Alt + T 로 실행할 수 있습니다（키는 설정 →「기본」에서 변경）.
・Shift 키를 누른 채로 실행하면 설정 화면이 열립니다.

■ 화면 버튼
・Go！ …………… 모든 처리를 순서대로 실행
・진행 상황 ……… 끝난 항목에 ✓, 실행 중인 항목에 ▶
・개별 수동 실행 … 하나의 처리만 바로 실행（복구는 24시간 이내라도 실행 가능）
・로그 폴더 …… 로그와 리포트 저장 위치를 엽니다
・결과 복사 …… 화면의 로그를 복사（채팅이나 메일에 붙여넣기 가능）
・설정 …………… 아래 탭으로 나뉘어 있습니다

■ 설정 화면의 탭
・기본 ……… 표시 언어, 단축키, 끝나면 닫기, 자동 업데이트, 로그 보관 일수
・전송 대상 … 전송 URL（보통은 비워 둠. exe에 들어 있음）, API 토큰（보통은 비워 둠）
・정보 수집 … 이벤트 로그 일수・제외 ID, 디스크 경고 기준, 연속 가동 경고 일수
・유지보수 … 복원 지점, 정리・조각 모음（와 간격）, 메모리, DISM・SFC
・리포트 … 리포트를 만들지, 넣을 항목
・자동 실행 … 로그온 시 화면 없이 실행할지, 끝났을 때 알림
・임시 조치 … Windows Update・OneDrive 중지（고객에게 확인 후）

■ 기타
・자동 업데이트：실행할 때마다 새 버전을 확인하고, 있으면 교체합니다.
・로그는 30일이 지나면 자동으로 삭제됩니다（설정에서 변경）.
・SFC・DISM・조각 모음은 검은 명령 창에 진행 상황이 표시됩니다. 닫지 마세요.
・표시 언어：일본어／한국어（설정에서 전환. 다음 실행부터）
'@

    $f = New-Object System.Windows.Forms.Form
    $f.Text = T "help_title"
    $f.Size = New-Object System.Drawing.Size(720, 680)
    $f.StartPosition = "CenterScreen"
    $f.FormBorderStyle = "Sizable"
    $f.MinimizeBox = $false
    $f.TopMost = $false
    if ($script:MainForm -and -not $script:MainForm.IsDisposed) {
        $f.Owner = $script:MainForm
    }

    $textBox = New-Object System.Windows.Forms.RichTextBox
    $textBox.Location = New-Object System.Drawing.Point(15, 15)
    $textBox.Size = New-Object System.Drawing.Size(675, 560)
    $textBox.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Bottom -bor `
                       [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
    $textBox.ReadOnly = $true
    $textBox.Font = New-Object System.Drawing.Font("Yu Gothic UI", 10)
    $textBox.Text = if ($script:CurrentLang -eq "ko") { $helpText_ko } else { $helpText_ja }
    # v1.16.0：「■」の見出しを太字・青にして、見たいところを探しやすくする
    try {
        $headFont = New-Object System.Drawing.Font("Yu Gothic UI", 11, [System.Drawing.FontStyle]::Bold)
        $headColor = [System.Drawing.Color]::FromArgb(30, 110, 200)
        for ($li = 0; $li -lt $textBox.Lines.Count; $li++) {
            if (-not $textBox.Lines[$li].StartsWith([string][char]0x25A0)) { continue }
            $textBox.Select($textBox.GetFirstCharIndexFromLine($li), $textBox.Lines[$li].Length)
            $textBox.SelectionFont = $headFont
            $textBox.SelectionColor = $headColor
        }
        $textBox.Select(0, 0)
    } catch {}
    $f.Controls.Add($textBox)

    $btnCloseHelp = New-Object System.Windows.Forms.Button
    $btnCloseHelp.Text = T "btn_close"
    $btnCloseHelp.Location = New-Object System.Drawing.Point(600, 590)
    $btnCloseHelp.Size = New-Object System.Drawing.Size(90, 30)
    $btnCloseHelp.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Right
    $btnCloseHelp.Add_Click({ $f.Close() })
    $f.Controls.Add($btnCloseHelp)

    $f.ShowDialog() | Out-Null
}

function Show-SettingsForm {
    # v1.14.0：項目が増えて1枚の長い画面では探しにくかったため、カテゴリごとのタブに分けた
    $cfg = Get-EngrowConfig

    $f = New-Object System.Windows.Forms.Form
    $f.Text = T "settings_title"
    $f.ClientSize = New-Object System.Drawing.Size(560, 560)
    $f.StartPosition = "CenterScreen"
    $f.FormBorderStyle = "FixedDialog"
    $f.MaximizeBox = $false
    $f.MinimizeBox = $false
    $f.TopMost = $false
    $f.Font = New-Object System.Drawing.Font("Yu Gothic UI", 9)
    if ($script:MainForm -and -not $script:MainForm.IsDisposed) { $f.Owner = $script:MainForm }
    $fontSection = New-Object System.Drawing.Font("Yu Gothic UI", 9.5, [System.Drawing.FontStyle]::Bold)
    $clrNote = [System.Drawing.Color]::FromArgb(110, 118, 126)
    $clrWarn = [System.Drawing.Color]::Firebrick
    $clrSection = [System.Drawing.Color]::FromArgb(30, 110, 200)

    $tabs = New-Object System.Windows.Forms.TabControl
    $tabs.Location = New-Object System.Drawing.Point(8, 8)
    $tabs.Size = New-Object System.Drawing.Size(544, 498)
    $tabs.Padding = New-Object System.Drawing.Point(10, 5)
    $f.Controls.Add($tabs)

    # ----- 部品を置くための小さな関数（いまのタブと、縦の位置 Y を覚えておく） -----
    $Lay = @{ P = $null; Y = 0 }
    $W = 488   # タブの中で使える幅

    function New-Page([string]$Title) {
        $p = New-Object System.Windows.Forms.TabPage
        $p.Text = $Title
        $p.AutoScroll = $true
        $p.UseVisualStyleBackColor = $true
        [void]$tabs.TabPages.Add($p)
        $Lay.P = $p; $Lay.Y = 12
    }
    function Add-Section([string]$Text) {
        if ($Lay.Y -gt 12) { $Lay.Y += 8 }
        $l = New-Object System.Windows.Forms.Label
        $l.Text = $Text
        $l.Font = $fontSection
        $l.ForeColor = $clrSection
        $l.Location = New-Object System.Drawing.Point(12, $Lay.Y)
        $l.Size = New-Object System.Drawing.Size($W, 20)
        $Lay.P.Controls.Add($l)
        $Lay.Y += 26
    }
    function Add-Note([string]$Text, [int]$Height = 18, [int]$Indent = 0, $Color = $null) {
        $l = New-Object System.Windows.Forms.Label
        $l.Text = $Text
        $l.ForeColor = if ($Color) { $Color } else { $clrNote }
        $l.Location = New-Object System.Drawing.Point((14 + $Indent), $Lay.Y)
        $l.Size = New-Object System.Drawing.Size(($W - $Indent), $Height)
        $Lay.P.Controls.Add($l)
        $Lay.Y += $Height + 6
        return $l
    }
    function Add-Check([string]$Text, [bool]$Checked, [int]$Indent = 0, [int]$Height = 22) {
        $c = New-Object System.Windows.Forms.CheckBox
        $c.Text = $Text
        $c.Checked = $Checked
        $c.Location = New-Object System.Drawing.Point((14 + $Indent), $Lay.Y)
        $c.Size = New-Object System.Drawing.Size(($W - $Indent), $Height)
        $Lay.P.Controls.Add($c)
        $Lay.Y += $Height + 4
        return $c
    }
    # 左に説明、右に数字の欄（同じ行）
    function Add-Num([string]$Text, $Value, [int]$Min, [int]$Max, [int]$Indent = 0) {
        $l = New-Object System.Windows.Forms.Label
        $l.Text = $Text
        $l.Location = New-Object System.Drawing.Point((14 + $Indent), ($Lay.Y + 3))
        $l.Size = New-Object System.Drawing.Size((390 - $Indent), 34)
        $Lay.P.Controls.Add($l)
        $n = New-Object System.Windows.Forms.NumericUpDown
        $n.Location = New-Object System.Drawing.Point(414, $Lay.Y)
        $n.Size = New-Object System.Drawing.Size(72, 22)
        $n.Minimum = $Min
        $n.Maximum = $Max
        # 保存済みの値が範囲外だと例外で画面が作れなくなるので、範囲内に収めてから入れる
        try { $v = [decimal]$Value } catch { $v = [decimal]$Min }
        if ($v -lt $Min) { $v = [decimal]$Min }
        if ($v -gt $Max) { $v = [decimal]$Max }
        $n.Value = $v
        $Lay.P.Controls.Add($n)
        $Lay.Y += 38
        return $n
    }
    # 上に説明、下に入力欄
    function Add-Text([string]$Label, [string]$Value, [int]$Width = 0) {
        $l = New-Object System.Windows.Forms.Label
        $l.Text = $Label
        $l.Location = New-Object System.Drawing.Point(14, $Lay.Y)
        $l.Size = New-Object System.Drawing.Size($W, 18)
        $Lay.P.Controls.Add($l)
        $Lay.Y += 20
        $t = New-Object System.Windows.Forms.TextBox
        $t.Text = $Value
        $t.Location = New-Object System.Drawing.Point(14, $Lay.Y)
        $t.Size = New-Object System.Drawing.Size($(if ($Width -gt 0) { $Width } else { $W }), 22)
        $Lay.P.Controls.Add($t)
        $Lay.Y += 28
        return $t
    }

    # ===== 1. 基本 =====
    New-Page (T "tab_general")
    Add-Section (T "sec_display")
    $lblLang = New-Object System.Windows.Forms.Label
    $lblLang.Text = T "settings_language"
    $lblLang.Location = New-Object System.Drawing.Point(14, ($Lay.Y + 3))
    $lblLang.Size = New-Object System.Drawing.Size(120, 20)
    $Lay.P.Controls.Add($lblLang)
    $cmbLanguage = New-Object System.Windows.Forms.ComboBox
    $cmbLanguage.Location = New-Object System.Drawing.Point(140, $Lay.Y)
    $cmbLanguage.Size = New-Object System.Drawing.Size(160, 22)
    $cmbLanguage.DropDownStyle = "DropDownList"
    [void]$cmbLanguage.Items.Add("日本語")
    [void]$cmbLanguage.Items.Add("한국어")
    $cmbLanguage.SelectedIndex = if ($cfg.Language -eq "ko") { 1 } else { 0 }
    $Lay.P.Controls.Add($cmbLanguage)
    $Lay.Y += 28
    [void](Add-Note (T "settings_lang_note"))

    Add-Section (T "sec_launch")
    $txtHotkey = Add-Text (T "settings_hotkey") ([string]$cfg.ShortcutHotkey) 180
    $Lay.Y -= 28
    $lblHk = New-Object System.Windows.Forms.Label
    $lblHk.Text = T "settings_hotkey_note"
    $lblHk.ForeColor = $clrNote
    $lblHk.Location = New-Object System.Drawing.Point(204, ($Lay.Y + 3))
    $lblHk.Size = New-Object System.Drawing.Size(296, 20)
    $Lay.P.Controls.Add($lblHk)
    $Lay.Y += 28
    $chkAutoClose = Add-Check (T "settings_autoclose") ([bool]$cfg.AutoCloseAfterRun)
    $chkShowConsole = Add-Check (T "settings_showconsole") ([bool]$cfg.ShowCommandWindow)

    Add-Section (T "sec_update")
    $chkAutoUpdate = Add-Check (T "settings_autoupdate") ([bool]$cfg.AutoUpdateEnabled)
    $numLogRetention = Add-Num (T "settings_log_retention") $cfg.LogRetentionDays 0 365

    # ===== 2. 送信先 =====
    New-Page (T "tab_connection")
    Add-Section (T "sec_destination")
    $txtGasUrl = Add-Text (T "settings_gas_url") ([string]$cfg.GasUrlOverride)
    $builtInText = if ([string]$script:BuiltInGasUrl -and [string]$script:BuiltInGasUrl -notmatch 'ここに') { (T "settings_gas_url_builtin") -f $script:BuiltInGasUrl } else { T "settings_gas_url_none" }
    [void](Add-Note $builtInText 34)
    [void](Add-Note (T "note_gas_fallback") 34)
    Add-Section (T "sec_token")
    $txtApiToken = Add-Text (T "settings_api_token_short") ([string]$cfg.ApiToken)
    [void](Add-Note (T "note_api_token") 50)

    # ===== 3. 情報収集 =====
    New-Page (T "tab_collect")
    Add-Section (T "sec_eventlog")
    $numDaysAgo = Add-Num (T "settings_days_ago") $cfg.DaysAgo 1 90
    $chkEventCritical = Add-Check (T "settings_event_critical") ([bool]$cfg.EventLogCriticalEnabled)
    $txtEventExcluded = Add-Text (T "settings_event_excluded") ([string]$cfg.EventLogExcludedIds)
    $numEventTopN = Add-Num (T "settings_event_topn") $cfg.EventLogTopN 1 50
    Add-Section (T "sec_disk")
    $chkDiskSystemOnly = Add-Check (T "settings_disk_system_only") ([bool]$cfg.DiskSystemDriveOnly) 0 34
    $numDiskAlert = Add-Num (T "settings_disk_alert") $cfg.DiskAlertThreshold 50 99
    $chkBeep = Add-Check (T "settings_beep") ([bool]$cfg.EnableBeep)
    $chkDiskEventExternal = Add-Check (T "settings_diskevent_external") ([bool]$cfg.DiskEventLogIncludeExternal) 0 34
    $numDiskEventRetry = Add-Num (T "settings_diskevent_retry") $cfg.DiskEventRetryThreshold 1 100
    [void](Add-Note (T "diag_note") 34)
    Add-Section (T "sec_other_checks")
    $numUptimeWarn = Add-Num (T "settings_uptime_warn") $cfg.UptimeWarnDays 1 365
    $chkWinUpdate = Add-Check (T "settings_winupdate_check") ([bool]$cfg.WindowsUpdateCheckEnabled) 0 34

    # ===== 4. メンテナンス =====
    New-Page (T "tab_maint")
    [void](Add-Note (T "note_maint_order") 34)
    Add-Section (T "sec_safety")
    $chkRestorePoint = Add-Check (T "settings_restorepoint") ([bool]$cfg.CreateRestorePoint) 0 34
    Add-Section (T "sec_cleanup")
    $chkDiskCleanup = Add-Check (T "settings_diskcleanup") ([bool]$cfg.DiskCleanupEnabled)
    $numDiskCleanupInterval = Add-Num (T "settings_diskcleanup_interval") $cfg.DiskCleanupIntervalDays 1 90 20
    $chkMemOpt = Add-Check (T "settings_memopt") ([bool]$cfg.MemoryOptimizeEnabled)
    $chkDefrag = Add-Check (T "settings_defrag") ([bool]$cfg.DefragEnabled)
    $numDefragInterval = Add-Num (T "settings_defrag_interval") $cfg.DefragIntervalDays 1 90 20
    Add-Section (T "sec_repair")
    $chkDismEnabled = Add-Check (T "settings_dism") ([bool]$cfg.DismRepairEnabled)
    $chkSfcEnabled = Add-Check (T "settings_sfc") ([bool]$cfg.SfcRepairEnabled)
    [void](Add-Note (T "note_repair") 34)
    # 間隔は、そのメンテナンスをオンにしているときだけ触れるようにする
    $numDiskCleanupInterval.Enabled = $chkDiskCleanup.Checked
    $chkDiskCleanup.Add_CheckedChanged({ $numDiskCleanupInterval.Enabled = $chkDiskCleanup.Checked })
    $numDefragInterval.Enabled = $chkDefrag.Checked
    $chkDefrag.Add_CheckedChanged({ $numDefragInterval.Enabled = $chkDefrag.Checked })

    # ===== 5. レポート =====
    New-Page (T "tab_report")
    Add-Section (T "sec_report")
    $chkReport = Add-Check (T "settings_report") ([bool]$cfg.ReportEnabled)
    [void](Add-Note (T "settings_report_items"))
    $lstReportItems = New-Object System.Windows.Forms.CheckedListBox
    $lstReportItems.Location = New-Object System.Drawing.Point(14, $Lay.Y)
    $lstReportItems.Size = New-Object System.Drawing.Size($W, 300)
    $lstReportItems.CheckOnClick = $true
    $lstReportItems.MultiColumn = $true
    $lstReportItems.ColumnWidth = 240
    $hiddenNow = @(([string]$cfg.ReportHiddenItems) -split ',' | ForEach-Object { $_.Trim() })
    foreach ($ri in $script:ReportItemKeys) {
        [void]$lstReportItems.Items.Add((T $ri[1]), ($hiddenNow -notcontains $ri[0]))
    }
    $lstReportItems.Enabled = $chkReport.Checked
    $chkReport.Add_CheckedChanged({ $lstReportItems.Enabled = $chkReport.Checked })
    $Lay.P.Controls.Add($lstReportItems)
    $Lay.Y += 306

    # ===== 6. 自動実行 =====
    New-Page (T "tab_background")
    Add-Section (T "sec_startup")
    # 設定ファイルではなく、実際にタスクスケジューラへ登録されているかを見て初期状態を決める
    $startupNow = Test-EngrowStartupEnabled
    $chkStartup = Add-Check (T "settings_startup") $startupNow
    $chkSilent = Add-Check (T "settings_silent") ([bool]$cfg.SilentMode)
    $numJitter = Add-Num (T "settings_jitter") $cfg.ScheduledJitterMaxMinutes 0 60
    Add-Section (T "sec_popup")
    $chkCompletionPopup = Add-Check (T "settings_popup") ([bool]$cfg.SilentCompletionPopupEnabled) 0 34
    $numPopupTimeout = Add-Num (T "settings_popup_timeout") $cfg.SilentCompletionPopupTimeoutSeconds 3 120 20
    $numPopupTimeout.Enabled = $chkCompletionPopup.Checked
    $chkCompletionPopup.Add_CheckedChanged({ $numPopupTimeout.Enabled = $chkCompletionPopup.Checked })
    Add-Section (T "sec_netscan")
    $chkNetWeekly = Add-Check (T "settings_netweekly") ([bool]$cfg.NetScanWeekly) 0 34
    [void](Add-Note (T "note_netweekly") 52)
    [void](Add-Note ((T "note_background") -f $script:StartupTaskName) 52)

    # ===== 7. 一時対処 =====
    New-Page (T "tab_tempfix")
    [void](Add-Note (T "note_tempfix") 34)
    Add-Section "Windows Update"
    # 設定ファイルではなく、実際のレジストリ/サービスの状態を見て初期状態を決める
    $chkWuDisable = Add-Check (T "settings_winupdate_disable") (Test-WindowsUpdateDisabled)
    [void](Add-Note ("※ " + (T "settings_winupdate_warn")) 50 20 $clrWarn)
    Add-Section "OneDrive"
    $chkOneDriveDisable = Add-Check (T "settings_onedrive_disable") (Test-OneDriveDisabled)
    [void](Add-Note ("※ " + (T "settings_onedrive_warn")) 50 20 $clrWarn)
    [void](Add-Note (T "note_onedrive_auto") 34 20)

    # ----- 下の帯：バージョンと 保存／キャンセル -----
    $lblVer = New-Object System.Windows.Forms.Label
    $lblVer.Text = "PC情報取得ツール v" + $script:AppVersion
    $lblVer.ForeColor = $clrNote
    $lblVer.Location = New-Object System.Drawing.Point(12, 524)
    $lblVer.Size = New-Object System.Drawing.Size(300, 20)
    $f.Controls.Add($lblVer)

    $btnSave = New-Object System.Windows.Forms.Button
    $btnSave.Text = T "btn_save"
    $btnSave.Location = New-Object System.Drawing.Point(366, 516)
    $btnSave.Size = New-Object System.Drawing.Size(88, 32)
    $f.Controls.Add($btnSave)

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = T "btn_cancel"
    $btnCancel.Location = New-Object System.Drawing.Point(462, 516)
    $btnCancel.Size = New-Object System.Drawing.Size(88, 32)
    $f.Controls.Add($btnCancel)
    $f.CancelButton = $btnCancel

    # 画面が小さいPCでは、高さを画面に収める（タブの中はスクロールできる）
    $maxH = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea.Height - 60
    if ($f.Height -gt $maxH) {
        $diff = $f.Height - $maxH
        $f.Height = $maxH
        $tabs.Height -= $diff
        foreach ($c in @($lblVer, $btnSave, $btnCancel)) { $c.Top -= $diff }
    }

    $btnSave.Add_Click({
        $hotkeyOk = ($null -ne (ConvertTo-HotkeyText $txtHotkey.Text))
        $newCfg = [ordered]@{
            Language              = if ($cmbLanguage.SelectedIndex -eq 1) { "ko" } else { "ja" }
            GasUrlOverride        = $(if ($txtGasUrl.Text.Trim() -eq [string]$script:BuiltInGasUrl) { "" } else { $txtGasUrl.Text.Trim() })
            ApiToken              = $txtApiToken.Text.Trim()
            DaysAgo               = [int]$numDaysAgo.Value
            EventLogCriticalEnabled = $chkEventCritical.Checked
            EventLogExcludedIds   = $txtEventExcluded.Text.Trim()
            EventLogTopN          = [int]$numEventTopN.Value
            DiskAlertThreshold    = [int]$numDiskAlert.Value
            UptimeWarnDays        = [int]$numUptimeWarn.Value
            ScheduledJitterMaxMinutes = [int]$numJitter.Value
            DiskEventLogIncludeExternal = $chkDiskEventExternal.Checked
            DiskSystemDriveOnly   = $chkDiskSystemOnly.Checked
            DiskEventRetryThreshold = [int]$numDiskEventRetry.Value
            EnableBeep            = $chkBeep.Checked
            SilentMode            = $chkSilent.Checked
            SilentCompletionPopupEnabled = $chkCompletionPopup.Checked
            SilentCompletionPopupTimeoutSeconds = [int]$numPopupTimeout.Value
            LogRetentionDays      = [int]$numLogRetention.Value
            AutoUpdateEnabled     = $chkAutoUpdate.Checked
            ShowCommandWindow     = $chkShowConsole.Checked
            AutoCloseAfterRun     = $chkAutoClose.Checked
            NetScanAutoSend       = [bool]$cfg.NetScanAutoSend
            NetScanWeekly         = $chkNetWeekly.Checked
            NetScanLastAuto       = [string]$cfg.NetScanLastAuto
            ShortcutHotkey        = $(if ($hotkeyOk) { ConvertTo-HotkeyText $txtHotkey.Text } else { [string]$cfg.ShortcutHotkey })
            HotkeyDefaultT        = $true
            ReportEnabled         = $chkReport.Checked
            ReportHiddenItems     = ((0..($script:ReportItemKeys.Count - 1) | Where-Object { -not $lstReportItems.GetItemChecked($_) } | ForEach-Object { $script:ReportItemKeys[$_][0] }) -join ',')
            CreateRestorePoint    = $chkRestorePoint.Checked
            SfcRepairEnabled      = $chkSfcEnabled.Checked
            DismRepairEnabled     = $chkDismEnabled.Checked
            DiskCleanupEnabled    = $chkDiskCleanup.Checked
            DiskCleanupIntervalDays = [int]$numDiskCleanupInterval.Value
            MemoryOptimizeEnabled = $chkMemOpt.Checked
            DefragEnabled         = $chkDefrag.Checked
            DefragIntervalDays    = [int]$numDefragInterval.Value
            WindowsUpdateCheckEnabled = $chkWinUpdate.Checked
        }
        Save-EngrowConfig -Config $newCfg

        # 変えたときだけ反映する（前は保存のたびにタスクを作り直し、OneDrive を起動し直し、Windows Update のサービスも触っていた）
        $startupOk = $true; $wuOk = $true; $odOk = $true
        if ($chkStartup.Checked -ne $startupNow) { $startupOk = Set-EngrowStartup -Enable $chkStartup.Checked }
        if ($chkWuDisable.Checked -ne (Test-WindowsUpdateDisabled)) { $wuOk = Set-WindowsUpdateDisabled -Disable $chkWuDisable.Checked }
        if ($chkOneDriveDisable.Checked -ne (Test-OneDriveDisabled)) { $odOk = Set-OneDriveDisabled -Disable $chkOneDriveDisable.Checked }

        $problems = @()
        if (-not $hotkeyOk) { $problems += (T "err_hotkey") }
        elseif (Test-InstalledExe) {
            $sc = Set-ToolShortcut -Hotkey $newCfg.ShortcutHotkey
            if (-not $sc.Ok) { $problems += ((T "err_hotkey_save") + " " + $sc.Message) }
        }
        if (-not $startupOk) { $problems += (T "err_startup") }
        if (-not $wuOk)      { $problems += (T "err_wu") }
        if (-not $odOk)      { $problems += (T "err_od") }

        if ($problems.Count -eq 0) {
            [System.Windows.Forms.MessageBox]::Show($f, (T "msg_saved"), (T "msg_saved_title"), [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
        } else {
            $msg = (T "err_partial_save") + "`n" + ($problems -join "`n")
            $msg += "`n" + (T "err_check_admin")
            [System.Windows.Forms.MessageBox]::Show($f, $msg, (T "msg_saved_title"), [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
        }
        $f.Close()
    })

    $btnCancel.Add_Click({ $f.Close() })

    $f.ShowDialog() | Out-Null
}

if ($Settings -or $script:OverrideKeyHeld) {
    try {
        Show-SettingsForm
    } catch {
        [System.Windows.Forms.MessageBox]::Show("設定画面の表示中にエラーが発生しました:`n$($_.Exception.Message)", "PC情報取得ツール", "OK", "Error") | Out-Null
    }
    exit
}

# =====================================================
# 上限時間つきの実行（v1.5.0 フリーズ対策）
# =====================================================
# WMI・ストレージ・Windows Update の取得は、環境によって何分も戻らないことがある。
# 別のスレッド（ランスペース）で動かし、上限を過ぎたら待つのをやめて既定値を返す。
# 待っている間も画面が固まらないよう DoEvents を回す。
# 上限を過ぎた処理は裏に置いたまま進む（止められないCOM呼び出しもあるため）。
function Invoke-WithTimeout {
    param(
        [scriptblock]$Script,
        [int]$Seconds = 60,
        $Default = $null,
        [object[]]$Arguments = @(),
        [string]$Name = ""
    )
    # 実行ポリシーの影響を受けないランスペースで動かす（モジュールの自動読み込みが止められないように）
    # v1.11.1：CreateDefault2 だとコマンドの自動読み込みに失敗する環境があるため、確実に動く CreateDefault に戻す
    $iss = [System.Management.Automation.Runspaces.InitialSessionState]::CreateDefault()
    try { $iss.ExecutionPolicy = [Microsoft.PowerShell.ExecutionPolicy]::Bypass } catch {}
    $rs = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspace($iss)
    try { $rs.Open() } catch {
        # 実行ポリシーを指定できない環境では、ふつうのランスペースで動かす
        $rs = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspace()
        $rs.Open()
    }
    $ps = [powershell]::Create()
    $ps.Runspace = $rs
    $handle = $null
    try {
        [void]$ps.AddScript($Script.ToString())
        foreach ($a in $Arguments) { [void]$ps.AddArgument($a) }
        $handle = $ps.BeginInvoke()
        $end = (Get-Date).AddSeconds($Seconds)
        while (-not $handle.IsCompleted -and (Get-Date) -lt $end) {
            Start-Sleep -Milliseconds 150
            [System.Windows.Forms.Application]::DoEvents()
        }
        if (-not $handle.IsCompleted) {
            try { [void]$ps.BeginStop($null, $null) } catch {}
            if ($Name) { try { Write-EngrowLogLine ((T "log_timeout") + " $Name（${Seconds}秒）") "Warn" } catch {} }
            return $Default
        }
        $out = $ps.EndInvoke($handle)
        if ($out.Count -eq 0) { return $null }       # 時間内に終わって、結果が無かった
        if ($out.Count -eq 1) { return $out[0] }
        return @($out)
    } catch {
        return $Default
    } finally {
        # 時間切れのものは裏で動いているので片付けない（待つとここで固まるため）
        if ($handle -and $handle.IsCompleted) { try { $ps.Dispose(); $rs.Dispose() } catch {} }
    }
}

# =====================================================
# 情報収集ロジック（GUI／サイレント共通）
# =====================================================

# 同じクラスを何度も問い合わせないよう、1回の実行の中で使い回す（v1.9.0 高速化）。失敗は覚えない
$script:CimCache = @{}
function Get-CimCached {
    param([string]$ClassName)
    if ($script:CimCache.ContainsKey($ClassName)) { return $script:CimCache[$ClassName] }
    $r = Get-CimInstance -ClassName $ClassName -OperationTimeoutSec 20 -ErrorAction Stop
    $script:CimCache[$ClassName] = $r
    return $r
}

function Get-SerialNumberSafe {
    $serial = $null
    try { $serial = (Get-CimCached Win32_BIOS).SerialNumber } catch {}
    if (-not $serial) { try { $serial = (Get-CimCached Win32_BaseBoard).SerialNumber } catch {} }
    if (-not $serial) { try { $serial = (Get-CimInstance Win32_ComputerSystemProduct -OperationTimeoutSec 20 -ErrorAction Stop).UUID } catch {} }
    if ([string]::IsNullOrWhiteSpace($serial)) { return "取得失敗" }
    return $serial
}

function Get-ManufacturerSafe {
    $m = ""
    try { $m = (Get-CimCached Win32_ComputerSystem).Manufacturer } catch {}
    if ([string]::IsNullOrWhiteSpace($m) -or $m -match "To Be Filled|System manufacturer") {
        try { $m = (Get-CimCached Win32_BaseBoard).Manufacturer } catch {}
    }
    if ([string]::IsNullOrWhiteSpace($m)) { return "不明" }
    return $m.Trim()
}

function Get-IPSafe {
    $usable = { param($a) $a -and $a -notlike '169.254.*' -and $a -ne '127.0.0.1' }
    if (Get-Command Get-NetIPAddress -ErrorAction SilentlyContinue) {
        # v1.9.0：インターネットへ出ていく（既定ゲートウェイのある）アダプターのIPを優先する。
        #   前は最初に見つかったIPを返していたので、Hyper-V・VPN などの仮想アダプターのIPが出ることがあった
        try {
            $route = Get-NetRoute -AddressFamily IPv4 -DestinationPrefix '0.0.0.0/0' -ErrorAction Stop |
                Sort-Object RouteMetric | Select-Object -First 1
            if ($route) {
                $ip = Get-NetIPAddress -AddressFamily IPv4 -InterfaceIndex $route.ifIndex -ErrorAction Stop |
                    Where-Object { & $usable $_.IPAddress } | Select-Object -First 1 -ExpandProperty IPAddress
                if ($ip) { return $ip }
            }
        } catch {}
        try {
            $ip = Get-NetIPAddress -AddressFamily IPv4 -ErrorAction Stop |
                Where-Object { & $usable $_.IPAddress } | Select-Object -First 1 -ExpandProperty IPAddress
            if ($ip) { return $ip }
        } catch {}
    }
    try {
        $ip = Get-CimInstance Win32_NetworkAdapterConfiguration -OperationTimeoutSec 20 -ErrorAction Stop |
            Where-Object { $_.IPEnabled -and $_.IPAddress } |
            ForEach-Object { $_.IPAddress } | Where-Object { $_ -match '^\d+\.\d+\.\d+\.\d+$' -and (& $usable $_) } |
            Select-Object -First 1
        if ($ip) { return $ip }
    } catch {}
    return "取得失敗"
}

function Get-PrinterSummary {
    try {
        # 印刷スプーラーが不調だと Get-Printer が戻らないことがあるため上限60秒
        $printers = Invoke-WithTimeout -Seconds 60 -Name "プリンター情報" -Default $null -Script {
            if (Get-Command Get-Printer -ErrorAction SilentlyContinue) { Get-Printer | Select-Object Name, DriverName, PortName }
            else { Get-CimInstance Win32_Printer -OperationTimeoutSec 30 | Select-Object Name, DriverName, PortName }
        }
        if (-not $printers) { return "なし" }
        $lines = @()
        foreach ($p in $printers) {
            $lines += "■ $($p.Name)"
            $lines += "  ドライバー: $($p.DriverName)"
            $lines += "  ポート: $($p.PortName)"
            $lines += ""
        }
        return ($lines -join "`n").Trim()
    } catch { return "取得失敗" }
}

# Get-PhysicalDisk の結果を、S.M.A.R.T. とディスク異常イベントで使い回す（v1.9.0 高速化）
$script:PhysicalDiskCache = $null
function Get-PhysicalDiskCached {
    if ($null -ne $script:PhysicalDiskCache) { return $script:PhysicalDiskCache }
    $all = Invoke-WithTimeout -Seconds 60 -Name "ディスク情報" -Default "__timeout__" -Script { Get-PhysicalDisk -ErrorAction Stop }
    if ($all -is [string] -and $all -eq "__timeout__") { throw "timeout" }
    $script:PhysicalDiskCache = @(@($all) | Where-Object { $_ })
    return $script:PhysicalDiskCache
}

# Windows（システムドライブ）が入っているディスクの番号。分からなければ $null
function Get-SystemDiskNumber {
    try {
        $p = Get-Partition -DriveLetter ($env:SystemDrive.TrimEnd(':')) -ErrorAction Stop | Select-Object -First 1
        if ($null -ne $p.DiskNumber) { return [int]$p.DiskNumber }
    } catch {}
    return $null
}

function Get-SmartStatus {
    param([scriptblock]$Status, [int]$AlertThreshold = 80, [bool]$SystemDriveOnly = $true)

    & $Status (T "log_smart_section") "Info"

    $lines = @()
    $diskObjs = @()      # 前回との比較用（v1.6.0）
    $alertFlag = $false
    $healthAlertFlag = $false

    try {
        # 外付け（USB接続）ドライブはブリッジチップの仕様上、S.M.A.R.T.情報が
        # 正しく取得できない、または不正確なことが多いため対象から除外する
        # 一部のRAID・ストレージドライバーで戻らないことがあるため上限60秒
        $allDisks = Get-PhysicalDiskCached
        $internal = @($allDisks | Where-Object { $_ -and $_.BusType -ne "USB" })

        # v1.9.0：ディスク番号を先に調べ、既定では Windows の入ったディスクだけを見る。
        #   記憶域スペース・RAID などで見分けられないときは、内蔵ドライブ全部に戻す
        $numbered = foreach ($d in $internal) {
            $n = $null
            try { $n = ($d | Get-Disk -ErrorAction Stop).Number } catch {}
            [PSCustomObject]@{ Disk = $d; Number = $n }
        }
        $numbered = @($numbered)
        $sysNo = Get-SystemDiskNumber
        $targets = $numbered
        if ($SystemDriveOnly -and $null -ne $sysNo) {
            $onlySys = @($numbered | Where-Object { $null -ne $_.Number -and $_.Number -eq $sysNo })
            if ($onlySys.Count) { $targets = $onlySys }
        }

        foreach ($nd in $targets) {
            $d = $nd.Disk
            $health = $d.HealthStatus
            $wear = $null; $temp = $null; $readErrors = $null

            try {
                $counter = Invoke-WithTimeout -Seconds 30 -Name "S.M.A.R.T.情報" -Arguments @($d) -Script { param($disk) $disk | Get-StorageReliabilityCounter -ErrorAction SilentlyContinue }
                if ($counter) {
                    $wear = $counter.Wear
                    $temp = $counter.Temperature
                    $readErrors = $counter.ReadErrorsTotal
                }
            } catch {}

            # 種別（SSD/HDD）と容量は、このディスク自身のプロパティから取得する
            $type = switch ($d.MediaType) {
                "SSD" { "SSD" }
                "HDD" { "HDD" }
                default { if ($d.FriendlyName -match "SSD") { "SSD" } else { "不明" } }
            }
            $sizeGB = if ($d.Size) { [math]::Round($d.Size / 1GB, 1) } else { $null }

            # ----- このディスクに属するボリュームだけを対象に使用率・空き容量を計算 -----
            $usageText = "取得不可"
            $volUsedPct = $null
            $isSystemDisk = $false
            try {
                $diskNumber = $nd.Number
                if ($null -eq $diskNumber) { throw "no disk number" }
                $partitions = Get-Partition -DiskNumber $diskNumber -ErrorAction SilentlyContinue |
                    Where-Object { $_.DriveLetter }

                # OS（システムドライブ）が含まれるディスクかどうかを判定
                $systemDriveLetter = [char]($env:SystemDrive.TrimEnd(':'))
                if ($partitions.DriveLetter -contains $systemDriveLetter) { $isSystemDisk = $true }

                $volumes = $partitions | ForEach-Object { Get-Volume -Partition $_ -ErrorAction SilentlyContinue }

                $volTotal = ($volumes | Measure-Object Size -Sum).Sum
                $volFree  = ($volumes | Measure-Object SizeRemaining -Sum).Sum

                if ($volTotal -gt 0) {
                    $volTotalGB = [math]::Round($volTotal / 1GB, 1)
                    $volFreeGB  = [math]::Round($volFree / 1GB, 1)
                    $volUsedPct = [math]::Round((($volTotal - $volFree) / $volTotal) * 100, 1)
                    $usageText = "空き: ${volFreeGB}GB / 使用率: ${volUsedPct}%"

                    if ($volUsedPct -ge $AlertThreshold) { $alertFlag = $true }
                } else {
                    $usageText = "対象ボリュームなし（未フォーマット領域等）"
                }
            } catch {}

            $osMarker = if ($isSystemDisk) { " ★OS" } else { "" }
            $lines += "■ $($d.FriendlyName)（$type）$osMarker"
            if ($null -ne $sizeGB) { $lines += "  容量: ${sizeGB}GB" }
            $lines += "  $usageText"
            $lines += "  健康状態: $health"
            if ($null -ne $wear -and $wear -ge 0) { $lines += "  推定消耗度: ${wear}%" }
            if ($null -ne $temp -and $temp -gt 0) { $lines += "  温度: ${temp}℃" }
            if ($null -ne $readErrors -and $readErrors -gt 0) { $lines += "  読み取りエラー累計: $readErrors" }
            $lines += ""

            $diskKey = if ($d.SerialNumber -and ([string]$d.SerialNumber).Trim()) { ([string]$d.SerialNumber).Trim() } else { [string]$d.FriendlyName }
            $diskObjs += @{ Key = $diskKey; Name = [string]$d.FriendlyName; Health = [string]$health; Wear = $wear; Used = $volUsedPct }

            # Unknownは「不明」であって「異常」ではないため、警告扱いにしない
            if ($health -eq "Warning" -or $health -eq "Unhealthy") {
                $alertFlag = $true
                $healthAlertFlag = $true
            }
            # ※ReadErrorsTotal（読み取りエラー累計）は生涯累計値のため警告条件にしない。
            #   HealthStatusとSSDの推定消耗度のみを信頼できる基準として扱う。
            if ($null -ne $wear -and $wear -ge 90) {
                $healthAlertFlag = $true
            }
        }
    } catch {
        & $Status (T "log_smart_fail") "Warn"
        return @{ Text = "取得失敗"; Alert = $false; HealthAlert = $false; Disks = @() }
    }

    if (-not $lines) {
        & $Status (T "log_smart_notfound") "Info"
        return @{ Text = "なし（内蔵ディスクなし、または外付けのみのため対象外）"; Alert = $false; HealthAlert = $false; Disks = @() }
    }

    if ($alertFlag) {
        & $Status (T "log_smart_warn") "Warn"
    } else {
        & $Status (T "log_smart_ok") "OK"
    }

    return @{ Text = ($lines -join "`n").Trim(); Alert = $alertFlag; HealthAlert = $healthAlertFlag; Disks = $diskObjs }
}

# ----- ディスク関連イベントID検出（故障・I/Oエラーの早期検知） -----
# 対象：
#   7  (Disk)              不良ブロック検出
#   11 (Disk)               コントローラーのI/Oエラー
#   15 (Disk)               デバイスがアクセス可能な状態になっていない
#   51 (Disk)               ページング処理中のI/Oエラー
#   55 (Ntfs)               ファイルシステム破損
#   57 (Ntfs)               データ損失の可能性
#   98 (Ntfs)               ボリューム破損の可能性
#   129 (storahci/stornvme) デバイスへのリセット発生
#   153 (storahci/stornvme) I/O処理が再試行された
#   157 (Disk)              ディスクが突然取り外された
function Get-DiskEventLogAlerts {
    param(
        [scriptblock]$Status,
        [array]$Events,             # イベント要約（重大・エラー）で既に取得済みの生イベントを渡す
        [bool]$IncludeExternal = $false,
        [int]$RetryEventThreshold = 5,
        [bool]$SystemDriveOnly = $true
    )

    $severeIds = @(7, 11, 15, 51, 55, 57, 98, 157)
    $retryIds  = @(129, 153)
    $targetIds = $severeIds + $retryIds

    # 独自にイベントログへ問い合わせず、イベント要約（Level 1,2）で取得済みの
    # 生イベントから対象IDだけを抜き出す（集計範囲を完全に一致させるため）
    # v1.21.0：同じ番号を別の仕組みも使うので、出どころも確かめる
    #   7・11・15・51・157 は Disk、55・57・98 は Ntfs。129・153 はストレージのドライバー（storahci・stornvme・iaStor など）
    $events = @($Events) | Where-Object {
        $id = $_.Id; $pv = [string]$_.ProviderName
        if (-not ($targetIds -contains $id)) { $false }
        elseif (@(7, 11, 15, 51, 157) -contains $id) { $pv -ieq 'disk' }
        elseif (@(55, 57, 98) -contains $id) { $pv -match '(?i)ntfs' }
        else { $true }
    }

    if (-not $events -or $events.Count -eq 0) {
        return @{ Text = "なし"; Alert = $false; SystemAlert = $false; Count = 0 }
    }

    $busTypeMap = @{}
    try {
        Get-PhysicalDiskCached | ForEach-Object { $busTypeMap[[string]$_.DeviceId] = $_.BusType }
    } catch {}
    $sysNo = Get-SystemDiskNumber
    $sysLetter = $env:SystemDrive.TrimEnd(':').ToUpper()

    $driveLetterMap = @{}
    try {
        Get-Disk -ErrorAction Stop | ForEach-Object {
            $diskNum = [string]$_.Number
            $letters = Get-Partition -DiskNumber $_.Number -ErrorAction SilentlyContinue |
                Where-Object { $_.DriveLetter } |
                ForEach-Object { "$($_.DriveLetter):" }
            if ($letters) { $driveLetterMap[$diskNum] = ($letters -join ", ") }
        }
    } catch {}

    $candidates = @()
    foreach ($e in $events) {
        $msg = [string]$e.Message
        $diskNum = $null
        if ($msg -match '\\Device\\Harddisk(\d+)\\') { $diskNum = $Matches[1] }

        $busType = if ($diskNum -and $busTypeMap.ContainsKey($diskNum)) { $busTypeMap[$diskNum] } else { $null }
        $isExternal = ($busType -eq "USB")
        $driveLabel = if ($null -eq $busType) { "ドライブ種別不明" } elseif ($isExternal) { "外付けドライブ" } else { "内蔵ドライブ" }

        if ($diskNum -and $driveLetterMap.ContainsKey($diskNum)) {
            $driveLabel += "（$($driveLetterMap[$diskNum])）"
        }

        if ($isExternal -and -not $IncludeExternal) { continue }

        # v1.9.0：既定では Windows の入ったドライブのイベントだけ。どのドライブか分からないものは安全側で残す
        if ($SystemDriveOnly) {
            if ($diskNum -and $null -ne $sysNo -and [int]$diskNum -ne $sysNo) { continue }
            if (-not $diskNum -and $msg -match '(?i)(?:volume|ボリューム|볼륨)\s*"?([A-Z]):') {
                if ($Matches[1].ToUpper() -ne $sysLetter) { continue }
            }
        }

        # Windows の入ったドライブか（どのドライブか分からないものは、安全側で「入ったドライブ」とみなす）
        $isSys = $true
        if ($diskNum -and $null -ne $sysNo) { $isSys = ([int]$diskNum -eq $sysNo) }
        elseif (-not $diskNum -and $msg -match '(?i)(?:volume|ボリューム|볼륨)\s*"?([A-Z]):') { $isSys = ($Matches[1].ToUpper() -eq $sysLetter) }
        if (-not $isSys -and -not $isExternal) { $driveLabel += "・Windows 以外" }

        $candidates += [PSCustomObject]@{
            IsSys   = $isSys
            Id      = $e.Id
            Time    = $e.TimeCreated
            Drive   = $driveLabel
            Message = ($msg -replace "`r|`n", " ")
        }
    }

    if ($candidates.Count -eq 0) {
        return @{ Text = "なし"; Alert = $false; SystemAlert = $false; Count = 0 }
    }

    $retryCount = ($candidates | Where-Object { $retryIds -contains $_.Id }).Count
    $includeRetry = ($retryCount -ge $RetryEventThreshold)

    $matched = $candidates | Where-Object { ($severeIds -contains $_.Id) -or $includeRetry }

    if ($matched.Count -eq 0) {
        if ($retryCount -gt 0) {
            $text = "重大な異常はなし（リセット/再試行イベントを ${retryCount} 件検出。しきい値 ${RetryEventThreshold} 件未満のため今回は経過観察）"
            return @{ Text = $text; Alert = $false; SystemAlert = $false; Count = 0 }
        }
        return @{ Text = "なし"; Alert = $false; SystemAlert = $false; Count = 0 }
    }

    $lines = foreach ($m in ($matched | Sort-Object Time -Descending | Select-Object -First 10)) {
        "■ EventID $($m.Id)（$($m.Drive)）[$($m.Time.ToString('yyyy/MM/dd HH:mm'))]`n  $($m.Message)"
    }
    $omitted = $matched.Count - [Math]::Min($matched.Count, 10)
    if ($omitted -gt 0) { $lines += "…ほか ${omitted} 件"}

    $sysAlert = [bool](@($matched | Where-Object { $_.IsSys }).Count)
    return @{ Text = ($lines -join "`n`n"); Alert = $true; SystemAlert = $sysAlert; Count = $matched.Count }
}

# v1.9.0：重大(1)とエラー(2)を1回の読み込みでまとめて取る（前は2回ログ全体を読んでいた）。
# 件数が極端に多いPCで固まらないよう、新しい順に最大10000件まで
function Get-SystemEventsRaw {
    param([int[]]$Levels, [datetime]$StartDate)
    try {
        # 先頭のカンマ：配列のまま返す（0件・1件でも $null や単体にほどかれないように）
        return ,@(Get-WinEvent -FilterHashtable @{ LogName = 'System'; Level = $Levels; StartTime = $StartDate } -MaxEvents 10000 -ErrorAction Stop)
    } catch {
        # 「該当するイベントがない」も例外になるので、それは空として扱う
        if ($_.FullyQualifiedErrorId -match 'NoMatchingEventsFound') { return ,@() }
        return $null
    }
}

function Get-EventSummary {
    param(
        [int]$Level,
        [array]$Events,             # Get-SystemEventsRaw で取ったもの（$null＝取得失敗）
        [int[]]$ExcludedIds = @(),
        [int]$TopN = 10
    )
    if ($null -eq $Events) { return @{ Count = -1; Log = "取得失敗"; RawEvents = @() } }
    $events = @($Events | Where-Object { $_.Level -eq $Level } | Select-Object -First 5000)

    if ($events -and $ExcludedIds -and $ExcludedIds.Count -gt 0) {
        $events = $events | Where-Object { $ExcludedIds -notcontains $_.Id }
    }

    if (-not $events -or $events.Count -eq 0) { return @{ Count = 0; Log = "なし"; RawEvents = @() } }

    $groups = $events | Group-Object Id | Sort-Object Count -Descending
    $topGroups = $groups | Select-Object -First $TopN
    $omittedGroupCount = $groups.Count - $topGroups.Count

    $lines = @()
    foreach ($g in $topGroups) {
        $e = $g.Group | Sort-Object TimeCreated -Descending | Select-Object -First 1
        $msg = $e.Message -replace "`r|`n"," "
        $lines += "■ EventID $($g.Name)（件数: $($g.Count)）"
        $lines += "  [$($e.TimeCreated.ToString('yyyy/MM/dd HH:mm'))] $msg"
        $lines += ""
    }
    if ($omittedGroupCount -gt 0) {
        $lines += "…ほか $omittedGroupCount 種類のEvent ID（件数の少ないもの）は省略"
    }

    return @{ Count = $events.Count; Log = ($lines -join "`n").Trim(); RawEvents = @($events) }
}

# ----- BitLocker暗号化状況の取得 -----
function Get-BitLockerStatus {
    param([scriptblock]$Status)

    & $Status (T "log_bitlocker_section") "Info"

    if (-not (Get-Command Get-BitLockerVolume -ErrorAction SilentlyContinue)) {
        & $Status (T "log_bitlocker_unavail") "Info"
        return "利用不可（BitLocker非対応環境）"
    }

    try {
        $volumes = Invoke-WithTimeout -Seconds 60 -Name "BitLocker" -Default "__timeout__" -Script { Get-BitLockerVolume -ErrorAction Stop }
        if ($volumes -is [string] -and $volumes -eq "__timeout__") { throw "timeout" }
    } catch {
        & $Status (T "log_bitlocker_fail") "Warn"
        return "取得失敗"
    }

    if (-not $volumes) {
        & $Status (T "log_bitlocker_none") "Info"
        return "なし"
    }

    $lines = @()
    $unprotectedFlag = $false
    foreach ($v in $volumes) {
        $lines += "■ $($v.MountPoint)"
        $lines += "  保護状態: $($v.ProtectionStatus)"
        $lines += "  暗号化状況: $($v.VolumeStatus)"
        $lines += "  暗号化割合: $($v.EncryptionPercentage)%"
        $lines += ""
        if ($v.ProtectionStatus -eq "Off" -and $v.MountPoint -eq $env:SystemDrive) { $unprotectedFlag = $true }
    }

    if ($unprotectedFlag) {
        & $Status (T "log_bitlocker_unencrypted") "Warn"
    } else {
        & $Status (T "log_bitlocker_ok") "OK"
    }

    return ($lines -join "`n").Trim()
}

# ----- ウイルス対策ソフトの状態 -----
# productStateのビットは非公式な解釈のため、「の可能性」という表現にとどめる。
function Get-AntivirusStatus {
    try {
        $products = Get-CimInstance -Namespace "root\SecurityCenter2" -ClassName AntiVirusProduct -OperationTimeoutSec 20 -ErrorAction Stop
        if (-not $products) { return "検出されませんでした" }

        $lines = foreach ($p in $products) {
            $hex = "{0:x6}" -f [int]$p.productState
            $statusByte = $hex.Substring(2, 2)
            $enabledText = switch ($statusByte) {
                { $_ -in @("10","11") } { "有効の可能性"; break }
                { $_ -in @("00","01") } { "無効の可能性"; break }
                default { "状態不明" }
            }
            "$($p.displayName)（$enabledText）"
        }
        return ($lines -join " / ")
    } catch {
        return "取得失敗（このWindowsバージョンでは非対応の可能性があります）"
    }
}

# ----- バッテリー状態（ノートPC向け） -----
function Get-BatteryHealth {
    # ----- 方式①：WMI（root\wmi の BatteryStaticData / BatteryFullChargedCapacity） -----
    try {
        $designCap = (Get-CimInstance -Namespace root\wmi -ClassName BatteryStaticData -OperationTimeoutSec 20 -ErrorAction Stop | Select-Object -First 1).DesignedCapacity
        $fullCap = (Get-CimInstance -Namespace root\wmi -ClassName BatteryFullChargedCapacity -OperationTimeoutSec 20 -ErrorAction Stop | Select-Object -First 1).FullChargedCapacity
        if ($designCap -and $fullCap -and $designCap -gt 0) {
            $healthPct = [math]::Round(($fullCap / $designCap) * 100, 1)
            $level = if ($healthPct -ge 80) { "OK" } elseif ($healthPct -ge 50) { "Warn" } else { "Error" }
            $text = "劣化状況: 設計容量比 ${healthPct}%（設計:${designCap}mWh / 満充電:${fullCap}mWh）"
            return @{ Text = $text; Level = $level; HasBattery = $true; Percent = $healthPct }
        }
    } catch {}

    # ----- 方式②：powercfg /batteryreport（XML出力を正規表現でパース） -----
    try {
        $xmlPath = Join-Path $env:TEMP ("battery_report_{0}.xml" -f (Get-Random))
        $pc = Start-Process -FilePath "powercfg.exe" -ArgumentList "/batteryreport","/xml","/output","`"$xmlPath`"" -PassThru -WindowStyle Hidden
        if (-not $pc.WaitForExit(30000)) { try { $pc.Kill() } catch {} }
        if (Test-Path $xmlPath) {
            $raw = Get-Content -Path $xmlPath -Raw -ErrorAction Stop
            Remove-Item -Path $xmlPath -Force -ErrorAction SilentlyContinue

            $designMatch = [regex]::Match($raw, '<[^>]*DesignCapacity[^>]*>(\d+)</[^>]*DesignCapacity[^>]*>', 'IgnoreCase')
            $fullMatch   = [regex]::Match($raw, '<[^>]*FullChargeCapacity[^>]*>(\d+)</[^>]*FullChargeCapacity[^>]*>', 'IgnoreCase')

            if ($designMatch.Success -and $fullMatch.Success) {
                $designCap = [double]$designMatch.Groups[1].Value
                $fullCap = [double]$fullMatch.Groups[1].Value
                if ($designCap -gt 0) {
                    $healthPct = [math]::Round(($fullCap / $designCap) * 100, 1)
                    $level = if ($healthPct -ge 80) { "OK" } elseif ($healthPct -ge 50) { "Warn" } else { "Error" }
                    $text = "劣化状況: 設計容量比 ${healthPct}%（設計:${designCap}mWh / 満充電:${fullCap}mWh）※powercfgレポートより取得"
                    return @{ Text = $text; Level = $level; HasBattery = $true; Percent = $healthPct }
                }
            }
        }
    } catch {}

    # ----- 方式③：Win32_Batteryで存在確認のみ -----
    try {
        $hasBattery = [bool](Get-CimInstance -ClassName Win32_Battery -OperationTimeoutSec 20 -ErrorAction Stop | Select-Object -First 1)
        if ($hasBattery) {
            return @{ Text = "バッテリーは検出されましたが、劣化状況の詳細（設計容量・満充電容量）は取得できませんでした"; Level = "Info"; HasBattery = $true }
        }
    } catch {}

    return @{ Text = "バッテリーなし（デスクトップの可能性）"; Level = "Info"; HasBattery = $false }
}

# ----- システム稼働時間（アップタイム）チェック -----
function Get-UptimeStatus {
    param([int]$WarnDays = 30)
    try {
        $os = Get-CimInstance -ClassName Win32_OperatingSystem -OperationTimeoutSec 20 -ErrorAction Stop
        $lastBoot = $os.LastBootUpTime
        $days = [math]::Round(((Get-Date) - $lastBoot).TotalDays, 1)
        $level = if ($days -ge $WarnDays) { "Warn" } else { "OK" }
        $text = "稼働時間: 約 ${days} 日（最終起動: $($lastBoot.ToString('yyyy/MM/dd HH:mm'))）"
        return @{ Text = $text; Level = $level; Days = $days }
    } catch {
        return @{ Text = "取得失敗"; Level = "Info"; Days = -1 }
    }
}

# ----- クラッシュダンプ（BSOD）の検出 -----
function Get-CrashDumpStatus {
    try {
        $dumpPath = "$env:WINDIR\Minidump"
        if (-not (Test-Path $dumpPath)) {
            return @{ Text = "クラッシュダンプなし"; Level = "OK"; Count = 0 }
        }
        $files = Get-ChildItem -Path $dumpPath -Filter "*.dmp" -File -ErrorAction SilentlyContinue
        if (-not $files -or $files.Count -eq 0) {
            return @{ Text = "クラッシュダンプなし"; Level = "OK"; Count = 0 }
        }
        $latest = $files | Sort-Object LastWriteTime -Descending | Select-Object -First 1
        $text = "クラッシュダンプ $($files.Count)件検出（最新: $($latest.LastWriteTime.ToString('yyyy/MM/dd HH:mm'))）"
        return @{ Text = $text; Level = "Warn"; Count = $files.Count }
    } catch {
        return @{ Text = "取得失敗"; Level = "Info"; Count = -1 }
    }
}

# ----- 前回メンテナンス実行日時のサマリー -----
function Get-LastMaintenanceSummary {
    $markers = Get-LastRunMarkers
    $labels = [ordered]@{
        sfc         = "SFC"
        dism        = "DISM"
        diskcleanup = "ディスククリーンアップ"
        defrag      = "デフラグ"
    }
    $parts = foreach ($key in $labels.Keys) {
        $value = if ($markers.ContainsKey($key)) { $markers[$key] } else { "未実行" }
        "$($labels[$key]): $value"
    }
    return ($parts -join " / ")
}

function Get-WindowsUpdateStatus {
    param([scriptblock]$Status)

    & $Status (T "log_winupdate_section") "Info"

    $rebootPending = $false
    try {
        $rebootKeys = @(
            "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending",
            "HKLM:\SOFTWARE\Microsoft\WindowsUpdate\Auto Update\RebootRequired"
        )
        foreach ($k in $rebootKeys) {
            if (Test-Path $k) { $rebootPending = $true }
        }
    } catch {}

    $lastInstalled = "不明"
    try {
        $lastHotfix = Invoke-WithTimeout -Seconds 60 -Name "適用済みの更新プログラム" -Script { Get-HotFix -ErrorAction SilentlyContinue | Sort-Object InstalledOn -Descending | Select-Object -First 1 HotFixID, InstalledOn }
        if ($lastHotfix -and $lastHotfix.InstalledOn) {
            $lastInstalled = "$($lastHotfix.HotFixID)（$($lastHotfix.InstalledOn.ToString('yyyy/MM/dd'))）"
        }
    } catch {}

    $pendingCount = "取得失敗"
    try {
        & $Status (T "log_winupdate_searching") "Info"
        # Windows Update の検索は、サービスの状態によって何分も戻らないことがある（フリーズの主な原因）。上限3分
        $pendingCount = Invoke-WithTimeout -Seconds 180 -Name "Windows Update の確認" -Default "取得失敗" -Script {
            $session = New-Object -ComObject Microsoft.Update.Session
            $session.CreateUpdateSearcher().Search("IsInstalled=0 and IsHidden=0").Updates.Count
        }
    } catch {
        $pendingCount = "取得失敗"
    }
    # v1.9.0：検索が中でエラーになると空で返ってくるので、そのときも「取得失敗」にする
    if ($null -eq $pendingCount -or "$pendingCount" -notmatch '^\d+$') { $pendingCount = "取得失敗" }
    $pendingText = if ($pendingCount -eq "取得失敗") { $pendingCount } else { "$pendingCount 件" }

    if ($rebootPending) {
        & $Status (T "log_winupdate_reboot") "Warn"
    }

    $wuLogCount = if ($pendingCount -eq "取得失敗") { $pendingCount } else { "$pendingCount " + (T "log_wu_count") }
    & $Status ((T "log_wu_summary") + " $lastInstalled / " + (T "log_wu_pending") + " $wuLogCount") "OK"

    return "再起動待ち: $(if ($rebootPending) { 'あり' } else { 'なし' }) / 直近の適用: $lastInstalled / 保留中の更新: $pendingText"
}


# ----- システムドライブの空き容量取得（クリーンアップ系機能の前後比較レポート用） -----
function Get-FreeSpaceGB {
    try {
        # v1.10.0：Get-Volume（ストレージのモジュール読み込みで数秒かかることがある）をやめて、.NET で直接読む
        $drive = New-Object System.IO.DriveInfo ($env:SystemDrive)
        return [math]::Round($drive.TotalFreeSpace / 1GB, 2)
    } catch {
        return $null
    }
}

# ----- 実行日時マーカー（1つのJSONに集約） -----
$script:LastRunMarkerPath = "$env:ProgramData\engrow_last_run.json"

function Get-LastRunMarkers {
    if (-not (Test-Path $script:LastRunMarkerPath)) { return @{} }
    try {
        $json = Get-Content $script:LastRunMarkerPath -Raw -Encoding UTF8 | ConvertFrom-Json
        $map = @{}
        if ($json) {
            $json.PSObject.Properties | ForEach-Object { $map[$_.Name] = $_.Value }
        }
        return $map
    } catch {
        return @{}
    }
}

function Test-RecentRun {
    param([string]$Key, [int]$Hours = 24)
    $markers = Get-LastRunMarkers
    if (-not $markers.ContainsKey($Key)) { return $false }
    try {
        $lastRunDate = [datetime]$markers[$Key]
        return ((Get-Date) -lt $lastRunDate.AddHours($Hours))
    } catch { return $false }
}

function Save-RunTimestamp {
    param([string]$Key)
    try {
        $markers = Get-LastRunMarkers
        $markers[$Key] = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
        $markers | ConvertTo-Json | Out-File -FilePath $script:LastRunMarkerPath -Force -Encoding UTF8
    } catch {}
}

# ----- 時間のかかるコマンドの実行（v1.3.0） -----
# 表示モードで ShowCommandWindow が有効な場合は、コマンドプロンプト画面を表示して
# SFC/DISM/デフラグ自身の進捗表示（%表示・プログレスバー）をそのまま見せる。
# バックグラウンド実行時は従来どおり非表示で実行する。
# 一時バッチ経由で実行し、終了コードはバッチの exit で本体へ返す。
$script:ShowConsoleWindow = $false

function Invoke-LongCommand {
    param(
        [string]$Title,
        [string]$CommandLine,   # 例: 'sfc.exe /scannow'
        [int]$MaxMinutes = 120, # これを超えたら中断する（フリーズ対策）
        [scriptblock]$Status = $null
    )

    $dir = Join-Path $env:TEMP "PCInfoTool_Cmd"
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $bat = Join-Path $dir ("run_{0}.cmd" -f (Get-Random))

    $visible = [bool]$script:ShowConsoleWindow
    $lines = @(
        '@echo off',
        'chcp 65001 >nul',
        "title $Title",
        "echo ===== $Title =====",
        "echo $(T 'console_note')",
        'echo.',
        $CommandLine,
        'set RC=%ERRORLEVEL%',
        'echo.'
    )
    if ($visible) {
        $lines += "echo $(T 'console_done')"
        $lines += 'ping -n 6 127.0.0.1 >nul'
    }
    $lines += 'exit %RC%'

    # chcp 65001 で日本語を表示するため、BOMなしUTF-8で保存する（BOMがあると1行目が壊れる）
    [System.IO.File]::WriteAllText($bat, ($lines -join "`r`n"), (New-Object System.Text.UTF8Encoding($false)))

    # メイン画面が最前面固定(TopMost)だとコマンド画面が裏に隠れるため、実行中だけ解除する
    $restoreTopMost = $false
    if ($visible -and $script:MainForm -and -not $script:MainForm.IsDisposed -and $script:MainForm.TopMost) {
        $script:MainForm.TopMost = $false
        $restoreTopMost = $true
    }

    try {
        $style = if ($visible) { "Normal" } else { "Hidden" }
        $p = Start-Process -FilePath "$env:SystemRoot\System32\cmd.exe" -ArgumentList "/c `"`"$bat`"`"" -PassThru -WindowStyle $style
        # v1.9.0：ハンドルを先に開いておかないと、終わったあと ExitCode が空になることがある（.NET の仕様）
        $null = $p.Handle
        $deadline = (Get-Date).AddMinutes($MaxMinutes)
        while (-not $p.HasExited) {
            if ((Get-Date) -gt $deadline) {
                # コマンド画面ごと（子プロセスも含めて）止める
                try { Start-Process -FilePath "taskkill.exe" -ArgumentList "/PID $($p.Id) /T /F" -WindowStyle Hidden -Wait } catch {}
                if ($Status) { & $Status ((T "log_timeout") + " $Title（${MaxMinutes}分）") "Warn" }
                return -999
            }
            Start-Sleep -Milliseconds 300
            [System.Windows.Forms.Application]::DoEvents()
        }
        $p.WaitForExit()
        return $p.ExitCode
    } finally {
        if ($restoreTopMost) { $script:MainForm.TopMost = $true }
        Remove-Item $bat -Force -ErrorAction SilentlyContinue
    }
}

# ----- システム修復を裏で始める（v1.20.0） -----
# DISM・SFC は 30分〜1時間かかることがあり、前はツールが終わるのを待っていた。
# いまは別の cmd で始めるだけにして、ツールはすぐ終われるようにする（ツールが終わっても修復は続く）。
# 結果（終了コード）は Logs\repair_日時.log に残る。すでに DISM・SFC が動いていれば重ねて始めない。
function Start-SystemRepairDetached {
    param([scriptblock]$Status, [bool]$Dism, [bool]$Sfc)
    if (Get-Process -Name 'sfc', 'DISM' -ErrorAction SilentlyContinue) {
        & $Status "システム修復はもう動いているので、重ねて始めません" "Info"
        return
    }
    try {
        if (-not (Test-Path $script:LogDir)) { New-Item -ItemType Directory -Path $script:LogDir -Force | Out-Null }
        $log = Join-Path $script:LogDir ("repair_{0}.log" -f (Get-Date -Format "yyyyMMdd_HHmmss"))
        $dir = Join-Path $env:ProgramData 'PCInfoTool'
        if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        $bat = Join-Path $dir 'repair_run.cmd'
        $visible = [bool]$script:ShowConsoleWindow
        $what = @(); if ($Dism) { $what += 'DISM' }; if ($Sfc) { $what += 'SFC' }
        $title = 'PC情報取得ツール：システム修復（' + ($what -join ' → ') + '）'
        $lines = @(
            '@echo off',
            'chcp 65001 >nul',
            "title $title",
            "echo ===== $title =====",
            'echo PC情報取得ツールは先に終わっています。修復が終わるまで、電源を切らずにお待ちください。',
            'echo.',
            "echo [%date% %time%] 開始>> `"$log`""
        )
        if ($Dism) {
            $lines += 'DISM.exe /Online /Cleanup-Image /RestoreHealth'
            $lines += "echo [%date% %time%] DISM 終了コード %ERRORLEVEL%（0 なら正常）>> `"$log`""
        }
        if ($Sfc) {
            $lines += 'sfc.exe /scannow'
            $lines += "echo [%date% %time%] SFC 終了コード %ERRORLEVEL%（0 なら問題なし・1 なら修復した）>> `"$log`""
        }
        $lines += "echo [%date% %time%] 終了>> `"$log`""
        if ($visible) {
            $lines += 'echo.'
            $lines += "echo $(T 'console_done')"
            $lines += 'ping -n 6 127.0.0.1 >nul'
        }
        $lines += 'exit 0'
        [System.IO.File]::WriteAllText($bat, ($lines -join "`r`n"), (New-Object System.Text.UTF8Encoding($false)))
        $style = if ($visible) { 'Normal' } else { 'Hidden' }
        Start-Process -FilePath "$env:SystemRoot\System32\cmd.exe" -ArgumentList "/c `"`"$bat`"`"" -WindowStyle $style -ErrorAction Stop | Out-Null
        if ($Dism) { Save-RunTimestamp -Key "dism" }
        if ($Sfc)  { Save-RunTimestamp -Key "sfc" }
        & $Status ("システム修復（" + ($what -join ' → ') + "）を裏で始めました。ツールは先に終わっても、修復は続きます（30分〜1時間ほど。終わるまで電源を切らない）") "OK"
        & $Status ("修復の結果はここに残ります：" + $log) "Info"
    } catch {
        & $Status ("システム修復を始められませんでした：" + $_.Exception.Message) "Warn"
    }
}

# ----- 修復機能：SFC と DISM -----
# -Force（手動ボタン）は24時間スキップ・確認ダイアログを無視して即実行する。
function Invoke-SystemRepair {
    param(
        [scriptblock]$Status,
        [bool]$SfcEnabled,
        [bool]$DismEnabled,
        [bool]$AutoRun,
        [scriptblock]$ConfirmRepair,
        [switch]$Force,
        [switch]$Detached   # v1.20.0：裏で始めるだけで、終わるのを待たない（Go！・バックグラウンド実行）
    )

    if ($Force) {
        $SfcEnabled = $true
        $DismEnabled = $true
    }

    if (-not $SfcEnabled -and -not $DismEnabled) {
        & $Status (T "log_repair_disabled") "Info"
        return
    }

    & $Status (T "log_repair_section") "Info"

    $needSfc  = $SfcEnabled  -and ($Force -or -not (Test-RecentRun -Key "sfc"))
    $needDism = $DismEnabled -and ($Force -or -not (Test-RecentRun -Key "dism"))

    if (-not $needSfc -and -not $needDism) {
        & $Status (T "log_repair_skip_both") "Info"
        return
    }

    $proceed = if ($Force -or $AutoRun) { $true } else { & $ConfirmRepair }

    if (-not $proceed) {
        & $Status (T "log_repair_skip") "Info"
        return
    }

    if ($Detached) {
        Start-SystemRepairDetached -Status $Status -Dism $needDism -Sfc $needSfc
        return
    }

    # v1.11.0：DISM（Windows の部品の修復）を先に、SFC（システムファイルの確認）をあとに
    if ($needDism) {
        & $Status (T "log_dism_running") "Info"
        $dismExit = Invoke-LongCommand -Title "DISM /RestoreHealth" -CommandLine "DISM.exe /Online /Cleanup-Image /RestoreHealth" -MaxMinutes 120 -Status $Status
        Save-RunTimestamp -Key "dism"

        switch ($dismExit) {
            0 { & $Status (T "log_dism_ok") "OK" }
            default { & $Status ((T "log_dism_warn") + " $dismExit" + (T "log_dism_warn2")) "Warn" }
        }
    }

    if ($needSfc) {
        & $Status (T "log_sfc_running") "Info"
        $sfcExit = Invoke-LongCommand -Title "SFC /scannow" -CommandLine "sfc.exe /scannow" -MaxMinutes 120 -Status $Status
        Save-RunTimestamp -Key "sfc"

        switch ($sfcExit) {
            0 { & $Status (T "log_sfc_ok") "OK" }
            1 { & $Status (T "log_sfc_fixed") "OK" }
            default { & $Status ((T "log_sfc_error") + " $sfcExit）") "Warn" }
        }
    }
}

# ----- Windows標準のディスク クリーンアップ（全カテゴリ、ごみ箱を含む）-----
function Invoke-DiskCleanup {
    param(
        [scriptblock]$Status,
        [int]$IntervalDays = 7,
        [switch]$Force
    )

    & $Status (T "log_cleanup_section") "Info"

    if (-not $Force -and (Test-RecentRun -Key "diskcleanup" -Hours ($IntervalDays * 24))) {
        & $Status ((T "log_cleanup_skip") + " ${IntervalDays} " + (T "log_cleanup_skip2")) "Info"
        return
    }

    # 本ツール専用のsageset番号（他と衝突しにくい番号）
    $sageNumber = "6425"
    $volumeCachesPath = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\VolumeCaches"
    $stateFlagsName = "StateFlags" + $sageNumber

    try {
        # v1.9.0：「ダウンロード」フォルダー（DownloadsFolder）は、お客様のファイルが消えるので対象にしない。
        #   前のバージョンで印を付けてしまったPCもあるので、ここで外す
        $excludedCategories = @('DownloadsFolder')
        $categories = Get-ChildItem -Path $volumeCachesPath -ErrorAction Stop
        foreach ($cat in $categories) {
            try {
                if ($excludedCategories -contains $cat.PSChildName) {
                    Remove-ItemProperty -Path $cat.PSPath -Name $stateFlagsName -ErrorAction SilentlyContinue
                    continue
                }
                New-ItemProperty -Path $cat.PSPath -Name $stateFlagsName -Value 2 -PropertyType DWord -Force -ErrorAction Stop | Out-Null
            } catch {}
        }
    } catch {
        & $Status ((T "log_cleanup_setfail") + ": $($_.Exception.Message)") "Error"
        return
    }

    & $Status (T "log_cleanup_running") "Info"

    try {
        # 表示モードでは cleanmgr 自身の進捗ダイアログを見せる（v1.3.0）
        $cleanStyle = if ($script:ShowConsoleWindow) { "Normal" } else { "Hidden" }
        $process = Start-Process -FilePath "cleanmgr.exe" -ArgumentList "/sagerun:$sageNumber" -PassThru -WindowStyle $cleanStyle
        # cleanmgr は、隠れた画面を出したまま止まることがあるため上限60分
        $deadline = (Get-Date).AddMinutes(60)
        $timedOut = $false
        while (-not $process.HasExited) {
            if ((Get-Date) -gt $deadline) {
                try { $process.Kill() } catch {}
                $timedOut = $true
                break
            }
            Start-Sleep -Milliseconds 500
            [System.Windows.Forms.Application]::DoEvents()
        }
        if ($timedOut) {
            & $Status ((T "log_timeout") + " cleanmgr（60分）") "Warn"
        } else {
            Save-RunTimestamp -Key "diskcleanup"
            & $Status (T "log_cleanup_ok") "OK"
        }
    } catch {
        & $Status ((T "log_cleanup_fail") + ": $($_.Exception.Message)") "Error"
    }
}

# ----- メモリの最適化（各プロセスのワーキングセットをトリミング） -----
function Invoke-MemoryOptimization {
    param([scriptblock]$Status)

    & $Status (T "log_memopt_section") "Info"

    $before = $null
    try { $before = (Get-CimInstance Win32_OperatingSystem -OperationTimeoutSec 20 -ErrorAction Stop).FreePhysicalMemory } catch {}

    # v1.9.0：前は MinWorkingSet に同じ値を入れ直していただけで、実際には何も減っていなかった。
    #   Windows の EmptyWorkingSet で、各プロセスの使っていないメモリを手放させる
    if (-not ('EngrowPsApi' -as [type])) {
        Add-Type @"
using System;
using System.Runtime.InteropServices;
public class EngrowPsApi {
    [DllImport("psapi.dll", SetLastError = true)]
    public static extern bool EmptyWorkingSet(IntPtr hProcess);
}
"@
    }
    $count = 0
    foreach ($proc in [System.Diagnostics.Process]::GetProcesses()) {
        try {
            if ($proc.Id -le 4) { continue }      # System Idle / System
            if ([EngrowPsApi]::EmptyWorkingSet($proc.Handle)) { $count++ }
            if ($count % 20 -eq 0) { [System.Windows.Forms.Application]::DoEvents() }
        } catch {} finally {
            $proc.Dispose()
        }
    }

    Start-Sleep -Milliseconds 800
    $after = $null
    try { $after = (Get-CimInstance Win32_OperatingSystem -OperationTimeoutSec 20 -ErrorAction Stop).FreePhysicalMemory } catch {}

    if ($before -and $after) {
        $freedMB = [math]::Round(($after - $before) / 1024, 1)
        & $Status ((T "log_memopt_ok") + "（$count " + (T "log_memopt_proc") + " ${freedMB}" + (T "log_freed_mb") + "）") "OK"
    } else {
        & $Status ((T "log_memopt_ok") + "（$count " + (T "log_memopt_proc2") + "）") "OK"
    }
}

# ----- Windows標準のメモリ診断（mdsched.exe）を起動 -----
function Invoke-MemoryDiagnostic {
    param([scriptblock]$Status)

    & $Status (T "log_memdiag_section") "Info"

    try {
        Start-Process -FilePath "mdsched.exe"
        & $Status (T "log_memdiag_started") "Info"
    } catch {
        & $Status ((T "log_memdiag_fail") + ": $($_.Exception.Message)") "Error"
    }
}

# ----- SMB有効化（一方向、無効化機能なし） -----
function Invoke-EnableSmb {
    param([scriptblock]$Status)

    & $Status (T "log_smb_section") "Info"

    $needsRestart = $false

    try {
        $feature = Get-WindowsOptionalFeature -Online -FeatureName "SMB1Protocol" -ErrorAction Stop
        if ($feature.State -ne "Enabled") {
            & $Status (T "log_smb_enabling") "Info"
            # 更新プログラムの処理中などは長く待たされることがあるため上限10分
            $result = Invoke-WithTimeout -Seconds 600 -Name "SMB1.0/CIFS の有効化" -Default "__timeout__" -Script { Enable-WindowsOptionalFeature -Online -FeatureName "SMB1Protocol" -NoRestart -ErrorAction Stop }
            if ($result -is [string] -and $result -eq "__timeout__") { throw (T "log_timeout") }
            if ($result -and $result.RestartNeeded) { $needsRestart = $true }
            & $Status (T "log_smb_ok") "OK"
        } else {
            & $Status (T "log_smb_already") "OK"
        }
    } catch {
        & $Status ((T "log_smb_fail") + ": $($_.Exception.Message)") "Error"
    }

    try {
        Set-Service -Name LanmanServer -StartupType Automatic -ErrorAction SilentlyContinue
        Start-Service -Name LanmanServer -ErrorAction SilentlyContinue
        Set-Service -Name LanmanWorkstation -StartupType Automatic -ErrorAction SilentlyContinue
        Start-Service -Name LanmanWorkstation -ErrorAction SilentlyContinue
        & $Status (T "log_smb_svc_ok") "OK"
    } catch {
        & $Status (T "log_smb_svc_warn") "Warn"
    }

    try {
        Enable-NetFirewallRule -DisplayGroup "ファイルとプリンターの共有" -ErrorAction SilentlyContinue
        Enable-NetFirewallRule -DisplayGroup "File and Printer Sharing" -ErrorAction SilentlyContinue
    } catch {}

    if ($needsRestart) {
        & $Status (T "log_smb_reboot") "Warn"
    }
}

# ----- ディスク最適化（デフラグ）-----
function Invoke-DiskDefrag {
    param(
        [scriptblock]$Status,
        [int]$IntervalDays = 7,
        [switch]$Force,
        [bool]$SystemDriveOnly = $true
    )

    & $Status (T "log_defrag_section") "Info"

    if (-not $Force -and (Test-RecentRun -Key "defrag" -Hours ($IntervalDays * 24))) {
        & $Status ((T "log_defrag_skip") + " ${IntervalDays} " + (T "log_defrag_skip2")) "Info"
        return
    }

    & $Status (T "log_defrag_running") "Info"

    try {
        # v1.9.0：既定では Windows の入ったドライブだけ（前は /C で外付けを含む全ドライブだった）
        $target = if ($SystemDriveOnly) { $env:SystemDrive } else { "/C" }
        $defragExit = Invoke-LongCommand -Title "Defrag" -CommandLine "defrag.exe $target /O /U /V" -MaxMinutes 180 -Status $Status
        Save-RunTimestamp -Key "defrag"

        switch ($defragExit) {
            0 { & $Status (T "log_defrag_ok") "OK" }
            default { & $Status ((T "log_defrag_warn") + " $defragExit）") "Warn" }
        }
    } catch {
        & $Status ((T "log_defrag_fail") + ": $($_.Exception.Message)") "Error"
    }
}

# ----- OneDriveの確認（メンテナンス処理の一環） -----
function Invoke-OneDriveCheck {
    param([scriptblock]$Status)

    & $Status (T "log_onedrive_section") "Info"

    if (Test-OneDriveDisabled) {
        & $Status (T "log_onedrive_already_disabled") "Info"
        return
    }

    if (Test-OneDriveSignedIn) {
        & $Status (T "log_onedrive_signedin_warn") "Warn"
        return
    }

    # v1.11.0：誰もサインインしていない（使っていない）なら、確認なしですぐ無効にする
    if (Set-OneDriveDisabled -Disable $true) {
        & $Status (T "log_onedrive_disabled_now") "OK"
    } else {
        & $Status (T "log_onedrive_disable_fail") "Error"
    }
}

# =====================================================
# スタートアップアプリの一覧（v1.6.0）
# =====================================================
# 「設定 → アプリ → スタートアップ」と同じ場所（Run キーとスタートアップフォルダー）を読む。
# 有効／無効は StartupApproved（タスクマネージャーで切り替えたときの記録）で判断する。
# ※このユーザーのぶん（HKCU）は、ツールを起動した（管理者に昇格した）ユーザーのもの。
function Get-StartupApps {
    $items = @()
    $isEnabled = {
        param([string]$Root, [string]$Sub, [string]$Name)
        try {
            $v = (Get-ItemProperty -Path "$Root\Software\Microsoft\Windows\CurrentVersion\Explorer\StartupApproved\$Sub" -Name $Name -ErrorAction Stop).$Name
            if ($v -and $v.Length -gt 0) { return (($v[0] -band 1) -eq 0) }   # 先頭が奇数（03/07…）なら無効
        } catch {}
        return $true
    }
    $skip = @('PSPath', 'PSParentPath', 'PSChildName', 'PSDrive', 'PSProvider', '(default)')
    $runKeys = @(
        @{ Path = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Run';             Root = 'HKLM:'; Sub = 'Run';   Scope = '全ユーザー' },
        @{ Path = 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Run'; Root = 'HKLM:'; Sub = 'Run32'; Scope = '全ユーザー' },
        @{ Path = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run';             Root = 'HKCU:'; Sub = 'Run';   Scope = 'このユーザー' }
    )
    foreach ($k in $runKeys) {
        if (-not (Test-Path $k.Path)) { continue }
        $props = Get-ItemProperty -Path $k.Path -ErrorAction SilentlyContinue
        if (-not $props) { continue }
        foreach ($pp in $props.PSObject.Properties) {
            if ($skip -contains $pp.Name) { continue }
            $items += [PSCustomObject]@{ Name = $pp.Name; Command = [string]$pp.Value; Scope = $k.Scope; Enabled = (& $isEnabled $k.Root $k.Sub $pp.Name) }
        }
    }
    $folders = @(
        @{ Path = (Join-Path $env:ProgramData 'Microsoft\Windows\Start Menu\Programs\StartUp'); Root = 'HKLM:'; Scope = '全ユーザー' },
        @{ Path = (Join-Path $env:APPDATA 'Microsoft\Windows\Start Menu\Programs\Startup');     Root = 'HKCU:'; Scope = 'このユーザー' }
    )
    foreach ($fd in $folders) {
        if (-not (Test-Path $fd.Path)) { continue }
        Get-ChildItem -Path $fd.Path -File -ErrorAction SilentlyContinue | Where-Object { $_.Name -ne 'desktop.ini' } | ForEach-Object {
            $items += [PSCustomObject]@{ Name = $_.BaseName; Command = $_.FullName; Scope = $fd.Scope; Enabled = (& $isEnabled $fd.Root 'StartupFolder' $_.Name) }
        }
    }

    $items = @($items | Sort-Object @{ Expression = { -not $_.Enabled } }, Name)
    $enabled = @($items | Where-Object { $_.Enabled })
    $lines = @("有効 $($enabled.Count)件 / 無効 $($items.Count - $enabled.Count)件")
    foreach ($it in $items) {
        $state = if ($it.Enabled) { "有効" } else { "無効" }
        $cmd = $it.Command
        if ($cmd.Length -gt 150) { $cmd = $cmd.Substring(0, 150) + "…" }
        $lines += "■ $($it.Name)（$state・$($it.Scope)）"
        $lines += "  $cmd"
    }
    return @{
        Text = ($lines -join "`n")
        Total = $items.Count
        Enabled = $enabled.Count
        Names = @($enabled | ForEach-Object { $_.Name } | Sort-Object -Unique)
    }
}

# =====================================================
# 前回との比較（v1.6.0）
# =====================================================
# 前回の主な数値をこのPCに保存しておき、今回と比べて悪くなったものを知らせる。
# 保存先：%ProgramData%\PCInfoTool\last_snapshot.json（1回ぶんだけ。毎回上書き）
$script:SnapshotPath = Join-Path $script:ConfigDir "last_snapshot.json"

function Save-RunSnapshot {
    param([hashtable]$Snap)
    try {
        if (-not (Test-Path $script:ConfigDir)) { New-Item -ItemType Directory -Path $script:ConfigDir -Force | Out-Null }
        $Snap | ConvertTo-Json -Depth 5 | Out-File -FilePath $script:SnapshotPath -Encoding UTF8 -Force
    } catch {}
}

function Read-RunSnapshot {
    if (-not (Test-Path $script:SnapshotPath)) { return $null }
    try { return (Get-Content $script:SnapshotPath -Raw -Encoding UTF8 | ConvertFrom-Json) } catch { return $null }
}

# 数値に直せないものは $null
function ConvertTo-NumberOrNull {
    param($Value)
    if ($null -eq $Value -or "$Value" -eq "") { return $null }
    $n = 0.0
    if ([double]::TryParse("$Value", [ref]$n)) { return $n }
    return $null
}

# 戻り値：@{ Header = 見出し; Items = @(@{T=文; L=OK/Info/Warn/Error}); Text = 送信用の文 }
function Compare-RunSnapshot {
    param($Prev, [hashtable]$Now)
    $items = @()
    if (-not $Prev) {
        $msg = T "cmp_none"
        return @{ Header = (T "rpt_compare"); Items = @(@{ T = $msg; L = "Info" }); Text = $msg }
    }
    $num = { param($v) ConvertTo-NumberOrNull $v }
    $header = (T "cmp_header") -f $Prev.at

    # Cドライブの空き容量：5GB以上減ったら
    $pf = & $num $Prev.freeC; $nf = & $num $Now.freeC
    if ($null -ne $pf -and $null -ne $nf -and ($pf - $nf) -ge 5) {
        $items += @{ T = ((T "cmp_free_down") -f [math]::Round($pf - $nf, 1), $pf, $nf); L = "Warn" }
    }
    # ディスクごと（シリアルで突き合わせる）
    foreach ($d in @($Now.disks)) {
        $old = $null
        if ($Prev.disks) { $old = @($Prev.disks) | Where-Object { $_.Key -eq $d.Key } | Select-Object -First 1 }
        if (-not $old) { continue }
        if ($old.Health -and $d.Health -and $old.Health -ne $d.Health -and $d.Health -ne 'Healthy' -and $d.Health -ne 'Unknown') {
            $items += @{ T = ((T "cmp_health") -f $d.Name, $old.Health, $d.Health); L = "Error" }
        }
        $ow = & $num $old.Wear; $nw = & $num $d.Wear
        if ($null -ne $ow -and $null -ne $nw -and ($nw - $ow) -ge 5) { $items += @{ T = ((T "cmp_wear") -f $d.Name, $ow, $nw); L = "Warn" } }
        $ou = & $num $old.Used; $nu = & $num $d.Used
        if ($null -ne $ou -and $null -ne $nu -and ($nu - $ou) -ge 10) { $items += @{ T = ((T "cmp_used") -f $d.Name, $ou, $nu); L = "Warn" } }
    }
    # イベントログ：エラーは「2倍以上かつ50件以上増」、重大は「3件以上増」
    $oe = & $num $Prev.err; $ne = & $num $Now.err
    if ($null -ne $oe -and $null -ne $ne -and $ne -ge ($oe * 2) -and ($ne - $oe) -ge 50) { $items += @{ T = ((T "cmp_err") -f $oe, $ne); L = "Warn" } }
    $oc = & $num $Prev.crit; $nc = & $num $Now.crit
    if ($null -ne $oc -and $null -ne $nc -and ($nc - $oc) -ge 3) { $items += @{ T = ((T "cmp_crit") -f $oc, $nc); L = "Warn" } }
    # バッテリー：設計容量比が5ポイント以上下がったら
    $ob = & $num $Prev.battery; $nb = & $num $Now.battery
    if ($null -ne $ob -and $null -ne $nb -and ($ob - $nb) -ge 5) { $items += @{ T = ((T "cmp_battery") -f $ob, $nb); L = "Warn" } }
    # ブルースクリーン・ディスクの異常イベント：増えたら
    $ocr = & $num $Prev.crash; $ncr = & $num $Now.crash
    if ($null -ne $ocr -and $null -ne $ncr -and $ncr -gt $ocr) { $items += @{ T = ((T "cmp_crash") -f $ocr, $ncr); L = "Warn" } }
    $odv = & $num $Prev.diskEvents; $ndv = & $num $Now.diskEvents
    if ($null -ne $odv -and $null -ne $ndv -and $ndv -gt $odv) { $items += @{ T = ((T "cmp_diskev") -f $odv, $ndv); L = "Error" } }
    # スタートアップ：新しく有効になったアプリ
    if ($null -ne $Prev.startup -and $null -ne $Now.startup) {
        $added = @($Now.startup | Where-Object { @($Prev.startup) -notcontains $_ })
        if ($added.Count) { $items += @{ T = ((T "cmp_startup_new") -f ($added -join "、")); L = "Info" } }
    }

    if (-not $items.Count) {
        $msg = (T "cmp_nochange") -f $Prev.at
        return @{ Header = $header; Items = @(@{ T = $msg; L = "OK" }); Text = $msg }
    }
    return @{ Header = $header; Items = $items; Text = ($header + "`n" + (($items | ForEach-Object { "・" + $_.T }) -join "`n")) }
}

# =====================================================
# システムの復元ポイント（v1.6.0）
# =====================================================
# メンテナンスの前に1回だけ作る。Windowsは24時間に1つしか作らない決まりがあるので、
# 24時間以内のものがあればそれを使う。システムの保護が無効なPCでは作れない（設定は変えない）。
$script:RestorePointDone = $false

# システムの保護（Cドライブ）が有効か。$true / $false / $null（分からない）
function Test-SystemRestoreEnabled {
    if (-not (Get-Command Checkpoint-Computer -ErrorAction SilentlyContinue)) { return $false }   # Windows Server など
    try {
        $pol = Get-ItemProperty -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Windows NT\SystemRestore' -Name DisableSR -ErrorAction Stop
        if ($pol.DisableSR -eq 1) { return $false }    # グループポリシーで止められている
    } catch {}
    try {
        $v = (Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\SystemRestore' -Name RPSessionInterval -ErrorAction Stop).RPSessionInterval
        return ($v -ne 0)                              # 0 = システムの保護がオフ
    } catch {}
    return $null
}

function New-MaintenanceRestorePoint {
    param([scriptblock]$Status)
    if ($script:RestorePointDone) { return }
    $script:RestorePointDone = $true
    & $Status (T "log_rp_section") "Info"

    # 無効なPCでは、作ろうとせず（設定も変えず）知らせて飛ばす
    if ((Test-SystemRestoreEnabled) -eq $false) {
        & $Status (T "log_rp_disabled") "Warn"
        return
    }

    $last = Invoke-WithTimeout -Seconds 60 -Script {
        $rp = Get-ComputerRestorePoint -ErrorAction Stop | Sort-Object SequenceNumber -Descending | Select-Object -First 1
        if ($rp) { [System.Management.ManagementDateTimeConverter]::ToDateTime($rp.CreationTime) }
    }
    if ($last -is [datetime] -and $last -gt (Get-Date).AddHours(-24)) {
        & $Status ((T "log_rp_recent") -f $last.ToString("yyyy/MM/dd HH:mm")) "OK"
        return
    }

    & $Status (T "log_rp_creating") "Info"
    $r = Invoke-WithTimeout -Seconds 300 -Name "復元ポイントの作成" -Default "__fail__" -Script {
        Checkpoint-Computer -Description "PCInfoTool メンテナンス前" -RestorePointType MODIFY_SETTINGS -ErrorAction Stop
        "ok"
    }
    if ($r -eq "ok") {
        & $Status (T "log_rp_ok") "OK"
    } else {
        & $Status (T "log_rp_fail") "Warn"
    }
}

# =====================================================
# 送信（v1.5.0：送り直し・保存して次回送信）
# =====================================================
$script:PendingPath = Join-Path $script:ConfigDir "pending_send.json"

# 1回送る。戻り値：'ok'（届いた）／'retry'（通信の失敗・混雑。あとで送り直す価値がある）／'rejected'（設定の誤りなど。送り直しても無駄）
function Send-PayloadOnce {
    param([string]$Url, [byte[]]$Body, [int]$TimeoutSec = 60, [ref]$Message)
    $script:LastServerReply = $null
    $script:LastServerError = ""
    try {
        $r = Invoke-RestMethod -Uri $Url -Method Post -Body $Body -ContentType "application/json" -TimeoutSec $TimeoutSec
        $script:LastServerReply = $r      # v1.8.1：返事をログに出すために覚えておく
        # 旧受信GASは "OK" / "NG: …" の文字、PC管理パッケージは {ok, error, message} のJSONで返す
        if ($r -is [string]) {
            if ($r -match '^\s*OK') { return 'ok' }
            $Message.Value = $r
            if ($r -match '混雑|busy') { return 'retry' }
            return 'rejected'
        }
        if ($r -and $r.ok -eq $true) { return 'ok' }
        if ($r) { $script:LastServerError = [string]$r.error }
        $Message.Value = if ($r -and $r.message) { [string]$r.message } else { [string]$r.error }
        if ($r -and ($r.error -eq 'busy' -or $r.error -eq 'server')) { return 'retry' }
        return 'rejected'
    } catch {
        $Message.Value = $_.Exception.Message
        return 'retry'
    }
}

# v1.10.0：返事が PC管理パッケージのもの（{ok:…} のJSON）か。文字や空なら、旧受信GAS・別のページ・届いていない
function Test-PmpReply {
    param($Reply)
    return ($null -ne $Reply -and $Reply -isnot [string] -and $null -ne $Reply.PSObject.Properties['ok'])
}

function Test-BodyHasToken {
    param([byte[]]$Body)
    $s = [System.Text.Encoding]::UTF8.GetString($Body)
    return [regex]::IsMatch($s, '"token"\s*:\s*"[^"]+"')
}

# 送る中身から APIトークンを抜く（トークンなし＝仮受付で送るため）
function Remove-TokenFromBody {
    param([byte[]]$Body)
    $s = [System.Text.Encoding]::UTF8.GetString($Body)
    $s = [regex]::Replace($s, '"token"\s*:\s*"[^"]*"', '"token":  ""')
    return ,([System.Text.Encoding]::UTF8.GetBytes($s))
}

# 設定を書き換えて保存する（$Config は呼び出し元と別の入れ物のことがあるので、両方に書く）
function Set-ConfigValues {
    param([hashtable]$Config, [hashtable]$Values)
    foreach ($k in $Values.Keys) {
        if ($Config) { $Config[$k] = $Values[$k] }
        if ($script:config) { $script:config[$k] = $Values[$k] }
    }
    try { Save-EngrowConfig -Config $(if ($script:config) { $script:config } else { $Config }) } catch {}
}

# v1.10.0：送信の窓口。古いまま残った送信先・トークンで届かないのを、その場で直して送る
#   ・APIトークンを断られた（unauthorized）→ トークンなし（仮受付）で送り直す。届いたらこのPCのトークンを消す
#     （登録済みのPCは、サーバーがシリアルで元の顧客の機器を見つけて更新する）
#   ・設定で上書きしたURLが届かない・PC管理ではない → exe に入っているURLで送り直す。届いたら上書きを消す
#   戻り値は Send-PayloadOnce と同じ（'ok'／'retry'／'rejected'）
$script:SkipToken = $false
function Send-ToServer {
    param([hashtable]$Config, [byte[]]$Body, [int]$TimeoutSec = 60, [ref]$Message, [scriptblock]$Status)
    $urls = @(Get-ServerUrls $Config)
    if ($urls.Count -eq 0) {
        $Message.Value = "送信先URLが入っていません（exe を作り直すか、設定画面の「送信先URL（上書き）」に入れてください）"
        return 'rejected'
    }
    if ($script:SkipToken -and (Test-BodyHasToken $Body)) { $Body = Remove-TokenFromBody $Body }
    $result = 'retry'
    for ($i = 0; $i -lt $urls.Count; $i++) {
        $url = $urls[$i]
        $isLast = ($i -eq $urls.Count - 1)
        $msg = ""
        $result = Send-PayloadOnce -Url $url -Body $Body -TimeoutSec $TimeoutSec -Message ([ref]$msg)
        if ($result -eq 'rejected' -and $script:LastServerError -eq 'unauthorized' -and (Test-BodyHasToken $Body)) {
            if ($Status) { & $Status "APIトークンが断られたので、トークンなし（仮受付）で送り直します" "Warn" }
            $noTok = Remove-TokenFromBody $Body
            $msg2 = ""
            $r2 = Send-PayloadOnce -Url $url -Body $noTok -TimeoutSec $TimeoutSec -Message ([ref]$msg2)
            if ($r2 -eq 'ok') {
                $script:SkipToken = $true
                $Body = $noTok
                $result = 'ok'; $msg = ""
                if ([string]$Config.ApiToken -and [string]$Config.ApiToken -ne [string]$script:BuiltInApiToken) {
                    Set-ConfigValues -Config $Config -Values @{ ApiToken = "" }
                    if ($Status) { & $Status "古いAPIトークンをこのPCの設定から消しました（これからはトークンなしで送ります）" "Info" }
                }
            } else {
                $result = $r2
                $msg = if ($script:LastServerError -eq 'unauthorized') { "APIトークンが正しくなく、PC管理の「トークンなしの仮受付」も閉じています" } else { $msg2 }
            }
        }
        if (-not $isLast -and -not (Test-PmpReply $script:LastServerReply)) {
            if ($Status) { & $Status ("送信先URL（上書き）に届かないか、PC管理ではありません。exe に入っているURLで送り直します（" + $msg + "）") "Warn" }
            continue
        }
        if ($result -eq 'ok' -and $url -ne [string]$Config.GasUrl) {
            Set-ConfigValues -Config $Config -Values @{ GasUrlOverride = ""; GasUrl = $url }
            if ($Status) { & $Status "exe に入っているURLで届いたので、古い送信先URL（上書き）を設定から消しました" "Info" }
        }
        $Message.Value = $msg
        return $result
    }
    $Message.Value = $msg
    return $result
}

# サーバーの返事を、1行のログ文にする（v1.8.1）。送信先が正しいか、どの機器に入ったかを見分けるため
function Get-ServerReplyText {
    param($Reply)
    if ($null -eq $Reply) { return @{ T = "サーバーの返事が空でした（送信先がPC管理パッケージではない可能性があります）"; L = "Warn" } }
    if ($Reply -is [string]) {
        $s = $Reply.Trim(); if ($s.Length -gt 80) { $s = $s.Substring(0, 80) }
        return @{ T = "サーバーの返事が想定と違います（文字で「$s」）。送信先が古い受信用のGASで、PC管理のシートには入っていない可能性があります。送信先URLを確認してください"; L = "Warn" }
    }
    if ($null -ne $Reply.deviceId) {
        $kind = if ($Reply.created -eq $true) { "新規登録" } else { "更新" }
        $where = if ($Reply.customerName) { "／登録先: " + [string]$Reply.customerName } else { "" }
        return @{ T = "サーバーの返事: 機器ID " + [string]$Reply.deviceId + "（" + $kind + "）" + $where; L = "Info" }
    }
    return @{ T = "サーバーの返事が想定と違います（機器IDがありません）。送信先がPC管理パッケージではない可能性があります"; L = "Warn" }
}

# 送り直しつきで送る。だめなら保存して次回送る。届いたら $true
function Send-PayloadWithRetry {
    param([hashtable]$Config, [byte[]]$Body, [scriptblock]$Status)
    $waits = @(10, 30)       # 1回目の失敗のあと10秒、2回目のあと30秒待って、計3回
    $total = $waits.Count + 1
    for ($i = 1; $i -le $total; $i++) {
        $msg = ""
        $result = Send-ToServer -Config $Config -Body $Body -Message ([ref]$msg) -Status $Status
        if ($result -eq 'ok') {
            & $Status (T "log_send_ok") "OK"
            $rt = Get-ServerReplyText -Reply $script:LastServerReply
            & $Status $rt.T $rt.L
            if (Test-Path $script:PendingPath) {
                Remove-Item $script:PendingPath -Force -ErrorAction SilentlyContinue
                & $Status (T "log_pending_obsolete") "Info"
            }
            return $true
        }
        if ($result -eq 'rejected') {
            & $Status ((T "log_send_rejected") + " $msg") "Error"
            return $false
        }
        & $Status ((T "log_send_fail") + ": $msg") "Warn"
        if ($i -lt $total) {
            $wait = $waits[$i - 1]
            & $Status ((T "log_send_retry") -f $wait, $i, ($total - 1)) "Info"
            $until = (Get-Date).AddSeconds($wait)
            while ((Get-Date) -lt $until) { Start-Sleep -Milliseconds 200; [System.Windows.Forms.Application]::DoEvents() }
        }
    }
    # 送れなかった：最新の1回ぶんだけ保存（同じPCのデータは新しいもので上書きされるため）
    try {
        if (-not (Test-Path $script:ConfigDir)) { New-Item -ItemType Directory -Path $script:ConfigDir -Force | Out-Null }
        [System.IO.File]::WriteAllBytes($script:PendingPath, $Body)
        & $Status (T "log_send_saved") "Warn"
    } catch {}
    return $false
}

# 前回送れなかったデータがあれば送る（起動時に呼ぶ。待ちすぎないよう1回だけ・短めの時間で）
function Send-PendingData {
    param([hashtable]$Config, [scriptblock]$Status)
    if (-not (Test-Path $script:PendingPath)) { return }
    try {
        # 7日より古いものは送らずに捨てる
        if ((Get-Item $script:PendingPath).LastWriteTime -lt (Get-Date).AddDays(-7)) { Remove-Item $script:PendingPath -Force; return }
        & $Status (T "log_pending_sending") "Info"
        $body = [System.IO.File]::ReadAllBytes($script:PendingPath)
        $msg = ""
        $result = Send-ToServer -Config $Config -Body $body -TimeoutSec 20 -Message ([ref]$msg) -Status $Status
        if ($result -eq 'ok') {
            Remove-Item $script:PendingPath -Force -ErrorAction SilentlyContinue
            & $Status (T "log_pending_ok") "OK"
        } elseif ($result -eq 'rejected') {
            Remove-Item $script:PendingPath -Force -ErrorAction SilentlyContinue
            & $Status ((T "log_send_rejected") + " $msg") "Error"
        } else {
            & $Status (T "log_pending_fail") "Warn"
        }
    } catch {}
}

# =====================================================
# 結果レポート（v1.5.0：お客様向けHTML）
# =====================================================
function ConvertTo-HtmlText {
    param($Value)
    return [System.Net.WebUtility]::HtmlEncode([string]$Value)
}

# レポート（HTML）をサーバーへ送る（v1.7.0）。PC管理パッケージ v0.25.0 以降が受け取り、機器に貼り付ける。
# 古い受信GASや、受け取らないサーバーでは何もしない（失敗しても収集は続ける）
function Send-ReportToServer {
    param([hashtable]$Config, [string]$Path, [string]$Serial, [string]$ComputerName, [scriptblock]$Status)
    try {
        if (-not $Path -or -not (Test-Path $Path)) { return }
        $bytes = [System.IO.File]::ReadAllBytes($Path)
        if ($bytes.Length -gt 1400000) { & $Status "レポートが大きいため、PC管理には送りませんでした" "Warn"; return }
        $body = @{
            kind = 'report'; token = $Config.ApiToken; serial = $Serial; computerName = $ComputerName
            name = [System.IO.Path]::GetFileName($Path); base64 = [Convert]::ToBase64String($bytes); toolVersion = $script:AppVersion
        } | ConvertTo-Json -Depth 3
        $msg = ""
        $result = Send-ToServer -Config $Config -Body ([System.Text.Encoding]::UTF8.GetBytes($body)) -TimeoutSec 60 -Message ([ref]$msg) -Status $Status
        if ($result -eq 'ok') { & $Status "レポートをPC管理の機器に貼り付けました" "OK" }
        else { & $Status ("レポートはPC管理に貼り付けられませんでした（" + $msg + "）") "Warn" }
    } catch {
        & $Status ("レポートの送信をとばしました：" + $_.Exception.Message) "Warn"
    }
}

function New-RunReport {
    param([hashtable]$Data, [System.Collections.ArrayList]$RunLog, [int]$MaintStart, [string]$Hidden = "")
    $hiddenSet = @($Hidden -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    $show = { param($key) $hiddenSet -notcontains $key }
    $badge = {
        param($level)
        switch ($level) {
            "OK"    { '<span class="b ok">' + (T "rpt_ok") + '</span>' }
            "Warn"  { '<span class="b warn">' + (T "rpt_warn") + '</span>' }
            "Error" { '<span class="b err">' + (T "rpt_error") + '</span>' }
            default { '<span class="b info">' + (T "rpt_info") + '</span>' }
        }
    }
    $row = {
        param($label, $level, $text)
        '<tr><th>' + (ConvertTo-HtmlText $label) + '</th><td class="lv">' + (& $badge $level) + '</td><td><div class="v">' + (ConvertTo-HtmlText $text) + '</div></td></tr>'
    }

    # 確認が必要な項目＝処理中に「注意」「エラー」になった行
    $attention = @($RunLog | Where-Object { $_.L -eq 'Warn' -or $_.L -eq 'Error' } | ForEach-Object { $_.T } | Select-Object -Unique)
    $attentionHtml = if ($attention.Count) {
        '<ul class="att">' + (($attention | ForEach-Object { '<li>' + (ConvertTo-HtmlText $_) + '</li>' }) -join '') + '</ul>'
    } else { '<p class="good">' + (T "rpt_no_attention") + '</p>' }

    $maint = @()
    for ($i = $MaintStart; $i -lt $RunLog.Count; $i++) {
        $e = $RunLog[$i]
        if (($e.L -eq 'OK' -or $e.L -eq 'Warn' -or $e.L -eq 'Error') -and $e.T -and $e.T -notmatch '^===') { $maint += $e }
    }
    $maintHtml = if ($maint.Count) {
        '<ul class="mt">' + (($maint | ForEach-Object { '<li class="' + $_.L.ToLower() + '">' + (ConvertTo-HtmlText $_.T) + '</li>' }) -join '') + '</ul>'
    } else { '<p>' + (T "rpt_no_maint") + '</p>' }

    $freeHtml = ''
    if ($null -ne $Data.FreeBefore -and $null -ne $Data.FreeAfter) {
        $delta = [math]::Round($Data.FreeAfter - $Data.FreeBefore, 2)
        $sign = if ($delta -ge 0) { "+" } else { "" }
        $freeHtml = '<div class="free"><span>' + (T "rpt_freespace") + '</span><b>' + $Data.FreeBefore + ' GB → ' + $Data.FreeAfter + ' GB</b><em>（' + $sign + $delta + ' GB）</em></div>'
    } elseif ($null -ne $Data.FreeNow) {
        $freeHtml = '<div class="free"><span>' + (T "rpt_freespace") + '</span><b>' + $Data.FreeNow + ' GB</b></div>'
    }

    $basic = @(
        @("PC名", $Data.ComputerName), @("メーカー / 機種", "$($Data.Manufacturer) $($Data.Model)"), @("シリアル", $Data.Serial),
        @("OS", $Data.OS), @("CPU", $Data.CPU), @("メモリ", $Data.Memory), @("IPアドレス", $Data.IP)
    )
    $basicHtml = '<table class="kv">' + (($basic | ForEach-Object { '<tr><th>' + (ConvertTo-HtmlText $_[0]) + '</th><td>' + (ConvertTo-HtmlText $_[1]) + '</td></tr>' }) -join '') + '</table>'

    $checkRows = @(
        @('disk', 'rpt_disk', $Data.DiskLevel, $Data.Disk),
        @('diskevents', 'rpt_diskevents', $Data.DiskEventLevel, $Data.DiskEvents),
        @('battery', 'rpt_battery', $Data.BatteryLevel, $Data.Battery),
        @('uptime', 'rpt_uptime', $Data.UptimeLevel, $Data.Uptime),
        @('crash', 'rpt_crash', $Data.CrashLevel, $Data.Crash),
        @('events', 'rpt_events', $Data.EventLevel, $Data.Events),
        @('bitlocker', 'rpt_bitlocker', 'Info', $Data.BitLocker),
        @('av', 'rpt_av', 'Info', $Data.Antivirus),
        @('wu', 'rpt_wu', $Data.WuLevel, $Data.WindowsUpdate),
        @('printer', 'rpt_printer', 'Info', $Data.Printer),
        @('startup', 'rpt_startup', 'Info', $Data.Startup)
    )
    $checks = (@($checkRows | Where-Object { & $show $_[0] } | ForEach-Object { & $row (T $_[1]) $_[2] $_[3] })) -join ''
    $checksSection = if ($checks) { '<section><h2>' + (T "rpt_checks") + '</h2><table>' + $checks + '</table></section>' } else { '' }

    # 前回との比較（v1.6.0）
    $compareHtml = ''
    if ($Data.Compare -and (& $show 'compare')) {
        $compareHtml = '<section><h2>' + (ConvertTo-HtmlText $Data.Compare.Header) + '</h2><ul class="mt">' +
            ((@($Data.Compare.Items) | ForEach-Object { '<li class="' + ([string]$_.L).ToLower() + '">' + (& $badge $_.L) + ' ' + (ConvertTo-HtmlText $_.T) + '</li>' }) -join '') + '</ul></section>'
    }

    $html = @"
<!DOCTYPE html><html lang="ja"><head><meta charset="utf-8"><title>$(T "rpt_title") - $(ConvertTo-HtmlText $Data.ComputerName)</title>
<style>
body{font-family:"Yu Gothic UI","Meiryo","Malgun Gothic",sans-serif;color:#1f2933;background:#eef1f4;margin:0;padding:24px}
.page{max-width:860px;margin:0 auto;background:#fff;border-radius:10px;box-shadow:0 1px 6px rgba(0,0,0,.12);overflow:hidden}
header{background:#212f3d;color:#fff;padding:20px 28px}header h1{margin:0;font-size:22px}header p{margin:6px 0 0;color:#becbd8;font-size:13px}
section{padding:18px 28px;border-top:1px solid #e5e9ed}h2{font-size:16px;margin:0 0 12px;border-left:4px solid #1e6ec8;padding-left:8px}
.att{margin:0;padding-left:20px;color:#9a3412}.att li{margin:4px 0}.good{color:#2e7d32;font-weight:bold;margin:0}
table{border-collapse:collapse;width:100%}th,td{text-align:left;vertical-align:top;padding:8px;border-bottom:1px solid #eef1f4;font-size:13px}
th{width:190px;color:#52606d;font-weight:600}.lv{width:72px}.v{white-space:pre-wrap;word-break:break-word}
.kv th{width:140px}.b{display:inline-block;padding:2px 8px;border-radius:10px;font-size:12px;font-weight:bold;white-space:nowrap}
.ok{background:#e3f4e5;color:#2e7d32}.warn{background:#fff4e0;color:#b45309}.err{background:#fde8e8;color:#b91c1c}.info{background:#e8eef5;color:#475569}
.mt{margin:0;padding-left:20px}.mt li{margin:4px 0}.mt li.warn{color:#b45309;background:none}.mt li.error{color:#b91c1c}.mt li.ok{color:#1f2933;background:none}.mt li.info{color:#475569;background:none}
.free{display:flex;gap:12px;align-items:baseline;background:#f6f8fa;border-radius:8px;padding:10px 14px;margin-bottom:12px}.free b{font-size:18px}.free em{color:#2e7d32;font-style:normal}
footer{padding:14px 28px;color:#7b8794;font-size:12px;border-top:1px solid #e5e9ed}
@media print{body{background:#fff;padding:0}.page{box-shadow:none}}
</style></head><body><div class="page">
<header><h1>$(T "rpt_title")</h1><p>$(T "rpt_run_at")：$(ConvertTo-HtmlText $Data.RunAt)　／　$(ConvertTo-HtmlText $Data.ComputerName)</p></header>
$(if (& $show 'attention') { '<section><h2>' + (T "rpt_attention") + '</h2>' + $attentionHtml + '</section>' })
$compareHtml
$checksSection
$(if (& $show 'maint') { '<section><h2>' + (T "rpt_maint") + '</h2>' + $freeHtml + $maintHtml + '</section>' })
$(if (& $show 'basic') { '<section><h2>' + (T "rpt_basic") + '</h2>' + $basicHtml + '</section>' })
<footer>$(T "rpt_footer")　v$($script:AppVersion)</footer>
</div></body></html>
"@
    $path = Join-Path $script:LogDir ("report_{0}_{1}.html" -f ($Data.ComputerName -replace '[^A-Za-z0-9_-]', '_'), (Get-Date -Format "yyyyMMdd_HHmmss"))
    [System.IO.File]::WriteAllText($path, $html, (New-Object System.Text.UTF8Encoding($true)))
    return $path
}

function Invoke-PCInfoCollection {
    param(
        [hashtable]$Config,
        [scriptblock]$Status,      # param($Text,$Level)
        [scriptblock]$Progress,    # param($Step,$Title)
        [scriptblock]$ConfirmDiskHealth # param($Message) returns $true/$false
    )

    # レポート用に、処理中のメッセージを記録しておく（v1.5.0）
    $script:RunLog = New-Object System.Collections.ArrayList
    $script:LastReportPath = $null
    $reportOuterStatus = $Status
    $Status = { param($Text, $Level) [void]$script:RunLog.Add(@{ T = [string]$Text; L = [string]$Level }); & $reportOuterStatus $Text $Level }

    & $Status (T "log_start") "Info"

    & $Progress 1 "[1/13] 基本情報"
    $script:CimCache = @{}      # 実行のたびに取り直す
    $script:PhysicalDiskCache = $null
    $serialNumber = Get-SerialNumberSafe
    $manufacturer = Get-ManufacturerSafe
    $computerName = $env:COMPUTERNAME
    try { $pcModel = (Get-CimCached Win32_ComputerSystem).Model } catch { $pcModel = "取得失敗" }
    $ip = Get-IPSafe
    try { $os  = (Get-CimCached Win32_OperatingSystem).Caption } catch { $os = "取得失敗" }
    try { $cpu = (Get-CimInstance Win32_Processor -OperationTimeoutSec 20 -ErrorAction Stop | Select-Object -First 1 -ExpandProperty Name) } catch { $cpu = "取得失敗" }
    try { $memoryGB = [math]::Round(((Get-CimInstance Win32_PhysicalMemory -OperationTimeoutSec 20 -ErrorAction Stop | Measure-Object Capacity -Sum).Sum / 1GB), 1) } catch { $memoryGB = "取得失敗" }
    & $Status ((T "log_basic_ok") + "（$computerName / $manufacturer $pcModel）") "OK"

    & $Progress 2 "[2/13] イベントログ"
    $startDate = (Get-Date).AddDays(-[int]$Config.DaysAgo)
    $excludedEventIds = @($Config.EventLogExcludedIds -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ -match '^\d+$' } | ForEach-Object { [int]$_ })
    $eventTopN = [int]$Config.EventLogTopN

    $levels = if ($Config.EventLogCriticalEnabled) { @(1, 2) } else { @(2) }
    $rawSystemEvents = Get-SystemEventsRaw -Levels $levels -StartDate $startDate
    if ($Config.EventLogCriticalEnabled) {
        $criticalEvents = Get-EventSummary -Level 1 -Events $rawSystemEvents -ExcludedIds $excludedEventIds -TopN $eventTopN
    } else {
        $criticalEvents = @{ Count = 0; Log = "確認していません（設定で無効）" }
    }
    $errorEvents = Get-EventSummary -Level 2 -Events $rawSystemEvents -ExcludedIds $excludedEventIds -TopN $eventTopN
    # v1.21.0：ディスクの故障イベントは、除外リストを通す前のものから拾う（除外リストに 7 があり、
    #   ディスクの「不良ブロック」（Disk 7）まで見落としていた）
    $diskEventIds = @(7, 11, 15, 51, 55, 57, 98, 129, 153, 157)
    $diskSourceEvents = @($rawSystemEvents | Where-Object { $_ -and $diskEventIds -contains $_.Id })
    $rawSystemEvents = $null
    & $Status ((T "log_event_ok") + "（重大: $($criticalEvents.Count)件 / エラー: $($errorEvents.Count)件）") "OK"

    & $Progress 3 "[3/13] ディスク・S.M.A.R.T.情報"
    # v1.21.0：故障の確認は、D: など Windows の入っていない内蔵ドライブも見る（読むだけなので負担はない。デフラグは今までどおり設定に従う）
    $smartResult = Get-SmartStatus -Status $Status -AlertThreshold ([int]$Config.DiskAlertThreshold) -SystemDriveOnly $false
    $smartInfo = $smartResult.Text
    if ($smartResult.Alert -and $Config.EnableBeep) { [console]::Beep(1500, 800) }

    $diskEventResult = Get-DiskEventLogAlerts -Status $Status -Events $diskSourceEvents -IncludeExternal ([bool]$Config.DiskEventLogIncludeExternal) -RetryEventThreshold ([int]$Config.DiskEventRetryThreshold) -SystemDriveOnly $false
    if ($diskEventResult.Alert) {
        & $Status ((T "log_diskevent_found") + " $($diskEventResult.Count)件") "Warn"
    } else {
        & $Status (T "log_diskevent_none") "OK"
    }
    # バックアップ推奨警告は、イベントログでの実際の異常検出のみを判定基準にする
    # v1.21.0：メンテナンスを止めるのは Windows の入ったドライブ（か、どのドライブか分からないもの）の異常のときだけ。
    #   D: などの異常は報告・警告するが、C のクリーンアップや修復までは止めない
    $diskHealthAlertCombined = [bool]$diskEventResult.SystemAlert

    & $Progress 4 "[4/13] BitLocker暗号化状況"
    $bitlockerInfo = Get-BitLockerStatus -Status $Status

    & $Progress 5 "[5/13] Windows Update状況"
    $windowsUpdateInfo = "確認していません（設定で無効）"
    if ($Config.WindowsUpdateCheckEnabled) {
        $windowsUpdateInfo = Get-WindowsUpdateStatus -Status $Status
    } else {
        & $Status (T "log_winupdate_disabled_skip") "Info"
    }

    & $Progress 6 "[6/13] プリンター"
    $printerSummary = Get-PrinterSummary
    & $Status (T "log_printer_ok") "OK"

    & $Progress 7 "[7/13] セキュリティ・バッテリー等"
    $antivirusInfo = Get-AntivirusStatus

    $batteryResult = Get-BatteryHealth
    & $Status ((T "log_battery_prefix") + $batteryResult.Text) $batteryResult.Level

    $uptimeResult = Get-UptimeStatus -WarnDays ([int]$Config.UptimeWarnDays)
    & $Status $uptimeResult.Text $uptimeResult.Level

    $crashDumpResult = Get-CrashDumpStatus
    & $Status $crashDumpResult.Text $crashDumpResult.Level

    $lastMaintenanceInfo = Get-LastMaintenanceSummary
    & $Status (T "log_extra_ok") "OK"

    # ----- スタートアップアプリ（v1.6.0） -----
    $startupResult = @{ Text = "取得失敗"; Total = $null; Enabled = $null; Names = $null }
    try {
        $startupResult = Get-StartupApps
        & $Status ((T "log_startup_ok") -f $startupResult.Total, $startupResult.Enabled) "OK"
    } catch {
        & $Status (T "log_startup_fail") "Warn"
    }

    # ----- 前回との比較（v1.6.0） -----
    $nowSnap = @{
        at = (Get-Date -Format "yyyy/MM/dd HH:mm")
        freeC = (Get-FreeSpaceGB)
        disks = @($smartResult.Disks)
        crit = $criticalEvents.Count
        err = $errorEvents.Count
        battery = $batteryResult.Percent
        crash = $crashDumpResult.Count
        diskEvents = $diskEventResult.Count
        startup = $startupResult.Names
    }
    $compareResult = Compare-RunSnapshot -Prev (Read-RunSnapshot) -Now $nowSnap
    & $Status ("--- " + $compareResult.Header + " ---") "Info"
    foreach ($ci in $compareResult.Items) { & $Status $ci.T $ci.L }
    Save-RunSnapshot -Snap $nowSnap

    # ----- ここまでが情報収集。先にサーバーへ送信してから、メンテナンス処理に入る -----

    & $Progress 8 "[8/13] データ送信中"
    & $Status (T "log_send") "Info"

    $payload = @{
        serial = $serialNumber
        token = $Config.ApiToken
        data = @{
            'メーカー名'             = if ($manufacturer) { $manufacturer } else { "不明" }
            '機種名'                 = $pcModel
            'シリアル'               = $serialNumber
            'コンピューター名'       = $computerName
            'IPアドレス'             = $ip
            'OS'                     = $os
            'CPU'                    = $cpu
            'メモリ'                 = "$memoryGB GB"
            'SSD/HDD'                = $smartInfo
            'イベント重大'           = $criticalEvents.Count
            'イベント重大（内容）'   = $criticalEvents.Log
            'イベントエラー'         = $errorEvents.Count
            'イベントエラー（内容）' = $errorEvents.Log
            'プリンター情報'         = $printerSummary
            'BitLocker暗号化状況'    = $bitlockerInfo
            'Windows Update状況'     = $windowsUpdateInfo
            'ツールバージョン'       = $script:AppVersion
            'ウイルス対策ソフト'     = $antivirusInfo
            'バッテリー状態'         = $batteryResult.Text
            '前回メンテナンス'       = $lastMaintenanceInfo
            '稼働時間'               = $uptimeResult.Text
            'クラッシュダンプ'       = $crashDumpResult.Text
            'ディスク関連イベント'   = $diskEventResult.Text
            'スタートアップ'         = $startupResult.Text
            '前回との比較'           = $compareResult.Text
            'Cドライブ空き'          = $nowSnap.freeC
        }
    }

    $json = $payload | ConvertTo-Json -Depth 6
    $utf8Json = [System.Text.Encoding]::UTF8.GetBytes($json)

    $script:MainSent = [bool](Send-PayloadWithRetry -Config $Config -Body $utf8Json -Status $Status)

    # ----- ここからがメンテナンス処理 -----
    $maintLogStart = $script:RunLog.Count

    $diskMaintenanceAllowed = $true
    if ($diskHealthAlertCombined) {
        & $Status (T "log_disk_health_warning") "Warn"
        $diskMaintenanceAllowed = & $ConfirmDiskHealth (T "disk_health_confirm_msg")
        if (-not $diskMaintenanceAllowed) {
            & $Status (T "log_disk_maintenance_skipped") "Warn"
        }
    }

    # ----- メンテナンスの前に復元ポイント（v1.6.0） -----
    $maintWillRun = [bool]$Config.SfcRepairEnabled -or [bool]$Config.DismRepairEnabled -or [bool]$Config.DiskCleanupEnabled -or [bool]$Config.DefragEnabled
    if ($diskMaintenanceAllowed -and $maintWillRun -and [bool]$Config.CreateRestorePoint) {
        & $Progress 9 "[9/13] システムの復元ポイント"
        New-MaintenanceRestorePoint -Status $Status
    }

    # ディスククリーンアップ／デフラグの前後で空き容量を比較するため、開始前に記録しておく
    $freeSpaceBeforeGB = Get-FreeSpaceGB
    $freeSpaceAfterGB = $null
    $spaceReportNeeded = $diskMaintenanceAllowed -and ([bool]$Config.DiskCleanupEnabled -or [bool]$Config.DefragEnabled)

    & $Progress 9 "[9/13] ディスククリーンアップ"
    if (-not $diskMaintenanceAllowed) {
        & $Status (T "log_cleanup_skip_diskhealth") "Warn"
    } elseif ($Config.DiskCleanupEnabled) {
        Invoke-DiskCleanup -Status $Status -IntervalDays ([int]$Config.DiskCleanupIntervalDays)
    } else {
        & $Status (T "log_cleanup_disabled") "Info"
    }

    & $Progress 10 "[10/13] メモリの最適化"
    if ($Config.MemoryOptimizeEnabled) {
        Invoke-MemoryOptimization -Status $Status
    } else {
        & $Status (T "log_memopt_disabled") "Info"
    }

    & $Progress 11 "[11/13] ディスク最適化（デフラグ）"
    if (-not $diskMaintenanceAllowed) {
        & $Status (T "log_defrag_skip_diskhealth") "Warn"
    } elseif ($Config.DefragEnabled) {
        Invoke-DiskDefrag -Status $Status -IntervalDays ([int]$Config.DefragIntervalDays) -SystemDriveOnly ([bool]$Config.DiskSystemDriveOnly)
    } else {
        & $Status (T "log_defrag_disabled") "Info"
    }

    if ($spaceReportNeeded -and $null -ne $freeSpaceBeforeGB) {
        $freeSpaceAfterGB = Get-FreeSpaceGB
        if ($null -ne $freeSpaceAfterGB) {
            $deltaGB = [math]::Round($freeSpaceAfterGB - $freeSpaceBeforeGB, 2)
            $deltaText = if ($deltaGB -ge 0) { "+${deltaGB}GB 解放" } else { "${deltaGB}GB（減少）" }
            & $Status ((T "log_freespace") + " ${freeSpaceBeforeGB}GB → ${freeSpaceAfterGB}GB（$deltaText）") "OK"
        }
    }

    & $Progress 12 "[12/13] OneDrive確認"
    Invoke-OneDriveCheck -Status $Status

    # v1.11.0：システム修復（SFC/DISM）は時間がかかるので、いちばん最後に確認なしで自動実行する
    & $Progress 13 "[13/13] システム修復チェック（SFC/DISM）"
    if ($diskMaintenanceAllowed) {
        Invoke-SystemRepair -Status $Status `
            -SfcEnabled ([bool]$Config.SfcRepairEnabled) `
            -DismEnabled ([bool]$Config.DismRepairEnabled) `
            -AutoRun $true -ConfirmRepair { $true } -Detached
    } else {
        & $Status (T "log_repair_skip_diskhealth") "Warn"
    }

    # ----- 結果レポート（v1.5.0） -----
    if ([bool]$Config.ReportEnabled) {
        try {
            $wuLevel = if ($windowsUpdateInfo -match '再起動待ち: あり') { "Warn" } else { "Info" }
            $evLevel = if ([int]$errorEvents.Count -ge 200) { "Warn" } else { "Info" }
            $reportData = @{
                RunAt = (Get-Date -Format "yyyy/MM/dd HH:mm"); ComputerName = $computerName; Manufacturer = $manufacturer; Model = $pcModel
                Serial = $serialNumber; OS = $os; CPU = $cpu; Memory = "$memoryGB GB"; IP = $ip
                Disk = $smartInfo; DiskLevel = $(if ($smartResult.Alert) { "Warn" } else { "OK" })
                DiskEvents = $diskEventResult.Text; DiskEventLevel = $(if ($diskEventResult.Alert) { "Error" } else { "OK" })
                Battery = $batteryResult.Text; BatteryLevel = $batteryResult.Level
                Uptime = $uptimeResult.Text; UptimeLevel = $uptimeResult.Level
                Crash = $crashDumpResult.Text; CrashLevel = $crashDumpResult.Level
                Events = "重大: $($criticalEvents.Count) 件 / エラー: $($errorEvents.Count) 件（直近 $($Config.DaysAgo) 日）"; EventLevel = $evLevel
                BitLocker = $bitlockerInfo; Antivirus = $antivirusInfo; WindowsUpdate = $windowsUpdateInfo; WuLevel = $wuLevel; Printer = $printerSummary
                Startup = $startupResult.Text; Compare = $compareResult
                FreeBefore = $(if ($spaceReportNeeded) { $freeSpaceBeforeGB } else { $null }); FreeAfter = $freeSpaceAfterGB; FreeNow = (Get-FreeSpaceGB)
            }
            $script:LastReportPath = New-RunReport -Data $reportData -RunLog $script:RunLog -MaintStart $maintLogStart -Hidden ([string]$Config.ReportHiddenItems)
            & $reportOuterStatus ((T "log_report_ok") + " $($script:LastReportPath)") "OK"
            # v1.7.0：レポートをPC管理にも送る（本体のデータが届いたときだけ。1回だけ試す）
            if ($script:MainSent) { Send-ReportToServer -Config $Config -Path $script:LastReportPath -Serial $serialNumber -ComputerName $computerName -Status $reportOuterStatus }
        } catch {
            & $reportOuterStatus ((T "log_report_fail") + ": $($_.Exception.Message)") "Warn"
        }
    }

    & $Progress 13 "完了"
    & $reportOuterStatus "" "Info"
    & $reportOuterStatus (T "log_done") "OK"
}

# =====================================================
# ネットワーク診断（v1.15.0）
# =====================================================
#   ・ネットワークテスト：ルーター → DNS → インターネット → 名前解決 → Web → PC管理 の順に届くかを調べ、
#     どこで止まっているかを一言で示す（電話サポートで「どこが悪いか」を切り分けるため）
#   ・機器スキャン：同じネットワークの機器（ルーター／UTM・NAS・プリンター・アクセスポイント・PC など）を探して一覧にする。
#     種類は、名前（ホスト名）・管理画面（Web）のタイトル・開いているポートからの推定
#   ・ping：相手と回数を決めて送る（0 回で止めるまで連続）
#   画面が固まらないよう、.NET の非同期処理（Task）を画面のタイマーで見守る。裏のスレッドで PowerShell は動かさない
#   （v1.10〜v1.11 の更新確認で、裏のスレッドの結果が返らない環境があったため）

function ConvertTo-IpNumber([string]$Ip) {
    $b = [System.Net.IPAddress]::Parse($Ip).GetAddressBytes()
    return ([int64]$b[0] * 16777216) + ([int64]$b[1] * 65536) + ([int64]$b[2] * 256) + [int64]$b[3]
}
function ConvertFrom-IpNumber([int64]$N) {
    return "{0}.{1}.{2}.{3}" -f (($N -shr 24) -band 255), (($N -shr 16) -band 255), (($N -shr 8) -band 255), ($N -band 255)
}

# 使えるネットワーク（IPv4）の一覧。ゲートウェイのあるもの・仮想でないものを先に並べる
function Get-LocalNetworks {
    $list = New-Object System.Collections.ArrayList
    $v4 = [System.Net.Sockets.AddressFamily]::InterNetwork
    $nics = @()
    try { $nics = [System.Net.NetworkInformation.NetworkInterface]::GetAllNetworkInterfaces() } catch {}
    foreach ($ni in $nics) {
        try {
            if ($ni.OperationalStatus -ne [System.Net.NetworkInformation.OperationalStatus]::Up) { continue }
            $type = [string]$ni.NetworkInterfaceType
            if ($type -eq 'Loopback' -or $type -eq 'Tunnel') { continue }
            $props = $ni.GetIPProperties()
            $gw = ''
            foreach ($g in $props.GatewayAddresses) {
                if ($g.Address.AddressFamily -eq $v4 -and $g.Address.ToString() -ne '0.0.0.0') { $gw = $g.Address.ToString(); break }
            }
            $dns = @()
            foreach ($d in $props.DnsAddresses) { if ($d.AddressFamily -eq $v4) { $dns += $d.ToString() } }
            $mac = (@($ni.GetPhysicalAddress().GetAddressBytes() | ForEach-Object { $_.ToString('X2') }) -join '-')
            $dhcp = $false; $dhcpSrv = ''
            try { $dhcp = [bool]$props.GetIPv4Properties().IsDhcpEnabled } catch {}
            try { foreach ($x in $props.DhcpServerAddresses) { if ($x.AddressFamily -eq $v4) { $dhcpSrv = $x.ToString(); break } } } catch {}
            foreach ($ua in $props.UnicastAddresses) {
                if ($ua.Address.AddressFamily -ne $v4) { continue }
                $ip = $ua.Address.ToString()
                if ($ip -like '169.254.*' -or $ip -like '127.*') { continue }
                $prefix = 24
                try {
                    $bits = 0
                    foreach ($x in $ua.IPv4Mask.GetAddressBytes()) { for ($i = 0; $i -lt 8; $i++) { if ($x -band (128 -shr $i)) { $bits++ } } }
                    if ($bits -gt 0) { $prefix = $bits }
                } catch {}
                [void]$list.Add([pscustomobject]@{
                    Name = [string]$ni.Name; Desc = [string]$ni.Description; IP = $ip; Prefix = $prefix; Gateway = $gw; Dns = $dns; Mac = $mac
                    SpeedMbps = [int64]($ni.Speed / 1000000); Wireless = ($type -eq 'Wireless80211'); Dhcp = $dhcp; DhcpServer = $dhcpSrv
                    Virtual = [bool]($ni.Description -match 'Hyper-V|VirtualBox|VMware|Virtual|VPN|TAP-|WireGuard|Npcap|Bluetooth')
                })
            }
        } catch {}
    }
    return @($list | Sort-Object @{ Expression = { if ($_.Gateway) { 0 } else { 1 } } }, @{ Expression = { if ($_.Virtual) { 1 } else { 0 } } })
}

# スキャンする相手（自分のいるネットワーク。広すぎる＝/22 より大きいときは、自分のいる /24 だけ）
function Get-ScanTargets($Net) {
    $out = New-Object System.Collections.ArrayList
    $me = ConvertTo-IpNumber $Net.IP
    $prefix = [int]$Net.Prefix
    if ($prefix -lt 22) { $prefix = 24 }
    if ($prefix -gt 30) { return ,$out }
    $size = [int64][math]::Pow(2, 32 - $prefix)
    $base = $me - ($me % $size)
    for ($n = $base + 1; $n -lt $base + $size - 1; $n++) { if ($n -ne $me) { [void]$out.Add((ConvertFrom-IpNumber $n)) } }
    return ,$out
}

# ----- 種類の推定（v1.17.0 で強化） -----
#   集めた手がかり（名前・管理画面のタイトル・UPnP / mDNS / WS-Discovery / SNMP の答え・MAC のメーカー・開いているポート）を
#   1つの文にして、機種名・メーカー名の言葉で決める。決まらなければ、ポートや仕組みの答えで決める。
#   上から順に見るので、細かい機種名（例：YAMAHA の SWX はスイッチ）を、メーカー全体の言葉より先に置く。
$script:NetKindRules = @(
    @{ K = 'UTM';                R = 'FortiGate|Fortinet|FortiWiFi|Sophos|WatchGuard|Firebox|SonicWall|Palo ?Alto|Check ?Point|Barracuda|Cyberoam|\bUTM\b|\bFWX\d' },
    @{ K = 'ネットワークカメラ';   R = 'Hikvision|HIKVISION|Dahua|\bAXIS\b|i-PRO|\bWV-S|\bBB-S|Vivotek|Hanwha|Wisenet|Reolink|Amcrest|NetworkVideoTransmitter|ONVIF|IP ?Camera|Network ?Camera|ネットワークカメラ|防犯カメラ|DVR|\bNVR(?!\d{3})' },
    @{ K = 'NAS';                R = 'Synology|DiskStation|RackStation|QNAP|TeraStation|LinkStation|LANDISK|\bHDL\d|ReadyNAS|TrueNAS|FreeNAS|My ?Cloud|Asustor|\bTS-\d{3}|\bDS\d{3}|\bNAS\b' },
    @{ K = 'プリンター・複合機';   R = 'Brother|\bBRN[0-9A-F]|EPSON|Canon|RICOH|KYOCERA|ECOSYS|TASKalfa|SHARP MX|\bMX-\d|FUJIFILM|Fuji ?Xerox|DocuCentre|DocuPrint|Apeos|Konica|bizhub|imageRUNNER|imageCLASS|Xerox|Lexmark|\bOKI\b|MICROLINE|COREFIDO|LaserJet|OfficeJet|DeskJet|PIXUS|SATERA|PrintDeviceType|Printer|プリンタ|複合機' },
    @{ K = 'アクセスポイント';     R = 'Aironet|UniFi|\bUAP\b|\bU6-|Meraki MR|\bMR\d{2}\b|Aruba ?AP|Instant ?On AP|\bAP-\d{3}|WAPM|WAPS|WLX\d|QX-W|Omada|\bEAP\d|WLANAccessPoint|Access ?Point|アクセスポイント|無線LAN' },
    @{ K = 'スイッチ';            R = '\bSWX\d|\bGS\d{3}|ProSAFE|CentreCOM|\bAT-x\d|Catalyst|\bSG\d{3}|\bCBS\d{3}|BS-GS|BS-MS|TL-SG|JetStream|Aruba ?2[59]\d\d|Switch|スイッチ' },
    @{ K = 'ルーター';            R = 'YAMAHA|\bRTX\d|\bNVR\d{3}|UNIVERGE|\bIX\d{4}|Aterm|AirStation|\bWXR-|\bWSR-|Archer|\bRT-AX|\bRT-AC|MikroTik|EdgeRouter|InternetGatewayDevice|Router|ルーター' },
    @{ K = 'サーバー';            R = 'Windows Server|PowerEdge|ProLiant|PRIMERGY|Express5800|\bESXi\b|VMware|Hyper-V|Proxmox' },
    @{ K = 'テレビ・家電（推定）';  R = '_googlecast|Chromecast|BRAVIA|AQUOS|REGZA|VIERA|MediaRenderer|Fire ?TV|Roku|\bnasne\b|PlayStation|Nintendo' }
)

# MAC アドレスの先頭（メーカーの番号）→ メーカー名。日本の事務所でよく見る機器のぶんだけ持つ（全部は持たない）
$script:OuiVendors = @{
    '00A0DE' = 'YAMAHA'; 'AC44F2' = 'YAMAHA'; '00A0B0' = 'I-O DATA'
    '001D73' = 'BUFFALO'; '106F3F' = 'BUFFALO'; '4CE676' = 'BUFFALO'; '0024A5' = 'BUFFALO'
    '001132' = 'Synology'; '00089B' = 'QNAP'; '245EBE' = 'QNAP'
    '008077' = 'Brother'; '30055C' = 'Brother'; '001BA9' = 'Brother'
    '000085' = 'Canon'; '001E8F' = 'Canon'; '000048' = 'EPSON'; '0026AB' = 'EPSON'; '64EB8C' = 'EPSON'
    '000074' = 'RICOH'; '002673' = 'RICOH'; '0017C8' = 'KYOCERA'; '00C0EE' = 'KYOCERA'
    '080037' = 'FUJIFILM（Fuji Xerox）'; '00206B' = 'Konica Minolta'; '008045' = 'Panasonic'
    '4419B6' = 'Hikvision'; 'C056E3' = 'Hikvision'; 'BCAD28' = 'Hikvision'; '4CBD8F' = 'Hikvision'
    '3CEF8C' = 'Dahua'; '9002A9' = 'Dahua'; 'E0508B' = 'Dahua'; '00408C' = 'AXIS'; 'ACCC8E' = 'AXIS'; 'B8A44F' = 'AXIS'
    '24A43C' = 'Ubiquiti'; '0418D6' = 'Ubiquiti'; '802AA8' = 'Ubiquiti'; 'F09FC2' = 'Ubiquiti'; '788A20' = 'Ubiquiti'
    'FCECDA' = 'Ubiquiti'; '7483C2' = 'Ubiquiti'; 'E063DA' = 'Ubiquiti'; '68D79A' = 'Ubiquiti'
    '00090F' = 'Fortinet'; '704CA5' = 'Fortinet'; '906CAC' = 'Fortinet'; '085B0E' = 'Fortinet'
    '00180A' = 'Cisco Meraki'; 'E0553D' = 'Cisco Meraki'; '881544' = 'Cisco Meraki'; '0C8DDB' = 'Cisco Meraki'
    '000B86' = 'Aruba'; '24DEC6' = 'Aruba'; '94B40F' = 'Aruba'
    '50C7BF' = 'TP-Link'; '14CC20' = 'TP-Link'; 'F4F26D' = 'TP-Link'; '98DAC4' = 'TP-Link'; '6032B1' = 'TP-Link'
    'A040A0' = 'NETGEAR'; '9C3DCF' = 'NETGEAR'; '00146C' = 'NETGEAR'
    '0000F4' = 'Allied Telesis'; '000941' = 'Allied Telesis'; '001AEB' = 'Allied Telesis'
    '00907F' = 'WatchGuard'; '001A8C' = 'Sophos'; '7C5A1C' = 'Sophos'; '0017C5' = 'SonicWall'; 'C0EAE4' = 'SonicWall'
    'B827EB' = 'Raspberry Pi'; 'DCA632' = 'Raspberry Pi'; 'E45F01' = 'Raspberry Pi'
    '005056' = 'VMware（仮想）'; '000C29' = 'VMware（仮想）'; '00155D' = 'Hyper-V（仮想）'
}
function Get-OuiVendor([string]$Mac) {
    $hex = ($Mac -replace '[^0-9A-Fa-f]', '').ToUpper()
    if ($hex.Length -lt 6) { return '' }
    $v = $script:OuiVendors[$hex.Substring(0, 6)]
    if ($v) { return [string]$v }
    return ''
}

# 種類の並び順（一覧の並べ替え・図の段）と色
$script:NetKindOrder = @('ルーター', 'UTM', 'スイッチ', 'アクセスポイント', 'NAS', 'サーバー', 'プリンター', 'カメラ', 'PC', 'Mac', '管理画面', 'ネットワーク機器', 'テレビ', 'スマホ', 'その他', 'このPC')
function Get-NetKindRank([string]$Kind) {
    for ($i = 0; $i -lt $script:NetKindOrder.Count; $i++) { if ($Kind.Contains($script:NetKindOrder[$i])) { return $i } }
    return $script:NetKindOrder.Count
}

# 機器1台の手がかりを、1つの文にする（種類の判定・画面の「判定のもと」に使う）
function Get-NetDeviceText($D) {
    return (@([string]$D.Title, [string]$D.Server, [string]$D.Host, [string]$D.NbName, [string]$D.Model, [string]$D.Vendor,
        [string]$D.Snmp, [string]$D.UpnpType, [string]$D.Mdns, [string]$D.Wsd) | Where-Object { $_ }) -join ' '
}
function Get-NetDeviceKind($D, [string]$Gateway, [string]$MyIp) {
    if ($D.IP -eq $MyIp) { return 'このPC' }
    if ($D.LedgerKind) { return [string]$D.LedgerKind }       # v1.18.0：PC管理の台帳で手で直した種類
    $text = Get-NetDeviceText $D
    $k = ''
    foreach ($r in $script:NetKindRules) { if ($text -match $r.R) { $k = $r.K; break } }
    if ($D.IP -eq $Gateway) {
        if ($k -eq 'UTM') { return 'UTM（ゲートウェイ）' }
        return 'ルーター（ゲートウェイ）'
    }
    if ($k) { return $k }
    $p = $D.Ports
    if ([string]$D.Wsd -match 'Computer' -or ($D.NbName -and ($p -contains 445 -or $p -contains 3389 -or $p -contains 135))) { return 'PC（Windows）' }
    if ([string]$D.Mdns -match '_companion-link|_airplay|MacBook|iMac|Mac ?mini|Mac ?Pro' -or [string]$D.Vendor -eq 'Apple') { return 'Mac・Apple 製品' }
    if ($p -contains 9100 -or $p -contains 515 -or $p -contains 631) { return 'プリンター・複合機' }
    if ($p -contains 554 -or $p -contains 37777) { return 'ネットワークカメラ' }
    if ($p -contains 5000 -or $p -contains 5001) { return 'NAS' }
    if ($p -contains 3389) { return 'PC（Windows）' }
    if ($D.NbName) { return 'PC（Windows）' }
    if ($p -contains 445) { return 'PC・NAS（共有あり）' }
    if ($D.Mac -match '^.[26AE]') { return 'スマホ・タブレット（推定）' }   # ランダム（プライベート）MAC
    if ($p -contains 80 -or $p -contains 443 -or $p -contains 8080 -or $p -contains 8443) { return '管理画面のある機器' }
    if ($p -contains 22 -or $p -contains 23) { return 'ネットワーク機器（推定）' }
    return 'その他'
}
# 一覧に出す名前（PC名・ホスト名を優先）と、メーカー・機種
function Get-NetDeviceName($D) {
    if ($D.LedgerName) { return [string]$D.LedgerName }       # v1.18.0：PC管理の台帳で付けた名前（例：1階 複合機）
    foreach ($v in @([string]$D.NbName, [string]$D.MdnsName, [string]$D.Host, [string]$D.UpnpName, [string]$D.SnmpName)) {
        if ($v) { return ($v -replace '\.(local|lan|home|localdomain)\.?$', '') }
    }
    return ''
}
function Get-NetDeviceModel($D) {
    $parts = New-Object System.Collections.ArrayList
    $vendor = [string]$D.Vendor
    $model = [string]$D.Model
    if ($vendor -and -not ($model -and $model.ToLower().Contains($vendor.Split(' （')[0].ToLower()))) { [void]$parts.Add($vendor) }
    if ($model) { [void]$parts.Add($model) }
    elseif ($D.Snmp) { [void]$parts.Add(([string]$D.Snmp -split "[\r\n]")[0]) }
    elseif ($D.Title) { [void]$parts.Add([string]$D.Title) }
    $s = ($parts -join ' ').Trim()
    if ($s.Length -gt 80) { $s = $s.Substring(0, 80) }
    return $s
}

# ----- 機器を見分けるための問い合わせ（v1.17.0）。どれも同じネットワークの中だけに送る -----
# NetBIOS の名前の一覧を問い合わせる（UDP 137。Windows の PC 名・ワークグループが分かる）
function New-NbStatPacket {
    $b = New-Object System.Collections.Generic.List[byte]
    $b.AddRange([byte[]](0x50, 0x43, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x20))
    $b.AddRange([System.Text.Encoding]::ASCII.GetBytes('CK' + ('A' * 30)))
    $b.AddRange([byte[]](0x00, 0x00, 0x21, 0x00, 0x01))
    return ,$b.ToArray()
}
# 答えから PC 名・ワークグループ・MAC を取り出す。だめなら $null
function Read-NbStatReply([byte[]]$Buf) {
    try {
        if ($Buf.Length -lt 57) { return $null }
        $pos = 12
        # 名前（ふつうは 0x20 + 32文字 + 0x00 の34バイト）を飛ばす
        while ($pos -lt $Buf.Length -and $Buf[$pos] -ne 0) { $pos += $Buf[$pos] + 1 }
        $pos += 1 + 2 + 2 + 4 + 2
        $count = $Buf[$pos]; $pos++
        $name = ''; $group = ''
        for ($i = 0; $i -lt $count -and ($pos + 18) -le $Buf.Length; $i++) {
            $n = [System.Text.Encoding]::Default.GetString($Buf, $pos, 15).Trim()   # 日本語の PC 名は Shift_JIS
            $suffix = $Buf[$pos + 15]
            $isGroup = ($Buf[$pos + 16] -band 0x80) -ne 0
            if ($suffix -eq 0) { if ($isGroup) { if (-not $group) { $group = $n } } elseif (-not $name) { $name = $n } }
            $pos += 18
        }
        $mac = ''
        if (($pos + 6) -le $Buf.Length) { $mac = (@($Buf[$pos..($pos + 5)] | ForEach-Object { $_.ToString('X2') }) -join '-') }
        if ($mac -eq '00-00-00-00-00-00') { $mac = '' }
        if (-not $name) { return $null }
        return @{ Name = $name; Group = $group; Mac = $mac }
    } catch { return $null }
}

# SNMP v1（コミュニティ public）で sysDescr.0 と sysName.0 を読む（UDP 161。複合機・NAS・スイッチ・ルーターの機種が分かる）
function New-SnmpPacket {
    return ,[byte[]](0x30, 0x37, 0x02, 0x01, 0x00, 0x04, 0x06, 0x70, 0x75, 0x62, 0x6C, 0x69, 0x63,
        0xA0, 0x2A, 0x02, 0x04, 0x50, 0x43, 0x49, 0x54, 0x02, 0x01, 0x00, 0x02, 0x01, 0x00,
        0x30, 0x1C,
        0x30, 0x0C, 0x06, 0x08, 0x2B, 0x06, 0x01, 0x02, 0x01, 0x01, 0x01, 0x00, 0x05, 0x00,
        0x30, 0x0C, 0x06, 0x08, 0x2B, 0x06, 0x01, 0x02, 0x01, 0x01, 0x05, 0x00, 0x05, 0x00)
}
function Read-SnmpString([byte[]]$Buf, [byte]$Last) {
    # OID 1.3.6.1.2.1.1.<Last>.0 の後ろの OCTET STRING を読む
    $oid = [byte[]](0x06, 0x08, 0x2B, 0x06, 0x01, 0x02, 0x01, 0x01, $Last, 0x00)
    for ($i = 0; $i -le $Buf.Length - $oid.Length - 2; $i++) {
        $hit = $true
        for ($k = 0; $k -lt $oid.Length; $k++) { if ($Buf[$i + $k] -ne $oid[$k]) { $hit = $false; break } }
        if (-not $hit) { continue }
        $p = $i + $oid.Length
        if ($Buf[$p] -ne 0x04) { return '' }
        $len = [int]$Buf[$p + 1]; $p += 2
        if ($len -eq 0x81) { $len = [int]$Buf[$p]; $p++ }
        elseif ($len -eq 0x82) { $len = [int]$Buf[$p] * 256 + [int]$Buf[$p + 1]; $p += 2 }
        if ($len -le 0 -or ($p + $len) -gt $Buf.Length) { return '' }
        $s = [System.Text.Encoding]::UTF8.GetString($Buf, $p, $len) -replace '[\x00-\x09\x0B-\x1F]', ' '
        return ($s -replace '\s+', ' ').Trim()
    }
    return ''
}

# mDNS（UDP 5353。Mac・プリンター・NAS・カメラなどが名前と機種を答える）
$script:MdnsServices = @('_services._dns-sd._udp', '_http._tcp', '_ipp._tcp', '_printer._tcp', '_pdl-datastream._tcp', '_smb._tcp', '_afpovertcp._tcp',
    '_device-info._tcp', '_workstation._tcp', '_rtsp._tcp', '_airplay._tcp', '_companion-link._tcp', '_googlecast._tcp', '_scanner._tcp', '_uscan._tcp')
function New-MdnsQuery {
    $b = New-Object System.Collections.Generic.List[byte]
    $b.AddRange([byte[]](0x00, 0x00, 0x00, 0x00, 0x00, [byte]$script:MdnsServices.Count, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00))
    foreach ($svc in $script:MdnsServices) {
        foreach ($label in (($svc + '.local') -split '\.')) {
            $bytes = [System.Text.Encoding]::ASCII.GetBytes($label)
            $b.Add([byte]$bytes.Length); $b.AddRange($bytes)
        }
        $b.AddRange([byte[]](0x00, 0x00, 0x0C, 0x80, 0x01))   # PTR・ユニキャストで答えてほしい印（QU）
    }
    return ,$b.ToArray()
}
function Read-DnsName([byte[]]$Buf, [int]$Pos) {
    # @{ Name; Next }。圧縮（ポインター）にも対応。壊れていたら $null
    $labels = New-Object System.Collections.ArrayList
    $next = -1; $jumps = 0
    while ($Pos -lt $Buf.Length) {
        $len = [int]$Buf[$Pos]
        if ($len -eq 0) { $Pos++; break }
        if (($len -band 0xC0) -eq 0xC0) {
            if ($Pos + 1 -ge $Buf.Length -or ++$jumps -gt 20) { return $null }
            if ($next -lt 0) { $next = $Pos + 2 }
            $Pos = (($len -band 0x3F) * 256) + [int]$Buf[$Pos + 1]
            continue
        }
        if ($Pos + 1 + $len -gt $Buf.Length) { return $null }
        [void]$labels.Add([System.Text.Encoding]::UTF8.GetString($Buf, $Pos + 1, $len))
        $Pos += 1 + $len
    }
    if ($next -lt 0) { $next = $Pos }
    return @{ Name = ($labels -join '.'); Next = $next }
}
# mDNS の答えから、名前（.local のホスト名）・サービス・機種（TXT の ty / model / product など）を取り出す
function Read-MdnsReply([byte[]]$Buf) {
    $out = @{ Host = ''; Services = New-Object System.Collections.ArrayList; Model = ''; Instance = '' }
    try {
        if ($Buf.Length -lt 12) { return $out }
        $qd = [int]$Buf[4] * 256 + $Buf[5]
        $rr = ([int]$Buf[6] * 256 + $Buf[7]) + ([int]$Buf[8] * 256 + $Buf[9]) + ([int]$Buf[10] * 256 + $Buf[11])
        $pos = 12
        for ($i = 0; $i -lt $qd; $i++) { $n = Read-DnsName $Buf $pos; if (-not $n) { return $out }; $pos = $n.Next + 4 }
        for ($i = 0; $i -lt $rr -and $pos -lt $Buf.Length; $i++) {
            $n = Read-DnsName $Buf $pos; if (-not $n) { break }
            $pos = $n.Next
            if ($pos + 10 -gt $Buf.Length) { break }
            $type = [int]$Buf[$pos] * 256 + $Buf[$pos + 1]
            $rdlen = [int]$Buf[$pos + 8] * 256 + $Buf[$pos + 9]
            $rd = $pos + 10
            if ($rd + $rdlen -gt $Buf.Length) { break }
            $owner = [string]$n.Name
            if ($type -eq 1 -and $owner -match '\.local$' -and -not $out.Host) { $out.Host = $owner }               # A
            elseif ($type -eq 12) {                                                                                   # PTR
                $t = Read-DnsName $Buf $rd
                if ($t) {
                    if ($owner -match '^(_[^.]+\._(tcp|udp))\.local$' -and $owner -ne '_services._dns-sd._udp.local') {
                        if ($out.Services -notcontains $Matches[1]) { [void]$out.Services.Add($Matches[1]) }
                        if (-not $out.Instance) { $out.Instance = ([string]$t.Name -replace '\._[^.]+\._(tcp|udp)\.local$', '') }
                    }
                }
            }
            elseif ($type -eq 33) {                                                                                   # SRV
                $t = Read-DnsName $Buf ($rd + 6)
                if ($t -and -not $out.Host) { $out.Host = [string]$t.Name }
                if ($owner -match '\.(_[^.]+\._(tcp|udp))\.local$' -and $out.Services -notcontains $Matches[1]) { [void]$out.Services.Add($Matches[1]) }
            }
            elseif ($type -eq 16) {                                                                                   # TXT
                $q = $rd
                while ($q -lt $rd + $rdlen) {
                    $l = [int]$Buf[$q]
                    if ($l -gt 0 -and $q + 1 + $l -le $rd + $rdlen) {
                        $kv = [System.Text.Encoding]::UTF8.GetString($Buf, $q + 1, $l)
                        if (-not $out.Model -and $kv -match '^(ty|model|product|usb_MDL|md)=(.+)$') { $out.Model = ($Matches[2] -replace '^\(|\)$', '').Trim() }
                    }
                    $q += 1 + $l
                }
            }
            $pos = $rd + $rdlen
        }
    } catch {}
    return $out
}

# SSDP（UPnP。UDP 1900）。ルーター・NAS・AP・カメラ・テレビが、機器の説明（XML）の場所を答える
function New-SsdpSearch {
    return ,[System.Text.Encoding]::ASCII.GetBytes("M-SEARCH * HTTP/1.1`r`nHOST: 239.255.255.250:1900`r`nMAN: `"ssdp:discover`"`r`nMX: 2`r`nST: upnp:rootdevice`r`n`r`n")
}
# WS-Discovery（UDP 3702）。ネットワークカメラ（ONVIF）・プリンター・Windows の PC が答える
function New-WsdProbe {
    $xml = '<?xml version="1.0" encoding="utf-8"?><soap:Envelope xmlns:soap="http://www.w3.org/2003/05/soap-envelope" xmlns:wsa="http://schemas.xmlsoap.org/ws/2004/08/addressing" xmlns:wsd="http://schemas.xmlsoap.org/ws/2005/04/discovery">' +
        '<soap:Header><wsa:To>urn:schemas-xmlsoap-org:ws:2005:04:discovery</wsa:To><wsa:Action>http://schemas.xmlsoap.org/ws/2005/04/discovery/Probe</wsa:Action>' +
        '<wsa:MessageID>urn:uuid:' + [guid]::NewGuid().ToString() + '</wsa:MessageID></soap:Header><soap:Body><wsd:Probe/></soap:Body></soap:Envelope>'
    return ,[System.Text.Encoding]::UTF8.GetBytes($xml)
}
function Read-WsdReply([string]$Text) {
    $types = ''; $name = ''; $hw = ''
    if ($Text -match '(?s)<[^>]*:?Types>(.*?)</[^>]*:?Types>') { $types = ($Matches[1] -replace '\s+', ' ').Trim() }
    if ($Text -match '(?s)<[^>]*:?Scopes[^>]*>(.*?)</[^>]*:?Scopes>') {
        $sc = $Matches[1]
        if ($sc -match 'onvif://www\.onvif\.org/name/(\S+)') { $name = [System.Uri]::UnescapeDataString($Matches[1]) }
        if ($sc -match 'onvif://www\.onvif\.org/hardware/(\S+)') { $hw = [System.Uri]::UnescapeDataString($Matches[1]) }
    }
    $kind = if ($types -match 'NetworkVideoTransmitter') { 'NetworkVideoTransmitter（ONVIF カメラ）' } elseif ($types -match 'Print') { 'PrintDeviceType' } elseif ($types -match 'Computer') { 'Computer' } elseif ($types -match 'Scan') { 'ScanDeviceType' } else { '' }
    return @{ Types = $types; Kind = $kind; Name = $name; Model = $hw }
}

# 管理画面の HTML を文字にする（日本の機器は Shift_JIS / EUC-JP も多い）
function ConvertFrom-HtmlBytes([byte[]]$Bytes, [string]$ContentType) {
    $cs = ''
    if ($ContentType -match 'charset=([\w-]+)') { $cs = $Matches[1] }
    if (-not $cs) {
        $head = [System.Text.Encoding]::ASCII.GetString($Bytes, 0, [math]::Min($Bytes.Length, 4096))
        if ($head -match 'charset=["'']?([\w-]+)') { $cs = $Matches[1] }
    }
    $enc = $null
    try { if ($cs) { $enc = [System.Text.Encoding]::GetEncoding($cs) } } catch {}
    if (-not $enc) { $enc = [System.Text.Encoding]::UTF8 }
    return $enc.GetString($Bytes)
}

# ----- ネットワーク図（v1.17.0）：見つかった機器から、幹線図の形（インターネット → ゲートウェイ → スイッチ → 各機器）を作る -----
#   配線（どの機器がどのスイッチの何番につながっているか）はネットワークからは分からないので、種類ごとの推定の形。
#   PC管理の「台帳から幹線図を作る」も、同じ考え方で作る（記号の種類の名前もそろえている）
$script:NetMapKinds = [ordered]@{
    onu = @('ONU', [System.Drawing.Color]::FromArgb(23, 80, 143)); router = @('RT', [System.Drawing.Color]::FromArgb(45, 106, 79))
    fw = @('FW', [System.Drawing.Color]::FromArgb(179, 38, 30)); hub = @('SW', [System.Drawing.Color]::FromArgb(15, 118, 110))
    ap = @('AP', [System.Drawing.Color]::FromArgb(179, 107, 0)); nas = @('NAS', [System.Drawing.Color]::FromArgb(107, 78, 155))
    server = @('SV', [System.Drawing.Color]::FromArgb(61, 72, 84)); mfp = @('複合', [System.Drawing.Color]::FromArgb(122, 92, 46))
    cam = @('CAM', [System.Drawing.Color]::FromArgb(138, 59, 111)); pc = @('PC', [System.Drawing.Color]::FromArgb(69, 90, 100))
}
function Get-NetMapCode([string]$Kind) {
    switch -Regex ($Kind) {
        'UTM' { return 'fw' }
        'ルーター' { return 'router' }
        'スイッチ' { return 'hub' }
        'アクセスポイント' { return 'ap' }
        'NAS' { return 'nas' }
        'サーバー' { return 'server' }
        'プリンター' { return 'mfp' }
        'カメラ' { return 'cam' }
    }
    return ''
}
function Get-NetMapModel($Devs, $Net) {
    $nodes = New-Object System.Collections.ArrayList
    $links = New-Object System.Collections.ArrayList
    $add = { param($code, $label, $sub, $row) $id = 'n' + ($nodes.Count + 1); [void]$nodes.Add(@{ Id = $id; Code = $code; Label = $label; Sub = $sub; Row = $row }); return $id }
    $label = {
        param($d)
        $n = Get-NetDeviceName $d
        $m = Get-NetDeviceModel $d
        if ($n) { return $n } elseif ($m) { return $m }
        return ([string]$d.Kind -replace '（.*?）', '')
    }
    $onu = & $add 'onu' 'インターネット' '（ONU・回線）' 0
    $gw = @($Devs | Where-Object { [string]$_.Kind -match 'ゲートウェイ' })[0]
    if ($gw) { $gwId = & $add $(if ($gw.Kind -match 'UTM') { 'fw' } else { 'router' }) (& $label $gw) $gw.IP 1 }
    else { $gwId = & $add 'router' 'ルーター（見つからず）' $(if ($Net) { [string]$Net.Gateway } else { '' }) 1 }
    [void]$links.Add(@{ A = $onu; B = $gwId; Type = 'wan' })
    $core = & $add 'hub' 'スイッチ（推定）' '' 2
    [void]$links.Add(@{ A = $gwId; B = $core; Type = 'trunk' })
    # 種類ごとに並べる。多い種類（9台以上）と PC・その他は、まとめて1つの記号にする
    $order = @('router', 'fw', 'hub', 'ap', 'nas', 'server', 'mfp', 'cam')
    $groups = @{}
    $pcs = 0; $others = 0
    foreach ($d in $Devs) {
        if ($gw -and $d.IP -eq $gw.IP) { continue }
        if ([string]$d.Kind -eq 'このPC' -or [string]$d.Kind -match 'PC|Mac') { $pcs++; continue }
        $c = Get-NetMapCode ([string]$d.Kind)
        if (-not $c) { $others++; continue }
        if (-not $groups[$c]) { $groups[$c] = New-Object System.Collections.ArrayList }
        [void]$groups[$c].Add($d)
    }
    $ends = New-Object System.Collections.ArrayList
    foreach ($c in $order) {
        $list = @($groups[$c] | Where-Object { $_ } | Sort-Object { $_.Num })
        if ($list.Count -eq 0) { continue }
        if ($list.Count -gt 8) { [void]$ends.Add(@{ Code = $c; Label = ("{0} {1}台" -f ([string]$list[0].Kind -replace '（.*?）', ''), $list.Count); Sub = ''; Type = $(if ($c -eq 'hub') { 'trunk' } else { 'lan' }) }); continue }
        foreach ($d in $list) { [void]$ends.Add(@{ Code = $c; Label = (& $label $d); Sub = $d.IP; Type = $(if ($c -eq 'hub') { 'trunk' } else { 'lan' }) }) }
    }
    if ($pcs) { [void]$ends.Add(@{ Code = 'pc'; Label = "PC・Mac {0}台" -f $pcs; Sub = 'このPCを含む'; Type = 'lan' }) }
    if ($others) { [void]$ends.Add(@{ Code = 'pc'; Label = "その他の機器 {0}台" -f $others; Sub = 'スマホ・家電など'; Type = 'lan' }) }
    $per = 7
    for ($i = 0; $i -lt $ends.Count; $i++) {
        $e = $ends[$i]
        $id = & $add $e.Code $e.Label $e.Sub (3 + [math]::Floor($i / $per))
        [void]$links.Add(@{ A = $core; B = $id; Type = $e.Type })
    }
    return @{ Nodes = $nodes; Links = $links }
}
function Draw-NetMapImage($Model) {
    $bw = 150; $bh = 56; $gx = 22; $gy = 46; $top = 24
    $rows = @{}
    foreach ($n in $Model.Nodes) { if (-not $rows[[int]$n.Row]) { $rows[[int]$n.Row] = New-Object System.Collections.ArrayList }; [void]$rows[[int]$n.Row].Add($n) }
    $maxCols = 1; foreach ($k in $rows.Keys) { if ($rows[$k].Count -gt $maxCols) { $maxCols = $rows[$k].Count } }
    $rowCount = 0; foreach ($k in $rows.Keys) { if ($k + 1 -gt $rowCount) { $rowCount = $k + 1 } }
    $W = [math]::Max(830, $maxCols * ($bw + $gx) + 40)
    $H = $top * 2 + $rowCount * $bh + ($rowCount - 1) * $gy + 30
    $pos = @{}
    foreach ($k in $rows.Keys) {
        $list = $rows[$k]
        $span = $list.Count * $bw + ($list.Count - 1) * $gx
        $x0 = [math]::Floor(($W - $span) / 2)
        for ($i = 0; $i -lt $list.Count; $i++) { $pos[$list[$i].Id] = @{ X = $x0 + $i * ($bw + $gx); Y = $top + $k * ($bh + $gy) } }
    }
    $bmp = New-Object System.Drawing.Bitmap ([int]$W), ([int]$H)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    try {
        $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
        $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::ClearTypeGridFit
        $g.Clear([System.Drawing.Color]::White)
        $penOf = @{
            wan = (New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(23, 80, 143)), 3)
            trunk = (New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(179, 38, 30)), 4)
            lan = (New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(45, 106, 79)), 2)
        }
        foreach ($l in $Model.Links) {
            $a = $pos[$l.A]; $b = $pos[$l.B]
            if (-not $a -or -not $b) { continue }
            $x1 = $a.X + $bw / 2; $y1 = $a.Y + $bh; $x2 = $b.X + $bw / 2; $y2 = $b.Y
            $mid = $y1 + ($y2 - $y1) / 2
            if ($b.Y - $a.Y -gt ($bh + $gy + 1)) { $mid = $y2 - $gy / 2 }     # 2段目より下は、その段のすぐ上で横に分ける
            $pen = $penOf[[string]$l.Type]; if (-not $pen) { $pen = $penOf.lan }
            $g.DrawLines($pen, [System.Drawing.PointF[]]@(
                (New-Object System.Drawing.PointF ([float]$x1), ([float]$y1)), (New-Object System.Drawing.PointF ([float]$x1), ([float]$mid)),
                (New-Object System.Drawing.PointF ([float]$x2), ([float]$mid)), (New-Object System.Drawing.PointF ([float]$x2), ([float]$y2))))
        }
        $fBadge = New-Object System.Drawing.Font("Yu Gothic UI", 8.5, [System.Drawing.FontStyle]::Bold)
        $fName = New-Object System.Drawing.Font("Yu Gothic UI", 9, [System.Drawing.FontStyle]::Bold)
        $fSub = New-Object System.Drawing.Font("Yu Gothic UI", 8)
        $sf = New-Object System.Drawing.StringFormat
        $sf.Alignment = [System.Drawing.StringAlignment]::Center; $sf.Trimming = [System.Drawing.StringTrimming]::EllipsisCharacter
        $sf.FormatFlags = [System.Drawing.StringFormatFlags]::NoWrap
        $border = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(195, 204, 214)), 1
        $sfC = New-Object System.Drawing.StringFormat
        $sfC.Alignment = [System.Drawing.StringAlignment]::Center; $sfC.LineAlignment = [System.Drawing.StringAlignment]::Center
        foreach ($n in $Model.Nodes) {
            $p = $pos[$n.Id]
            $k = $script:NetMapKinds[[string]$n.Code]; if (-not $k) { $k = $script:NetMapKinds.pc }
            $rect = New-Object System.Drawing.Rectangle ([int]$p.X), ([int]$p.Y), $bw, $bh
            $g.FillRectangle([System.Drawing.Brushes]::White, $rect)
            $g.DrawRectangle($border, $rect)
            $badge = New-Object System.Drawing.Rectangle ([int]$p.X), ([int]$p.Y), 40, $bh
            $br = New-Object System.Drawing.SolidBrush ($k[1])
            $g.FillRectangle($br, $badge); $br.Dispose()
            $g.DrawString([string]$k[0], $fBadge, [System.Drawing.Brushes]::White, (New-Object System.Drawing.RectangleF ([float]$p.X), ([float]$p.Y), 40, ([float]$bh)), $sfC)
            $g.DrawString([string]$n.Label, $fName, [System.Drawing.Brushes]::Black, (New-Object System.Drawing.RectangleF ([float]($p.X + 42)), ([float]($p.Y + 9)), ([float]($bw - 46)), 18), $sf)
            if ($n.Sub) { $g.DrawString([string]$n.Sub, $fSub, [System.Drawing.Brushes]::DimGray, (New-Object System.Drawing.RectangleF ([float]($p.X + 42)), ([float]($p.Y + 30)), ([float]($bw - 46)), 16), $sf) }
        }
        $g.DrawString(("ネットワーク図（自動・推定）　{0}　{1}" -f $env:COMPUTERNAME, (Get-Date -Format 'yyyy/MM/dd HH:mm')), $fSub, [System.Drawing.Brushes]::Gray, 8, ([float]($H - 20)))
        foreach ($pen in $penOf.Values) { $pen.Dispose() }
        $border.Dispose(); $sf.Dispose(); $sfC.Dispose(); $fBadge.Dispose(); $fName.Dispose(); $fSub.Dispose()
    } finally { $g.Dispose() }
    return $bmp
}

# ----- v1.18.0：スキャン結果からの「気になる点」（セキュリティの簡易チェック） -----
#   開いている窓口（ポート）と答え方を数えるだけ。パスワードを試すような調べ方はしない
function Get-NetRisks($D, [string]$Gateway, [string]$MyIp) {
    $out = New-Object System.Collections.ArrayList
    if ($D.IP -eq $MyIp) { return ,$out.ToArray() }
    $p = $D.Ports
    $isPc = ([string]$D.Kind -match 'PC|Mac|スマホ')
    $add = { param($lv, $tx) [void]$out.Add(@{ Level = $lv; Text = $tx }) }
    if ($D.DupMac) { & $add '高' ("IP アドレスの重複の疑い（MAC {0} と {1} の2つが答えました。有線と Wi-Fi の両方につないだ PC のこともあります）" -f $D.ArpMac, $D.DupMac) }
    if ($p -contains 23) { & $add '高' 'Telnet（23番）が開いています。パスワードも暗号化されずに流れます。使わないなら止めてください' }
    if ($p -contains 21) { & $add '中' 'FTP（21番）が開いています。暗号化なしのファイル転送です' }
    if (-not $isPc -and ($p -contains 80 -or $p -contains 8080) -and -not ($p -contains 443 -or $p -contains 8443)) { & $add '中' '管理画面が http だけです（暗号化なし。https に切り替えられないか確認）' }
    if ($D.Snmp -or $D.SnmpName) { & $add '中' 'SNMP が初期設定の「public」で答えます（機器の情報をだれでも読めます。コミュニティ名を変えるか、使わないなら止める）' }
    if ($D.IP -eq $Gateway -and $D.Ssdp) { & $add '注意' 'ルーターの UPnP が有効です（中の機器が勝手にポートを開けられます。不要なら無効に）' }
    if ($p -contains 3389) { & $add '注意' 'リモートデスクトップ（3389番）が開いています。インターネットから入れる設定になっていないか確認' }
    return ,$out.ToArray()
}
function Get-NetRiskText($Risks) { return ((@($Risks) | ForEach-Object { "[{0}] {1}" -f $_.Level, $_.Text }) -join ' / ') }

# このPCが記録した「IP アドレスがほかの機器とぶつかった」（システムログ Tcpip 4199。過去30日）
function Get-IpConflictEvents {
    $out = New-Object System.Collections.ArrayList
    try {
        $ev = Get-WinEvent -FilterHashtable @{ LogName = 'System'; ProviderName = 'Tcpip'; Id = 4199; StartTime = (Get-Date).AddDays(-30) } -MaxEvents 20 -ErrorAction Stop
        foreach ($e in $ev) {
            $m = [string]$e.Message
            $ip = if ($m -match '(\d{1,3}(\.\d{1,3}){3})') { $Matches[1] } else { '' }
            $mac = if ($m -match '([0-9A-Fa-f]{2}([-:])[0-9A-Fa-f]{2}(\2[0-9A-Fa-f]{2}){4})') { $Matches[1].ToUpper() -replace ':', '-' } else { '' }
            [void]$out.Add(@{ Time = $e.TimeCreated; IP = $ip; Mac = $mac })
        }
    } catch {}
    return ,$out.ToArray()
}

# 空いている IP と、IP の重複の疑い（v1.18.0）
function Get-FreeIpText($Net, $Devs, $Targets, $Conflicts, [bool]$Partial) {
    $L = New-Object System.Collections.ArrayList
    $used = @{}
    foreach ($d in $Devs) { $used[[int64]$d.Num] = $true }
    $nums = @($Targets | ForEach-Object { [int64](ConvertTo-IpNumber $_) } | Sort-Object)
    $gwNum = if ($Net.Gateway) { [int64](ConvertTo-IpNumber $Net.Gateway) } else { [int64]-1 }
    $free = @($nums | Where-Object { -not $used.ContainsKey($_) -and $_ -ne $gwNum })
    [void]$L.Add(("空いている IP アドレス（{0}　{1}）" -f $env:COMPUTERNAME, (Get-Date -Format 'yyyy/MM/dd HH:mm')))
    if ($nums.Count) { [void]$L.Add(("調べた範囲：{0} 〜 {1}（{2} 個）" -f (ConvertFrom-IpNumber $nums[0]), (ConvertFrom-IpNumber $nums[$nums.Count - 1]), $nums.Count)) }
    [void]$L.Add(("使っている番号：{0} 個　　空いている番号：{1} 個" -f ($nums.Count - $free.Count), $free.Count))
    if ($Net.Dhcp) { [void]$L.Add(("このPCは DHCP（自動）で IP をもらっています（DHCP サーバー {0}）。" -f $(if ($Net.DhcpServer) { $Net.DhcpServer } else { '不明' }))) }
    else { [void]$L.Add("このPCは固定 IP です。") }
    [void]$L.Add("固定 IP にする機器は、ルーターの設定画面の「DHCP」で配っている範囲の外から選んでください（範囲はここからは分かりません）。")
    if ($Partial) { [void]$L.Add("※ スキャンを途中で止めたので、使っている番号が足りません。もう一度最後までスキャンしてください。") }
    [void]$L.Add("※ 電源の切れている機器・ping にも答えない機器の番号は、空いているように見えます。決める前に、その番号へ ping して答えないことも確かめてください。")
    [void]$L.Add("")
    [void]$L.Add("■ 空いている番号（まとまりごと）")
    $ranges = New-Object System.Collections.ArrayList
    $s = $null; $prev = $null
    foreach ($n in $free) {
        if ($null -ne $prev -and $n -eq $prev + 1) { $prev = $n; continue }
        if ($null -ne $s) { [void]$ranges.Add(@($s, $prev)) }
        $s = $n; $prev = $n
    }
    if ($null -ne $s) { [void]$ranges.Add(@($s, $prev)) }
    $best = $null
    foreach ($r in $ranges) { if (-not $best -or ($r[1] - $r[0]) -gt ($best[1] - $best[0])) { $best = $r } }
    $i = 0
    foreach ($r in $ranges) {
        if ($i++ -ge 60) { [void]$L.Add("　…ほか {0} か所" -f ($ranges.Count - 60)); break }
        if ($r[0] -eq $r[1]) { [void]$L.Add("　" + (ConvertFrom-IpNumber $r[0])) }
        else { [void]$L.Add(("　{0} 〜 {1}（{2} 個）" -f (ConvertFrom-IpNumber $r[0]), (ConvertFrom-IpNumber $r[1]), ($r[1] - $r[0] + 1))) }
    }
    if (-not $ranges.Count) { [void]$L.Add("　ありません") }
    if ($best) { [void]$L.Add(("いちばん大きいまとまり：{0} 〜 {1}（{2} 個）" -f (ConvertFrom-IpNumber $best[0]), (ConvertFrom-IpNumber $best[1]), ($best[1] - $best[0] + 1))) }
    [void]$L.Add("")
    [void]$L.Add("■ IP アドレスの重複")
    $found = $false
    foreach ($d in ($Devs | Sort-Object { $_.Num })) {
        if (-not $d.DupMac) { continue }
        $found = $true
        [void]$L.Add(("　疑い：{0}　MAC {1} と {2} の2つが答えました（有線と Wi-Fi の両方につないだ PC のこともあります）" -f $d.IP, $d.ArpMac, $d.DupMac))
    }
    foreach ($c in @($Conflicts)) {
        $found = $true
        [void]$L.Add(("　このPCの記録：{0:yyyy/MM/dd HH:mm}　{1} がほかの機器（MAC {2}）とぶつかりました" -f $c.Time, $c.IP, $(if ($c.Mac) { $c.Mac } else { '不明' })))
    }
    if (-not $found) { [void]$L.Add("　見つかりませんでした（分かるのは、名前の問い合わせの答えと、このPCの過去30日の記録からだけです）") }
    return ($L -join "`r`n")
}

# セキュリティの簡易チェックの文（v1.18.0）
function Get-SecurityText($Net, $Devs, $Wifi) {
    $L = New-Object System.Collections.ArrayList
    [void]$L.Add(("ネットワークの簡易セキュリティチェック（{0}　{1}）" -f $env:COMPUTERNAME, (Get-Date -Format 'yyyy/MM/dd HH:mm')))
    [void]$L.Add(("ネットワーク {0}/{1}　見つかった機器 {2} 台" -f $Net.IP, $Net.Prefix, @($Devs).Count))
    $items = New-Object System.Collections.ArrayList
    foreach ($d in ($Devs | Sort-Object { $_.Num })) {
        foreach ($r in @($d.Risks)) { [void]$items.Add(@{ Level = $r.Level; Line = ("・{0}　{1}{2}：{3}" -f ([string]$d.Kind -replace '（.*?）', ''), $d.IP, $(if (Get-NetDeviceName $d) { "（" + (Get-NetDeviceName $d) + "）" } else { '' }), $r.Text) }) }
    }
    if ($Wifi -and $Wifi.Auth) {
        if ($Wifi.Auth -match 'オープン|Open|開く|개방' -and $Wifi.Auth -notmatch 'WPA') { [void]$items.Add(@{ Level = '高'; Line = ("・Wi-Fi「{0}」：暗号化されていません（通信をだれでものぞけます）。WPA2／WPA3 にしてください" -f $Wifi.SSID) }) }
        elseif ($Wifi.Auth -match 'WEP' -or $Wifi.Enc -match 'WEP') { [void]$items.Add(@{ Level = '高'; Line = ("・Wi-Fi「{0}」：WEP は数分で破られます。WPA2／WPA3 にしてください" -f $Wifi.SSID) }) }
        elseif ($Wifi.Enc -match 'TKIP' -or ($Wifi.Auth -match 'WPA' -and $Wifi.Auth -notmatch 'WPA2|WPA3')) { [void]$items.Add(@{ Level = '中'; Line = ("・Wi-Fi「{0}」：古い暗号（WPA／TKIP）です。WPA2（AES）以上に" -f $Wifi.SSID) }) }
    }
    foreach ($lv in @(@('高', '■ 高（すぐ対処したい）'), @('中', '■ 中（できれば対処）'), @('注意', '■ 注意（設定を確認）'))) {
        $hit = @($items | Where-Object { $_.Level -eq $lv[0] })
        [void]$L.Add("")
        [void]$L.Add(("{0}　{1} 件" -f $lv[1], $hit.Count))
        foreach ($h in $hit) { [void]$L.Add($h.Line) }
        if (-not $hit.Count) { [void]$L.Add("・なし") }
    }
    [void]$L.Add("")
    [void]$L.Add("※ 同じネットワークの中から、開いている窓口（ポート）と答え方を見ただけの簡易チェックです。パスワードを試すような調べ方はしていません。")
    [void]$L.Add("※ インターネット側から見えるか（ルーターのポート開放など）は調べていません。Wi-Fi の暗号は「Wi-Fi」タブで調べたときだけ入ります。")
    return ($L -join "`r`n")
}

# 文を見せる小さな画面（コピー・保存つき）
function Show-NetTextDialog($Owner, [string]$Title, [string]$Text, [string]$FileBase) {
    $d = New-Object System.Windows.Forms.Form
    $d.Text = $Title; $d.ClientSize = New-Object System.Drawing.Size(760, 540); $d.StartPosition = 'CenterParent'
    $d.Font = New-Object System.Drawing.Font("Yu Gothic UI", 9.5); $d.MinimizeBox = $false
    $tb = New-Object System.Windows.Forms.TextBox
    $tb.Multiline = $true; $tb.ReadOnly = $true; $tb.ScrollBars = 'Vertical'; $tb.BackColor = [System.Drawing.Color]::White
    $tb.Location = New-Object System.Drawing.Point(12, 12); $tb.Size = New-Object System.Drawing.Size(736, 474)
    $tb.Anchor = 'Top, Bottom, Left, Right'; $tb.Text = $Text
    $d.Controls.Add($tb)
    $b1 = New-Object System.Windows.Forms.Button; $b1.Text = 'コピー'; $b1.Location = New-Object System.Drawing.Point(12, 496); $b1.Size = New-Object System.Drawing.Size(110, 32); $b1.Anchor = 'Bottom, Left'
    $b2 = New-Object System.Windows.Forms.Button; $b2.Text = 'テキストで保存'; $b2.Location = New-Object System.Drawing.Point(128, 496); $b2.Size = New-Object System.Drawing.Size(130, 32); $b2.Anchor = 'Bottom, Left'
    $b3 = New-Object System.Windows.Forms.Button; $b3.Text = '閉じる'; $b3.Location = New-Object System.Drawing.Point(648, 496); $b3.Size = New-Object System.Drawing.Size(100, 32); $b3.Anchor = 'Bottom, Right'
    $b1.Add_Click({ try { [System.Windows.Forms.Clipboard]::SetText($tb.Text) } catch {} })
    $b2.Add_Click({
        $sd = New-Object System.Windows.Forms.SaveFileDialog
        $sd.Filter = "テキスト (*.txt)|*.txt"
        $sd.FileName = "{0}_{1}_{2}.txt" -f $FileBase, $env:COMPUTERNAME, (Get-Date -Format 'yyyyMMdd_HHmm')
        try { $sd.InitialDirectory = $script:LogDir } catch {}
        if ($sd.ShowDialog($d) -ne [System.Windows.Forms.DialogResult]::OK) { return }
        try { [System.IO.File]::WriteAllText($sd.FileName, $tb.Text, (New-Object System.Text.UTF8Encoding $true)) } catch { [System.Windows.Forms.MessageBox]::Show($d, "保存できませんでした：" + $_.Exception.Message) | Out-Null }
    })
    $b3.Add_Click({ $d.Close() })
    $d.Controls.AddRange(@($b1, $b2, $b3))
    $d.Add_Shown({ $tb.SelectionStart = 0; $tb.SelectionLength = 0 })
    [void]$d.ShowDialog($Owner)
    $d.Dispose()
}

# ----- v1.18.0：Wi-Fi の電波診断（Windows 標準の netsh の結果を読む） -----
function Invoke-Netsh([string]$Arguments) {
    try {
        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName = Join-Path $env:SystemRoot 'System32\netsh.exe'
        $psi.Arguments = $Arguments
        $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true
        $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true
        try { $psi.StandardOutputEncoding = [System.Text.Encoding]::GetEncoding([System.Globalization.CultureInfo]::CurrentCulture.TextInfo.OEMCodePage) } catch {}
        $p = [System.Diagnostics.Process]::Start($psi)
        $out = $p.StandardOutput.ReadToEnd()
        [void]$p.WaitForExit(10000)
        return [string]$out
    } catch { return '' }
}
# 「netsh wlan show networks mode=bssid」の結果を、アクセスポイント（BSSID）ごとにする。見出しは言語で変わるので、値の形で見分ける
function Read-WlanNetworks([string]$Text) {
    $list = New-Object System.Collections.ArrayList
    $cur = $null; $ssid = ''; $auth = ''; $enc = ''
    foreach ($line in ($Text -split "`r?`n")) {
        if ($line -match '^SSID \d+\s*:\s*(.*)$') { $ssid = $Matches[1].Trim(); $auth = ''; $enc = ''; $cur = $null; continue }
        if ($line -match '^\s+BSSID \d+\s*:\s*([0-9a-fA-F]{2}(:[0-9a-fA-F]{2}){5})') {
            $cur = @{ SSID = $ssid; Auth = $auth; Enc = $enc; Bssid = $Matches[1].ToUpper(); Signal = 0; Channel = 0; Band = ''; Radio = '' }
            [void]$list.Add($cur); continue
        }
        if ($line -notmatch '^\s+(.+?)\s*:\s*(.+?)\s*$') { continue }
        $k = $Matches[1]; $v = $Matches[2]
        if (-not $cur) {
            if (-not $auth -and $v -match 'WPA|WEP|Open|オープン|開く|개방|SAE|OWE') { $auth = $v }
            elseif ($auth -and -not $enc -and $v -match 'CCMP|TKIP|GCMP|WEP|なし|None|없음') { $enc = $v }
            continue
        }
        if ($v -match '^(\d+)\s*%$') { $cur.Signal = [int]$Matches[1] }
        elseif ($v -match '802\.11') { $cur.Radio = $v }
        elseif ($v -match '^(\d(\.\d)?)\s*GHz$') { $cur.Band = $Matches[1] + ' GHz' }
        elseif ($k -match 'チャネル|チャンネル|Channel|채널|Kanal|Canal' -and $k -notmatch '使用率|Utili|利用|사용' -and $v -match '^\d+$') { $cur.Channel = [int]$v }
    }
    foreach ($c in $list) { if (-not $c.Band -and $c.Channel) { $c.Band = if ($c.Channel -le 14) { '2.4 GHz' } else { '5 GHz' } } }
    return ,$list.ToArray()
}
# 「netsh wlan show interfaces」から、今つないでいる Wi-Fi
function Read-WlanInterface([string]$Text) {
    $cur = $null
    foreach ($line in ($Text -split "`r?`n")) {
        if ($line -notmatch '^\s+(.+?)\s*:\s*(.*?)\s*$') { continue }
        $k = $Matches[1]; $v = $Matches[2]
        if ($k -match '^SSID$') { if ($cur -and $cur.SSID) { break }; if (-not $cur) { $cur = @{ SSID = ''; Bssid = ''; Signal = 0; Channel = 0; Band = ''; Radio = ''; Auth = ''; Enc = ''; Rx = ''; Tx = '' } }; $cur.SSID = $v; continue }
        if (-not $cur) { continue }
        if ($k -match 'BSSID' -and $v -match '^([0-9a-fA-F]{2}(:[0-9a-fA-F]{2}){5})') { $cur.Bssid = $Matches[1].ToUpper() }
        elseif ($v -match '^(\d+)\s*%$') { $cur.Signal = [int]$Matches[1] }
        elseif ($v -match '802\.11') { $cur.Radio = $v }
        elseif ($v -match '^(\d(\.\d)?)\s*GHz$') { $cur.Band = $Matches[1] + ' GHz' }
        elseif ($k -match 'チャネル|チャンネル|Channel|채널' -and $v -match '^\d+$') { $cur.Channel = [int]$v }
        elseif ($k -match '受信|Receive|수신' -and $v -match '^[\d.]+$') { $cur.Rx = $v }
        elseif ($k -match '送信|Transmit|송신' -and $v -match '^[\d.]+$') { $cur.Tx = $v }
        elseif (-not $cur.Auth -and $v -match 'WPA|WEP|Open|オープン|開く|개방') { $cur.Auth = $v }
        elseif ($cur.Auth -and -not $cur.Enc -and $v -match 'CCMP|TKIP|GCMP|WEP|なし|None') { $cur.Enc = $v }
    }
    if ($cur -and $cur.SSID) {
        if (-not $cur.Band -and $cur.Channel) { $cur.Band = if ($cur.Channel -le 14) { '2.4 GHz' } else { '5 GHz' } }
        return $cur
    }
    return $null
}
# 2.4GHz のチャネルの混み具合（まわりの電波の強さで重みをつける。隣のチャネルも半分くらい邪魔になる）
function Get-WifiChannelScore($List, [int]$Ch, [string]$MyBssid) {
    $s = 0.0
    foreach ($a in $List) {
        if (-not $a.Channel -or $a.Channel -gt 14 -or $a.Bssid -eq $MyBssid) { continue }
        $dist = [Math]::Abs($a.Channel - $Ch)
        if ($dist -ge 5) { continue }
        $s += ($a.Signal / 100.0) * (1 - $dist / 5.0)
    }
    return $s
}
function Get-WifiAdvice($Cur, $List) {
    $r = @{ Now = ''; Lines = (New-Object System.Collections.ArrayList); Rec = 0; Bad = $false }
    $n24 = @($List | Where-Object { $_.Channel -and $_.Channel -le 14 }).Count
    $n5 = @($List | Where-Object { $_.Channel -gt 14 }).Count
    $best = 1; $bestS = 1e9
    foreach ($c in @(1, 6, 11)) { $sc = Get-WifiChannelScore $List $c $(if ($Cur) { $Cur.Bssid } else { '' }); if ($sc -lt $bestS) { $bestS = $sc; $best = $c } }
    $r.Rec = $best
    if (-not $Cur) {
        $r.Now = "Wi-Fi につながっていません（有線でつないでいるか、Wi-Fi がオフです）"
        [void]$r.Lines.Add(("まわりの Wi-Fi：2.4GHz {0} 台・5GHz {1} 台。2.4GHz で空いているのは ch{2} です。" -f $n24, $n5, $best))
        return $r
    }
    $rate = if ($Cur.Rx -or $Cur.Tx) { "・受信 {0} / 送信 {1} Mbps" -f $(if ($Cur.Rx) { $Cur.Rx } else { '-' }), $(if ($Cur.Tx) { $Cur.Tx } else { '-' }) } else { '' }
    $r.Now = "接続中：{0}（{1}・ch{2}・信号 {3}%{4}・{5}）" -f $Cur.SSID, $Cur.Band, $Cur.Channel, $Cur.Signal, $rate, $(if ($Cur.Radio) { $Cur.Radio } else { '-' })
    if ($Cur.Signal -ge 70) { [void]$r.Lines.Add("電波は強いです。") }
    elseif ($Cur.Signal -ge 50) { [void]$r.Lines.Add("電波はふつうです。離れた場所や壁の向こうでは遅くなることがあります。") }
    else { $r.Bad = $true; [void]$r.Lines.Add("電波が弱いです。アクセスポイントに近づく・高い所に置く・中継器やアクセスポイントの追加を考えてください。") }
    if ($Cur.Auth -match 'オープン|Open|開く|개방' -and $Cur.Auth -notmatch 'WPA') { $r.Bad = $true; [void]$r.Lines.Add("暗号化されていません（通信をだれでものぞけます）。WPA2／WPA3 にしてください。") }
    elseif ($Cur.Auth -match 'WEP' -or $Cur.Enc -match 'WEP') { $r.Bad = $true; [void]$r.Lines.Add("WEP は数分で破られます。WPA2／WPA3 にしてください。") }
    elseif ($Cur.Enc -match 'TKIP') { [void]$r.Lines.Add("古い暗号（TKIP）です。AES（CCMP）にすると安全で速くなります。") }
    if ($Cur.Channel -and $Cur.Channel -le 14) {
        $mine = Get-WifiChannelScore $List $Cur.Channel $Cur.Bssid
        $near = @($List | Where-Object { $_.Channel -and $_.Channel -le 14 -and $_.Bssid -ne $Cur.Bssid -and [Math]::Abs($_.Channel - $Cur.Channel) -lt 5 }).Count
        if ($best -ne $Cur.Channel -and $mine -gt $bestS + 0.5) { [void]$r.Lines.Add(("今の ch{0} のまわりに Wi-Fi が {1} 台あり混んでいます。アクセスポイントのチャネルを ch{2} に変えると良くなるかもしれません。" -f $Cur.Channel, $near, $best)) }
        else { [void]$r.Lines.Add(("今の ch{0} は、まわりと比べて混んでいません（まわりに {1} 台）。" -f $Cur.Channel, $near)) }
        if (@($List | Where-Object { $_.SSID -eq $Cur.SSID -and $_.Channel -gt 14 }).Count) { [void]$r.Lines.Add("この SSID は 5GHz でも出ています。5GHz のほうが速く、混みにくいです（壁には少し弱い）。") }
    } elseif ($Cur.Channel) {
        $same = @($List | Where-Object { $_.Channel -eq $Cur.Channel -and $_.Bssid -ne $Cur.Bssid }).Count
        if ($same -ge 3) { [void]$r.Lines.Add(("5GHz の ch{0} に、ほかの Wi-Fi が {1} 台あります。遅いときはチャネルを変えてみてください。" -f $Cur.Channel, $same)) }
        else { [void]$r.Lines.Add(("5GHz の ch{0}。同じチャネルのほかの Wi-Fi は {1} 台で、混んでいません。" -f $Cur.Channel, $same)) }
    }
    [void]$r.Lines.Add(("まわりの Wi-Fi：2.4GHz {0} 台・5GHz {1} 台。" -f $n24, $n5))
    return $r
}
# チャネルごとの Wi-Fi の数の図（青＝今つないでいるチャネル、緑の番号＝2.4GHz のおすすめ）
function Draw-WifiChart($List, $Cur, [int]$Rec, [int]$W, [int]$H) {
    $bmp = New-Object System.Drawing.Bitmap $W, $H
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    try {
        $g.Clear([System.Drawing.Color]::White)
        $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::ClearTypeGridFit
        $f8 = New-Object System.Drawing.Font("Yu Gothic UI", 8)
        $fb = New-Object System.Drawing.Font("Yu Gothic UI", 8.5, [System.Drawing.FontStyle]::Bold)
        $gray = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(160, 170, 180))
        $blue = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(30, 110, 200))
        $green = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(46, 125, 50))
        $c24 = @{}; $c5 = @{}
        foreach ($a in $List) {
            if (-not $a.Channel) { continue }
            if ($a.Channel -le 14) { $c24[[int]$a.Channel] = 1 + [int]$c24[[int]$a.Channel] } else { $c5[[int]$a.Channel] = 1 + [int]$c5[[int]$a.Channel] }
        }
        $max = 1
        foreach ($v in (@($c24.Values) + @($c5.Values))) { if ($v -gt $max) { $max = $v } }
        $top = 34; $base = $H - 18; $hh = $base - $top
        $g.DrawString('2.4GHz のチャネル（数字＝そのチャネルの Wi-Fi の数）', $fb, [System.Drawing.Brushes]::Black, 8, 2)
        $g.DrawString('5GHz のチャネル', $fb, [System.Drawing.Brushes]::Black, 440, 2)
        $g.DrawString('青＝今つないでいるチャネル　緑の番号＝2.4GHz のおすすめ', $f8, [System.Drawing.Brushes]::DimGray, 8, 17)
        $bw = 24
        for ($ch = 1; $ch -le 13; $ch++) {
            $x = 10 + ($ch - 1) * ($bw + 6)
            $n = [int]$c24[$ch]
            $h = [int]($hh * $n / $max)
            $br = if ($Cur -and $Cur.Channel -eq $ch) { $blue } else { $gray }
            if ($n) { $g.FillRectangle($br, $x, $base - $h, $bw, $h); $g.DrawString([string]$n, $f8, [System.Drawing.Brushes]::Black, ($x + 7), [Math]::Max($top - 2, $base - $h - 14)) }
            $lb = if ($ch -eq $Rec) { $green } else { [System.Drawing.Brushes]::DimGray }
            $g.DrawString([string]$ch, $(if ($ch -eq $Rec) { $fb } else { $f8 }), $lb, ($x + 5), ($base + 1))
        }
        $keys = @($c5.Keys | Sort-Object)
        if ($keys.Count -gt 16) { $keys = @($keys | Sort-Object { -$c5[$_] } | Select-Object -First 16 | Sort-Object) }
        if (-not $keys.Count) { $g.DrawString('5GHz の Wi-Fi は見つかりません', $f8, [System.Drawing.Brushes]::DimGray, 440, ($top + 20)) }
        for ($i = 0; $i -lt $keys.Count; $i++) {
            $ch = [int]$keys[$i]
            $x = 442 + $i * ($bw + 2)
            $n = [int]$c5[$ch]
            $h = [int]($hh * $n / $max)
            $br = if ($Cur -and $Cur.Channel -eq $ch) { $blue } else { $gray }
            $g.FillRectangle($br, $x, $base - $h, $bw - 2, $h)
            $g.DrawString([string]$n, $f8, [System.Drawing.Brushes]::Black, ($x + 6), [Math]::Max($top - 2, $base - $h - 14))
            $g.DrawString([string]$ch, $f8, [System.Drawing.Brushes]::DimGray, ($x - 1), ($base + 1))
        }
        $f8.Dispose(); $fb.Dispose(); $gray.Dispose(); $blue.Dispose(); $green.Dispose()
    } finally { $g.Dispose() }
    return $bmp
}

# ----- v1.18.0：途切れの記録の図（1秒ごとの ping の結果。緑＝届いた、橙＝遅い（200ms 以上）、赤＝届かない） -----
function Draw-OutageGraph($Times, $Gw, $Inet, [int]$W, [int]$H) {
    $bmp = New-Object System.Drawing.Bitmap $W, $H
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    try {
        $g.Clear([System.Drawing.Color]::White)
        $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::ClearTypeGridFit
        $f8 = New-Object System.Drawing.Font("Yu Gothic UI", 8)
        $f9 = New-Object System.Drawing.Font("Yu Gothic UI", 9, [System.Drawing.FontStyle]::Bold)
        $lx = 96; $pw = $W - $lx - 10
        $g.DrawString('ルーター', $f9, [System.Drawing.Brushes]::Black, 6, 8)
        $g.DrawString('インターネット', $f9, [System.Drawing.Brushes]::Black, 6, 36)
        $g.DrawString('遅れ（ms）', $f9, [System.Drawing.Brushes]::Black, 6, 70)
        $n = $Times.Count
        if ($n -eq 0) {
            $g.DrawString('「記録を始める」を押すと、ここに 1 秒ごとの結果が出ます（緑＝届いた　橙＝遅い　赤＝届かない）', $f8, [System.Drawing.Brushes]::DimGray, $lx, 40)
        } else {
            $per = [int][Math]::Max(1, [Math]::Ceiling($n / $pw))
            $cols = [int][Math]::Ceiling($n / $per)
            $cw = [int][Math]::Max(1, [Math]::Min(6, [Math]::Floor($pw / $cols)))
            $bOk = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(67, 160, 71))
            $bSlow = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(230, 150, 0))
            $bBad = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(211, 47, 47))
            $bNone = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(225, 228, 232))
            $yTop = 66; $yBot = $H - 22; $full = 200.0
            $pts = New-Object 'System.Collections.Generic.List[System.Drawing.PointF]'
            $gridPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(230, 233, 237)), 1
            $g.DrawLine($gridPen, $lx, $yTop, $lx + $pw, $yTop); $g.DrawLine($gridPen, $lx, $yBot, $lx + $pw, $yBot)
            $g.DrawString('200', $f8, [System.Drawing.Brushes]::DimGray, ($lx - 26), ($yTop - 6)); $g.DrawString('0', $f8, [System.Drawing.Brushes]::DimGray, ($lx - 14), ($yBot - 8))
            for ($c = 0; $c -lt $cols; $c++) {
                $i0 = $c * $per; $i1 = [Math]::Min($n, $i0 + $per) - 1
                $x = $lx + $c * $cw
                $row = 0
                foreach ($arr in @($Gw, $Inet)) {
                    $state = 0; $any = $false
                    for ($i = $i0; $i -le $i1; $i++) {
                        $v = $arr[$i]
                        if ($v -eq -2) { continue }
                        $any = $true
                        if ($v -eq -1) { $state = 3; break }
                        if ($v -ge 200 -and $state -lt 2) { $state = 2 }
                        elseif ($state -lt 1) { $state = 1 }
                    }
                    $br = if (-not $any) { $bNone } elseif ($state -eq 3) { $bBad } elseif ($state -eq 2) { $bSlow } else { $bOk }
                    $g.FillRectangle($br, $x, (6 + $row * 28), $cw, 20)
                    $row++
                }
                $sum = 0; $cnt = 0
                for ($i = $i0; $i -le $i1; $i++) { $v = $Inet[$i]; if ($v -ge 0) { $sum += $v; $cnt++ } }
                if ($cnt) { $ms = [Math]::Min($full, $sum / $cnt); $pts.Add((New-Object System.Drawing.PointF ([float]($x + $cw / 2)), ([float]($yBot - ($yBot - $yTop) * $ms / $full)))) }
            }
            if ($pts.Count -ge 2) {
                $pen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(30, 110, 200)), 1.5
                $g.DrawLines($pen, $pts.ToArray()); $pen.Dispose()
            }
            $g.DrawString(("{0:HH:mm:ss}" -f $Times[0]), $f8, [System.Drawing.Brushes]::DimGray, $lx, ($H - 18))
            $endX = [Math]::Min($lx + $cols * $cw, $lx + $pw) - 46
            $g.DrawString(("{0:HH:mm:ss}" -f $Times[$n - 1]), $f8, [System.Drawing.Brushes]::DimGray, ([float][Math]::Max($lx + 60, $endX)), ($H - 18))
            $bOk.Dispose(); $bSlow.Dispose(); $bBad.Dispose(); $bNone.Dispose(); $gridPen.Dispose()
        }
        $f8.Dispose(); $f9.Dispose()
    } finally { $g.Dispose() }
    return $bmp
}

# ----- v1.18.0：週に1回の自動スキャン（バックグラウンド実行のときに呼ぶ。画面は出さない） -----
function Invoke-WeeklyNetScan {
    param([hashtable]$Config, [scriptblock]$Status)
    $last = [datetime]::MinValue
    try { if ([string]$Config.NetScanLastAuto) { $last = [datetime]::Parse([string]$Config.NetScanLastAuto) } } catch {}
    if (((Get-Date) - $last).TotalDays -lt 7) { return }
    if ($Status) { & $Status "ネットワークの定期スキャン（週1回）を始めます" "Info" }
    $r = ''
    try { $r = [string](Show-NetworkToolForm -Auto) } catch { $r = "エラー：" + $_.Exception.Message }
    Set-ConfigValues -Config $Config -Values @{ NetScanLastAuto = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') }
    if ($Status) { & $Status ("ネットワークの定期スキャン：" + $(if ($r) { $r } else { '終わりました' })) "Info" }
}

function Show-NetworkToolForm {
    param([switch]$Auto)   # v1.18.0：-Auto … 画面を出さずに機器スキャンだけして台帳へ送り、閉じる（週1回の自動スキャン）
    $nets = @(Get-LocalNetworks)
    $clrOk = [System.Drawing.Color]::FromArgb(46, 125, 50)
    $clrWarnC = [System.Drawing.Color]::FromArgb(200, 110, 0)
    $clrNg = [System.Drawing.Color]::Firebrick
    $clrNote = [System.Drawing.Color]::FromArgb(110, 118, 126)
    $fontB = New-Object System.Drawing.Font("Yu Gothic UI", 10, [System.Drawing.FontStyle]::Bold)

    # ----- 非同期の仕事を回す仕組み（キュー → 実行中 → 終わったら Done） -----
    $NS = @{
        Queue = New-Object System.Collections.Queue; Running = New-Object System.Collections.ArrayList
        Max = 250; AfterIdle = $null; Stop = $false; Devices = @{}; Busy = ''; Done = 0; Total = 0
        Tests = @{}; P = $null; Net = $null; SendSoon = $false; Sent = $false
        Timers = New-Object System.Collections.ArrayList; Udp = @{}; Lo = 0; Hi = 0; PingLeft = 0; PhaseText = ''; StartedAt = (Get-Date)
        SortCol = 0; SortDesc = $false; MapBmp = $null; NbPacket = (New-NbStatPacket); SnmpPacket = (New-SnmpPacket)
        Auto = [bool]$Auto; AutoStart = (Get-Date); AutoResult = ''; Targets = @(); Conflicts = @(); WifiCur = $null; LastStopped = $false
    }
    function Get-TaskResult($j) {
        if ($j.TimedOut -or $j.Failed -or -not $j.Task) { return $null }
        if ([string]$j.Task.Status -ne 'RanToCompletion') { return $null }
        return $j.Task.Result
    }
    function Complete-NetJob($j) {
        try { & $j.Done $j } catch {}
        Close-NetJobObject $j
    }
    # 使い終わった Ping / TcpClient / WebClient を片付ける（TcpClient は古い .NET だと Dispose が見えないので Close）
    function Close-NetJobObject($j) {
        if (-not $j.Obj) { return }
        try { $j.Obj.Dispose() } catch { try { $j.Obj.Close() } catch {} }
    }
    function New-PingJob([string]$Ip, [int]$TimeoutMs, [scriptblock]$Done) {
        return @{
            Ip = $Ip; PingTimeout = $TimeoutMs; Timeout = ($TimeoutMs + 2500); Done = $Done
            Start = { param($j) $j.Obj = New-Object System.Net.NetworkInformation.Ping; $j.Obj.SendPingAsync($j.Ip, [int]$j.PingTimeout) }
            Abort = { param($j) try { $j.Obj.SendAsyncCancel() } catch {} }
        }
    }
    function New-PortJob([string]$Ip, [int]$Port, [scriptblock]$Done) {
        return @{
            Ip = $Ip; Port = $Port; Timeout = 900; Done = $Done
            Start = { param($j) $j.Obj = New-Object System.Net.Sockets.TcpClient; $j.Obj.ConnectAsync($j.Ip, [int]$j.Port) }
            Abort = { param($j) try { $j.Obj.Close() } catch {} }
        }
    }
    function New-HttpJob([string]$Url, [int]$TimeoutMs, [scriptblock]$Done) {
        return @{
            Url = $Url; Timeout = $TimeoutMs; Done = $Done
            Start = {
                param($j)
                $j.Obj = New-Object System.Net.WebClient
                $j.Obj.Headers.Add('User-Agent', 'Mozilla/5.0 (Windows NT 10.0) PCInfoTool')
                $j.Obj.DownloadDataTaskAsync([uri]$j.Url)
            }
            Abort = { param($j) try { $j.Obj.CancelAsync() } catch {} }
        }
    }
    function Add-NetJob($J) { $NS.Queue.Enqueue($J) }
    function Stop-NetJobs {
        $NS.Queue.Clear()
        foreach ($j in @($NS.Running)) { try { if ($j.Abort) { & $j.Abort $j } } catch {}; Close-NetJobObject $j }
        $NS.Running.Clear()
        $NS.AfterIdle = $null
    }

    $f = New-Object System.Windows.Forms.Form
    $f.Text = "ネットワーク診断"
    $f.ClientSize = New-Object System.Drawing.Size(900, 640)
    $f.StartPosition = "CenterScreen"
    $f.FormBorderStyle = "FixedDialog"
    $f.MaximizeBox = $false
    $f.MinimizeBox = $false
    $f.Font = New-Object System.Drawing.Font("Yu Gothic UI", 9)
    if ($script:MainForm -and -not $script:MainForm.IsDisposed) { $f.Owner = $script:MainForm }
    if ($Auto) { $f.ShowInTaskbar = $false; $f.Opacity = 0; $f.StartPosition = 'Manual'; $f.Location = New-Object System.Drawing.Point(-3000, -3000) }

    # ----- 上：どのネットワークを調べるか -----
    $lblNet = New-Object System.Windows.Forms.Label
    $lblNet.Text = "ネットワーク："
    $lblNet.Location = New-Object System.Drawing.Point(12, 15)
    $lblNet.Size = New-Object System.Drawing.Size(84, 20)
    $f.Controls.Add($lblNet)
    $cmbNet = New-Object System.Windows.Forms.ComboBox
    $cmbNet.DropDownStyle = "DropDownList"
    $cmbNet.Location = New-Object System.Drawing.Point(98, 12)
    $cmbNet.Size = New-Object System.Drawing.Size(790, 24)
    foreach ($n in $nets) {
        $kind = if ($n.Wireless) { "Wi-Fi" } else { "有線" }
        [void]$cmbNet.Items.Add(("{0}（{1}）  {2}/{3}" -f $n.Name, $kind, $n.IP, $n.Prefix) + $(if ($n.Virtual) { "  ※仮想・VPN" } else { "" }))
    }
    $f.Controls.Add($cmbNet)
    $lblNetInfo = New-Object System.Windows.Forms.Label
    $lblNetInfo.ForeColor = $clrNote
    $lblNetInfo.Location = New-Object System.Drawing.Point(98, 40)
    $lblNetInfo.Size = New-Object System.Drawing.Size(790, 20)
    $f.Controls.Add($lblNetInfo)

    $tabs = New-Object System.Windows.Forms.TabControl
    $tabs.Location = New-Object System.Drawing.Point(8, 66)
    $tabs.Size = New-Object System.Drawing.Size(884, 528)
    $tabs.Padding = New-Object System.Drawing.Point(12, 5)
    $f.Controls.Add($tabs)
    $pgTest = New-Object System.Windows.Forms.TabPage; $pgTest.Text = "ネットワークテスト"; $pgTest.UseVisualStyleBackColor = $true
    $pgScan = New-Object System.Windows.Forms.TabPage; $pgScan.Text = "機器スキャン"; $pgScan.UseVisualStyleBackColor = $true
    $pgMap = New-Object System.Windows.Forms.TabPage; $pgMap.Text = "ネットワーク図"; $pgMap.UseVisualStyleBackColor = $true
    $pgWifi = New-Object System.Windows.Forms.TabPage; $pgWifi.Text = "Wi-Fi"; $pgWifi.UseVisualStyleBackColor = $true
    $pgOut = New-Object System.Windows.Forms.TabPage; $pgOut.Text = "途切れの記録"; $pgOut.UseVisualStyleBackColor = $true
    [void]$tabs.TabPages.Add($pgTest); [void]$tabs.TabPages.Add($pgScan); [void]$tabs.TabPages.Add($pgMap); [void]$tabs.TabPages.Add($pgWifi); [void]$tabs.TabPages.Add($pgOut)

    function New-Btn([string]$Text, [int]$X, [int]$Y, [int]$W = 120) {
        $b = New-FlatButton $Text $W 30
        $b.Location = New-Object System.Drawing.Point($X, $Y)
        return $b
    }
    function New-ListView([int]$X, [int]$Y, [int]$W, [int]$H, $Cols) {
        $lv = New-Object System.Windows.Forms.ListView
        $lv.View = "Details"; $lv.FullRowSelect = $true; $lv.GridLines = $true; $lv.HideSelection = $false
        $lv.Location = New-Object System.Drawing.Point($X, $Y)
        $lv.Size = New-Object System.Drawing.Size($W, $H)
        foreach ($c in $Cols) { [void]$lv.Columns.Add($c[0], $c[1]) }
        return $lv
    }

    # ===== タブ1：ネットワークテスト =====
    $btnTest = New-Btn "テスト開始" 12 12 120
    $btnTest.BackColor = [System.Drawing.Color]::FromArgb(30, 110, 200); $btnTest.ForeColor = [System.Drawing.Color]::White
    $pgTest.Controls.Add($btnTest)
    $lblVerdict = New-Object System.Windows.Forms.Label
    $lblVerdict.Text = "「テスト開始」を押すと、ルーター → インターネット → 名前解決 → Web → PC管理 の順に届くかを調べます。"
    $lblVerdict.Font = $fontB
    $lblVerdict.Location = New-Object System.Drawing.Point(144, 10)
    $lblVerdict.Size = New-Object System.Drawing.Size(716, 44)
    $pgTest.Controls.Add($lblVerdict)
    $lvTest = New-ListView 12 60 852 214 @(@('項目', 230), @('結果', 230), @('詳細', 370))
    $pgTest.Controls.Add($lvTest)

    $lblPing = New-Object System.Windows.Forms.Label
    $lblPing.Text = "ping を送る　相手（IPアドレスか名前）"
    $lblPing.Location = New-Object System.Drawing.Point(12, 290)
    $lblPing.Size = New-Object System.Drawing.Size(240, 20)
    $pgTest.Controls.Add($lblPing)
    $txtPing = New-Object System.Windows.Forms.TextBox
    $txtPing.Location = New-Object System.Drawing.Point(252, 287)
    $txtPing.Size = New-Object System.Drawing.Size(200, 24)
    $pgTest.Controls.Add($txtPing)
    $lblCount = New-Object System.Windows.Forms.Label
    $lblCount.Text = "回数（0で連続）"
    $lblCount.Location = New-Object System.Drawing.Point(464, 290)
    $lblCount.Size = New-Object System.Drawing.Size(100, 20)
    $pgTest.Controls.Add($lblCount)
    $numCount = New-Object System.Windows.Forms.NumericUpDown
    $numCount.Location = New-Object System.Drawing.Point(566, 287)
    $numCount.Size = New-Object System.Drawing.Size(60, 24)
    $numCount.Minimum = 0; $numCount.Maximum = 1000; $numCount.Value = 10
    $pgTest.Controls.Add($numCount)
    $btnPing = New-Btn "送る" 640 284 100; $pgTest.Controls.Add($btnPing)
    $btnPingStop = New-Btn "止める" 746 284 100; $btnPingStop.Enabled = $false; $pgTest.Controls.Add($btnPingStop)
    $txtPingOut = New-Object System.Windows.Forms.TextBox
    $txtPingOut.Multiline = $true; $txtPingOut.ReadOnly = $true; $txtPingOut.ScrollBars = "Vertical"
    $txtPingOut.BackColor = [System.Drawing.Color]::White
    $txtPingOut.Font = New-Object System.Drawing.Font("Consolas", 9)
    $txtPingOut.Location = New-Object System.Drawing.Point(12, 320)
    $txtPingOut.Size = New-Object System.Drawing.Size(852, 132)
    $pgTest.Controls.Add($txtPingOut)
    $btnCopyTest = New-Btn "結果をコピー" 12 460 120; $pgTest.Controls.Add($btnCopyTest)

    # ===== タブ2：機器スキャン（v1.17.0 で並びを見直し） =====
    $btnScan = New-Btn "スキャン開始" 12 12 120
    $btnScan.BackColor = [System.Drawing.Color]::FromArgb(30, 110, 200); $btnScan.ForeColor = [System.Drawing.Color]::White
    $pgScan.Controls.Add($btnScan)
    $btnScanStop = New-Btn "止める" 138 12 80; $btnScanStop.Enabled = $false; $pgScan.Controls.Add($btnScanStop)
    $lblFilter = New-Object System.Windows.Forms.Label
    $lblFilter.Text = "表示"
    $lblFilter.Location = New-Object System.Drawing.Point(232, 18)
    $lblFilter.Size = New-Object System.Drawing.Size(36, 20)
    $pgScan.Controls.Add($lblFilter)
    $cmbFilter = New-Object System.Windows.Forms.ComboBox
    $cmbFilter.DropDownStyle = "DropDownList"
    $cmbFilter.Location = New-Object System.Drawing.Point(268, 15)
    $cmbFilter.Size = New-Object System.Drawing.Size(250, 24)
    foreach ($x in @("すべての機器", "ネットワーク機器だけ（PC・スマホを隠す）", "PC・Mac だけ")) { [void]$cmbFilter.Items.Add($x) }
    $cmbFilter.SelectedIndex = 0
    $pgScan.Controls.Add($cmbFilter)
    $lblScan = New-Object System.Windows.Forms.Label
    $lblScan.Location = New-Object System.Drawing.Point(530, 18)
    $lblScan.Size = New-Object System.Drawing.Size(334, 20)
    $lblScan.ForeColor = $clrNote
    $lblScan.Text = "「スキャン開始」で、このネットワークの機器を探します（10秒ほど）"
    $pgScan.Controls.Add($lblScan)
    $pbScan = New-Object System.Windows.Forms.ProgressBar
    $pbScan.Location = New-Object System.Drawing.Point(12, 48)
    $pbScan.Size = New-Object System.Drawing.Size(852, 8)
    $pgScan.Controls.Add($pbScan)
    $lvScan = New-ListView 12 62 852 226 @(@('種類', 150), @('IPアドレス', 100), @('名前（PC名など）', 150), @('メーカー・機種', 230), @('MACアドレス', 118), @('ポート', 64), @('応答', 38))
    $pgScan.Controls.Add($lvScan)
    $txtDetail = New-Object System.Windows.Forms.TextBox
    $txtDetail.Multiline = $true; $txtDetail.ReadOnly = $true; $txtDetail.ScrollBars = "Vertical"
    $txtDetail.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
    $txtDetail.Location = New-Object System.Drawing.Point(12, 294)
    $txtDetail.Size = New-Object System.Drawing.Size(852, 76)
    $txtDetail.Text = "行を選ぶと、ここにその機器の詳しい情報と「なぜその種類と判定したか」が出ます。ダブルクリックで管理画面（Web）を開きます。"
    $pgScan.Controls.Add($txtDetail)
    # v1.16.0：PC管理の「ネットワーク機器台帳」へ送る
    $chkAutoSend = New-Object System.Windows.Forms.CheckBox
    $chkAutoSend.Text = "終わったら PC管理の台帳へ送る"
    $chkAutoSend.Checked = [bool]$script:config.NetScanAutoSend
    $chkAutoSend.Location = New-Object System.Drawing.Point(12, 412)
    $chkAutoSend.Size = New-Object System.Drawing.Size(220, 24)
    $pgScan.Controls.Add($chkAutoSend)
    $btnSendScan = New-Btn "PC管理へ送る" 236 409 116; $btnSendScan.Enabled = $false; $pgScan.Controls.Add($btnSendScan)
    # v1.18.0：選んだ機器への操作と、スキャン全体から分かること（空いている IP・セキュリティ）
    $btnPingSel = New-Btn "選んだ機器へ ping" 12 376 140; $btnPingSel.Enabled = $false; $pgScan.Controls.Add($btnPingSel)
    $btnWebSel = New-Btn "管理画面を開く" 158 376 130; $btnWebSel.Enabled = $false; $pgScan.Controls.Add($btnWebSel)
    $btnFreeIp = New-Btn "空いているIP・重複" 294 376 150; $btnFreeIp.Enabled = $false; $pgScan.Controls.Add($btnFreeIp)
    $btnSecurity = New-Btn "セキュリティ簡易チェック" 450 376 190; $btnSecurity.Enabled = $false; $pgScan.Controls.Add($btnSecurity)
    $btnCsv = New-Btn "CSVで保存" 646 376 100; $btnCsv.Enabled = $false; $pgScan.Controls.Add($btnCsv)
    $btnCopyScan = New-Btn "一覧をコピー" 752 376 112; $btnCopyScan.Enabled = $false; $pgScan.Controls.Add($btnCopyScan)
    $lblSend = New-Object System.Windows.Forms.Label
    $lblSend.ForeColor = $clrNote
    $lblSend.Location = New-Object System.Drawing.Point(12, 446)
    $lblSend.Size = New-Object System.Drawing.Size(852, 20)
    $pgScan.Controls.Add($lblSend)
    $lblScanNote = New-Object System.Windows.Forms.Label
    $lblScanNote.Text = "種類は、名前・機種名・開いているポートなどからの推定です。PC名は NetBIOS、機種は UPnP・mDNS・SNMP（public）・WS-Discovery の答えも使って調べます。"
    $lblScanNote.ForeColor = $clrNote
    $lblScanNote.Location = New-Object System.Drawing.Point(12, 466)
    $lblScanNote.Size = New-Object System.Drawing.Size(852, 30)
    $pgScan.Controls.Add($lblScanNote)

    # ===== タブ3：ネットワーク図（v1.17.0） =====
    $btnMapDraw = New-Btn "図を作り直す" 12 12 130; $btnMapDraw.Enabled = $false; $pgMap.Controls.Add($btnMapDraw)
    $btnMapSave = New-Btn "画像で保存" 148 12 120; $btnMapSave.Enabled = $false; $pgMap.Controls.Add($btnMapSave)
    $btnMapCopy = New-Btn "画像をコピー" 274 12 120; $btnMapCopy.Enabled = $false; $pgMap.Controls.Add($btnMapCopy)
    $lblMap = New-Object System.Windows.Forms.Label
    $lblMap.ForeColor = $clrNote
    $lblMap.Location = New-Object System.Drawing.Point(404, 12)
    $lblMap.Size = New-Object System.Drawing.Size(460, 34)
    $lblMap.Text = "「機器スキャン」が終わると、見つかった機器から幹線図（インターネット → ルーター → スイッチ → 各機器）を自動で描きます。"
    $pgMap.Controls.Add($lblMap)
    $pnlMap = New-Object System.Windows.Forms.Panel
    $pnlMap.Location = New-Object System.Drawing.Point(12, 50)
    $pnlMap.Size = New-Object System.Drawing.Size(852, 410)
    $pnlMap.AutoScroll = $true
    $pnlMap.BorderStyle = "FixedSingle"
    $pnlMap.BackColor = [System.Drawing.Color]::White
    $pgMap.Controls.Add($pnlMap)
    $picMap = New-Object System.Windows.Forms.PictureBox
    $picMap.Location = New-Object System.Drawing.Point(0, 0)
    $picMap.SizeMode = "AutoSize"
    $pnlMap.Controls.Add($picMap)
    $lblMapNote = New-Object System.Windows.Forms.Label
    $lblMapNote.ForeColor = $clrNote
    $lblMapNote.Location = New-Object System.Drawing.Point(12, 466)
    $lblMapNote.Size = New-Object System.Drawing.Size(852, 30)
    $lblMapNote.Text = "どの機器がどのスイッチにつながっているか（配線）は、ネットワークからは分かりません。図は種類ごとの推定の形です。PC管理の台帳から作る幹線図は、レイアウト図の上で手直しできます。"
    $pgMap.Controls.Add($lblMapNote)

    # ===== タブ4：Wi-Fi の電波診断（v1.18.0） =====
    $btnWifi = New-Btn "電波を調べる" 12 12 130
    $btnWifi.BackColor = [System.Drawing.Color]::FromArgb(30, 110, 200); $btnWifi.ForeColor = [System.Drawing.Color]::White
    $pgWifi.Controls.Add($btnWifi)
    $chkWifiAuto = New-Object System.Windows.Forms.CheckBox
    $chkWifiAuto.Text = "10秒ごとに調べ直す（歩きながら電波の強さを見る）"
    $chkWifiAuto.Location = New-Object System.Drawing.Point(152, 16)
    $chkWifiAuto.Size = New-Object System.Drawing.Size(330, 24)
    $pgWifi.Controls.Add($chkWifiAuto)
    $btnWifiLoc = New-Btn "位置情報の設定を開く" 694 12 170; $btnWifiLoc.Visible = $false; $pgWifi.Controls.Add($btnWifiLoc)
    $lblWifiNow = New-Object System.Windows.Forms.Label
    $lblWifiNow.Font = $fontB; $lblWifiNow.ForeColor = $clrNote
    $lblWifiNow.Location = New-Object System.Drawing.Point(12, 48)
    $lblWifiNow.Size = New-Object System.Drawing.Size(852, 24)
    $lblWifiNow.Text = "「電波を調べる」で、今つないでいる Wi-Fi の強さ・チャネルの混み具合・暗号を調べます"
    $pgWifi.Controls.Add($lblWifiNow)
    $lblWifiAdvice = New-Object System.Windows.Forms.Label
    $lblWifiAdvice.Location = New-Object System.Drawing.Point(12, 74)
    $lblWifiAdvice.Size = New-Object System.Drawing.Size(852, 64)
    $pgWifi.Controls.Add($lblWifiAdvice)
    $picWifi = New-Object System.Windows.Forms.PictureBox
    $picWifi.Location = New-Object System.Drawing.Point(12, 140)
    $picWifi.Size = New-Object System.Drawing.Size(852, 130)
    $picWifi.BorderStyle = "FixedSingle"; $picWifi.BackColor = [System.Drawing.Color]::White
    $pgWifi.Controls.Add($picWifi)
    $lvWifi = New-ListView 12 276 852 182 @(@('SSID（Wi-Fi の名前）', 200), @('信号', 54), @('帯域', 64), @('ch', 40), @('規格', 150), @('認証・暗号', 180), @('BSSID', 140))
    $pgWifi.Controls.Add($lvWifi)
    $lblWifiNote = New-Object System.Windows.Forms.Label
    $lblWifiNote.ForeColor = $clrNote
    $lblWifiNote.Location = New-Object System.Drawing.Point(12, 464)
    $lblWifiNote.Size = New-Object System.Drawing.Size(852, 30)
    $lblWifiNote.Text = "Windows の netsh で、このPCに見えている Wi-Fi を調べます（Windows がときどき探し直した結果）。青い行＝今つないでいるアクセスポイント、赤い行＝暗号なし・WEP の Wi-Fi。Windows 11 は「位置情報」がオフだと、まわりの Wi-Fi が出ません。"
    $pgWifi.Controls.Add($lblWifiNote)

    # ===== タブ5：途切れの記録（v1.18.0） =====
    $lblOutGw = New-Object System.Windows.Forms.Label; $lblOutGw.Text = "ルーター"; $lblOutGw.Location = New-Object System.Drawing.Point(12, 16); $lblOutGw.Size = New-Object System.Drawing.Size(58, 20); $pgOut.Controls.Add($lblOutGw)
    $txtOutGw = New-Object System.Windows.Forms.TextBox; $txtOutGw.Location = New-Object System.Drawing.Point(72, 13); $txtOutGw.Size = New-Object System.Drawing.Size(126, 24); $pgOut.Controls.Add($txtOutGw)
    $lblOutIn = New-Object System.Windows.Forms.Label; $lblOutIn.Text = "インターネット"; $lblOutIn.Location = New-Object System.Drawing.Point(208, 16); $lblOutIn.Size = New-Object System.Drawing.Size(92, 20); $pgOut.Controls.Add($lblOutIn)
    $txtOutInet = New-Object System.Windows.Forms.TextBox; $txtOutInet.Text = "8.8.8.8"; $txtOutInet.Location = New-Object System.Drawing.Point(300, 13); $txtOutInet.Size = New-Object System.Drawing.Size(126, 24); $pgOut.Controls.Add($txtOutInet)
    $lblOutDur = New-Object System.Windows.Forms.Label; $lblOutDur.Text = "時間"; $lblOutDur.Location = New-Object System.Drawing.Point(436, 16); $lblOutDur.Size = New-Object System.Drawing.Size(34, 20); $pgOut.Controls.Add($lblOutDur)
    $cmbOutDur = New-Object System.Windows.Forms.ComboBox; $cmbOutDur.DropDownStyle = "DropDownList"
    $cmbOutDur.Location = New-Object System.Drawing.Point(470, 13); $cmbOutDur.Size = New-Object System.Drawing.Size(110, 24)
    foreach ($x in @("30分", "1時間", "3時間", "8時間", "止めるまで")) { [void]$cmbOutDur.Items.Add($x) }
    $cmbOutDur.SelectedIndex = 1
    $pgOut.Controls.Add($cmbOutDur)
    $btnOutStart = New-Btn "記録を始める" 594 10 140
    $btnOutStart.BackColor = [System.Drawing.Color]::FromArgb(30, 110, 200); $btnOutStart.ForeColor = [System.Drawing.Color]::White
    $pgOut.Controls.Add($btnOutStart)
    $btnOutStop = New-Btn "止める" 740 10 124; $btnOutStop.Enabled = $false; $pgOut.Controls.Add($btnOutStop)
    $lblOutSum = New-Object System.Windows.Forms.Label
    $lblOutSum.ForeColor = $clrNote
    $lblOutSum.Location = New-Object System.Drawing.Point(12, 46)
    $lblOutSum.Size = New-Object System.Drawing.Size(852, 52)
    $pgOut.Controls.Add($lblOutSum)
    $picOut = New-Object System.Windows.Forms.PictureBox
    $picOut.Location = New-Object System.Drawing.Point(12, 100)
    $picOut.Size = New-Object System.Drawing.Size(852, 160)
    $picOut.BorderStyle = "FixedSingle"; $picOut.BackColor = [System.Drawing.Color]::White
    $pgOut.Controls.Add($picOut)
    $lstOut = New-Object System.Windows.Forms.ListBox
    $lstOut.Location = New-Object System.Drawing.Point(12, 266)
    $lstOut.Size = New-Object System.Drawing.Size(852, 148)
    $lstOut.HorizontalScrollbar = $true
    $pgOut.Controls.Add($lstOut)
    $btnOutSave = New-Btn "記録を保存（CSV）" 12 420 160; $btnOutSave.Enabled = $false; $pgOut.Controls.Add($btnOutSave)
    $btnOutCopy = New-Btn "まとめをコピー" 178 420 140; $btnOutCopy.Enabled = $false; $pgOut.Controls.Add($btnOutCopy)
    $lblOutNote = New-Object System.Windows.Forms.Label
    $lblOutNote.ForeColor = $clrNote
    $lblOutNote.Location = New-Object System.Drawing.Point(12, 456)
    $lblOutNote.Size = New-Object System.Drawing.Size(852, 44)
    $lblOutNote.Text = "1秒ごとにルーターとインターネットへ ping を送り、届かなかった時間を記録します（下の一覧は2秒以上の途切れ）。ルーターまで届かない＝LAN・Wi-Fi・ルーターの問題、ルーターまでは届くのにインターネットに出られない＝回線・プロバイダー側、の目安です。記録中は PC をスリープさせないでください。止めるとログフォルダーにも CSV を残します。"
    $pgOut.Controls.Add($lblOutNote)

    # ----- Wi-Fi の中身 -----
    $WF = @{ Timer = (New-Object System.Windows.Forms.Timer); Bmp = $null }
    $WF.Timer.Interval = 10000
    function Update-Wifi {
        $f.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        $netTxt = Invoke-Netsh 'wlan show networks mode=bssid'
        $ifTxt = Invoke-Netsh 'wlan show interfaces'
        $f.Cursor = [System.Windows.Forms.Cursors]::Default
        $list = Read-WlanNetworks $netTxt
        if (-not $list) { $list = @() }
        $cur = Read-WlanInterface $ifTxt
        $NS.WifiCur = $cur
        $locNg = ($list.Count -eq 0 -and ($netTxt -match '位置情報|location|위치'))
        $btnWifiLoc.Visible = $locNg
        if ($list.Count -eq 0 -and -not $cur) {
            $lblWifiNow.ForeColor = $clrNote
            $lblWifiNow.Text = if ($locNg) { "まわりの Wi-Fi を読むには、Windows の「位置情報」をオンにする必要があります" } elseif (-not $netTxt -and -not $ifTxt) { "netsh を動かせませんでした" } else { "Wi-Fi が見つかりません（この PC に Wi-Fi が無いか、オフになっています）" }
            $lblWifiAdvice.Text = if ($locNg) { "「位置情報の設定を開く」→「位置情報サービス」と「デスクトップ アプリに位置情報へのアクセスを許可する」をオンにして、もう一度「電波を調べる」を押してください。" } else { "" }
            $lvWifi.Items.Clear()
            return
        }
        $adv = Get-WifiAdvice $cur $list
        $lblWifiNow.ForeColor = if ($adv.Bad) { $clrNg } elseif ($cur) { $clrOk } else { $clrNote }
        $lblWifiNow.Text = $adv.Now
        $lblWifiAdvice.Text = ($adv.Lines -join "`r`n") + $(if ($locNg) { "`r`nまわりの Wi-Fi を読むには、Windows の「位置情報」をオンにしてください。" } else { "" })
        $lvWifi.BeginUpdate()
        $lvWifi.Items.Clear()
        foreach ($a in ($list | Sort-Object @{ Expression = { $_.Signal }; Descending = $true })) {
            $it = New-Object System.Windows.Forms.ListViewItem($(if ($a.SSID) { [string]$a.SSID } else { '（名前を隠した Wi-Fi）' }))
            foreach ($v in @("$($a.Signal)%", $a.Band, $(if ($a.Channel) { [string]$a.Channel } else { '' }), $a.Radio, ((@($a.Auth, $a.Enc) | Where-Object { $_ }) -join ' / '), $a.Bssid)) { [void]$it.SubItems.Add([string]$v) }
            if ($cur -and $a.Bssid -eq $cur.Bssid) { $it.ForeColor = [System.Drawing.Color]::FromArgb(30, 110, 200); $it.Font = New-Object System.Drawing.Font($lvWifi.Font, [System.Drawing.FontStyle]::Bold) }
            elseif (($a.Auth -match 'オープン|Open|開く|개방' -and $a.Auth -notmatch 'WPA') -or $a.Auth -match 'WEP' -or $a.Enc -match 'WEP') { $it.ForeColor = $clrNg }
            [void]$lvWifi.Items.Add($it)
        }
        $lvWifi.EndUpdate()
        $old = $WF.Bmp
        $WF.Bmp = Draw-WifiChart $list $cur $adv.Rec 850 128
        $picWifi.Image = $WF.Bmp
        if ($old) { $old.Dispose() }
    }
    $btnWifi.Add_Click({ Update-Wifi })
    $chkWifiAuto.Add_CheckedChanged({ if ($chkWifiAuto.Checked) { $WF.Timer.Start(); Update-Wifi } else { $WF.Timer.Stop() } })
    $WF.Timer.Add_Tick({ if ($tabs.SelectedTab -eq $pgWifi) { Update-Wifi } })
    $btnWifiLoc.Add_Click({ try { Start-Process 'ms-settings:privacy-location' } catch {} })

    # ----- 途切れの記録の中身（ほかの調べものとは別のタイマー・別の ping で動かす） -----
    $OR = @{
        On = $false; Timer = (New-Object System.Windows.Forms.Timer); P1 = $null; P2 = $null; T1 = $null; T2 = $null
        Times = (New-Object 'System.Collections.Generic.List[datetime]'); Gw = (New-Object 'System.Collections.Generic.List[int]'); Inet = (New-Object 'System.Collections.Generic.List[int]')
        Start = $null; Until = $null; GwHost = ''; InetHost = ''; DownStart = $null; DownGw = $false; DownN = 0; Blips = 0; Longest = 0
        Events = (New-Object System.Collections.ArrayList); S = @{ gw = @{ N = 0; Loss = 0; Sum = 0; Max = 0 }; inet = @{ N = 0; Loss = 0; Sum = 0; Max = 0 } }
        LastDraw = (Get-Date); Bmp = $null; Saved = ''
    }
    $OR.Timer.Interval = 1000
    # ping の結果：ミリ秒、届かない＝-1、調べていない＝-2
    function Get-OutMs($t) {
        if (-not $t) { return -2 }
        if (-not $t.IsCompleted -or [string]$t.Status -ne 'RanToCompletion') { return -1 }
        $r = $t.Result
        if ([string]$r.Status -eq 'Success') { return [int][Math]::Max(0, $r.RoundtripTime) }
        return -1
    }
    function Add-OutStat([string]$Key, [int]$Ms) {
        if ($Ms -eq -2) { return }
        $st = $OR.S[$Key]
        $st.N++
        if ($Ms -lt 0) { $st.Loss++ } else { $st.Sum += $Ms; if ($Ms -gt $st.Max) { $st.Max = $Ms } }
    }
    function Get-OutStatText([string]$Label, [string]$Key) {
        $st = $OR.S[$Key]
        if (-not $st.N) { return "$Label 調べていません" }
        $ok = $st.N - $st.Loss
        return "{0} 届かない {1} 回（{2:0.0}%）・平均 {3} ms・最大 {4} ms" -f $Label, $st.Loss, (100.0 * $st.Loss / $st.N), $(if ($ok) { [int]($st.Sum / $ok) } else { '-' }), $st.Max
    }
    function Add-OutEvent($From, $To, [bool]$GwDown, [string]$Tail = '') {
        $sec = [int][Math]::Round(($To - $From).TotalSeconds)
        if ($sec -gt $OR.Longest) { $OR.Longest = $sec }
        $why = if ($GwDown) { "ルーターまで届かない（LAN・Wi-Fi・ルーターの問題）" } else { "ルーターまでは届くが、インターネットに出られない（回線・プロバイダー側）" }
        $line = "{0:MM/dd HH:mm:ss} 〜 {1:HH:mm:ss}（{2} 秒）　{3}{4}" -f $From, $To, $sec, $why, $Tail
        [void]$OR.Events.Add($line)
        $lstOut.Items.Insert(0, $line)
    }
    function Update-OutView {
        $OR.LastDraw = Get-Date
        $n = $OR.Times.Count
        $span = if ($n) { $OR.Times[$n - 1] - $OR.Times[0] } else { [TimeSpan]::Zero }
        $state = if ($OR.On) { "記録中" + $(if ($OR.Until) { "（{0:HH:mm} まで）" -f $OR.Until } else { "（止めるまで）" }) } elseif ($n) { "記録を止めました" + $(if ($OR.Saved) { "（ログフォルダーに保存済み）" } else { "" }) } else { "まだ記録していません" }
        $lblOutSum.Text = ("{0}　{1}　途切れ {2} 回（最長 {3} 秒）・一瞬だけ届かなかった {4} 回`r`n{5}`r`n{6}" -f $state, $span.ToString('hh\:mm\:ss'), $OR.Events.Count, $OR.Longest, $OR.Blips, (Get-OutStatText 'ルーター：' 'gw'), (Get-OutStatText 'インターネット：' 'inet'))
        $lblOutSum.ForeColor = if ($OR.Events.Count) { $clrNg } elseif ($OR.On) { $clrOk } else { $clrNote }
        $old = $OR.Bmp
        $OR.Bmp = Draw-OutageGraph $OR.Times $OR.Gw $OR.Inet 850 158
        $picOut.Image = $OR.Bmp
        if ($old) { $old.Dispose() }
    }
    function Save-OutCsv([string]$Path) {
        $sb = New-Object System.Text.StringBuilder
        [void]$sb.AppendLine('"日時","ルーター(ms)","インターネット(ms)"')
        for ($i = 0; $i -lt $OR.Times.Count; $i++) {
            $a = $OR.Gw[$i]; $b = $OR.Inet[$i]
            [void]$sb.AppendLine(('"{0:yyyy/MM/dd HH:mm:ss}","{1}","{2}"' -f $OR.Times[$i], $(if ($a -eq -1) { '×' } elseif ($a -eq -2) { '' } else { $a }), $(if ($b -eq -1) { '×' } elseif ($b -eq -2) { '' } else { $b })))
        }
        if ($OR.Events.Count) {
            [void]$sb.AppendLine('')
            [void]$sb.AppendLine('"途切れ（2秒以上）"')
            foreach ($ev in $OR.Events) { [void]$sb.AppendLine('"' + ($ev -replace '"', '""') + '"') }
        }
        [System.IO.File]::WriteAllText($Path, $sb.ToString(), (New-Object System.Text.UTF8Encoding $true))
    }
    function Stop-OutRec {
        if (-not $OR.On) { return }
        $OR.On = $false
        $OR.Timer.Stop()
        if ($OR.DownStart -and $OR.DownN -ge 2) { Add-OutEvent $OR.DownStart (Get-Date) $OR.DownGw '　※止めた時も切れていた' }
        $OR.DownStart = $null
        foreach ($pg in @($OR.P1, $OR.P2)) { if ($pg) { try { $pg.Dispose() } catch {} } }
        $OR.P1 = $null; $OR.P2 = $null; $OR.T1 = $null; $OR.T2 = $null
        $btnOutStart.Enabled = $true; $btnOutStop.Enabled = $false
        $txtOutGw.Enabled = $true; $txtOutInet.Enabled = $true; $cmbOutDur.Enabled = $true
        $btnOutSave.Enabled = ($OR.Times.Count -gt 0); $btnOutCopy.Enabled = ($OR.Times.Count -gt 0)
        if ($OR.Times.Count) {
            try {
                $path = Join-Path $script:LogDir ("outage_{0}_{1:yyyyMMdd_HHmm}.csv" -f $env:COMPUTERNAME, $OR.Start)
                Save-OutCsv $path
                $OR.Saved = $path
            } catch {}
        }
        Update-OutView
    }
    function Start-OutRec {
        if ($OR.On) { return }
        $inh = $txtOutInet.Text.Trim()
        if (-not $inh) { $inh = '8.8.8.8'; $txtOutInet.Text = $inh }
        $OR.GwHost = $txtOutGw.Text.Trim(); $OR.InetHost = $inh
        $OR.Times.Clear(); $OR.Gw.Clear(); $OR.Inet.Clear(); $OR.Events.Clear(); $lstOut.Items.Clear()
        $OR.S = @{ gw = @{ N = 0; Loss = 0; Sum = 0; Max = 0 }; inet = @{ N = 0; Loss = 0; Sum = 0; Max = 0 } }
        $OR.DownStart = $null; $OR.DownN = 0; $OR.Blips = 0; $OR.Longest = 0; $OR.Saved = ''
        $OR.P1 = New-Object System.Net.NetworkInformation.Ping; $OR.P2 = New-Object System.Net.NetworkInformation.Ping
        $OR.T1 = $null; $OR.T2 = $null
        $OR.Start = Get-Date
        $mins = @(30, 60, 180, 480, 0)[[Math]::Max(0, $cmbOutDur.SelectedIndex)]
        $OR.Until = if ($mins) { $OR.Start.AddMinutes($mins) } else { $null }
        $OR.On = $true
        $btnOutStart.Enabled = $false; $btnOutStop.Enabled = $true; $btnOutSave.Enabled = $false; $btnOutCopy.Enabled = $false
        $txtOutGw.Enabled = $false; $txtOutInet.Enabled = $false; $cmbOutDur.Enabled = $false
        $OR.Timer.Start()
        Update-OutView
    }
    $OR.Timer.Add_Tick({
        if (-not $OR.On) { return }
        $now = Get-Date
        if ($OR.T1 -or $OR.T2) {
            $a = Get-OutMs $OR.T1
            $b = Get-OutMs $OR.T2
            # 1秒で答えが来なかった ping は捨てて、作り直す（同じ Ping で次を送れないため）
            if ($OR.T1 -and -not $OR.T1.IsCompleted) { try { $OR.P1.SendAsyncCancel() } catch {}; $OR.P1 = New-Object System.Net.NetworkInformation.Ping }
            if ($OR.T2 -and -not $OR.T2.IsCompleted) { try { $OR.P2.SendAsyncCancel() } catch {}; $OR.P2 = New-Object System.Net.NetworkInformation.Ping }
            $OR.Times.Add($now); $OR.Gw.Add($a); $OR.Inet.Add($b)
            Add-OutStat 'gw' $a; Add-OutStat 'inet' $b
            if ($a -eq -1 -or $b -eq -1) {
                if (-not $OR.DownStart) { $OR.DownStart = $now; $OR.DownGw = $false; $OR.DownN = 0 }
                $OR.DownN++
                if ($a -eq -1) { $OR.DownGw = $true }
            } elseif ($OR.DownStart) {
                if ($OR.DownN -ge 2) { Add-OutEvent $OR.DownStart $now $OR.DownGw } else { $OR.Blips++ }
                $OR.DownStart = $null
            }
        }
        if ($OR.Until -and $now -ge $OR.Until) { Stop-OutRec; return }
        $OR.T1 = $null; $OR.T2 = $null
        if ($OR.GwHost) { try { $OR.T1 = $OR.P1.SendPingAsync($OR.GwHost, 900) } catch { $OR.T1 = $null } }
        try { $OR.T2 = $OR.P2.SendPingAsync($OR.InetHost, 900) } catch { $OR.T2 = $null }
        if (($now - $OR.LastDraw).TotalSeconds -ge $(if ($OR.Times.Count -gt 3600) { 15 } else { 5 })) { Update-OutView }
    })
    $btnOutStart.Add_Click({ Start-OutRec })
    $btnOutStop.Add_Click({ Stop-OutRec })
    $btnOutSave.Add_Click({
        $dlg = New-Object System.Windows.Forms.SaveFileDialog
        $dlg.Filter = "CSV (*.csv)|*.csv"
        $dlg.FileName = "outage_{0}_{1:yyyyMMdd_HHmm}.csv" -f $env:COMPUTERNAME, $OR.Start
        try { $dlg.InitialDirectory = $script:LogDir } catch {}
        if ($dlg.ShowDialog($f) -ne [System.Windows.Forms.DialogResult]::OK) { return }
        try { Save-OutCsv $dlg.FileName } catch { [System.Windows.Forms.MessageBox]::Show($f, "保存できませんでした：" + $_.Exception.Message) | Out-Null }
    })
    $btnOutCopy.Add_Click({
        $lines = @(("途切れの記録（{0}　{1:yyyy/MM/dd HH:mm} から）" -f $env:COMPUTERNAME, $OR.Start), ("相手：ルーター {0}　インターネット {1}" -f $(if ($OR.GwHost) { $OR.GwHost } else { 'なし' }), $OR.InetHost), $lblOutSum.Text, "")
        $lines += @($OR.Events)
        if (-not $OR.Events.Count) { $lines += "2秒以上の途切れはありませんでした" }
        try { [System.Windows.Forms.Clipboard]::SetText(($lines -join "`r`n")) } catch {}
    })
    Update-OutView

    $btnCloseNet = New-Btn "閉じる" 792 602 100
    $f.Controls.Add($btnCloseNet)

    # ----- 選んだネットワークの表示 -----
    function Update-NetInfo {
        $n = $NS.Net
        if (-not $n) { $lblNetInfo.Text = "使えるネットワークが見つかりません（LANケーブル・Wi-Fi の接続を確認してください）"; return }
        $spd = if ($n.SpeedMbps -gt 0) { "$($n.SpeedMbps)Mbps" } else { "-" }
        if (-not $OR.On) { $txtOutGw.Text = [string]$n.Gateway }
        $lblNetInfo.Text = "IP {0}/{1}　ゲートウェイ {2}　DNS {3}　速度 {4}　MAC {5}" -f $n.IP, $n.Prefix, $(if ($n.Gateway) { $n.Gateway } else { "なし" }), $(if ($n.Dns.Count) { $n.Dns -join ', ' } else { "なし" }), $spd, $n.Mac
    }
    $cmbNet.Add_SelectedIndexChanged({ if ($cmbNet.SelectedIndex -ge 0) { $NS.Net = $nets[$cmbNet.SelectedIndex] }; Update-NetInfo })
    if ($nets.Count -gt 0) { $cmbNet.SelectedIndex = 0 } else { Update-NetInfo; $btnTest.Enabled = $true; $btnScan.Enabled = $false }

    # ===== ネットワークテストの中身 =====
    function Set-TestRow($Item, [string]$State, [string]$Result, [string]$Detail) {
        $Item.SubItems[1].Text = $Result
        $Item.SubItems[2].Text = $Detail
        $Item.ForeColor = switch ($State) { 'ok' { $clrOk } 'warn' { $clrWarnC } 'ng' { $clrNg } default { [System.Drawing.Color]::Black } }
    }
    function Add-TestRow([string]$Key, [string]$Label) {
        $it = New-Object System.Windows.Forms.ListViewItem($Label)
        [void]$it.SubItems.Add("確認中…"); [void]$it.SubItems.Add("")
        [void]$lvTest.Items.Add($it)
        $NS.Tests[$Key] = @{ Item = $it; State = '' }
        return $it
    }
    function Start-PingSeries([string]$Key, [string]$Label, [string]$Target) {
        $it = Add-TestRow $Key $Label
        if (-not $Target) { Set-TestRow $it 'skip' "とばしました" "相手がありません"; $NS.Tests[$Key].State = 'skip'; return }
        $agg = @{ Key = $Key; Item = $it; Target = $Target; N = 4; Done = 0; Ok = 0; Times = New-Object System.Collections.ArrayList }
        for ($i = 0; $i -lt 4; $i++) {
            $job = New-PingJob $Target 1500 {
                param($j)
                $a = $j.Agg; $a.Done = $a.Done + 1
                $r = Get-TaskResult $j
                if ($r -and [string]$r.Status -eq 'Success') { $a.Ok = $a.Ok + 1; [void]$a.Times.Add([int]$r.RoundtripTime) }
                if ($a.Done -lt $a.N) { return }
                if ($a.Ok -eq 0) { $st = 'ng'; $res = "NG（応答なし）" }
                elseif ($a.Ok -lt $a.N) { $st = 'warn'; $res = "注意（{0}/{1} 応答）" -f $a.Ok, $a.N }
                else { $st = 'ok'; $res = "OK（{0}/{1} 応答）" -f $a.Ok, $a.N }
                $det = $a.Target
                if ($a.Times.Count) {
                    $avg = [math]::Round((($a.Times | Measure-Object -Average).Average), 0)
                    $det += "　平均 {0}ms（最小 {1} / 最大 {2}）" -f $avg, (($a.Times | Measure-Object -Minimum).Minimum), (($a.Times | Measure-Object -Maximum).Maximum)
                    $NS.Tests[$a.Key].Avg = $avg
                }
                Set-TestRow $a.Item $st $res $det
                $NS.Tests[$a.Key].State = $st
            }
            $job.Agg = $agg
            Add-NetJob $job
        }
    }
    function Get-TestState([string]$Key) { if ($NS.Tests.ContainsKey($Key)) { return [string]$NS.Tests[$Key].State } return '' }
    function Show-TestVerdict {
        $n = $NS.Net
        $gw = Get-TestState 'gw'; $i1 = Get-TestState 'inet1'; $i2 = Get-TestState 'inet2'
        $dnsr = Get-TestState 'resolve'; $web = Get-TestState 'web'; $pmp = Get-TestState 'pmp'
        $inetOk = ($i1 -eq 'ok' -or $i1 -eq 'warn' -or $i2 -eq 'ok' -or $i2 -eq 'warn')
        $msg = ''; $st = 'ok'
        if (-not $n) { $msg = "使えるネットワークがありません。LANケーブル・Wi-Fi の接続を確認してください"; $st = 'ng' }
        elseif (-not $n.Gateway) { $msg = "ルーター（デフォルトゲートウェイ）が設定されていません。IPアドレスの設定か、ルーターのDHCPを確認してください"; $st = 'ng' }
        elseif ($gw -eq 'ng' -and -not $inetOk) { $msg = "ルーターまで届いていません。LANケーブル・Wi-Fi の接続と、ルーター・ハブの電源を確認してください"; $st = 'ng' }
        elseif (-not $inetOk -and $dnsr -ne 'ok') { $msg = "ルーターから先（回線・プロバイダー・UTM）で止まっています。ルーター・ONUのランプと回線を確認してください"; $st = 'ng' }
        elseif ($dnsr -eq 'ng') { $msg = "インターネットには出られますが、名前解決（DNS）ができません。DNSサーバーの設定を確認してください"; $st = 'ng' }
        elseif ($web -eq 'ng') { $msg = "Web（https）に出られません。UTM・プロキシ・フィルタリングの設定を確認してください"; $st = 'ng' }
        elseif ($pmp -eq 'ng') { $msg = "インターネットは正常ですが、PC管理のサーバーに届きません。送信先URLや、Google への接続制限を確認してください"; $st = 'warn' }
        elseif ($gw -eq 'ng') { $msg = "正常です（ルーターは ping に答えない設定のようです）"; $st = 'ok' }
        elseif ($gw -eq 'warn' -or $i1 -eq 'warn' -or $i2 -eq 'warn') { $msg = "つながっていますが、ping が一部届いていません。Wi-Fi の電波やケーブルが不安定な可能性があります"; $st = 'warn' }
        else {
            $msg = "ネットワークは正常です"
            $gwAvg = if ($NS.Tests.ContainsKey('gw')) { $NS.Tests['gw'].Avg } else { $null }
            if ($null -ne $gwAvg -and $gwAvg -ge 30) { $msg += "（ルーターまでの応答が {0}ms と遅め。Wi-Fi が弱い可能性があります）" -f $gwAvg; $st = 'warn' }
        }
        $lblVerdict.Text = $msg
        $lblVerdict.ForeColor = switch ($st) { 'ok' { $clrOk } 'warn' { $clrWarnC } default { $clrNg } }
        $btnTest.Enabled = $true
        $NS.Busy = ''
    }
    function Start-NetTest {
        if ($NS.Busy) { return }
        $NS.Busy = 'test'; $btnTest.Enabled = $false
        $lvTest.Items.Clear(); $NS.Tests = @{}
        $lblVerdict.Text = "調べています…"; $lblVerdict.ForeColor = [System.Drawing.Color]::Black
        $n = $NS.Net
        $it = Add-TestRow 'nic' "ネットワークアダプター"
        if ($n) {
            $kind = if ($n.Wireless) { "Wi-Fi" } else { "有線" }
            Set-TestRow $it 'ok' ("{0}（{1}）" -f $kind, $(if ($n.SpeedMbps -gt 0) { "$($n.SpeedMbps)Mbps" } else { "-" })) ("{0}  IP {1}/{2}" -f $n.Name, $n.IP, $n.Prefix)
            if ($n.IP -like '169.254.*') { Set-TestRow $it 'ng' "NG（IPアドレスが取れていません）" "DHCP から IP が配られていません" }
        } else { Set-TestRow $it 'ng' "NG（見つかりません）" "LANケーブル・Wi-Fi の接続を確認してください" }
        Start-PingSeries 'gw' "ルーター（ゲートウェイ）" $(if ($n) { $n.Gateway } else { "" })
        Start-PingSeries 'dns' "DNSサーバー" $(if ($n -and $n.Dns.Count) { $n.Dns[0] } else { "" })
        Start-PingSeries 'inet1' "インターネット（8.8.8.8）" "8.8.8.8"
        Start-PingSeries 'inet2' "インターネット（1.1.1.1）" "1.1.1.1"

        $itR = Add-TestRow 'resolve' "名前解決（www.google.com）"
        Add-NetJob @{
            Timeout = 6000; Item = $itR
            Start = { param($j) [System.Net.Dns]::GetHostAddressesAsync('www.google.com') }
            Done = {
                param($j)
                $r = Get-TaskResult $j
                $v4 = @($r | Where-Object { $_.AddressFamily -eq [System.Net.Sockets.AddressFamily]::InterNetwork })
                if ($v4.Count) { Set-TestRow $j.Item 'ok' "OK" ("www.google.com → " + $v4[0].ToString()); $NS.Tests['resolve'].State = 'ok' }
                else { Set-TestRow $j.Item 'ng' "NG（名前を引けません）" "DNSサーバーに問い合わせられない・答えがない"; $NS.Tests['resolve'].State = 'ng' }
            }
        }
        $itW = Add-TestRow 'web' "Web（https://www.google.com）"
        $wj = New-HttpJob "https://www.google.com/generate_204" 10000 {
            param($j)
            if ($null -ne (Get-TaskResult $j)) { Set-TestRow $j.Item 'ok' "OK" "https で外に出られます"; $NS.Tests['web'].State = 'ok' }
            else {
                $why = if ($j.TimedOut) { "時間切れ" } elseif ($j.Task -and $j.Task.Exception) { $j.Task.Exception.GetBaseException().Message } else { "" }
                Set-TestRow $j.Item 'ng' "NG" $why; $NS.Tests['web'].State = 'ng'
            }
        }
        $wj.Item = $itW; Add-NetJob $wj
        $itP = Add-TestRow 'pmp' "PC管理のサーバー"
        $url = [string]$script:config.GasUrl
        if ($url) {
            $pj = New-HttpJob ($url + '?action=version&token=') 15000 {
                param($j)
                $b = Get-TaskResult $j
                $txt = if ($b) { [System.Text.Encoding]::UTF8.GetString($b) } else { "" }
                if ($txt -match '"ok"\s*:') { Set-TestRow $j.Item 'ok' "OK" "PC管理に届きます"; $NS.Tests['pmp'].State = 'ok' }
                elseif ($b) { Set-TestRow $j.Item 'ng' "NG（PC管理ではない返事）" "送信先URLを確認してください"; $NS.Tests['pmp'].State = 'ng' }
                else {
                    $why = if ($j.TimedOut) { "時間切れ" } elseif ($j.Task -and $j.Task.Exception) { $j.Task.Exception.GetBaseException().Message } else { "" }
                    Set-TestRow $j.Item 'ng' "NG（届きません）" $why; $NS.Tests['pmp'].State = 'ng'
                }
            }
            $pj.Item = $itP; Add-NetJob $pj
        } else { Set-TestRow $itP 'skip' "とばしました" "送信先URLが入っていません"; $NS.Tests['pmp'].State = 'skip' }
        $NS.AfterIdle = { Show-TestVerdict }
    }

    # ===== ping（回数指定・連続） =====
    function Add-PingLine([string]$Text) { $txtPingOut.AppendText($Text + "`r`n") }
    function Stop-PingRun {
        if (-not $NS.P) { return }
        $NS.P.Timer.Stop()
        $p = $NS.P
        if ($p.Sent -gt 0) {
            $loss = [math]::Round((($p.Sent - $p.Recv) * 100.0) / $p.Sent, 0)
            $line = "--- {0}：送信 {1}・受信 {2}・損失 {3}%" -f $p.Target, $p.Sent, $p.Recv, $loss
            if ($p.Times.Count) { $line += "　最小 {0}ms / 平均 {1}ms / 最大 {2}ms" -f (($p.Times | Measure-Object -Minimum).Minimum), [math]::Round((($p.Times | Measure-Object -Average).Average), 0), (($p.Times | Measure-Object -Maximum).Maximum) }
            Add-PingLine $line
        }
        $NS.P = $null
        $btnPing.Enabled = $true; $btnPingStop.Enabled = $false
    }
    function Start-PingRun([string]$Target) {
        $Target = $Target.Trim()
        if (-not $Target) { return }
        if ($NS.P) { Stop-PingRun }
        $txtPing.Text = $Target
        $tm = New-Object System.Windows.Forms.Timer
        $tm.Interval = 1000
        $NS.P = @{ Target = $Target; Limit = [int]$numCount.Value; Sent = 0; Recv = 0; Answered = 0; Times = New-Object System.Collections.ArrayList; Timer = $tm }
        Add-PingLine ("=== {0} に ping を送ります（{1}）" -f $Target, $(if ($NS.P.Limit -gt 0) { "$($NS.P.Limit) 回" } else { "止めるまで連続" }))
        $btnPing.Enabled = $false; $btnPingStop.Enabled = $true
        $tm.Add_Tick({
            $p = $NS.P
            if (-not $p) { return }
            if ($p.Limit -gt 0 -and $p.Sent -ge $p.Limit) {
                if ($p.Answered -ge $p.Sent) { Stop-PingRun }
                return
            }
            $p.Sent = $p.Sent + 1
            $job = New-PingJob $p.Target 2000 {
                param($j)
                $pp = $NS.P
                if (-not $pp -or $j.Run -ne $pp) { return }
                $pp.Answered = $pp.Answered + 1
                $r = Get-TaskResult $j
                $ts = Get-Date -Format 'HH:mm:ss'
                if ($r -and [string]$r.Status -eq 'Success') {
                    $pp.Recv = $pp.Recv + 1; [void]$pp.Times.Add([int]$r.RoundtripTime)
                    $ttl = ''; try { if ($r.Options) { $ttl = " TTL=" + $r.Options.Ttl } } catch {}
                    Add-PingLine ("{0}  {1} から応答：時間={2}ms{3}" -f $ts, $r.Address, $r.RoundtripTime, $ttl)
                } elseif ($r) {
                    Add-PingLine ("{0}  届きませんでした（{1}）" -f $ts, $r.Status)
                } else {
                    $why = if ($j.TimedOut) { "時間切れ" } elseif ($j.Task -and $j.Task.Exception) { $j.Task.Exception.GetBaseException().Message } else { "失敗" }
                    Add-PingLine ("{0}  届きませんでした（{1}）" -f $ts, $why)
                }
            }
            $job.Run = $p
            Add-NetJob $job
        })
        $tm.Start()
    }
    $btnPing.Add_Click({ Start-PingRun $txtPing.Text })
    $btnPingStop.Add_Click({ Stop-PingRun })
    $txtPing.Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq 'Enter' -and $btnPing.Enabled) { $e.SuppressKeyPress = $true; Start-PingRun $txtPing.Text } })

    # ===== 機器スキャンの中身（v1.17.0：見つけた機器からすぐ次を調べる流れ作業にして速くした） =====
    #   ping・mDNS・UPnP・WS-Discovery を同時に始め、見つかった機器ごとに、名前（DNS・NetBIOS）・SNMP・ポート・
    #   管理画面のタイトルを、待たずに続けて調べる。全部が終わったら一覧を並べ直して、図を描く
    $script:NetScanPorts = @(80, 443, 8080, 8443, 445, 3389, 9100, 515, 631, 5000, 5001, 548, 554, 37777, 22, 23, 21)
    function Add-NetTimer([int]$Ms, [scriptblock]$Do) { [void]$NS.Timers.Add(@{ At = (Get-Date).AddMilliseconds($Ms); Do = $Do }) }
    function Test-ShowDevice($D) {
        switch ($cmbFilter.SelectedIndex) {
            1 { return -not ([string]$D.Kind -match 'PC|Mac|スマホ|テレビ') }
            2 { return ([string]$D.Kind -match 'PC|Mac') }
        }
        return $true
    }
    function Get-KindColor([string]$Kind) {
        switch -Regex ($Kind) {
            'UTM' { return [System.Drawing.Color]::FromArgb(179, 38, 30) }
            'ルーター' { return [System.Drawing.Color]::FromArgb(30, 110, 200) }
            'スイッチ' { return [System.Drawing.Color]::FromArgb(15, 118, 110) }
            'アクセスポイント' { return [System.Drawing.Color]::FromArgb(200, 110, 0) }
            'NAS' { return [System.Drawing.Color]::FromArgb(107, 78, 155) }
            'サーバー' { return [System.Drawing.Color]::FromArgb(61, 72, 84) }
            'プリンター' { return [System.Drawing.Color]::FromArgb(0, 120, 110) }
            'カメラ' { return [System.Drawing.Color]::FromArgb(138, 59, 111) }
            'このPC|確認中' { return $clrNote }
        }
        return [System.Drawing.Color]::Black
    }
    function Update-ScanRow($D) {
        if ($NS.Net) { $D.Kind = Get-NetDeviceKind $D $NS.Net.Gateway $NS.Net.IP }
        $it = $D.Item
        $it.SubItems[0].Text = [string]$D.Kind
        $it.SubItems[2].Text = Get-NetDeviceName $D
        $it.SubItems[3].Text = Get-NetDeviceModel $D
        $it.SubItems[4].Text = [string]$D.Mac
        $it.SubItems[5].Text = (@($D.Ports | Sort-Object) -join ',')
        $it.SubItems[6].Text = if ($null -ne $D.Ms) { "$($D.Ms)ms" } else { "-" }
        $it.ForeColor = Get-KindColor ([string]$D.Kind)
        # v1.18.0：気になる点（セキュリティ・IP の重複）がある機器は、行の色を変える
        if ($NS.Net) { $D.Risks = Get-NetRisks $D $NS.Net.Gateway $NS.Net.IP }
        $hi = @($D.Risks | Where-Object { $_.Level -ne '注意' }).Count
        $it.BackColor = if ($hi) { [System.Drawing.Color]::FromArgb(255, 238, 220) } else { [System.Drawing.Color]::White }
    }
    function Get-SortedDevices {
        $col = [int]$NS.SortCol
        $list = @($NS.Devices.Values)
        $sorted = switch ($col) {
            0 { $list | Sort-Object @{ Expression = { Get-NetKindRank ([string]$_.Kind) } }, @{ Expression = { $_.Num } } }
            1 { $list | Sort-Object { $_.Num } }
            default { $list | Sort-Object @{ Expression = { $_.Item.SubItems[$col].Text } }, @{ Expression = { $_.Num } } }
        }
        $sorted = @($sorted)
        if ($NS.SortDesc) { [array]::Reverse($sorted) }
        return $sorted
    }
    function Update-ScanList {
        $sel = if ($lvScan.SelectedItems.Count) { $lvScan.SelectedItems[0].SubItems[1].Text } else { '' }
        $lvScan.BeginUpdate()
        $lvScan.Items.Clear()
        foreach ($d in (Get-SortedDevices)) {
            Update-ScanRow $d
            if (Test-ShowDevice $d) { [void]$lvScan.Items.Add($d.Item); if ($sel -and $d.IP -eq $sel) { $d.Item.Selected = $true } }
        }
        $lvScan.EndUpdate()
    }
    function Add-ScanDevice([string]$Ip, $Ms, [string]$Mac) {
        if ($NS.Devices.ContainsKey($Ip)) {
            $d = $NS.Devices[$Ip]
            if ($Mac -and -not $d.Mac) { $d.Mac = $Mac; if (-not $d.Vendor) { $d.Vendor = Get-OuiVendor $Mac } }
            if ($null -ne $Ms -and $null -eq $d.Ms) { $d.Ms = $Ms }
            Update-ScanRow $d
            return $d
        }
        $num = ConvertTo-IpNumber $Ip
        if (($num -lt $NS.Lo -or $num -gt $NS.Hi) -and $Ip -ne $NS.Net.Gateway) { return $null }   # よそのネットワークの答えは載せない
        $it = New-Object System.Windows.Forms.ListViewItem("確認中…")
        for ($i = 1; $i -le 6; $i++) { [void]$it.SubItems.Add("") }
        $it.SubItems[1].Text = $Ip
        $d = @{
            IP = $Ip; Num = $num; Ms = $Ms; Mac = $Mac; Vendor = (Get-OuiVendor $Mac); Host = ''; Title = ''; Server = ''; Model = ''
            NbName = ''; NbGroup = ''; MdnsName = ''; Mdns = ''; Snmp = ''; SnmpName = ''; UpnpName = ''; UpnpType = ''; Wsd = ''
            Ports = New-Object System.Collections.ArrayList; Kind = '確認中…'; Item = $it; Probed = $false; Http = $false; Upnp = $false
            ArpMac = ''; NbMac = ''; DupMac = ''; Ssdp = $false; Risks = @(); LedgerName = ''; LedgerKind = ''; LedgerNote = ''
        }
        $it.Tag = $Ip
        $NS.Devices[$Ip] = $d
        Update-ScanRow $d
        [void]$lvScan.Items.Add($it)
        Set-ScanProgress
        Start-DeviceProbe $d
        return $d
    }
    function Set-ScanProgress([string]$Phase = '') {
        if ($Phase) { $NS.PhaseText = $Phase }
        $lblScan.Text = "{0}（見つかった機器 {1} 台）" -f $NS.PhaseText, $NS.Devices.Count
    }
    # 1台ぶんの調べもの（名前・ポート・NetBIOS・SNMP）を、見つけたらすぐ始める
    function Start-DeviceProbe($D) {
        if ($D.Probed -or $NS.Stop) { return }
        $D.Probed = $true
        Add-NetJob @{
            Timeout = 3000; Dev = $D
            Start = { param($j) [System.Net.Dns]::GetHostEntryAsync([string]$j.Dev.IP) }
            Done = {
                param($j)
                $r = Get-TaskResult $j
                if ($r -and $r.HostName -and $r.HostName -ne $j.Dev.IP) { $j.Dev.Host = [string]$r.HostName; Update-ScanRow $j.Dev }
            }
        }
        if ($D.IP -eq $NS.Net.IP) { return }
        $ep = New-Object System.Net.IPEndPoint ([System.Net.IPAddress]::Parse($D.IP)), 137
        try { if ($NS.Udp.nb) { [void]$NS.Udp.nb.Send($NS.NbPacket, $NS.NbPacket.Length, $ep) } } catch {}
        $ep = New-Object System.Net.IPEndPoint ([System.Net.IPAddress]::Parse($D.IP)), 161
        try { if ($NS.Udp.snmp) { [void]$NS.Udp.snmp.Send($NS.SnmpPacket, $NS.SnmpPacket.Length, $ep) } } catch {}
        foreach ($port in $script:NetScanPorts) {
            $pj = New-PortJob $D.IP $port {
                param($j)
                $ok = (-not $j.TimedOut) -and $j.Task -and ([string]$j.Task.Status -eq 'RanToCompletion')
                if (-not $ok) { return }
                [void]$j.Dev.Ports.Add([int]$j.Port)
                if (($j.Port -eq 80 -or $j.Port -eq 8080) -and -not $j.Dev.Http) {
                    $j.Dev.Http = $true
                    Start-HttpTitle $j.Dev ("http://{0}{1}/" -f $j.Dev.IP, $(if ($j.Port -eq 8080) { ':8080' } else { '' }))
                }
                Update-ScanRow $j.Dev
            }
            $pj.Timeout = 800
            $pj.Dev = $D
            Add-NetJob $pj
        }
    }
    # 管理画面（Web）のタイトルと Server ヘッダーを読む（認証が要る機器は realm を読む。機種名が入っていることが多い）
    function Start-HttpTitle($D, [string]$Url) {
        $hj = New-HttpJob $Url 3500 {
            param($j)
            $d = $j.Dev
            $b = Get-TaskResult $j
            try {
                if ($b) {
                    try { if (-not $d.Server) { $d.Server = [string]$j.Obj.ResponseHeaders['Server'] } } catch {}
                    $ct = ''; try { $ct = [string]$j.Obj.ResponseHeaders['Content-Type'] } catch {}
                    $html = ConvertFrom-HtmlBytes $b $ct
                    if ($html -match '(?is)<title[^>]*>(.*?)</title>') { $d.Title = ([System.Net.WebUtility]::HtmlDecode($Matches[1]) -replace '\s+', ' ').Trim() }
                } elseif ($j.Task -and $j.Task.Exception) {
                    $ex = $j.Task.Exception.GetBaseException()
                    if ($ex -is [System.Net.WebException] -and $ex.Response) {
                        if (-not $d.Server) { $d.Server = [string]$ex.Response.Headers['Server'] }
                        $wa = [string]$ex.Response.Headers['WWW-Authenticate']
                        if ($wa -match 'realm="([^"]+)"') { $d.Title = $Matches[1] }
                    }
                }
                if ($d.Title.Length -gt 80) { $d.Title = $d.Title.Substring(0, 80) }
            } catch {}
            Update-ScanRow $d
        }
        $hj.Dev = $D
        Add-NetJob $hj
    }
    # UPnP の機器の説明（XML）から、名前・メーカー・機種・種類を読む
    function Start-UpnpDescription($D, [string]$Url) {
        $hj = New-HttpJob $Url 3500 {
            param($j)
            $b = Get-TaskResult $j
            if (-not $b) { return }
            $d = $j.Dev
            try {
                $x = [System.Text.Encoding]::UTF8.GetString($b)
                $get = { param($tag) if ($x -match "(?s)<$tag>(.*?)</$tag>") { ([System.Net.WebUtility]::HtmlDecode($Matches[1]) -replace '\s+', ' ').Trim() } else { '' } }
                $fn = & $get 'friendlyName'; $mf = & $get 'manufacturer'; $mn = & $get 'modelName'; $mnum = & $get 'modelNumber'; $dt = & $get 'deviceType'
                if ($fn) { $d.UpnpName = $fn }
                if ($mf -and -not $d.Vendor) { $d.Vendor = $mf }
                $m = (@($mn, $mnum) | Where-Object { $_ } | Select-Object -Unique) -join ' '
                if ($m -and -not $d.Model) { $d.Model = $m }
                if ($dt -match 'device:([^:]+)') { $d.UpnpType = $Matches[1] }
            } catch {}
            Update-ScanRow $d
        }
        $hj.Dev = $D
        Add-NetJob $hj
    }
    # ----- UDP の問い合わせ（答えを待つ受け口） -----
    function Open-ScanUdp([bool]$Multicast) {
        try {
            $u = New-Object System.Net.Sockets.UdpClient (New-Object System.Net.IPEndPoint ([System.Net.IPAddress]::Parse($NS.Net.IP)), 0)
            if ($Multicast) {
                # 選んだネットワークの口から送る（有線と Wi-Fi の両方があるPCで、違う口に出ないように）
                $ipb = [System.Net.IPAddress]::Parse($NS.Net.IP).GetAddressBytes()
                $u.Client.SetSocketOption([System.Net.Sockets.SocketOptionLevel]::IP, [System.Net.Sockets.SocketOptionName]::MulticastInterface, [System.BitConverter]::ToInt32($ipb, 0))
                $u.Client.SetSocketOption([System.Net.Sockets.SocketOptionLevel]::IP, [System.Net.Sockets.SocketOptionName]::MulticastTimeToLive, 1)
            }
            return $u
        } catch { return $null }
    }
    function Start-UdpListener($Udp, [scriptblock]$OnPacket) {
        if (-not $Udp) { return }
        Add-NetJob @{
            Udp = $Udp; OnPacket = $OnPacket; Timeout = 120000
            Start = { param($j) $j.Udp.ReceiveAsync() }
            Abort = { param($j) try { $j.Udp.Close() } catch {} }
            Done = {
                param($j)
                $r = Get-TaskResult $j
                if (-not $r) { return }      # 閉じた（時間切れ・止めた）
                try { & $j.OnPacket ($r.RemoteEndPoint.Address.ToString()) $r.Buffer } catch {}
                # 届いている残りの答えは、ここでまとめて読む（1つずつ待つと遅い）
                try {
                    $n = 0
                    while ($j.Udp.Available -gt 0 -and $n -lt 200) {
                        $from = New-Object System.Net.IPEndPoint ([System.Net.IPAddress]::Any), 0
                        $buf = $j.Udp.Receive([ref]$from)
                        try { & $j.OnPacket ($from.Address.ToString()) $buf } catch {}
                        $n++
                    }
                } catch { return }
                Start-UdpListener $j.Udp $j.OnPacket
            }
        }
    }
    function Close-ScanSockets {
        foreach ($k in @($NS.Udp.Keys)) { try { $NS.Udp[$k].Close() } catch {} }
        $NS.Udp = @{}
    }
    $onNb = {
        param($ip, $buf)
        $r = Read-NbStatReply $buf
        if (-not $r) { return }
        $d = Add-ScanDevice $ip $null $r.Mac
        if (-not $d) { return }
        $d.NbName = $r.Name; $d.NbGroup = $r.Group
        if ($r.Mac) { $d.NbMac = $r.Mac }
        Update-ScanRow $d
    }
    $onSnmp = {
        param($ip, $buf)
        $d = $NS.Devices[$ip]
        if (-not $d) { return }
        $descr = Read-SnmpString $buf 1
        $name = Read-SnmpString $buf 5
        if ($descr) { if ($descr.Length -gt 160) { $descr = $descr.Substring(0, 160) }; $d.Snmp = $descr }
        if ($name) { $d.SnmpName = $name }
        Update-ScanRow $d
    }
    $onMdns = {
        param($ip, $buf)
        $r = Read-MdnsReply $buf
        if (-not $r.Host -and -not $r.Services.Count -and -not $r.Model) { return }
        $d = Add-ScanDevice $ip $null ''
        if (-not $d) { return }
        $nm = ([string]$r.Host -replace '\.local\.?$', '')
        if ($nm -and -not $d.MdnsName) { $d.MdnsName = $nm }
        elseif ($r.Instance -and -not $d.MdnsName) { $d.MdnsName = [string]$r.Instance }
        $svc = @(@(([string]$d.Mdns) -split ' ') + @($r.Services) | Where-Object { $_ } | Select-Object -Unique)
        $d.Mdns = $svc -join ' '
        if ($r.Model -and -not $d.Model) { $d.Model = [string]$r.Model }
        Update-ScanRow $d
    }
    $onSsdp = {
        param($ip, $buf)
        $t = [System.Text.Encoding]::ASCII.GetString($buf)
        $d = Add-ScanDevice $ip $null ''
        if (-not $d) { return }
        $d.Ssdp = $true
        if ($t -match '(?im)^SERVER:\s*(.+?)\s*$' -and -not $d.Server) { $d.Server = $Matches[1] }
        if ($t -match '(?im)^LOCATION:\s*(http://[^\s]+)\s*$' -and -not $d.Upnp) {
            $loc = $Matches[1]
            try { $u = [uri]$loc; if ($u.Host -eq $ip) { $d.Upnp = $true; Start-UpnpDescription $d $loc } } catch {}
        }
        Update-ScanRow $d
    }
    $onWsd = {
        param($ip, $buf)
        $r = Read-WsdReply ([System.Text.Encoding]::UTF8.GetString($buf))
        if (-not $r.Types) { return }
        $d = Add-ScanDevice $ip $null ''
        if (-not $d) { return }
        $d.Wsd = if ($r.Kind) { $r.Kind } else { $r.Types }
        if ($r.Name -and -not $d.UpnpName) { $d.UpnpName = $r.Name }
        if ($r.Model -and -not $d.Model) { $d.Model = $r.Model }
        Update-ScanRow $d
    }

    function Finish-Scan([bool]$Stopped) {
        $NS.Timers.Clear()
        Close-ScanSockets
        # v1.18.0：IP の重複の疑い（名前の問い合わせ（NetBIOS）の答えの MAC と、通信の記録（ARP）の MAC が違う）と、このPCの記録
        foreach ($d in $NS.Devices.Values) { $d.DupMac = ''; if ($d.ArpMac -and $d.NbMac -and $d.ArpMac -ne $d.NbMac) { $d.DupMac = $d.NbMac } }
        $NS.Conflicts = Get-IpConflictEvents
        $NS.LastStopped = $Stopped
        Update-ScanList
        $devs = @($NS.Devices.Values)
        $groups = @($devs | Where-Object { $_.Kind -ne 'このPC' } | Group-Object { ([string]$_.Kind -replace '（.*?）', '') } |
            Sort-Object @{ Expression = { Get-NetKindRank $_.Name } } | ForEach-Object { "{0} {1}" -f $_.Name, $_.Count })
        $sec = [math]::Round(((Get-Date) - $NS.StartedAt).TotalSeconds)
        $lblScan.Text = ("{0}：{1} 台（{2}秒）" -f $(if ($Stopped) { "途中まで" } else { "完了" }), $devs.Count, $sec)
        $pbScan.Style = "Continuous"; $pbScan.Value = 100
        $nRisk = @($devs | Where-Object { @($_.Risks | Where-Object { $_.Level -ne '注意' }).Count }).Count
        $nDup = @($devs | Where-Object { $_.DupMac }).Count + @($NS.Conflicts).Count
        if ($groups.Count) {
            $lblScanNote.Text = "見つかった機器：" + ($groups -join "・") + "。" +
                $(if ($nDup) { "IP の重複の疑いあり（「空いているIP・重複」で確認）。" } else { "" }) +
                $(if ($nRisk) { "注意の要る機器 {0} 台（色つきの行。「セキュリティ簡易チェック」で確認）。" -f $nRisk } else { "種類は推定です。" })
            $lblScanNote.ForeColor = if ($nRisk -or $nDup) { $clrWarnC } else { $clrNote }
        }
        $btnScan.Enabled = $true; $btnScanStop.Enabled = $false
        $has = ($devs.Count -gt 0)
        $btnCsv.Enabled = $has; $btnCopyScan.Enabled = $has; $btnSendScan.Enabled = $has; $btnMapDraw.Enabled = $has
        $btnFreeIp.Enabled = $has; $btnSecurity.Enabled = $has
        $NS.Busy = ''
        $NS.Sent = $false
        if ($has) { Update-NetMap }
        # 途中で止めたときは送らない（足りない一覧で「前回見つからない」が増えないように）
        if (-not $Stopped -and ($chkAutoSend.Checked -or $NS.Auto) -and $has) { $NS.SendSoon = $true }
        elseif ($NS.Auto) { $NS.AutoResult = '機器が見つからなかったので、送りませんでした'; $f.Close() }
    }
    # ping が全部終わったら：通信の記録（ARP）から、ping に答えない機器も拾う
    function Start-ScanArp {
        $n = $NS.Net
        Set-ScanProgress "通信の記録（ARP）を確認しています…"
        try {
            $nb = Get-NetNeighbor -AddressFamily IPv4 -ErrorAction Stop | Where-Object {
                $_.LinkLayerAddress -and $_.LinkLayerAddress -notmatch '^(00-00-00-00-00-00|FF-FF-FF-FF-FF-FF|01-00-5E)' -and [string]$_.State -ne 'Unreachable'
            }
            foreach ($e in $nb) {
                $d = Add-ScanDevice ([string]$e.IPAddress) $null ([string]$e.LinkLayerAddress)
                if ($d) { $d.ArpMac = ([string]$e.LinkLayerAddress).ToUpper() }
            }
        } catch {}
        if ($n.Gateway -and -not $NS.Devices.ContainsKey($n.Gateway)) { [void](Add-ScanDevice $n.Gateway $null '') }
        Set-ScanProgress "名前・機種・ポートを確認しています…"
        # 遅れて届く答え（NetBIOS・SNMP・mDNS など）を少し待ってから受け口を閉じ、残りの仕事が終わったら完了
        Add-NetTimer 2500 { Close-ScanSockets; $NS.AfterIdle = { Finish-Scan $false } }
    }
    function Start-NetScan {
        if ($NS.Busy -or -not $NS.Net) { return }
        $n = $NS.Net
        $NS.Busy = 'scan'; $NS.Stop = $false; $NS.StartedAt = Get-Date; $NS.Timers.Clear(); $NS.AfterIdle = $null
        $btnScan.Enabled = $false; $btnScanStop.Enabled = $true
        foreach ($b in @($btnCsv, $btnCopyScan, $btnSendScan, $btnPingSel, $btnWebSel, $btnMapDraw, $btnFreeIp, $btnSecurity)) { $b.Enabled = $false }
        $lblSend.Text = ""; $lblSend.ForeColor = $clrNote
        $lvScan.Items.Clear(); $NS.Devices = @{}
        $pbScan.Style = "Marquee"; $pbScan.MarqueeAnimationSpeed = 30
        $targets = Get-ScanTargets $n
        $NS.Targets = $targets
        if ($targets.Count -eq 0) { $NS.Busy = ''; $btnScan.Enabled = $true; $btnScanStop.Enabled = $false; $pbScan.Style = "Continuous"; $lblScan.Text = "このネットワークは小さすぎて調べられません"; return }
        $NS.Lo = ConvertTo-IpNumber $targets[0]; $NS.Hi = ConvertTo-IpNumber $targets[$targets.Count - 1]
        $me = ConvertTo-IpNumber $n.IP
        if ($me -lt $NS.Lo) { $NS.Lo = $me }; if ($me -gt $NS.Hi) { $NS.Hi = $me }
        Set-ScanProgress "機器を探しています…"
        [void](Add-ScanDevice $n.IP 0 $n.Mac)

        # 問い合わせの受け口を開き、mDNS・UPnP・WS-Discovery はネットワーク全体へ一度に聞く
        $NS.Udp = @{ nb = (Open-ScanUdp $false); snmp = (Open-ScanUdp $false); mdns = (Open-ScanUdp $true); ssdp = (Open-ScanUdp $true); wsd = (Open-ScanUdp $true) }
        Start-UdpListener $NS.Udp.nb $onNb
        Start-UdpListener $NS.Udp.snmp $onSnmp
        Start-UdpListener $NS.Udp.mdns $onMdns
        Start-UdpListener $NS.Udp.ssdp $onSsdp
        Start-UdpListener $NS.Udp.wsd $onWsd
        $sendMulti = {
            $q = New-MdnsQuery
            try { [void]$NS.Udp.mdns.Send($q, $q.Length, (New-Object System.Net.IPEndPoint ([System.Net.IPAddress]::Parse('224.0.0.251')), 5353)) } catch {}
            $q = New-SsdpSearch
            try { [void]$NS.Udp.ssdp.Send($q, $q.Length, (New-Object System.Net.IPEndPoint ([System.Net.IPAddress]::Parse('239.255.255.250')), 1900)) } catch {}
        }
        & $sendMulti
        $q = New-WsdProbe
        try { [void]$NS.Udp.wsd.Send($q, $q.Length, (New-Object System.Net.IPEndPoint ([System.Net.IPAddress]::Parse('239.255.255.250')), 3702)) } catch {}
        Add-NetTimer 1200 $sendMulti      # UDP は落ちることがあるので、もう一度だけ聞く

        # ping（見つかった機器から、すぐ名前・ポートを調べ始める）
        $NS.PingLeft = $targets.Count
        foreach ($ip in $targets) {
            Add-NetJob (New-PingJob $ip 900 {
                param($j)
                $r = Get-TaskResult $j
                if ($r -and [string]$r.Status -eq 'Success') { [void](Add-ScanDevice $j.Ip ([int]$r.RoundtripTime) '') }
                $NS.PingLeft = $NS.PingLeft - 1
                if ($NS.PingLeft -eq 0 -and -not $NS.Stop) { Add-NetTimer 0 { Start-ScanArp } }
            })
        }
    }
    function Stop-NetScan {
        $NS.Stop = $true
        $NS.Timers.Clear()
        Stop-NetJobs
        Close-ScanSockets
        $NS.AfterIdle = $null
        Finish-Scan $true
    }
    # 選んだ機器の詳しい情報（なぜその種類と判定したかも出す）
    function Show-ScanDetail {
        if ($lvScan.SelectedItems.Count -eq 0) { $btnPingSel.Enabled = $false; $btnWebSel.Enabled = $false; return }
        $d = $NS.Devices[[string]$lvScan.SelectedItems[0].Tag]
        if (-not $d) { return }
        $btnPingSel.Enabled = $true
        $btnWebSel.Enabled = [bool](Get-DeviceWebUrl $d)
        $lines = New-Object System.Collections.ArrayList
        [void]$lines.Add(("{0}　{1}　MAC {2}{3}" -f $d.Kind, $d.IP, $(if ($d.Mac) { $d.Mac } else { '不明' }), $(if ($d.Vendor) { "（$($d.Vendor)）" } else { '' })))
        $names = @()
        if ($d.NbName) { $names += ("PC名 {0}{1}" -f $d.NbName, $(if ($d.NbGroup) { "（ワークグループ $($d.NbGroup)）" } else { '' })) }
        if ($d.Host) { $names += "DNS $($d.Host)" }
        if ($d.MdnsName) { $names += "mDNS $($d.MdnsName)" }
        if ($d.UpnpName) { $names += "機器の名前 $($d.UpnpName)" }
        if ($d.SnmpName) { $names += "SNMP名 $($d.SnmpName)" }
        if ($names.Count) { [void]$lines.Add("名前：" + ($names -join ' / ')) }
        if ($d.LedgerName -or $d.LedgerNote) { [void]$lines.Add("PC管理の台帳：" + ((@($d.LedgerName, $d.LedgerKind, $d.LedgerNote) | Where-Object { $_ }) -join ' / ')) }
        foreach ($r in @($d.Risks)) { [void]$lines.Add(("⚠ [{0}] {1}" -f $r.Level, $r.Text)) }
        $info = @()
        if ($d.Model) { $info += "機種 $($d.Model)" }
        if ($d.Snmp) { $info += "SNMP「$($d.Snmp)」" }
        if ($d.Title) { $info += "管理画面「$($d.Title)」" }
        if ($d.Server) { $info += "Server $($d.Server)" }
        if ($d.UpnpType) { $info += "UPnP $($d.UpnpType)" }
        if ($d.Mdns) { $info += "mDNS $($d.Mdns)" }
        if ($d.Wsd) { $info += "WS-Discovery $($d.Wsd)" }
        if ($info.Count) { [void]$lines.Add("手がかり：" + ($info -join ' / ')) }
        [void]$lines.Add(("ポート：{0}　応答：{1}" -f $(if ($d.Ports.Count) { (@($d.Ports | Sort-Object) -join ',') } else { 'なし' }), $(if ($null -ne $d.Ms) { "$($d.Ms)ms" } else { 'ping に答えない' })))
        $txtDetail.Text = $lines -join "`r`n"
    }
    function Get-DeviceWebUrl($D) {
        if ($D.Ports -contains 80) { return "http://$($D.IP)/" }
        if ($D.Ports -contains 443) { return "https://$($D.IP)/" }
        if ($D.Ports -contains 8080) { return "http://$($D.IP):8080/" }
        if ($D.Ports -contains 8443) { return "https://$($D.IP):8443/" }
        if ($D.Ports -contains 5000) { return "http://$($D.IP):5000/" }
        return ''
    }

    # ===== ネットワーク図を描く =====
    function Update-NetMap {
        $model = Get-NetMapModel @($NS.Devices.Values) $NS.Net
        if ($NS.MapBmp) { try { $picMap.Image = $null; $NS.MapBmp.Dispose() } catch {} }
        $NS.MapBmp = Draw-NetMapImage $model
        $picMap.Image = $NS.MapBmp
        $btnMapSave.Enabled = $true; $btnMapCopy.Enabled = $true; $btnMapDraw.Enabled = $true
        $lblMap.Text = "見つかった機器 {0} 台から描きました（{1}）。" -f ($NS.Devices.Count - 1), (Get-Date -Format 'HH:mm')
    }
    $btnScan.Add_Click({ Start-NetScan })
    $btnScanStop.Add_Click({ Stop-NetScan })
    $cmbFilter.Add_SelectedIndexChanged({ if (-not $NS.Busy) { Update-ScanList } })
    $lvScan.Add_ColumnClick({
        param($sender, $e)
        if ($NS.Busy) { return }
        if ($NS.SortCol -eq $e.Column) { $NS.SortDesc = -not $NS.SortDesc } else { $NS.SortCol = $e.Column; $NS.SortDesc = $false }
        Update-ScanList
    })
    $lvScan.Add_SelectedIndexChanged({ Show-ScanDetail })
    $btnMapDraw.Add_Click({ Update-NetMap })
    $btnMapSave.Add_Click({
        if (-not $NS.MapBmp) { return }
        $dlg = New-Object System.Windows.Forms.SaveFileDialog
        $dlg.Filter = "PNG 画像 (*.png)|*.png"
        $dlg.FileName = "network_map_{0}_{1}.png" -f $env:COMPUTERNAME, (Get-Date -Format 'yyyyMMdd_HHmm')
        try { $dlg.InitialDirectory = $script:LogDir } catch {}
        if ($dlg.ShowDialog($f) -ne [System.Windows.Forms.DialogResult]::OK) { return }
        try { $NS.MapBmp.Save($dlg.FileName, [System.Drawing.Imaging.ImageFormat]::Png) } catch { [System.Windows.Forms.MessageBox]::Show($f, "保存できませんでした：" + $_.Exception.Message) | Out-Null }
    })
    $btnMapCopy.Add_Click({ if ($NS.MapBmp) { try { [System.Windows.Forms.Clipboard]::SetImage($NS.MapBmp) } catch {} } })
    $btnTest.Add_Click({ Start-NetTest })

    # ----- PC管理の「ネットワーク機器台帳」へ送る（v1.16.0。PC管理 v0.163.0〜） -----
    #   どの顧客の台帳に入れるかは、サーバーがこのPCのシリアル（取れない時はコンピューター名）で決める。
    #   なので、このPCの情報を一度も送っていないと入らない（先に「Go！」で送る）。
    function Send-ScanToPmp {
        $n = $NS.Net
        if (-not $n -or $NS.Devices.Count -eq 0) { return }
        if (-not [string]$script:config.GasUrl) {
            $lblSend.ForeColor = $clrNg; $lblSend.Text = "送信先URLが入っていないので送れません"
            if ($NS.Auto) { $NS.AutoResult = $lblSend.Text; $f.Close() }
            return
        }
        $list = New-Object System.Collections.ArrayList
        foreach ($d in @($NS.Devices.Values | Sort-Object { $_.Num })) {
            [void]$list.Add([ordered]@{
                ip = [string]$d.IP; mac = [string]$d.Mac; host = (Get-NetDeviceName $d); kind = [string]$d.Kind; vendor = [string]$d.Vendor
                title = $(if ($d.Model) { [string]$d.Model } elseif ($d.Snmp) { ([string]$d.Snmp).Split("`n")[0] } else { [string]$d.Title })
                server = [string]$d.Server; ports = (@($d.Ports | Sort-Object) -join ','); risks = (Get-NetRiskText $d.Risks)
            })
        }
        $serial = ""; try { $serial = [string](Get-SerialNumberSafe) } catch {}
        $body = [ordered]@{
            kind = 'netscan'; token = [string]$script:config.ApiToken; serial = $serial; computerName = $env:COMPUTERNAME; toolVersion = $script:AppVersion; auto = [bool]$NS.Auto
            network = [ordered]@{ ip = [string]$n.IP; prefix = [int]$n.Prefix; gateway = [string]$n.Gateway; name = [string]$n.Name; wireless = [bool]$n.Wireless }
            devices = $list.ToArray()
        } | ConvertTo-Json -Depth 5 -Compress
        if ($NS.Busy) { return }
        $NS.Busy = 'send'
        $btnSendScan.Enabled = $false; $btnScan.Enabled = $false
        $lblSend.ForeColor = $clrNote; $lblSend.Text = "PC管理へ送っています…（数秒かかります）"
        $f.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        [System.Windows.Forms.Application]::DoEvents()
        $msg = ""
        $result = 'rejected'
        try {
            $result = Send-ToServer -Config $script:config -Body ([System.Text.Encoding]::UTF8.GetBytes($body)) -TimeoutSec 60 -Message ([ref]$msg)
        } catch { $msg = $_.Exception.Message }
        $f.Cursor = [System.Windows.Forms.Cursors]::Default
        $NS.Busy = ''
        $btnSendScan.Enabled = $true; $btnScan.Enabled = $true
        $r = $script:LastServerReply
        if ($result -eq 'ok' -and $r -and $null -ne $r.PSObject.Properties['added']) {
            $NS.Sent = $true
            $lblSend.ForeColor = $clrOk
            $lblSend.Text = "台帳に送りました（{0}{1}：新しく {2} 台・更新 {3} 台）" -f $(if ($r.customerName) { [string]$r.customerName } else { "" }), $(if ($r.customerName) { " の台帳" } else { "台帳" }), $r.added, $r.updated
            if ($null -ne $r.PSObject.Properties['unknownNetwork'] -and $r.unknownNetwork) {
                $lblSend.ForeColor = $clrWarnC
                $lblSend.Text = "このネットワークは台帳にまだ無いので、自動スキャンの結果は入れませんでした（はじめは画面からスキャンして送ってください）"
            }
            # v1.18.0：台帳で付けた名前・直した種類を、一覧と図に出す
            if ($null -ne $r.PSObject.Properties['names']) { try { Set-LedgerNames $r.names } catch {} }
        } elseif ($result -eq 'ok') {
            $lblSend.ForeColor = $clrWarnC; $lblSend.Text = "送信先の PC管理が古く、台帳に入りませんでした（PC管理を v0.163.0 以上に）"
        } else {
            $lblSend.ForeColor = $clrNg; $lblSend.Text = "送れませんでした：" + $msg
        }
        if ($NS.Auto) { $NS.AutoResult = $lblSend.Text; $f.Close() }
    }
    # PC管理の台帳の名前・種類・備考を、見つかった機器に結びつける（MAC で。MAC の無い行は IP で）
    function Set-LedgerNames($Names) {
        $byMac = @{}; $byIp = @{}
        foreach ($x in @($Names)) {
            if (-not $x) { continue }
            if ([string]$x.mac) { $byMac[([string]$x.mac).ToUpper()] = $x } elseif ([string]$x.ip) { $byIp[[string]$x.ip] = $x }
        }
        foreach ($d in $NS.Devices.Values) {
            $x = $null
            $m = ([string]$d.Mac).ToUpper()
            if ($m -and $byMac.ContainsKey($m)) { $x = $byMac[$m] } elseif ($byIp.ContainsKey([string]$d.IP)) { $x = $byIp[[string]$d.IP] }
            if (-not $x) { continue }
            $d.LedgerName = [string]$x.name; $d.LedgerKind = [string]$x.kind; $d.LedgerNote = [string]$x.note
        }
        Update-ScanList
        if ($NS.Devices.Count) { Update-NetMap }
    }
    $btnSendScan.Add_Click({ Send-ScanToPmp })
    $chkAutoSend.Add_CheckedChanged({ try { Set-ConfigValues -Config $script:config -Values @{ NetScanAutoSend = $chkAutoSend.Checked } } catch {} })

    function Get-ScanTable {
        $rows = @("種類`tIPアドレス`t名前`tメーカー・機種`tMACアドレス`t開いているポート`t応答`tワークグループ`tSNMP`t管理画面のタイトル`t注意")
        foreach ($d in (Get-SortedDevices)) {
            $rows += (@($d.Kind, $d.IP, (Get-NetDeviceName $d), (Get-NetDeviceModel $d), $d.Mac, (@($d.Ports | Sort-Object) -join ','),
                $(if ($null -ne $d.Ms) { "$($d.Ms)ms" } else { "-" }), $d.NbGroup, $d.Snmp, $d.Title, (Get-NetRiskText $d.Risks)) | ForEach-Object { ([string]$_) -replace "[`t`r`n]", ' ' }) -join "`t"
        }
        return $rows
    }
    $btnCopyScan.Add_Click({ try { [System.Windows.Forms.Clipboard]::SetText(((Get-ScanTable) -join "`r`n")) } catch {} })
    $btnCsv.Add_Click({
        $dlg = New-Object System.Windows.Forms.SaveFileDialog
        $dlg.Filter = "CSV (*.csv)|*.csv"
        $dlg.FileName = "network_{0}_{1}.csv" -f $env:COMPUTERNAME, (Get-Date -Format 'yyyyMMdd_HHmm')
        try { $dlg.InitialDirectory = $script:LogDir } catch {}
        if ($dlg.ShowDialog($f) -ne [System.Windows.Forms.DialogResult]::OK) { return }
        $csv = @(Get-ScanTable | ForEach-Object { '"' + (($_ -split "`t") | ForEach-Object { $_ -replace '"', '""' }) -join '","' + '"' })
        try {
            [System.IO.File]::WriteAllText($dlg.FileName, ($csv -join "`r`n"), (New-Object System.Text.UTF8Encoding $true))   # Excel で文字化けしないよう BOM つき
        } catch { [System.Windows.Forms.MessageBox]::Show($f, "保存できませんでした：" + $_.Exception.Message) | Out-Null }
    })
    $btnCopyTest.Add_Click({
        $lines = @(("ネットワークテスト（{0}  {1}）" -f $env:COMPUTERNAME, (Get-Date -Format 'yyyy/MM/dd HH:mm')))
        $lines += $lblNetInfo.Text
        $lines += "判定：" + $lblVerdict.Text
        foreach ($it in $lvTest.Items) { $lines += ("{0}：{1}　{2}" -f $it.SubItems[0].Text, $it.SubItems[1].Text, $it.SubItems[2].Text) }
        if ($txtPingOut.Text) { $lines += ""; $lines += $txtPingOut.Text.TrimEnd() }
        try { [System.Windows.Forms.Clipboard]::SetText(($lines -join "`r`n")) } catch {}
    })
    $openWeb = {
        if ($lvScan.SelectedItems.Count -eq 0) { return }
        $d = $NS.Devices[[string]$lvScan.SelectedItems[0].Tag]
        $url = if ($d) { Get-DeviceWebUrl $d } else { '' }
        if (-not $url) { $url = "http://$([string]$lvScan.SelectedItems[0].Tag)/" }
        try { Start-Process $url } catch {}
    }
    $lvScan.Add_DoubleClick($openWeb)
    $btnWebSel.Add_Click($openWeb)
    $btnPingSel.Add_Click({
        if ($lvScan.SelectedItems.Count -eq 0) { return }
        $tabs.SelectedTab = $pgTest
        Start-PingRun ([string]$lvScan.SelectedItems[0].Tag)
    })
    $btnCloseNet.Add_Click({ $f.Close() })
    $btnFreeIp.Add_Click({ Show-NetTextDialog $f "空いている IP アドレス・IP の重複" (Get-FreeIpText $NS.Net @($NS.Devices.Values) $NS.Targets $NS.Conflicts ([bool]$NS.LastStopped)) 'free_ip' })
    $btnSecurity.Add_Click({
        if (-not $NS.WifiCur -and $NS.Net -and $NS.Net.Wireless) { try { $NS.WifiCur = Read-WlanInterface (Invoke-Netsh 'wlan show interfaces') } catch {} }
        Show-NetTextDialog $f "ネットワークの簡易セキュリティチェック" (Get-SecurityText $NS.Net @($NS.Devices.Values) $NS.WifiCur) 'security'
    })

    # ----- 仕事を回すタイマー（0.1秒ごと） -----
    $engine = New-Object System.Windows.Forms.Timer
    $engine.Interval = 50
    $engine.Add_Tick({
        # 自動スキャン（画面なし）が長引いたら、やめて閉じる
        if ($NS.Auto -and ((Get-Date) - $NS.AutoStart).TotalSeconds -gt 300) { $NS.Auto = $false; $NS.AutoResult = '時間がかかりすぎたので、途中でやめました'; $f.Close(); return }
        # 時間を決めた仕事（受け口を閉じる・もう一度聞く など）
        $now = Get-Date
        if ($NS.Timers.Count) {
            foreach ($t in @($NS.Timers)) {
                if ($t.At -le $now) { $NS.Timers.Remove($t); try { & $t.Do } catch {} }
            }
        }
        for ($i = $NS.Running.Count - 1; $i -ge 0; $i--) {
            $j = $NS.Running[$i]
            if ($j.Task.IsCompleted) { $NS.Running.RemoveAt($i); Complete-NetJob $j }
            elseif (($now - $j.Started).TotalMilliseconds -gt $j.Timeout) {
                $j.TimedOut = $true
                $NS.Running.RemoveAt($i)
                try { if ($j.Abort) { & $j.Abort $j } } catch {}
                Complete-NetJob $j
            }
        }
        $started = 0
        while ($NS.Running.Count -lt $NS.Max -and $NS.Queue.Count -gt 0 -and $started -lt 150) {
            $j = $NS.Queue.Dequeue()
            $started++
            try { $j.Task = & $j.Start $j; $j.Started = Get-Date; [void]$NS.Running.Add($j) }
            catch { $j.Failed = $true; Complete-NetJob $j }
        }
        if ($NS.Running.Count -eq 0 -and $NS.Queue.Count -eq 0 -and $NS.AfterIdle) {
            $cb = $NS.AfterIdle; $NS.AfterIdle = $null
            try { & $cb } catch { $NS.Busy = ''; $btnScan.Enabled = $true; $btnTest.Enabled = $true; $btnScanStop.Enabled = $false }
        }
        # スキャンが終わって一覧を出したあと、次の刻みで送る（一覧が先に見えるように）
        if ($NS.SendSoon -and -not $NS.Busy) { $NS.SendSoon = $false; try { Send-ScanToPmp } catch {} }
    })
    $engine.Start()
    $f.Add_FormClosing({
        param($sender, $e)
        if ($OR.On -and -not $NS.Auto) {
            $ans = [System.Windows.Forms.MessageBox]::Show($f, "途切れの記録の途中です。閉じると記録を止めます（ここまでの記録はログフォルダーに保存します）。閉じますか？", "ネットワーク診断", [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Question)
            if ($ans -ne [System.Windows.Forms.DialogResult]::Yes) { $e.Cancel = $true; return }
        }
        Stop-OutRec
        $WF.Timer.Stop()
        if ($WF.Bmp) { try { $picWifi.Image = $null; $WF.Bmp.Dispose() } catch {} }
        if ($OR.Bmp) { try { $picOut.Image = $null; $OR.Bmp.Dispose() } catch {} }
        $engine.Stop()
        if ($NS.P) { try { $NS.P.Timer.Stop() } catch {} }
        $NS.Stop = $true
        Stop-NetJobs
        Close-ScanSockets
        if ($NS.MapBmp) { try { $NS.MapBmp.Dispose() } catch {} }
    })
    $f.Add_Shown({
        if ($Auto) {
            # 自動スキャン：ゲートウェイのある、仮想でないネットワークのときだけ（ノートPCを持ち出した先などは、サーバー側でも弾く）
            if ($NS.Net -and $NS.Net.Gateway -and -not $NS.Net.Virtual) { Start-NetScan }
            else { $NS.AutoResult = 'つながっているネットワークが無いので、やめました'; $f.Close() }
            return
        }
        if ($nets.Count -gt 0) { Start-NetTest }    # 開いたらすぐネットワークテストを始める
    })

    $f.ShowDialog() | Out-Null
    $f.Dispose()
    if ($Auto) { return [string]$NS.AutoResult }
}

# =====================================================
# 実行モード分岐
# =====================================================

$config = Get-EngrowConfig
$isSilent = $Silent -or [bool]$config.SilentMode

# ----- ログファイルの共通初期化（表示・バックグラウンドどちらでも記録） -----
if (-not (Test-Path $script:LogDir)) { New-Item -ItemType Directory -Path $script:LogDir -Force | Out-Null }

# ----- ログのローテーション（古いログファイルの自動削除） -----
function Invoke-LogRotation {
    param([int]$RetentionDays = 30)

    if ($RetentionDays -le 0) { return }
    if (-not (Test-Path $script:LogDir)) { return }

    try {
        $cutoff = (Get-Date).AddDays(-$RetentionDays)
        Get-ChildItem -Path $script:LogDir -File -ErrorAction SilentlyContinue |
            Where-Object { $_.Name -like 'run_*.log' -or $_.Name -like 'repair_*.log' } |
            Where-Object { $_.LastWriteTime -lt $cutoff } |
            Remove-Item -Force -ErrorAction SilentlyContinue
    } catch {}
}
Invoke-LogRotation -RetentionDays ([int]$config.LogRetentionDays)

$script:LogFile = Join-Path $script:LogDir ("run_{0}.log" -f (Get-Date -Format "yyyyMMdd_HHmmss"))
$script:LogEncoding = New-Object System.Text.UTF8Encoding($true)

function Write-EngrowLogLine {
    param([string]$Text, [string]$Level = "Info")
    # v1.19.0：Out-File は1行ごとに重いので、.NET で直接追記する（BOM つき UTF-8 はファイルを作るときだけ付く）
    try {
        [System.IO.File]::AppendAllText($script:LogFile, ((Get-Date).ToString('HH:mm:ss') + " [$Level] $Text`r`n"), $script:LogEncoding)
    } catch {}
}

if ($isSilent) {
    # ----------------- サイレント（バックグラウンド）実行 -----------------
    # v1.9.0：GetNewClosure() を使うと、.ps1 で直接動かしたときにスクリプト内の関数が見えずログが出なかった
    $statusCb = { param($Text, $Level) Write-EngrowLogLine $Text $Level }

    # ----- 実行タイミングの分散（ジッター） -----
    $jitterMaxMinutes = [int]$config.ScheduledJitterMaxMinutes
    if ($jitterMaxMinutes -gt 0) {
        $jitterSeconds = Get-Random -Minimum 0 -Maximum ($jitterMaxMinutes * 60)
        Write-EngrowLogLine "実行タイミング分散のため ${jitterSeconds} 秒待機します" "Info"
        Start-Sleep -Seconds $jitterSeconds
    }

    Send-PendingData -Config $config -Status $statusCb

    $progressCb = { param($Step, $Title) }  # サイレント時は何もしない
    $confirmDiskHealthCb = { param($Message) $false }  # ディスク異常時は安全側で自動スキップ

    Invoke-PCInfoCollection -Config $config -Status $statusCb -Progress $progressCb -ConfirmDiskHealth $confirmDiskHealthCb

    # v1.18.0：週に1回、ネットワークをスキャンして PC管理の台帳へ送る（設定でオンにしたPCだけ。画面は出さない）
    if ([bool]$config.NetScanWeekly) {
        try { Invoke-WeeklyNetScan -Config $config -Status $statusCb } catch { Write-EngrowLogLine ("ネットワークの定期スキャンでエラー：" + $_.Exception.Message) "Warn" }
    }

    if ($config.SilentCompletionPopupEnabled) {
        try {
            $wshell = New-Object -ComObject WScript.Shell
            $timeoutSec = [int]$config.SilentCompletionPopupTimeoutSeconds
            $wshell.Popup("PC情報取得・メンテナンス処理が完了しました。", $timeoutSec, (T "msg_saved_title"), 64) | Out-Null
        } catch {
            Write-EngrowLogLine "完了ポップアップの表示に失敗しました: $($_.Exception.Message)" "Error"
        }
    }

    # ----- 自動更新（収集・送信が終わってから。差し替えのみで再起動はしない） -----
    if ($config.AutoUpdateEnabled) {
        Write-EngrowLogLine (T "log_update_check") "Info"
        $upd = Get-AvailableUpdate -Config $config
        if ($upd) {
            Write-EngrowLogLine ((T "log_update_found") + " v$($upd.version)") "Info"
            Start-SelfUpdate -Config $config -Info $upd -Status $statusCb | Out-Null
        } else {
            Write-EngrowLogLine (T "log_update_latest") "Info"
        }
    }

    exit
}

# ----------------- 通常（GUI）実行 -----------------
$script:ShowConsoleWindow = [bool]$config.ShowCommandWindow

# =====================================================
# メイン画面（v1.4.0 レイアウト）
#   ┌ ヘッダー：ツール名・PC名/OS/空き容量・設定/説明 ┐
#   │ 状態メッセージ＋プログレスバー                  │
#   │ [Go！]          │ 詳細ログ                       │
#   │ 進行状況(13)    │ 個別に手動実行（自動で詰めて並ぶ）│
#   └ ログフォルダー／結果をコピー ……… 閉じる        ┘
# =====================================================
$clrHeader  = [System.Drawing.Color]::FromArgb(33, 47, 61)
$clrHeaderSub = [System.Drawing.Color]::FromArgb(190, 203, 216)
$clrGo      = [System.Drawing.Color]::FromArgb(67, 160, 71)
$clrGoOff   = [System.Drawing.Color]::FromArgb(150, 160, 170)
$clrAccent  = [System.Drawing.Color]::FromArgb(30, 110, 200)
$clrDone    = [System.Drawing.Color]::FromArgb(46, 125, 50)
$clrMuted   = [System.Drawing.Color]::FromArgb(120, 128, 136)
$clrPanelBg = [System.Drawing.Color]::FromArgb(246, 248, 250)
$fontBase   = New-Object System.Drawing.Font("Yu Gothic UI", 9)
$fontBold   = New-Object System.Drawing.Font("Yu Gothic UI", 9, [System.Drawing.FontStyle]::Bold)

$form = New-Object System.Windows.Forms.Form
$form.Text            = T "app_title"
$form.ClientSize      = New-Object System.Drawing.Size(780, 660)
$form.StartPosition   = "CenterScreen"
$form.FormBorderStyle = "FixedDialog"
$form.MaximizeBox     = $false
$form.TopMost         = $false   # v1.8.2：強制的に最前面へ出さない（ほかの作業の邪魔にならない）
$form.BackColor       = [System.Drawing.Color]::White
$form.Font            = $fontBase
$script:MainForm      = $form

# 小さめの平たいボタンを作る（手動実行・フッター用）
function New-FlatButton {
    param([string]$Text, [int]$Width = 160, [int]$Height = 32)
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $Text
    $b.Size = New-Object System.Drawing.Size($Width, $Height)
    $b.FlatStyle = "Flat"
    $b.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(200, 206, 212)
    $b.FlatAppearance.MouseOverBackColor = [System.Drawing.Color]::FromArgb(232, 240, 250)
    $b.BackColor = [System.Drawing.Color]::White
    $b.Cursor = [System.Windows.Forms.Cursors]::Hand
    return $b
}

# ----- ヘッダー -----
$header = New-Object System.Windows.Forms.Panel
$header.Location = New-Object System.Drawing.Point(0, 0)
$header.Size = New-Object System.Drawing.Size(780, 70)
$header.BackColor = $clrHeader
$form.Controls.Add($header)

$lblAppTitle = New-Object System.Windows.Forms.Label
$lblAppTitle.Text = T "app_title"
$lblAppTitle.Font = New-Object System.Drawing.Font("Yu Gothic UI", 15, [System.Drawing.FontStyle]::Bold)
$lblAppTitle.ForeColor = [System.Drawing.Color]::White
$lblAppTitle.Location = New-Object System.Drawing.Point(16, 8)
$lblAppTitle.AutoSize = $true
$header.Controls.Add($lblAppTitle)

# このPCの要約（起動時に軽く取れるものだけ）
$pcOs = ""
# v1.10.0：WMI は最初の問い合わせが遅いので、レジストリから読む（Windows 11 もレジストリ上は「Windows 10」と書かれているため直す）
try {
    $cv = Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -ErrorAction Stop
    $pcOs = [string]$cv.ProductName
    if ([int]$cv.CurrentBuildNumber -ge 22000) { $pcOs = $pcOs -replace 'Windows 10', 'Windows 11' }
} catch {}
$pcFree = Get-FreeSpaceGB
$pcFreeText = if ($null -ne $pcFree) { "$pcFree GB" } else { "-" }
$lblPcSummary = New-Object System.Windows.Forms.Label
$lblPcSummary.Text = (T "pc_summary") -f $env:COMPUTERNAME, $pcOs, $pcFreeText
$lblPcSummary.ForeColor = $clrHeaderSub
$lblPcSummary.Location = New-Object System.Drawing.Point(18, 44)
$lblPcSummary.Size = New-Object System.Drawing.Size(540, 18)
$header.Controls.Add($lblPcSummary)

$btnSettings = New-Object System.Windows.Forms.Button
$btnSettings.Text = T "btn_settings"
$btnSettings.Location = New-Object System.Drawing.Point(580, 12)
$btnSettings.Size = New-Object System.Drawing.Size(88, 30)
$btnSettings.FlatStyle = "Flat"
$btnSettings.ForeColor = [System.Drawing.Color]::White
$btnSettings.FlatAppearance.BorderColor = $clrHeaderSub
$btnSettings.Cursor = [System.Windows.Forms.Cursors]::Hand
$header.Controls.Add($btnSettings)

$btnHelp = New-Object System.Windows.Forms.Button
$btnHelp.Text = T "btn_help"
$btnHelp.Location = New-Object System.Drawing.Point(676, 12)
$btnHelp.Size = New-Object System.Drawing.Size(88, 30)
$btnHelp.FlatStyle = "Flat"
$btnHelp.ForeColor = [System.Drawing.Color]::White
$btnHelp.FlatAppearance.BorderColor = $clrHeaderSub
$btnHelp.Cursor = [System.Windows.Forms.Cursors]::Hand
$btnHelp.Add_Click({ Show-HelpForm })
$header.Controls.Add($btnHelp)

$versionLabel = New-Object System.Windows.Forms.Label
$versionLabel.Text = "v$($script:AppVersion)"
$versionLabel.ForeColor = $clrHeaderSub
$versionLabel.Location = New-Object System.Drawing.Point(580, 46)
$versionLabel.Size = New-Object System.Drawing.Size(184, 18)
$versionLabel.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight
$header.Controls.Add($versionLabel)

# ----- 状態メッセージとプログレスバー -----
$titleLabel = New-Object System.Windows.Forms.Label
$titleLabel.Text = T "go_hint"
$titleLabel.Font = New-Object System.Drawing.Font("Yu Gothic UI", 11, [System.Drawing.FontStyle]::Bold)
$titleLabel.Location = New-Object System.Drawing.Point(16, 82)
$titleLabel.Size = New-Object System.Drawing.Size(748, 26)
$form.Controls.Add($titleLabel)

$progressBar = New-Object System.Windows.Forms.ProgressBar
$progressBar.Location = New-Object System.Drawing.Point(16, 110)
$progressBar.Size = New-Object System.Drawing.Size(748, 14)
$progressBar.Minimum = 0
$progressBar.Maximum = 13
$progressBar.Value = 0
$form.Controls.Add($progressBar)

# ----- 左：Go！ボタン -----
$btnGo = New-Object System.Windows.Forms.Button
$btnGo.Text = "▶  " + (T "btn_go")
$btnGo.Font = New-Object System.Drawing.Font("Yu Gothic UI", 20, [System.Drawing.FontStyle]::Bold)
$btnGo.Size = New-Object System.Drawing.Size(230, 80)
$btnGo.Location = New-Object System.Drawing.Point(16, 138)
$btnGo.BackColor = $clrGo
$btnGo.ForeColor = [System.Drawing.Color]::White
$btnGo.FlatStyle = "Flat"
$btnGo.FlatAppearance.BorderSize = 0
$btnGo.FlatAppearance.MouseOverBackColor = [System.Drawing.Color]::FromArgb(56, 142, 60)
$btnGo.FlatAppearance.MouseDownBackColor = [System.Drawing.Color]::FromArgb(46, 125, 50)
$btnGo.Cursor = [System.Windows.Forms.Cursors]::Hand
$btnGo.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter

# ----- 角丸にする（GraphicsPathでボタンの領域そのものを丸めた形に切り抜く） -----
function Set-RoundedButtonRegion {
    param([System.Windows.Forms.Button]$Button, [int]$Radius = 22)
    $w = $Button.Width
    $h = $Button.Height
    $path = New-Object System.Drawing.Drawing2D.GraphicsPath
    $d = $Radius * 2
    $path.AddArc(0, 0, $d, $d, 180, 90)
    $path.AddArc($w - $d, 0, $d, $d, 270, 90)
    $path.AddArc($w - $d, $h - $d, $d, $d, 0, 90)
    $path.AddArc(0, $h - $d, $d, $d, 90, 90)
    $path.CloseFigure()
    $Button.Region = New-Object System.Drawing.Region($path)
}
Set-RoundedButtonRegion -Button $btnGo -Radius 16
$form.Controls.Add($btnGo)

$goHintLabel = New-Object System.Windows.Forms.Label
$goHintLabel.Text = T "go_hint_click"
$goHintLabel.Location = New-Object System.Drawing.Point(16, 222)
$goHintLabel.Size = New-Object System.Drawing.Size(230, 34)
$goHintLabel.TextAlign = [System.Drawing.ContentAlignment]::TopCenter
$goHintLabel.ForeColor = $clrMuted
$form.Controls.Add($goHintLabel)

# ----- 左：進行状況（13ステップ） -----
$stepsPanel = New-Object System.Windows.Forms.Panel
$stepsPanel.Location = New-Object System.Drawing.Point(16, 260)
$stepsPanel.Size = New-Object System.Drawing.Size(230, 330)
$stepsPanel.BackColor = $clrPanelBg
$form.Controls.Add($stepsPanel)

$lblStepsTitle = New-Object System.Windows.Forms.Label
$lblStepsTitle.Text = T "steps_title"
$lblStepsTitle.Font = $fontBold
$lblStepsTitle.Location = New-Object System.Drawing.Point(10, 8)
$lblStepsTitle.Size = New-Object System.Drawing.Size(210, 18)
$stepsPanel.Controls.Add($lblStepsTitle)

$script:StepLabels = @()
for ($i = 1; $i -le 13; $i++) {
    $sl = New-Object System.Windows.Forms.Label
    $sl.Text = "○  $i. " + (T "step_$i")
    $sl.ForeColor = $clrMuted
    $sl.Location = New-Object System.Drawing.Point(10, (30 + ($i - 1) * 22))
    $sl.Size = New-Object System.Drawing.Size(214, 20)
    $stepsPanel.Controls.Add($sl)
    $script:StepLabels += $sl
}

# ----- 右：詳細ログ -----
$lblLogTitle = New-Object System.Windows.Forms.Label
$lblLogTitle.Text = T "log_title"
$lblLogTitle.Font = $fontBold
$lblLogTitle.Location = New-Object System.Drawing.Point(262, 138)
$lblLogTitle.Size = New-Object System.Drawing.Size(502, 18)
$form.Controls.Add($lblLogTitle)

$logBox = New-Object System.Windows.Forms.RichTextBox
$logBox.Location = New-Object System.Drawing.Point(262, 158)
$logBox.Size = New-Object System.Drawing.Size(502, 284)
$logBox.ReadOnly = $true
$logBox.BackColor = [System.Drawing.Color]::White
$logBox.BorderStyle = "FixedSingle"
$logBox.Font = New-Object System.Drawing.Font("Consolas", 9.5)
$form.Controls.Add($logBox)

# ----- 右下：個別に手動実行（非表示のボタンは自動で詰まる） -----
$toolbarLabel = New-Object System.Windows.Forms.Label
$toolbarLabel.Text = T "tools_title"
$toolbarLabel.Font = $fontBold
$toolbarLabel.Location = New-Object System.Drawing.Point(262, 450)
$toolbarLabel.Size = New-Object System.Drawing.Size(502, 18)
$form.Controls.Add($toolbarLabel)

$toolsFlow = New-Object System.Windows.Forms.FlowLayoutPanel
$toolsFlow.Location = New-Object System.Drawing.Point(262, 470)
$toolsFlow.Size = New-Object System.Drawing.Size(506, 120)
$toolsFlow.FlowDirection = "LeftToRight"
$toolsFlow.WrapContents = $true
$form.Controls.Add($toolsFlow)

$btnRunRepair      = New-FlatButton (T "btn_repair")
$btnRunDiskCleanup = New-FlatButton (T "btn_diskcleanup")
$btnRunMemOpt      = New-FlatButton (T "btn_memopt")
$btnRunDefrag      = New-FlatButton (T "btn_defrag")
$btnRunWinUpdate   = New-FlatButton (T "btn_winupdate")
$btnRunMemDiag     = New-FlatButton (T "btn_memdiag")
$btnRunSmb         = New-FlatButton (T "btn_smb")
$btnRunNetwork     = New-FlatButton (T "btn_network")   # v1.15.0：ネットワーク診断（テスト・機器スキャン・ping）
$btnRunNetwork.ForeColor = [System.Drawing.Color]::FromArgb(30, 110, 200)
foreach ($b in @($btnRunNetwork, $btnRunRepair, $btnRunDiskCleanup, $btnRunMemOpt, $btnRunDefrag, $btnRunWinUpdate, $btnRunMemDiag, $btnRunSmb)) {
    $b.Margin = New-Object System.Windows.Forms.Padding(0, 0, 6, 6)
    $toolsFlow.Controls.Add($b)
}
$btnRunRepair.Visible      = $true   # v1.11.0：Go！では毎回自動で最後に行う。手動はいつでもやり直せるように
$btnRunDiskCleanup.Visible = -not [bool]$config.DiskCleanupEnabled
$btnRunMemOpt.Visible      = -not [bool]$config.MemoryOptimizeEnabled
$btnRunDefrag.Visible      = -not [bool]$config.DefragEnabled
$btnRunWinUpdate.Visible   = -not [bool]$config.WindowsUpdateCheckEnabled

# ----- フッター -----
$btnOpenLogs = New-FlatButton (T "btn_open_logs") 120 30
$btnOpenLogs.Location = New-Object System.Drawing.Point(16, 604)
$btnOpenLogs.Add_Click({
    try { Start-Process -FilePath "explorer.exe" -ArgumentList "`"$($script:LogDir)`"" } catch {}
})
$form.Controls.Add($btnOpenLogs)

$btnCopyLog = New-FlatButton (T "btn_copy_log") 120 30
$btnCopyLog.Location = New-Object System.Drawing.Point(142, 604)
$btnCopyLog.Add_Click({
    try {
        if ($logBox.TextLength -gt 0) {
            [System.Windows.Forms.Clipboard]::SetText($logBox.Text)
            $titleLabel.Text = T "msg_copied"
        }
    } catch {}
})
$form.Controls.Add($btnCopyLog)

$btnOpenReport = New-FlatButton (T "btn_open_report") 130 30
$btnOpenReport.Location = New-Object System.Drawing.Point(268, 604)
$btnOpenReport.Visible = $false
$btnOpenReport.BackColor = [System.Drawing.Color]::FromArgb(232, 240, 250)
$btnOpenReport.Add_Click({
    try { if ($script:LastReportPath -and (Test-Path $script:LastReportPath)) { Start-Process -FilePath $script:LastReportPath } } catch {}
})
$form.Controls.Add($btnOpenReport)

# 実行中に×で閉じると、裏で処理が続いて固まったように見えるため止める（v1.5.0）
$script:Busy = $false
$form.Add_FormClosing({
    param($sender, $e)
    if ($script:Busy) {
        $e.Cancel = $true
        [System.Windows.Forms.MessageBox]::Show($form, (T "msg_busy_close"), (T "msg_saved_title"), [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
    }
})

$btnClose = New-FlatButton (T "btn_close") 106 30
$btnClose.Location = New-Object System.Drawing.Point(658, 604)
$btnClose.Visible = $false
$btnClose.Add_Click({ $form.Close() })
$form.Controls.Add($btnClose)

$lblCopyright = New-Object System.Windows.Forms.Label
$lblCopyright.Text = T "copyright"
$lblCopyright.Font = New-Object System.Drawing.Font("Yu Gothic UI", 8)
$lblCopyright.ForeColor = $clrMuted
$lblCopyright.Location = New-Object System.Drawing.Point(16, 638)
$lblCopyright.Size = New-Object System.Drawing.Size(748, 18)
$lblCopyright.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight
$form.Controls.Add($lblCopyright)

$btnSettings.Add_Click({
    try {
        Show-SettingsForm
    } catch {
        [System.Windows.Forms.MessageBox]::Show("設定画面の表示中にエラーが発生しました:`n$($_.Exception.Message)", "PC情報取得ツール", "OK", "Error") | Out-Null
    }
    # 設定画面で変更された内容（各「自動実行/有効」の有無）を反映するため再読込
    $script:config = Get-EngrowConfig
    $btnRunMemOpt.Visible  = -not [bool]$script:config.MemoryOptimizeEnabled
    $btnRunDefrag.Visible  = -not [bool]$script:config.DefragEnabled
    $btnRunWinUpdate.Visible = -not [bool]$script:config.WindowsUpdateCheckEnabled
    $btnRunDiskCleanup.Visible = -not [bool]$script:config.DiskCleanupEnabled
    $script:ShowConsoleWindow = [bool]$script:config.ShowCommandWindow
})

$form.Show()
[System.Windows.Forms.Application]::DoEvents()

function Update-Status {
    param([string]$Text, [string]$Level = "Info")
    $color = switch ($Level) {
        "OK"    { [System.Drawing.Color]::ForestGreen }
        "Warn"  { [System.Drawing.Color]::DarkOrange }
        "Error" { [System.Drawing.Color]::Firebrick }
        default { [System.Drawing.Color]::Black }
    }
    $logBox.SelectionStart = $logBox.TextLength
    $logBox.SelectionLength = 0
    $logBox.SelectionColor = $color
    $logBox.AppendText("$Text`n")
    $logBox.ScrollToCaret()
    [System.Windows.Forms.Application]::DoEvents()

    # 表示モードでも同じログファイルに記録する
    Write-EngrowLogLine $Text $Level
}

function Set-Progress {
    param([int]$Step, [string]$Title)
    $progressBar.Value = [Math]::Min($Step, $progressBar.Maximum)
    $titleLabel.Text = (T "collecting_title") + " $Title"

    # 進行状況：終わったステップは ✓、いまのステップは ▶（最後の「完了」は全部 ✓）
    $allDone = ($Title -eq "完了")
    for ($i = 1; $i -le $script:StepLabels.Count; $i++) {
        $sl = $script:StepLabels[$i - 1]
        $name = "$i. " + (T "step_$i")
        if ($allDone -or $i -lt $Step) {
            $sl.Text = "✓  $name"; $sl.ForeColor = $clrDone; $sl.Font = $fontBase
        } elseif ($i -eq $Step) {
            $sl.Text = "▶  $name"; $sl.ForeColor = $clrAccent; $sl.Font = $fontBold
        } else {
            $sl.Text = "○  $name"; $sl.ForeColor = $clrMuted; $sl.Font = $fontBase
        }
    }
    [System.Windows.Forms.Application]::DoEvents()
}

function Set-ToolbarEnabled {
    param([bool]$Enabled)
    $btnRunRepair.Enabled     = $Enabled
    $btnRunMemOpt.Enabled     = $Enabled
    $btnRunMemDiag.Enabled    = $Enabled
    $btnRunDefrag.Enabled     = $Enabled
    $btnRunWinUpdate.Enabled  = $Enabled
    $btnRunSmb.Enabled        = $Enabled
    $btnRunNetwork.Enabled    = $Enabled
    $btnRunDiskCleanup.Enabled = $Enabled
    # 実行中は設定も開けないようにし、閉じる操作も止める（v1.5.0 フリーズ対策）
    $btnSettings.Enabled = $Enabled
    $script:Busy = -not $Enabled
    # 手動実行の最中は Go！も押せないようにする（一度 Go！を押したあとは、完了の表示のまま）
    if (-not $script:GoUsed) {
        $btnGo.Enabled = $Enabled
        $btnGo.BackColor = if ($Enabled) { $clrGo } else { $clrGoOff }
    }
}

Set-ToolbarEnabled $true

# v1.9.0：GetNewClosure() をやめる（.ps1 で直接動かしたときにスクリプト内の関数が見えなくなるため）
$statusCb   = { param($Text, $Level) Update-Status $Text $Level }
$progressCb = { param($Step, $Title) Set-Progress $Step $Title }
# ディスク異常時の確認はタイムアウトで自動実行されると危険なため、タイムアウトなしのMessageBox
$confirmDiskHealthCb = {
    param($Message)
    # 親を指定して、最前面のメイン画面の裏に隠れないようにする（v1.5.0）
    $result = [System.Windows.Forms.MessageBox]::Show($script:MainForm, $Message, (T "msg_saved_title"), [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Warning)
    return ($result -eq [System.Windows.Forms.DialogResult]::Yes)
}

# ----- 手動実行ボタンのイベント（-Force で即実行） -----
$btnRunRepair.Add_Click({
    Set-ToolbarEnabled $false
    try {
        if ([bool]$script:config.CreateRestorePoint) { New-MaintenanceRestorePoint -Status $statusCb }
        Invoke-SystemRepair -Status $statusCb `
            -SfcEnabled ([bool]$config.SfcRepairEnabled) `
            -DismEnabled ([bool]$config.DismRepairEnabled) `
            -AutoRun $true -ConfirmRepair { $true } -Force
    } finally {
        Set-ToolbarEnabled $true
    }
})

$btnRunMemOpt.Add_Click({
    Set-ToolbarEnabled $false
    try {
        Invoke-MemoryOptimization -Status $statusCb
    } finally {
        Set-ToolbarEnabled $true
    }
})

$btnRunMemDiag.Add_Click({
    Set-ToolbarEnabled $false
    try {
        Invoke-MemoryDiagnostic -Status $statusCb
    } finally {
        Set-ToolbarEnabled $true
    }
})

$btnRunDefrag.Add_Click({
    Set-ToolbarEnabled $false
    try {
        if ([bool]$script:config.CreateRestorePoint) { New-MaintenanceRestorePoint -Status $statusCb }
        Invoke-DiskDefrag -Status $statusCb -IntervalDays ([int]$config.DefragIntervalDays) -Force -SystemDriveOnly ([bool]$script:config.DiskSystemDriveOnly)
    } finally {
        Set-ToolbarEnabled $true
    }
})

$btnRunWinUpdate.Add_Click({
    Set-ToolbarEnabled $false
    try {
        Get-WindowsUpdateStatus -Status $statusCb | Out-Null
    } finally {
        Set-ToolbarEnabled $true
    }
})

$btnRunNetwork.Add_Click({
    try { Show-NetworkToolForm } catch { Update-Status ("ネットワーク診断でエラーが起きました: " + $_.Exception.Message) "Error" }
})

$btnRunSmb.Add_Click({
    Set-ToolbarEnabled $false
    try {
        Invoke-EnableSmb -Status $statusCb
    } finally {
        Set-ToolbarEnabled $true
    }
})

$btnRunDiskCleanup.Add_Click({
    Set-ToolbarEnabled $false
    try {
        if ([bool]$script:config.CreateRestorePoint) { New-MaintenanceRestorePoint -Status $statusCb }
        Invoke-DiskCleanup -Status $statusCb -IntervalDays ([int]$config.DiskCleanupIntervalDays) -Force
    } finally {
        Set-ToolbarEnabled $true
    }
})

$btnGo.Add_Click({
    $script:GoUsed = $true
    $btnGo.Enabled = $false
    $btnGo.BackColor = $clrGoOff
    $btnGo.Text = T "go_running"
    $goHintLabel.Visible = $false
    Set-ToolbarEnabled $false

    $runFailed = $false
    try {
        Invoke-PCInfoCollection -Config $config -Status $statusCb -Progress $progressCb -ConfirmDiskHealth $confirmDiskHealthCb
    } catch {
        $runFailed = $true
        Update-Status ("エラーが起きたため中断しました: " + $_.Exception.Message) "Error"
    } finally {
        Set-ToolbarEnabled $true
    }
    if ($script:LastReportPath) { $btnOpenReport.Visible = $true }
    $btnGo.Text = T "go_done"
    $btnGo.BackColor = $clrDone
    $btnClose.Visible = $true

    # ----- 処理完了後の自動終了（v1.11.0：すぐ閉じる。エラーで中断したときは、ログを見られるよう閉じない） -----
    if ([bool]$script:config.AutoCloseAfterRun -and -not $runFailed -and -not $form.IsDisposed) {
        $form.Close()
    } else {
        $titleLabel.Text = T "autoclose_stopped"
    }
})

# =====================================================
# 起動後の裏仕事（v1.10.0）
#   前は「前回送れなかったデータの送信」と「更新の確認」が終わるまで画面が固まっていた。
#   更新の確認は裏のスレッドで行う（そのあいだも Go！を押せる）
# =====================================================

# 更新の確認が終わったら（画面のスレッドで）呼ぶ
function Complete-StartupUpdateCheck {
    param($Result)
    $upd = Resolve-UpdateResult -Result $Result
    if (-not $upd) {
        if ($Result -and $Result.Url) {
            $busy = ([string]$Result.Raw) -match '"error"\s*:\s*"busy"'
            if ($busy) { Update-Status "更新の確認：サーバーが混んでいました。次に起動したときにまた確かめます" "Info" }
            else { Update-Status (T "log_update_latest") "OK" }
        } else {
            $why = if ($Result -and $Result.Error) { "（" + [string]$Result.Error + "）" } else { "" }
            Update-Status ("更新の確認ができませんでした" + $why + "。次に起動したときにまた確かめます") "Warn"
        }
        return
    }
    Update-Status ((T "log_update_found") + " v$($upd.version)") "Info"
    # 実行中に確認の画面を出すと邪魔になるので、そのときは知らせるだけ（次に起動したときに更新できる）
    if ($script:GoUsed -or $script:Busy) {
        Update-Status "実行中のため、更新は次に起動したときに行います" "Info"
        return
    }
    $msg = (T "update_available_msg") -f $script:AppVersion, $upd.version, $upd.notes
    $ans = [System.Windows.Forms.MessageBox]::Show($form, $msg, (T "msg_saved_title"), [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Information)
    if ($ans -eq [System.Windows.Forms.DialogResult]::Yes) {
        if (Start-SelfUpdate -Config $script:config -Info $upd -Status $statusCb -Restart) {
            $form.Close()
        }
    }
}

# 更新の確認を、画面を止めずに行う（v1.11.3）
#   v1.10.0〜v1.11.2 は裏のスレッド（ランスペース）で動かしていたが、環境によって結果が返らなかった。
#   .NET の非同期ダウンロード（WebClient）を使い、終わったかどうかを画面のタイマーで見る。
#   PowerShell の処理は画面のスレッドだけで動くので、裏のスレッドの不具合が起きない
function Start-NextUpdateAttempt {
    while ($script:UpdQueue.Count -gt 0) {
        $a = $script:UpdQueue[0]
        $script:UpdQueue.RemoveAt(0)
        try {
            $wc = New-Object System.Net.WebClient
            $wc.Encoding = [System.Text.Encoding]::UTF8
            $script:UpdWc    = $wc
            $script:UpdCur   = $a
            $script:UpdStart = Get-Date
            $script:UpdTask  = $wc.DownloadStringTaskAsync([uri]($a.U + '?action=version&token=' + [uri]::EscapeDataString([string]$a.T)))
            return $true
        } catch {
            $script:UpdLastError = $_.Exception.Message
        }
    }
    return $false
}

# いまのURLは届かない・PC管理ではないので、同じURLの残り（トークンなしの聞き直し）をとばす
function Skip-UpdateUrl {
    param([string]$Url)
    for ($i = $script:UpdQueue.Count - 1; $i -ge 0; $i--) {
        if ($script:UpdQueue[$i].U -eq $Url) { $script:UpdQueue.RemoveAt($i) }
    }
}

function Complete-UpdateAttempts {
    param($Result)
    if ($script:UpdTimer) { $script:UpdTimer.Stop() }
    try { if ($script:UpdWc) { $script:UpdWc.Dispose() } } catch {}
    $script:UpdTask = $null
    Complete-StartupUpdateCheck -Result $Result
}

function Start-BackgroundUpdateCheck {
    $urls = [string[]]@(Get-ServerUrls $script:config)
    if ($urls.Count -eq 0) { return }
    Update-Status (T "log_update_check") "Info"
    $tok = if ($script:SkipToken) { "" } else { [string]$script:config.ApiToken }
    $script:UpdQueue = New-Object System.Collections.ArrayList
    foreach ($u in $urls) {
        if ($tok) { [void]$script:UpdQueue.Add(@{ U = $u; T = $tok }) }
        [void]$script:UpdQueue.Add(@{ U = $u; T = '' })
    }
    $script:UpdLastError = ''
    if (-not (Start-NextUpdateAttempt)) {
        Complete-StartupUpdateCheck -Result @{ Error = $script:UpdLastError }
        return
    }
    if (-not $script:UpdTimer) {
        $script:UpdTimer = New-Object System.Windows.Forms.Timer
        $script:UpdTimer.Interval = 250
        $script:UpdTimer.Add_Tick({
            $t = $script:UpdTask
            if ($null -eq $t) { $script:UpdTimer.Stop(); return }
            $cur = $script:UpdCur
            if (-not $t.IsCompleted) {
                if (((Get-Date) - $script:UpdStart).TotalSeconds -lt 25) { return }
                try { $script:UpdWc.CancelAsync() } catch {}
                $script:UpdLastError = '時間切れ（25秒）'
                Skip-UpdateUrl $cur.U
                if (-not (Start-NextUpdateAttempt)) { Complete-UpdateAttempts @{ Error = $script:UpdLastError } }
                return
            }
            if ($t.IsFaulted -or $t.IsCanceled) {
                $script:UpdLastError = if ($t.Exception) { [string]$t.Exception.GetBaseException().Message } else { '中止されました' }
                Skip-UpdateUrl $cur.U
                if (-not (Start-NextUpdateAttempt)) { Complete-UpdateAttempts @{ Error = $script:UpdLastError } }
                return
            }
            $text = ([string]$t.Result).Trim()
            if (-not $text.StartsWith('{') -or $text -notmatch '"ok"\s*:') {
                $script:UpdLastError = 'PC管理パッケージではない返事でした'
                Skip-UpdateUrl $cur.U
                if (-not (Start-NextUpdateAttempt)) { Complete-UpdateAttempts @{ Error = $script:UpdLastError } }
                return
            }
            if ($cur.T -and $text -match '"error"\s*:\s*"unauthorized"') {
                # 古いトークン → 同じURLにトークンなしで聞き直す（キューの次がそれ）
                $script:UpdLastError = 'APIトークンが断られました'
                if (-not (Start-NextUpdateAttempt)) { Complete-UpdateAttempts @{ Error = $script:UpdLastError } }
                return
            }
            Complete-UpdateAttempts @{ Raw = $text; Url = $cur.U; Token = $cur.T }
        })
    }
    $script:UpdTimer.Start()
}

function Start-StartupTasks {
    # v1.13.0：C の exe で動いていれば、スタートメニューのショートカット（キーつき）を作る・直す
    if (Test-InstalledExe) {
        $sc = Set-ToolShortcut -Hotkey ([string]$script:config.ShortcutHotkey)
        if ($sc.Changed) {
            if ($sc.Hotkey) { Update-Status ("スタートメニューにショートカットを登録しました。" + $sc.Hotkey + " で起動できます") "OK" }
            else { Update-Status "スタートメニューにショートカットを登録しました（キーなし）" "OK" }
        } elseif (-not $sc.Ok) { Update-Status ("ショートカットを作れませんでした：" + $sc.Message) "Warn" }
    }
    # v1.19.0：USB からインストールした直後なら、ちゃんと入ったことを知らせる
    if ($Installed -and (Test-InstalledExe)) {
        $hkNow = [string]$script:config.ShortcutHotkey
        Update-Status ("インストールできました（v" + $script:AppVersion + "・" + $script:AppDir + "）。USBメモリは抜いて大丈夫です") "OK"
        $how = 'スタートメニューの「PC情報取得ツール」'
        if ($hkNow) { $how += '、または ' + $hkNow }
        [System.Windows.Forms.MessageBox]::Show($script:MainForm,
            ("インストールできました（v" + $script:AppVersion + "）。`n`n場所：" + $script:AppDir + "`nUSBメモリは抜いて大丈夫です。`n`n次からは " + $how + " で起動できます。"),
            'PC情報取得ツール', 'OK', 'Information') | Out-Null
    } elseif ($script:RunningFromUsbOnce) {
        Update-Status "USBメモリのまま動いています（インストールしていません）。自動実行・自動更新を使うなら、もう一度起動して「インストールして起動」を選んでください" "Warn"
    }
    if (-not $script:config.GasUrl) {
        Update-Status "送信先URLが入っていません。exe を build.ps1 で作り直すか、設定画面の「送信先URL（上書き）」に入れてください（このままだとPC管理に届きません）" "Error"
        return
    }
    if ($script:config.AutoUpdateEnabled) { Start-BackgroundUpdateCheck }
    # 前回送れなかったデータがあれば送る（v1.5.0）
    if (Test-Path $script:PendingPath) {
        Set-ToolbarEnabled $false
        try { Send-PendingData -Config $script:config -Status $statusCb } finally { Set-ToolbarEnabled $true }
    }
}

# 画面が描かれてから始める（v1.11.0：画面は上の $form.Show() でもう出ているので、Shown を待たずタイマーで始める。
#   v1.10.0 は Shown を待っていたため、起動後の処理が動いていなかった）
$script:StartupTimer = New-Object System.Windows.Forms.Timer
$script:StartupTimer.Interval = 150
$script:StartupTimer.Add_Tick({
    $script:StartupTimer.Stop()
    Start-StartupTasks
})
$script:StartupTimer.Start()

[System.Windows.Forms.Application]::Run($form)
