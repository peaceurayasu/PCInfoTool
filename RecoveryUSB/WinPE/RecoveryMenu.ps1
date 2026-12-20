# =====================================================
# PC 回復ツール（WinPE 上で動くメニュー）
# =====================================================
# Windows が起動しなくなった PC を、USB から起動した WinPE の中で直すための画面。
# Build-RecoveryUsb.ps1 が WinPE の X:\Recovery に入れ、startnet.cmd から起動する。
#
# できること（左のボタン）
#   1. おまかせ修復 … 2 → 4 → 5（標準）→ 6 の順にまとめて実行
#   2. 途中で止まった更新を取り消す（DISM /RevertPendingActions）
#   3. 最近の更新プログラムを選んで外す（DISM /Remove-Package）
#   4. 起動の仕組みを作り直す（EFI / システムパーティションに bcdboot）
#   5. ディスクのエラーチェック（chkdsk /f、念入りなら /r）
#   6. システムファイルの修復（DISM /RestoreHealth → SFC。USB の install.wim を材料に使う）
#   7. セーフモードの切り替え（次回の起動から／元に戻す）
#   8. データを退避する（ユーザーのフォルダーを robocopy でコピー）
#   9. ログを保存する（失敗の原因が分かるログを USB に集める）
#  10. 純正の回復環境（WinRE）で再起動（スタートアップ修復・復元ポイントなど）
#  11. イメージを保存（DISM /Capture-Image。代替機の貸出前の状態を丸ごと残す）
#  12. イメージから戻す（フォーマット → DISM /Apply-Image → bcdboot。返却後に貸出前へ戻す）
#  13. ローカルアカウントのパスワードを空にする（忘れたお客様用。次の起動で SYSTEM として net user）
#
# v2.0.0：画面をカテゴリ分けに作り直し。修復ツールを追加
#   ・空き容量を作る（Windows.old・更新の残骸・一時ファイル・ごみ箱を消す）
#   ・自動修復ループを止めて、最後のブルースクリーンの原因（停止コード）を表示
#   ・ディスクの健康状態（SMART）を見る
#   ・レジストリの破損を RegBack から直す
#   ・問題のドライバーを外す
#   ・組み込みの管理者（Administrator）を有効にする
#      ディスクが1台だけの PC は、C を縮めて PC の中に保存領域（PCIMAGES。Windows には見せない）を作って保存できる
#
# Ventoy の USB に ISO を置いて起動してもよい（v1.3.0）。そのときは Ventoy のパーティションの PCRecovery フォルダーを
# データ用（ログ・install.wim・退避・イメージ）に使う。「純正の回復環境で再起動」は使えない。
#
# やったことは USB の PCRecoveryLogs と、直した PC の ProgramData\PCInfoTool に残す。
# 次に Windows が起動して PCInfoTool が動くと、その記録を PC管理へ送る。
#
# WinPE は PowerShell 5.1（.NET Framework）。PS7 の書き方は使わない。
# =====================================================

$ErrorActionPreference = 'Continue'
$script:RecVersion = '2.3.0'
$script:Here = Split-Path -Parent $MyInvocation.MyCommand.Path
if (-not $script:Here) { $script:Here = 'X:\Recovery' }

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

# -----------------------------------------------------
# 表示言語（ja / ko）。X:\Recovery\lang.txt が既定。画面の右上で切り替えられる
# -----------------------------------------------------
$script:Lang = 'ja'
try {
    $lf = Join-Path $script:Here 'lang.txt'
    if (Test-Path -LiteralPath $lf) {
        $v = ([System.IO.File]::ReadAllText($lf)).Trim()
        if ($v -eq 'ko' -or $v -eq 'ja') { $script:Lang = $v }
    }
} catch {}

$script:Str = @{
    ja = @{
        title           = 'PC 回復ツール'
        target          = '直す Windows：'
        rescan          = '探し直す'
        unlock          = 'BitLocker 解除'
        no_windows      = '（Windows が見つかりません）'
        locked_suffix   = '【BitLocker でロック中】'
        b1              = '1. おまかせ修復（おすすめ）'
        b2              = '2. 途中で止まった更新を取り消す'
        b3              = '3. 最近の更新プログラムを外す'
        b4              = '4. 起動の仕組みを作り直す'
        b5              = '5. ディスクのエラーチェック'
        b6              = '6. システムファイルの修復'
        b7              = '7. セーフモードの切り替え'
        b8              = '8. データを退避する'
        b9              = '9. ログを保存する'
        b10             = '10. 純正の回復環境で再起動'
        t1              = '2 → 4 → 5（標準）→ 6 の順にまとめて行います。更新に失敗して起動しないときは、まずこれ。'
        t2              = 'Windows Update が途中で止まり、起動のたびに失敗→元に戻すを繰り返すときに効きます。'
        t3              = '最近入った更新プログラムを一覧から選んで外します。特定の更新のあとから起動しないときに。'
        t4              = 'ブート領域（BCD）を作り直します。「ブート構成データがありません」等のエラーのときに。'
        t5              = 'ディスクのファイルシステムの傷を直します。念入り（/r）は数時間かかることがあります。'
        t6              = 'DISM で部品を直してから、SFC でシステムファイルを確かめます。USB の install.wim を使います。'
        t7              = '次の起動からセーフモードにする／通常の起動に戻します。'
        t8              = '直す前に、デスクトップ・ドキュメント・写真などを USB や外付けディスクにコピーします。'
        t9              = '失敗の原因が分かるログを USB に集めます（CBS.log・SrtTrail.txt・イベントログなど）。'
        t10             = 'USB の中の純正の回復環境で起動し直します（スタートアップ修復・システムの復元など）。'
        b11             = '11. イメージを保存（貸出前）'
        b12             = '12. イメージから戻す（返却後）'
        t11             = 'Windows のドライブを丸ごとイメージ（WIM）にして、外付けディスクなどに保存します。代替機を貸し出す前に。'
        t12             = '保存したイメージの時点に戻します。あとから入れたソフト・ファイルはすべて消えます。代替機が返ってきたら。'
        i_type          = '続けるには、半角大文字で {0} と入れてください：'
        i_no_dest       = 'イメージの保存先にできるドライブ（NTFS / exFAT）が見つかりません。外付けの SSD / HDD をつないで「探し直す」を押してください。'
        i_cap_title     = 'イメージを保存'
        i_cap_size      = 'Windows のドライブの使用量：{0} GB（保存先に {1} GB くらいの空きが要ります）'
        i_dest          = '保存先：'
        i_memo          = 'メモ：'
        i_memo_default  = '貸出前'
        i_cap_hint      = 'Office のライセンス認証・PCInfoTool の「代替機の同期対策」・更新まで済ませた、お客様に渡せる状態で保存してください。30分〜1時間ほどかかります（使用量と保存先の速さしだい）。USB 3.0 以上の外付け SSD がおすすめです。Windows の「再起動」から USB で起動してください（「シャットダウン」のあとだと高速スタートアップで正しく保存できないことがあります）。'
        i_cap_start     = '保存を始める'
        i_cap_low       = '保存先の空き（{0} GB）が足りないかもしれません（目安 {1} GB）。それでも続けますか？'
        i_cap_to        = '保存先：{0}'
        i_cap_ok        = 'イメージを保存しました：{0}（{1} GB）'
        i_none          = '保存したイメージが見つかりません。イメージの入った外付けディスクをつないで「探し直す」を押してください（PCImages フォルダーを探します）。'
        i_res_title     = 'イメージから戻す'
        i_res_hint      = 'この PC（シリアル {0}）のイメージが上に並びます。灰色はほかの PC のイメージです。戻すイメージを選んでください。'
        i_col_date      = '保存した日時'
        i_col_pc        = 'PC 名'
        i_col_serial    = 'シリアル'
        i_col_memo      = 'メモ'
        i_col_size      = '大きさ'
        i_col_path      = '場所'
        i_res_start     = 'このイメージに戻す'
        i_res_other     = 'このイメージはほかの PC（シリアル {0}）のものです。この PC はシリアル {1} です。`n`nほかの PC のイメージを戻すと、起動しない・ライセンス認証が外れることがあります。本当に続けますか？'
        i_res_noserial  = 'シリアルが読めないので、同じ PC のイメージか確かめられません。PC 名と日時を確かめてから続けてください。続けますか？'
        i_res_small     = 'このイメージ（使用量 {0} GB）は、この PC の Windows のドライブ（{1} GB）に入りきりません。'
        i_res_confirm   = '{0} の中身をすべて消して、イメージの時点に戻します。`n`n直す Windows：{1}`n戻すイメージ：{2}（{3}）`n`nイメージのあとに入れたソフト・保存したファイルはすべて消えます。お客様のデータが残っていそうなら、やめて先に「データを退避する」をしてください。'
        i_res_formatted = 'Windows のドライブをフォーマットしました'
        i_res_format_ng = 'フォーマットできませんでした（Windows はそのままです）：'
        i_res_apply_ng  = 'イメージを戻せませんでした。この PC は今は起動しません。原因（ログ）を確かめて、もう一度「12. イメージから戻す」をしてください。'
        i_res_boot_ng   = '起動の仕組みを作り直せませんでした。「4. 起動の仕組みを作り直す」を試してください。'
        i_res_ok        = '{0} のイメージに戻しました。USB を抜いて再起動してください。'
        i_loc_name      = 'この PC の中の保存領域'
        i_loc_make      = '（この PC の中に保存領域を作る ― ディスクが1台のとき）'
        i_loc_size      = '保存領域の大きさ（最大 {0} GB）：'
        i_loc_cannot    = 'この PC の中に保存領域を作るにも、C ドライブを縮められる量（{0} GB）が足りません（目安 {1} GB）。'
        i_loc_confirm   = '{0} を縮めて、空いたところに {1} GB の保存領域を作ります。`n`n・保存領域は Windows のエクスプローラーには出ません`n・縮めたあとも C には {2} GB 以上の空きを残します`n・同じディスクなので、ディスクが壊れたときはイメージも失われます`n`n大事なデータがあるなら、やめて先に退避してください。'
        i_loc_shrink    = '> {0} を縮めます：{1} GB → {2} GB'
        i_loc_made      = '保存領域（{0} GB）を作りました：{1}'
        i_loc_ng        = '保存領域を作れませんでした（C の中身はそのままです）：'
        i_loc_nodl_ng   = '保存領域を Windows から隠す設定ができませんでした（Windows でドライブとして見えることがあります）'
        i_old_delete    = '保存先の空きが足りません。この PC の古いイメージ（{0} 個：{1}）を古い順に消して空けますか？'
        i_old_deleted   = '古いイメージを消しました：{0}'
        b13             = '13. パスワードを消す（ローカル）'
        t13             = 'ローカルアカウントのパスワードを忘れたお客様用。選んだアカウントのパスワードを、次の起動で空にします。Microsoft アカウントには効きません。'
        b_esp_missing   = '起動用パーティション（EFI システム）が見つかりません。'
        b_esp_make      = '起動用パーティション（EFI システム）が見つかりません。C ドライブを少し（約 300MB）縮めて作り直しますか？'
        b_esp_confirm   = '{0} を約 300MB 縮めて、EFI システムパーティションを作ります。`n`n・Windows やデータは消えません（末尾の空きを使います）`n・うまくいかないこともあります。大事なデータは先に「データを退避する」をおすすめします`n`n続けますか？'
        b_esp_notgpt    = 'このディスクは GPT ではありません（UEFI 用の EFI パーティションは作れません）。'
        b_esp_nospace   = 'C ドライブを縮める余地がありません（空きが足りません）。'
        b_esp_ng        = 'EFI システムパーティションを作れませんでした：'
        b_esp_made      = 'EFI システムパーティションを作りました：{0}'
        b_set_active    = 'Windows のパーティションをアクティブにしました。'
        b_safeboot      = 'セーフモードで止まる設定（safeboot）を解除しました。'
        b_bcd_corrupt   = 'BCD が壊れているようなので、名前を変えて新しく作り直します。'
        pw_none         = 'ローカルアカウントが見つかりませんでした。'
        pw_title        = 'ローカルパスワードを消す'
        pw_pick         = 'パスワードを空にするアカウントにチェックを付けてください：'
        pw_hint         = '※ ローカルアカウントのパスワードだけを空にします。Microsoft アカウント（メールでサインイン）や PIN、BitLocker には効きません。`n※ 次に Windows が起動したとき、黒い画面が少し出てから消えます（そこで処理しています）。そのあとパスワードなしでサインインできます。'
        pw_confirm      = '次のアカウントのパスワードを空にします：`n{0}`n`n次に Windows を起動したときに実行されます。続けるなら YES と入れてください。'
        pw_start        = 'パスワードを空にする'
        pw_ng           = 'パスワードを空にする設定ができませんでした。'
        pw_ok           = 'パスワードを空にする予約をしました：{0}'
        pw_done         = '設定しました。USB を抜いて Windows を起動してください。`n起動のとき黒い画面が少し出たあと、パスワードなしでサインインできます。'
        sec_first       = '  まずはここから'
        sec_boot        = '  起動・Windows'
        sec_disk        = '  ディスク・ハード'
        sec_drv         = '  ドライバー・ログ'
        sec_acct        = '  アカウント・ログ'
        sec_mode        = '  セーフモード・回復環境'
        sec_loaner      = '  代替機（貸し出し）'
        lbl_auto        = 'おまかせ修復'
        lbl_scan        = 'PC の状態を調べる'
        lbl_memtest     = 'メモリを調べる（次の起動で診断）'
        lbl_boot        = '起動の仕組みを直す'
        lbl_diag        = '自動修復ループを止めて原因を見る'
        lbl_regfix      = 'レジストリの破損を直す'
        lbl_revert      = '止まった更新を取り消す'
        lbl_removepkg   = '更新プログラムを外す'
        lbl_chkdsk      = 'ディスクのエラーチェック'
        lbl_sfc         = 'システムファイルを直す'
        lbl_freespace   = '空き容量を作る'
        lbl_smart       = 'ディスクの健康状態を見る'
        lbl_driver      = '問題のドライバーを外す'
        lbl_logs        = 'ログを保存する'
        lbl_backup      = 'データを退避する'
        lbl_pwreset     = 'パスワードを消す（ローカル）'
        lbl_adminon     = '管理者を有効にする'
        lbl_safe        = 'セーフモードの切り替え'
        lbl_winre       = '純正の回復環境で再起動'
        lbl_imgsave     = 'イメージを保存（貸出前）'
        lbl_imgrestore  = 'イメージから戻す（返却後）'
        tip_auto        = 'ディスク・起動の設定・レジストリ・ドライバー・Windows Update・ブルースクリーン・イベントログを詳しく調べて、原因に合う修復を選んで実行し、直ったか確かめる。結果は HTML のレポートになる。'
        tip_scan        = '詳しく調べて結果と診断レポート（HTML）を出すだけ。PC には何も書き込まない。'
        tip_memtest     = '次の 1 回だけ、Windows の代わりに Windows メモリ診断を起動する（10〜20 分）。'
        tip_boot        = 'bcdboot で起動情報を作り直す。EFI が無ければ作る、セーフブート解除、壊れた BCD の作り直しも。'
        tip_diag        = '「自動修復」がくり返し出て進まないのを止めて、最後のブルースクリーンの原因（停止コード）を表示する。'
        tip_regfix      = '「レジストリを読み込めません」等のとき、バックアップ（RegBack）から戻す。'
        tip_revert      = '途中で止まった更新を取り消す（DISM /RevertPendingActions）。'
        sub_auto        = '調べて、原因に合う修復を選んで実行する（まずこれ）'
        sub_scan        = '何も変えずに、診断レポート（HTML）を作る'
        lbl_data        = 'データの退避・救出'
        sub_data        = 'バックアップ・壊れかけのディスク・ごみ箱・消えたファイル'
        lbl_loaner      = '代替機のイメージ'
        sub_loaner      = '貸し出し前に保存・返却後に元へ戻す'
        tip_data        = 'ふつうのバックアップのほか、壊れかけのディスクからの救出、ごみ箱から戻す、場所を問わず写真・書類を探す、消えたファイルの復元（PhotoRec）。'
        tip_loaner      = '代替機の中身をまるごと保存しておき、返却されたら元に戻す。'
        adv_show        = '詳しい道具を表示する  ▼'
        adv_hide        = '詳しい道具を隠す  ▲'
        lbl_wufix       = 'Windows Update の失敗を直す'
        tip_wufix       = '途中で止まった更新の取り消し・部品ストアの「処理中」の印の削除・更新のダウンロード置き場（SoftwareDistribution・catroot2）のリセットをまとめて行う。「更新を構成できませんでした」のくり返しに。'
        tip_removepkg   = '最近入った更新プログラムを一覧から選んで外す。'
        tip_chkdsk      = 'ディスクのファイルシステムの傷を直す（chkdsk /f、念入りは /r）。'
        tip_sfc         = 'DISM と SFC でシステムファイルを直す。USB の install.wim を材料に使う。'
        tip_freespace   = 'C が満杯で起動・更新できないとき、前の Windows・更新の残骸・一時ファイル・ごみ箱を消して空ける。'
        tip_smart       = 'ディスクの健康状態（SMART）を見る。寿命が近いなら「修復より交換」の判断に。'
        tip_driver      = '最近入ったサードパーティのドライバーを一覧から選んで外す（ドライバー原因のブルースクリーンに）。'
        tip_logs        = '失敗の原因が分かるログを USB に集める。'
        tip_backup      = 'デスクトップ・ドキュメント等を USB や外付けディスクにコピーする。'
        tip_pwreset     = 'ローカルアカウントのパスワードを次の起動で空にする（パスワードを忘れたとき）。'
        tip_adminon     = '組み込みの管理者（Administrator）を有効にする（管理者が居なくなったとき）。'
        tip_safe        = '次の起動からセーフモードにする／元に戻す。'
        tip_winre       = 'USB の中の純正の回復環境で起動し直す（スタートアップ修復・システムの復元など）。'
        tip_imgsave     = 'Windows のドライブを丸ごとイメージ（WIM）にして保存する。代替機の貸出前に。'
        tip_imgrestore  = '保存したイメージの時点に戻す。あとから入れたソフト・ファイルは消える。返却後に。'
        d_confirm       = '「自動修復を準備しています」がくり返し出て進まないときに使います。`n`n・自動修復をオフにして、デスクトップまで起動させます`n・あわせて、最後のブルースクリーンの原因（停止コード）を調べます`n`n続けますか？'
        d_loop_off      = '自動修復のループを止めました（次の起動からデスクトップまで進みます）。'
        d_nodump        = 'ブルースクリーンの記録（ミニダンプ）はありませんでした。'
        d_bugcheck      = '最後のブルースクリーン：{0}　停止コード {1} {2}'
        d_params        = 'パラメーター：'
        d_unknown       = '（名前の分からない停止コード）'
        d_dumponly      = '最後のブルースクリーン：{0}（{1}。停止コードは読めませんでした）'
        d_recent_drv    = '最近入った・更新されたドライバー（怪しい順の手がかり）：'
        fs_title        = '空き容量を作る'
        fs_free_now     = '今の C ドライブの空き：{0} GB'
        fs_note         = '※ チェックしたものを消します。消したものは戻せません。ミニダンプ（原因調査用）は残します。'
        fs_start        = '消して空ける'
        fs_doing        = '消しています：{0}'
        fs_done         = '空きが増えました：{0}GB → {1}GB（+{2}GB）'
        fs_winold       = '前の Windows（Windows.old）'
        fs_upgrade      = 'アップグレードの残り（WINDOWS.~BT）'
        fs_upgrade2     = 'アップグレードの残り（WINDOWS.~WS）'
        fs_wu           = 'Windows Update の一時ファイル'
        fs_wintemp      = '一時ファイル（Windows の Temp）'
        fs_recycle      = 'ごみ箱'
        fs_usertemp     = '各ユーザーの一時ファイル（Temp）'
        sm_wear         = '消耗 {0}%'
        sm_temp         = '温度 {0}℃'
        sm_readerr      = '読み取りエラー {0}'
        sm_hours        = '通電 {0} 時間'
        sm_predictfail  = 'SMART がまもなく故障と予測しています。すぐにバックアップし、交換をおすすめします。'
        sm_adivise      = 'このディスクは注意が必要です（修復より交換の検討を）。'
        rg_empty        = 'レジストリのバックアップ（RegBack）が空です。この Windows ではバックアップが残っていないため、ここからは直せません（システムの復元を試してください）。'
        rg_confirm      = 'レジストリのバックアップ（RegBack）から、次を戻します：{0}`n`n今のレジストリは USB のログ側に保存してから入れ替えます。続けますか？'
        rg_restored     = 'レジストリを戻しました：{0}'
        rg_fail         = 'レジストリを戻せませんでした：{0}（{1}）'
        dr_loading      = 'ドライバーの一覧を読んでいます…（1〜3分）'
        dr_loadng       = 'ドライバーの一覧を読めませんでした：'
        dr_none         = '外せるサードパーティのドライバーが見つかりませんでした。'
        dr_title        = '外すドライバーを選ぶ'
        dr_hint         = '新しい順に並んでいます。灰色は起動に関わるドライバー（外すと起動しなくなることがあります）。'
        dr_when         = '日付'
        dr_provider     = '提供元'
        dr_class        = '種類'
        dr_file         = 'ファイル'
        dr_inf          = '登録名'
        dr_remove       = 'チェックしたものを外す'
        dr_bootwarn     = '起動に関わるドライバー（灰色）が選ばれています。外すと起動しなくなることがあります。本当に続けますか？'
        dr_removed      = 'ドライバーを外しました：{0}'
        dr_removeng     = 'ドライバーを外せませんでした：{0}'
        ad_confirm      = '組み込みの管理者（Administrator）を有効にします。次に Windows を起動したときに有効になります。`n（管理者が誰も居なくなった PC 用。終わったら無効に戻すことをおすすめします）`n`n続けますか？'
        ad_ok           = '管理者（Administrator）を有効にする予約をしました。'
        ad_ng           = '管理者を有効にする設定ができませんでした。'
        ad_done         = '設定しました。USB を抜いて Windows を起動すると、Administrator でサインインできます（最初はパスワードなし）。'
        cmd             = 'コマンドプロンプト'
        reboot          = '再起動'
        shutdown        = '電源を切る'
        ready           = '準備ができました。上で直す Windows を確かめてから、左のボタンを押してください。'
        found_win       = 'Windows を見つけました：{0}'
        found_none      = 'Windows が見つかりませんでした。BitLocker でロックされていないか、ディスクが認識されているかを確かめてください。'
        found_locked    = 'BitLocker でロックされたドライブがあります：{0}（「BitLocker 解除」で回復キーを入れてください）'
        data_part       = 'データ用のパーティション：{0}（ログ・退避先・修復用イメージ）'
        data_none       = 'USB のデータ用パーティションが見つかりません。ログは一時的に X: に置きます（再起動で消えます）。'
        busy            = '処理中です。終わるまでお待ちください。'
        need_target     = '直す Windows を選んでください。'
        need_unlock     = 'このドライブは BitLocker でロックされています。先に「BitLocker 解除」をしてください。'
        confirm_title   = '確認'
        done_title      = '完了'
        err_title       = 'エラー'
        c1              = '次の順にまとめて行います（30分〜2時間ほど）。`n`n・途中で止まった更新を取り消す`n・起動の仕組みを作り直す`n・ディスクのエラーチェック（標準）`n・システムファイルの修復（DISM → SFC）`n`n始めますか？'
        c2              = '途中で止まった更新を取り消します。始めますか？'
        c4              = '起動の仕組み（BCD）を作り直します。今の BCD は USB に保存してから行います。始めますか？'
        c5              = 'ディスクのエラーチェックの方法を選んでください。`n`n［はい］標準（/f）… 数分〜数十分`n［いいえ］念入り（/r）… 不良セクターも調べる。数時間かかることがあります`n［キャンセル］やめる'
        c6              = 'システムファイルの修復（DISM → SFC）を行います。1時間ほどかかることがあります。始めますか？'
        c6_nosrc        = 'USB に修復用イメージ（install.wim）がありません。PC の中の部品だけで直すので、直せないことがあります。続けますか？'
        c6_mismatch     = 'USB の install.wim（ビルド {0}）と、この PC の Windows（ビルド {1}）の版が違います。材料として合わないことがあります。続けますか？'
        c7_on           = '次の起動からセーフモード（ネットワークあり）にしますか？`n（直ったら、もう一度このボタンで通常の起動に戻してください）'
        c7_off          = '今はセーフモードで起動する設定です。通常の起動に戻しますか？'
        c10             = 'USB の中の純正の回復環境で再起動します。USB は抜かないでください。続けますか？'
        c_esp_format    = '起動の仕組みを作れませんでした（コード {0}）。EFI システムパーティションが壊れている可能性があります。`n`nEFI システムパーティションをフォーマットしてから作り直しますか？（このパーティションの中身だけが消えます。Windows やデータは消えません）'
        s_start         = '=== {0} を始めます ==='
        s_end_ok        = '=== {0}：完了しました ==='
        s_end_ng        = '=== {0}：うまくいきませんでした（コード {1}）==='
        s_code          = '終わりました（コード {0}）'
        s_pending_bak   = 'pending.xml を残っていたので名前を変えました：{0}'
        s_pkg_loading   = '更新プログラムの一覧を読んでいます…（1〜3分）'
        s_pkg_none      = '外せる更新プログラムが見つかりませんでした。'
        s_pkg_perm      = 'この更新は外せない種類です（0x800f0825 など）。2 の「途中で止まった更新を取り消す」か、純正の回復環境の「最新の品質更新プログラムをアンインストール」を試してください。'
        s_fw            = '起動の方式：{0}'
        s_sys_part      = '起動用のパーティション：ディスク {0} のパーティション {1}（{2} に割り当て）'
        s_sys_none      = '起動用のパーティション（EFI / システム）が見つかりません。'
        s_bcd_saved     = '今の BCD を保存しました：{0}'
        s_src           = '修復用イメージ：{0}（ビルド {1}）'
        s_chk_codes     = 'chkdsk の結果：0＝問題なし／1＝直した／2＝片付けをした／3＝直せなかった'
        s_sfc_codes     = 'SFC の結果は上のメッセージを見てください（直したときは「修復しました」と出ます）'
        s_safe_on       = '次の起動からセーフモード（ネットワークあり）になります'
        s_safe_off      = '通常の起動に戻しました'
        s_backup_ok     = '退避しました：{0}'
        s_backup_ng     = '退避の途中で問題がありました（robocopy コード {0}）。ログを確かめてください'
        s_logs_ok       = 'ログを保存しました：{0}'
        s_marker        = '直した PC に作業の記録を残しました（次に PCInfoTool が動くと PC管理へ送ります）'
        s_winre_none    = 'USB の中に純正の回復環境が見つかりません（ISO から作ったときや、作成時に省いたとき）。'
        s_winre_ventoy  = 'Ventoy から起動したときは、ここからは切り替えられません。いったん再起動し、Ventoy のメニューで Windows 11 のインストール ISO を起動して「コンピューターを修復する」を選ぶと、純正の回復環境（スタートアップ修復・システムの復元など）が使えます。'
        data_ventoy     = 'Ventoy の USB から起動しています。データ用フォルダー：{0}（ログ・退避先・修復用イメージ）'
        s_unlock_ok     = '{0} のロックを解除しました'
        s_unlock_ng     = '{0} のロックを解除できませんでした（回復キーを確かめてください）'
        s_progress      = '進み具合：{0}'
        u_title         = 'BitLocker の解除'
        u_drive         = 'ドライブ：'
        u_keyid         = '回復キー ID（Microsoft アカウントや管理者に、この ID のキーを聞いてください）：'
        u_key           = '回復キー（48 桁の数字）：'
        ok              = 'OK'
        cancel          = 'キャンセル'
        p_title         = '外す更新プログラムを選ぶ'
        p_hint          = '新しい順に並んでいます。起動しなくなる前に入ったものにチェックを付けてください。'
        p_when          = '入った日時'
        p_type          = '種類'
        p_name          = 'パッケージ名'
        p_state         = '状態'
        p_remove        = 'チェックしたものを外す'
        k_title         = 'データを退避する'
        k_user          = 'ユーザー：'
        k_dest          = '退避先：'
        k_free          = '空き {0} GB'
        k_folders       = 'コピーするもの：'
        k_start         = '退避を始める'
        k_bookmarks     = 'ブラウザー（お気に入り・パスワード等：Edge・Chrome・Firefox）'
        k_apps_head     = 'アプリ・設定：'
        k_mail          = 'メール（Outlook の PST・署名、Thunderbird、Becky!）'
        k_cred          = 'Windows の資格情報（資格情報マネージャー・証明書）'
        k_info          = 'ソフト一覧・プロダクトキー・プリンター・Wi-Fi などの記録'
        k_misc          = '付箋・日本語入力（IME）のユーザー辞書'
        s_bk_browser    = 'ブラウザーを退避しました：{0}'
        s_bk_mail       = 'メールを退避しました：{0}'
        s_bk_cred       = '資格情報を退避しました（同じ PC の同じユーザーに戻すときだけ使えます）'
        s_bk_info       = 'ソフト一覧などの記録を作りました（ソフト {0} 件）：{1}'
        s_bk_misc       = '退避しました：{0}'
        s_bk_hive_ng    = 'レジストリを読めなかったので、ソフト一覧は作れませんでした：{0}'
        k_onedrive      = 'OneDrive フォルダー（クラウドだけのファイルはコピーできません）'
        k_no_dest       = '退避先にできるドライブが見つかりません。USB のデータ用パーティションか、外付けディスクをつないでください。'
        k_same          = '退避先が直す Windows と同じドライブです。別のドライブを選んでください。'
        fw_uefi         = 'UEFI'
        fw_bios         = 'BIOS（レガシー）'
    }
    ko = @{
        title           = 'PC 복구 도구'
        target          = '복구할 Windows：'
        rescan          = '다시 찾기'
        unlock          = 'BitLocker 해제'
        no_windows      = '（Windows를 찾을 수 없습니다）'
        locked_suffix   = '【BitLocker로 잠김】'
        b1              = '1. 자동 복구（추천）'
        b2              = '2. 중단된 업데이트 취소'
        b3              = '3. 최근 업데이트 제거'
        b4              = '4. 부팅 구성 다시 만들기'
        b5              = '5. 디스크 오류 검사'
        b6              = '6. 시스템 파일 복구'
        b7              = '7. 안전 모드 전환'
        b8              = '8. 데이터 백업'
        b9              = '9. 로그 저장'
        b10             = '10. 기본 복구 환경으로 재시작'
        t1              = '2 → 4 → 5（표준）→ 6 순서로 한 번에 실행합니다. 업데이트 실패로 부팅되지 않을 때는 먼저 이것을.'
        t2              = 'Windows Update가 도중에 멈춰 부팅할 때마다 실패→되돌리기를 반복할 때 효과가 있습니다.'
        t3              = '최근 설치된 업데이트를 목록에서 골라 제거합니다. 특정 업데이트 이후 부팅되지 않을 때.'
        t4              = '부팅 영역（BCD）을 다시 만듭니다. 「부팅 구성 데이터가 없습니다」등의 오류일 때.'
        t5              = '디스크의 파일 시스템 손상을 복구합니다. 정밀（/r）은 몇 시간 걸릴 수 있습니다.'
        t6              = 'DISM으로 구성 요소를 복구한 뒤 SFC로 시스템 파일을 확인합니다. USB의 install.wim을 사용합니다.'
        t7              = '다음 부팅부터 안전 모드로 하거나 일반 부팅으로 되돌립니다.'
        t8              = '복구 전에 바탕 화면・문서・사진 등을 USB나 외장 디스크에 복사합니다.'
        t9              = '실패 원인을 알 수 있는 로그를 USB에 모읍니다（CBS.log・SrtTrail.txt・이벤트 로그 등）.'
        t10             = 'USB 안의 기본 복구 환경으로 다시 시작합니다（시동 복구・시스템 복원 등）.'
        b11             = '11. 이미지 저장（대여 전）'
        b12             = '12. 이미지로 되돌리기（반납 후）'
        t11             = 'Windows 드라이브를 통째로 이미지（WIM）로 만들어 외장 디스크 등에 저장합니다. 대체기를 대여하기 전에.'
        t12             = '저장한 이미지 시점으로 되돌립니다. 이후에 설치한 소프트웨어・파일은 모두 지워집니다. 대체기가 반납되면.'
        i_type          = '계속하려면 반각 대문자로 {0} 를 입력하세요：'
        i_no_dest       = '이미지 저장 위치로 쓸 드라이브（NTFS / exFAT）를 찾을 수 없습니다. 외장 SSD / HDD를 연결하고「다시 찾기」를 누르세요.'
        i_cap_title     = '이미지 저장'
        i_cap_size      = 'Windows 드라이브 사용량：{0} GB（저장 위치에 {1} GB 정도의 여유 공간이 필요합니다）'
        i_dest          = '저장 위치：'
        i_memo          = '메모：'
        i_memo_default  = '대여 전'
        i_cap_hint      = 'Office 정품 인증・PCInfoTool의「대체기 동기화 대책」・업데이트까지 마친, 고객에게 건넬 수 있는 상태로 저장하세요. 30분～1시간 정도 걸립니다（사용량과 저장 위치의 속도에 따라）. USB 3.0 이상의 외장 SSD를 추천합니다. Windows의「다시 시작」에서 USB로 부팅하세요（「종료」후에는 빠른 시작 때문에 제대로 저장되지 않을 수 있습니다）.'
        i_cap_start     = '저장 시작'
        i_cap_low       = '저장 위치의 여유 공간（{0} GB）이 부족할 수 있습니다（기준 {1} GB）. 그래도 계속하시겠습니까？'
        i_cap_to        = '저장 위치：{0}'
        i_cap_ok        = '이미지를 저장했습니다：{0}（{1} GB）'
        i_none          = '저장한 이미지를 찾을 수 없습니다. 이미지가 든 외장 디스크를 연결하고「다시 찾기」를 누르세요（PCImages 폴더를 찾습니다）.'
        i_res_title     = '이미지로 되돌리기'
        i_res_hint      = '이 PC（시리얼 {0}）의 이미지가 위에 표시됩니다. 회색은 다른 PC의 이미지입니다. 되돌릴 이미지를 선택하세요.'
        i_col_date      = '저장 일시'
        i_col_pc        = 'PC 이름'
        i_col_serial    = '시리얼'
        i_col_memo      = '메모'
        i_col_size      = '크기'
        i_col_path      = '위치'
        i_res_start     = '이 이미지로 되돌리기'
        i_res_other     = '이 이미지는 다른 PC（시리얼 {0}）의 것입니다. 이 PC는 시리얼 {1}입니다.`n`n다른 PC의 이미지를 되돌리면 부팅되지 않거나 정품 인증이 해제될 수 있습니다. 정말 계속하시겠습니까？'
        i_res_noserial  = '시리얼을 읽을 수 없어 같은 PC의 이미지인지 확인할 수 없습니다. PC 이름과 일시를 확인한 뒤 계속하세요. 계속하시겠습니까？'
        i_res_small     = '이 이미지（사용량 {0} GB）는 이 PC의 Windows 드라이브（{1} GB）에 들어가지 않습니다.'
        i_res_confirm   = '{0}의 내용을 모두 지우고 이미지 시점으로 되돌립니다.`n`n복구할 Windows：{1}`n되돌릴 이미지：{2}（{3}）`n`n이미지 이후에 설치한 소프트웨어・저장한 파일은 모두 지워집니다. 고객 데이터가 남아 있을 것 같으면 그만두고 먼저「데이터 백업」을 하세요.'
        i_res_formatted = 'Windows 드라이브를 포맷했습니다'
        i_res_format_ng = '포맷하지 못했습니다（Windows는 그대로입니다）：'
        i_res_apply_ng  = '이미지를 되돌리지 못했습니다. 이 PC는 지금 부팅되지 않습니다. 원인（로그）을 확인하고 다시「12. 이미지로 되돌리기」를 하세요.'
        i_res_boot_ng   = '부팅 구성을 다시 만들지 못했습니다.「4. 부팅 구성 다시 만들기」를 시도하세요.'
        i_res_ok        = '{0}의 이미지로 되돌렸습니다. USB를 빼고 다시 시작하세요.'
        i_loc_name      = '이 PC 안의 저장 영역'
        i_loc_make      = '（이 PC 안에 저장 영역 만들기 ― 디스크가 1개일 때）'
        i_loc_size      = '저장 영역 크기（최대 {0} GB）：'
        i_loc_cannot    = '이 PC 안에 저장 영역을 만들기에도 C 드라이브를 줄일 수 있는 양（{0} GB）이 부족합니다（기준 {1} GB）.'
        i_loc_confirm   = '{0}을 줄이고, 비운 곳에 {1} GB의 저장 영역을 만듭니다.`n`n・저장 영역은 Windows 탐색기에 표시되지 않습니다`n・줄인 뒤에도 C에는 {2} GB 이상의 여유 공간을 남깁니다`n・같은 디스크이므로 디스크가 고장 나면 이미지도 잃게 됩니다`n`n중요한 데이터가 있다면 그만두고 먼저 백업하세요.'
        i_loc_shrink    = '> {0}을 줄입니다：{1} GB → {2} GB'
        i_loc_made      = '저장 영역（{0} GB）을 만들었습니다：{1}'
        i_loc_ng        = '저장 영역을 만들지 못했습니다（C의 내용은 그대로입니다）：'
        i_loc_nodl_ng   = '저장 영역을 Windows에서 숨기는 설정을 하지 못했습니다（Windows에서 드라이브로 보일 수 있습니다）'
        i_old_delete    = '저장 위치의 여유 공간이 부족합니다. 이 PC의 오래된 이미지（{0}개：{1}）를 오래된 순으로 지워 공간을 만드시겠습니까？'
        i_old_deleted   = '오래된 이미지를 지웠습니다：{0}'
        b13             = '13. 비밀번호 지우기（로컬）'
        t13             = '로컬 계정 비밀번호를 잊은 고객용. 선택한 계정의 비밀번호를 다음 부팅 때 비웁니다. Microsoft 계정에는 효과가 없습니다.'
        b_esp_missing   = '부팅용 파티션（EFI 시스템）을 찾을 수 없습니다.'
        b_esp_make      = '부팅용 파티션（EFI 시스템）을 찾을 수 없습니다. C 드라이브를 조금（약 300MB）줄여서 다시 만드시겠습니까？'
        b_esp_confirm   = '{0}을 약 300MB 줄여서 EFI 시스템 파티션을 만듭니다.`n`n・Windows와 데이터는 지워지지 않습니다（끝부분의 빈 공간을 사용）`n・잘 안 될 수도 있습니다. 중요한 데이터는 먼저「데이터 백업」을 권장합니다`n`n계속하시겠습니까？'
        b_esp_notgpt    = '이 디스크는 GPT가 아닙니다（UEFI용 EFI 파티션을 만들 수 없습니다）.'
        b_esp_nospace   = 'C 드라이브를 줄일 여유가 없습니다（공간이 부족합니다）.'
        b_esp_ng        = 'EFI 시스템 파티션을 만들지 못했습니다：'
        b_esp_made      = 'EFI 시스템 파티션을 만들었습니다：{0}'
        b_set_active    = 'Windows 파티션을 활성으로 설정했습니다.'
        b_safeboot      = '안전 모드로 멈추는 설정（safeboot）을 해제했습니다.'
        b_bcd_corrupt   = 'BCD가 손상된 것 같아 이름을 바꾸고 새로 다시 만듭니다.'
        pw_none         = '로컬 계정을 찾을 수 없습니다.'
        pw_title        = '로컬 비밀번호 지우기'
        pw_pick         = '비밀번호를 비울 계정에 체크하세요：'
        pw_hint         = '※ 로컬 계정 비밀번호만 비웁니다. Microsoft 계정（이메일 로그인）이나 PIN, BitLocker에는 효과가 없습니다.`n※ 다음에 Windows가 부팅될 때 검은 화면이 잠깐 나왔다 사라집니다（거기서 처리합니다）. 그 후 비밀번호 없이 로그인할 수 있습니다.'
        pw_confirm      = '다음 계정의 비밀번호를 비웁니다：`n{0}`n`n다음에 Windows를 부팅할 때 실행됩니다. 계속하려면 YES를 입력하세요.'
        pw_start        = '비밀번호 비우기'
        pw_ng           = '비밀번호를 비우는 설정을 하지 못했습니다.'
        pw_ok           = '비밀번호를 비우는 예약을 했습니다：{0}'
        pw_done         = '설정했습니다. USB를 빼고 Windows를 부팅하세요.`n부팅할 때 검은 화면이 잠깐 나온 뒤 비밀번호 없이 로그인할 수 있습니다.'
        sec_first       = '  여기서 시작'
        sec_boot        = '  부팅・Windows'
        sec_disk        = '  디스크・하드웨어'
        sec_drv         = '  드라이버・로그'
        sec_acct        = '  계정・로그'
        sec_mode        = '  안전 모드・복구 환경'
        sec_loaner      = '  대체기（대여）'
        lbl_auto        = '자동 복구'
        lbl_scan        = 'PC 상태 조사'
        lbl_memtest     = '메모리 검사（다음 부팅 시 진단）'
        lbl_boot        = '부팅 구성 복구'
        lbl_diag        = '자동 복구 루프 중지 후 원인 보기'
        lbl_regfix      = '레지스트리 손상 복구'
        lbl_revert      = '중단된 업데이트 취소'
        lbl_removepkg   = '업데이트 제거'
        lbl_chkdsk      = '디스크 오류 검사'
        lbl_sfc         = '시스템 파일 복구'
        lbl_freespace   = '빈 공간 확보'
        lbl_smart       = '디스크 건강 상태 보기'
        lbl_driver      = '문제 드라이버 제거'
        lbl_logs        = '로그 저장'
        lbl_backup      = '데이터 백업'
        lbl_pwreset     = '비밀번호 지우기（로컬）'
        lbl_adminon     = '관리자 활성화'
        lbl_safe        = '안전 모드 전환'
        lbl_winre       = '기본 복구 환경으로 재시작'
        lbl_imgsave     = '이미지 저장（대여 전）'
        lbl_imgrestore  = '이미지로 되돌리기（반납 후）'
        tip_auto        = '디스크・부팅 설정・레지스트리・드라이버・Windows Update・블루스크린・이벤트 로그를 자세히 조사하고, 원인에 맞는 복구를 골라 실행한 뒤 확인. 결과는 HTML 보고서로 저장.'
        tip_scan        = '자세히 조사해서 결과와 진단 보고서（HTML）만 출력. PC에는 아무것도 쓰지 않음.'
        tip_memtest     = '다음 1회만 Windows 대신 Windows 메모리 진단 실행（10〜20분）.'
        tip_boot        = 'bcdboot로 부팅 정보 재작성. EFI 없으면 생성, 안전 부팅 해제, 손상된 BCD 재작성도.'
        tip_diag        = '「자동 복구」가 반복되어 진행 안 되는 것을 멈추고, 마지막 블루스크린 원인（정지 코드）을 표시.'
        tip_regfix      = '「레지스트리를 읽을 수 없습니다」등일 때 백업（RegBack）에서 되돌림.'
        tip_revert      = '중단된 업데이트를 취소（DISM /RevertPendingActions）.'
        sub_auto        = '조사하고 원인에 맞는 복구를 골라 실행（먼저 이것）'
        sub_scan        = '아무것도 바꾸지 않고 진단 보고서（HTML）작성'
        lbl_data        = '데이터 백업・구출'
        sub_data        = '백업・고장 나는 디스크・휴지통・사라진 파일'
        lbl_loaner      = '대체기 이미지'
        sub_loaner      = '대여 전에 저장・반납 후 원래대로'
        tip_data        = '일반 백업 외에 고장 나는 디스크에서 구출, 휴지통에서 되돌리기, 위치와 관계없이 사진・문서 찾기, 사라진 파일 복원（PhotoRec）.'
        tip_loaner      = '대체기 내용을 통째로 저장해 두고, 반납되면 원래대로 되돌림.'
        adv_show        = '자세한 도구 표시  ▼'
        adv_hide        = '자세한 도구 숨기기  ▲'
        lbl_wufix       = 'Windows Update 실패 복구'
        tip_wufix       = '중단된 업데이트 취소・구성 요소 저장소의「처리 중」표시 삭제・업데이트 다운로드 폴더（SoftwareDistribution・catroot2）재설정을 한 번에. 「업데이트를 구성할 수 없습니다」반복에.'
        tip_removepkg   = '최근 설치된 업데이트를 목록에서 골라 제거.'
        tip_chkdsk      = '디스크 파일 시스템 손상 복구（chkdsk /f, 정밀은 /r）.'
        tip_sfc         = 'DISM와 SFC로 시스템 파일 복구. USB의 install.wim을 재료로 사용.'
        tip_freespace   = 'C가 꽉 차 부팅・업데이트 안 될 때 이전 Windows・업데이트 잔여물・임시 파일・휴지통을 비움.'
        tip_smart       = '디스크 건강 상태（SMART）를 봄. 수명이 임박하면 「복구보다 교체」 판단에.'
        tip_driver      = '최근 설치된 서드파티 드라이버를 골라 제거（드라이버 원인 블루스크린에）.'
        tip_logs        = '실패 원인을 알 수 있는 로그를 USB에 모음.'
        tip_backup      = '바탕 화면・문서 등을 USB나 외장 디스크에 복사.'
        tip_pwreset     = '로컬 계정 비밀번호를 다음 부팅 때 비움（비밀번호를 잊었을 때）.'
        tip_adminon     = '내장 관리자（Administrator）를 활성화（관리자가 없어졌을 때）.'
        tip_safe        = '다음 부팅부터 안전 모드로／원래대로.'
        tip_winre       = 'USB 안의 기본 복구 환경으로 다시 시작（시동 복구・시스템 복원 등）.'
        tip_imgsave     = 'Windows 드라이브를 통째로 이미지（WIM）로 저장. 대체기 대여 전에.'
        tip_imgrestore  = '저장한 이미지 시점으로 되돌림. 이후 설치한 소프트웨어・파일은 지워짐. 반납 후에.'
        d_confirm       = '「자동 복구 준비 중」이 반복되어 진행 안 될 때 사용합니다.`n`n・자동 복구를 끄고 바탕 화면까지 부팅시킵니다`n・아울러 마지막 블루스크린 원인（정지 코드）을 조사합니다`n`n계속하시겠습니까？'
        d_loop_off      = '자동 복구 루프를 멈췄습니다（다음 부팅부터 바탕 화면까지 진행）.'
        d_nodump        = '블루스크린 기록（미니덤프）이 없었습니다.'
        d_bugcheck      = '마지막 블루스크린：{0}　정지 코드 {1} {2}'
        d_params        = '매개변수：'
        d_unknown       = '（이름을 알 수 없는 정지 코드）'
        d_dumponly      = '마지막 블루스크린：{0}（{1}. 정지 코드를 읽지 못했습니다）'
        d_recent_drv    = '최근 설치・갱신된 드라이버（의심 순 단서）：'
        fs_title        = '빈 공간 확보'
        fs_free_now     = '현재 C 드라이브 여유：{0} GB'
        fs_note         = '※ 체크한 것을 지웁니다. 지운 것은 복구할 수 없습니다. 미니덤프（원인 조사용）는 남깁니다.'
        fs_start        = '지워서 비우기'
        fs_doing        = '지우는 중：{0}'
        fs_done         = '여유가 늘었습니다：{0}GB → {1}GB（+{2}GB）'
        fs_winold       = '이전 Windows（Windows.old）'
        fs_upgrade      = '업그레이드 잔여（WINDOWS.~BT）'
        fs_upgrade2     = '업그레이드 잔여（WINDOWS.~WS）'
        fs_wu           = 'Windows Update 임시 파일'
        fs_wintemp      = '임시 파일（Windows의 Temp）'
        fs_recycle      = '휴지통'
        fs_usertemp     = '각 사용자의 임시 파일（Temp）'
        sm_wear         = '마모 {0}%'
        sm_temp         = '온도 {0}℃'
        sm_readerr      = '읽기 오류 {0}'
        sm_hours        = '사용 {0} 시간'
        sm_predictfail  = 'SMART가 곧 고장을 예측하고 있습니다. 즉시 백업하고 교체를 권장합니다.'
        sm_adivise      = '이 디스크는 주의가 필요합니다（복구보다 교체 검토를）.'
        rg_empty        = '레지스트리 백업（RegBack）이 비어 있습니다. 이 Windows에는 백업이 남아 있지 않아 여기서는 복구할 수 없습니다（시스템 복원을 시도하세요）.'
        rg_confirm      = '레지스트리 백업（RegBack）에서 다음을 되돌립니다：{0}`n`n현재 레지스트리는 USB 로그 쪽에 저장한 뒤 교체합니다. 계속하시겠습니까？'
        rg_restored     = '레지스트리를 되돌렸습니다：{0}'
        rg_fail         = '레지스트리를 되돌리지 못했습니다：{0}（{1}）'
        dr_loading      = '드라이버 목록을 읽는 중…（1～3분）'
        dr_loadng       = '드라이버 목록을 읽지 못했습니다：'
        dr_none         = '제거할 수 있는 서드파티 드라이버를 찾지 못했습니다.'
        dr_title        = '제거할 드라이버 선택'
        dr_hint         = '최신 순으로 정렬. 회색은 부팅에 관여하는 드라이버（제거하면 부팅 안 될 수 있음）.'
        dr_when         = '날짜'
        dr_provider     = '제공자'
        dr_class        = '종류'
        dr_file         = '파일'
        dr_inf          = '등록명'
        dr_remove       = '체크한 항목 제거'
        dr_bootwarn     = '부팅에 관여하는 드라이버（회색）가 선택되었습니다. 제거하면 부팅 안 될 수 있습니다. 정말 계속하시겠습니까？'
        dr_removed      = '드라이버를 제거했습니다：{0}'
        dr_removeng     = '드라이버를 제거하지 못했습니다：{0}'
        ad_confirm      = '내장 관리자（Administrator）를 활성화합니다. 다음에 Windows를 부팅할 때 활성화됩니다.`n（관리자가 아무도 없는 PC용. 끝나면 다시 비활성화를 권장）`n`n계속하시겠습니까？'
        ad_ok           = '관리자（Administrator）를 활성화하는 예약을 했습니다.'
        ad_ng           = '관리자를 활성화하는 설정을 하지 못했습니다.'
        ad_done         = '설정했습니다. USB를 빼고 Windows를 부팅하면 Administrator로 로그인할 수 있습니다（처음에는 비밀번호 없음）.'
        cmd             = '명령 프롬프트'
        reboot          = '다시 시작'
        shutdown        = '전원 끄기'
        ready           = '준비되었습니다. 위에서 복구할 Windows를 확인한 뒤 왼쪽 버튼을 누르세요.'
        found_win       = 'Windows를 찾았습니다：{0}'
        found_none      = 'Windows를 찾지 못했습니다. BitLocker로 잠겨 있지 않은지, 디스크가 인식되는지 확인하세요.'
        found_locked    = 'BitLocker로 잠긴 드라이브가 있습니다：{0}（「BitLocker 해제」에서 복구 키를 입력하세요）'
        data_part       = '데이터용 파티션：{0}（로그・백업 위치・복구용 이미지）'
        data_none       = 'USB의 데이터용 파티션을 찾을 수 없습니다. 로그는 임시로 X:에 둡니다（다시 시작하면 사라집니다）.'
        busy            = '처리 중입니다. 끝날 때까지 기다려 주세요.'
        need_target     = '복구할 Windows를 선택하세요.'
        need_unlock     = '이 드라이브는 BitLocker로 잠겨 있습니다. 먼저「BitLocker 해제」를 하세요.'
        confirm_title   = '확인'
        done_title      = '완료'
        err_title       = '오류'
        c1              = '다음 순서로 한 번에 실행합니다（30분～2시간 정도）.`n`n・중단된 업데이트 취소`n・부팅 구성 다시 만들기`n・디스크 오류 검사（표준）`n・시스템 파일 복구（DISM → SFC）`n`n시작하시겠습니까？'
        c2              = '중단된 업데이트를 취소합니다. 시작하시겠습니까？'
        c4              = '부팅 구성（BCD）을 다시 만듭니다. 현재 BCD는 USB에 저장한 뒤 진행합니다. 시작하시겠습니까？'
        c5              = '디스크 오류 검사 방법을 선택하세요.`n`n［예］표준（/f）… 몇 분～수십 분`n［아니요］정밀（/r）… 불량 섹터도 검사. 몇 시간 걸릴 수 있습니다`n［취소］그만두기'
        c6              = '시스템 파일 복구（DISM → SFC）를 실행합니다. 1시간 정도 걸릴 수 있습니다. 시작하시겠습니까？'
        c6_nosrc        = 'USB에 복구용 이미지（install.wim）가 없습니다. PC 안의 구성 요소만으로 복구하므로 복구되지 않을 수 있습니다. 계속하시겠습니까？'
        c6_mismatch     = 'USB의 install.wim（빌드 {0}）과 이 PC의 Windows（빌드 {1}）의 버전이 다릅니다. 재료로 맞지 않을 수 있습니다. 계속하시겠습니까？'
        c7_on           = '다음 부팅부터 안전 모드（네트워크 사용）로 하시겠습니까？`n（복구되면 이 버튼으로 다시 일반 부팅으로 되돌리세요）'
        c7_off          = '현재 안전 모드로 부팅하도록 설정되어 있습니다. 일반 부팅으로 되돌리시겠습니까？'
        c10             = 'USB 안의 기본 복구 환경으로 다시 시작합니다. USB를 빼지 마세요. 계속하시겠습니까？'
        c_esp_format    = '부팅 구성을 만들지 못했습니다（코드 {0}）. EFI 시스템 파티션이 손상되었을 수 있습니다.`n`nEFI 시스템 파티션을 포맷한 뒤 다시 만드시겠습니까？（이 파티션의 내용만 지워집니다. Windows와 데이터는 지워지지 않습니다）'
        s_start         = '=== {0} 시작 ==='
        s_end_ok        = '=== {0}：완료되었습니다 ==='
        s_end_ng        = '=== {0}：잘 되지 않았습니다（코드 {1}）==='
        s_code          = '끝났습니다（코드 {0}）'
        s_pending_bak   = 'pending.xml이 남아 있어 이름을 바꿨습니다：{0}'
        s_pkg_loading   = '업데이트 목록을 읽는 중…（1～3분）'
        s_pkg_none      = '제거할 수 있는 업데이트를 찾지 못했습니다.'
        s_pkg_perm      = '이 업데이트는 제거할 수 없는 종류입니다（0x800f0825 등）. 2의「중단된 업데이트 취소」나 기본 복구 환경의「최신 품질 업데이트 제거」를 시도하세요.'
        s_fw            = '부팅 방식：{0}'
        s_sys_part      = '부팅용 파티션：디스크 {0}의 파티션 {1}（{2}에 할당）'
        s_sys_none      = '부팅용 파티션（EFI / 시스템）을 찾을 수 없습니다.'
        s_bcd_saved     = '현재 BCD를 저장했습니다：{0}'
        s_src           = '복구용 이미지：{0}（빌드 {1}）'
        s_chk_codes     = 'chkdsk 결과：0＝문제 없음／1＝복구함／2＝정리함／3＝복구하지 못함'
        s_sfc_codes     = 'SFC 결과는 위의 메시지를 확인하세요（복구한 경우「복구했습니다」라고 표시됩니다）'
        s_safe_on       = '다음 부팅부터 안전 모드（네트워크 사용）가 됩니다'
        s_safe_off      = '일반 부팅으로 되돌렸습니다'
        s_backup_ok     = '백업했습니다：{0}'
        s_backup_ng     = '백업 도중 문제가 있었습니다（robocopy 코드 {0}）. 로그를 확인하세요'
        s_logs_ok       = '로그를 저장했습니다：{0}'
        s_marker        = '복구한 PC에 작업 기록을 남겼습니다（다음에 PCInfoTool이 실행되면 PC 관리로 보냅니다）'
        s_winre_none    = 'USB 안에서 기본 복구 환경을 찾을 수 없습니다（ISO로 만들었거나 만들 때 생략한 경우）.'
        s_winre_ventoy  = 'Ventoy로 부팅한 경우 여기서는 전환할 수 없습니다. 다시 시작한 뒤 Ventoy 메뉴에서 Windows 11 설치 ISO를 부팅하고「컴퓨터 복구」를 선택하면 기본 복구 환경（시동 복구・시스템 복원 등）을 사용할 수 있습니다.'
        data_ventoy     = 'Ventoy USB로 부팅했습니다. 데이터용 폴더：{0}（로그・백업 위치・복구용 이미지）'
        s_unlock_ok     = '{0}의 잠금을 해제했습니다'
        s_unlock_ng     = '{0}의 잠금을 해제하지 못했습니다（복구 키를 확인하세요）'
        s_progress      = '진행 상황：{0}'
        u_title         = 'BitLocker 해제'
        u_drive         = '드라이브：'
        u_keyid         = '복구 키 ID（Microsoft 계정이나 관리자에게 이 ID의 키를 문의하세요）：'
        u_key           = '복구 키（48자리 숫자）：'
        ok              = '확인'
        cancel          = '취소'
        p_title         = '제거할 업데이트 선택'
        p_hint          = '최신 순으로 정렬되어 있습니다. 부팅되지 않기 전에 설치된 것에 체크하세요.'
        p_when          = '설치 일시'
        p_type          = '종류'
        p_name          = '패키지 이름'
        p_state         = '상태'
        p_remove        = '체크한 항목 제거'
        k_title         = '데이터 백업'
        k_user          = '사용자：'
        k_dest          = '백업 위치：'
        k_free          = '여유 {0} GB'
        k_folders       = '복사할 항목：'
        k_start         = '백업 시작'
        k_bookmarks     = '브라우저（즐겨찾기・비밀번호 등：Edge・Chrome・Firefox）'
        k_apps_head     = '앱・설정：'
        k_mail          = '메일（Outlook PST・서명, Thunderbird, Becky!）'
        k_cred          = 'Windows 자격 증명（자격 증명 관리자・인증서）'
        k_info          = '프로그램 목록・제품 키・프린터・Wi-Fi 등의 기록'
        k_misc          = '스티커 메모・IME 사용자 사전'
        s_bk_browser    = '브라우저를 백업했습니다：{0}'
        s_bk_mail       = '메일을 백업했습니다：{0}'
        s_bk_cred       = '자격 증명을 백업했습니다（같은 PC의 같은 사용자로 되돌릴 때만 사용 가능）'
        s_bk_info       = '프로그램 목록 등의 기록을 만들었습니다（프로그램 {0}개）：{1}'
        s_bk_misc       = '백업했습니다：{0}'
        s_bk_hive_ng    = '레지스트리를 읽을 수 없어 프로그램 목록을 만들지 못했습니다：{0}'
        k_onedrive      = 'OneDrive 폴더（클라우드에만 있는 파일은 복사할 수 없습니다）'
        k_no_dest       = '백업 위치로 쓸 드라이브를 찾을 수 없습니다. USB의 데이터용 파티션이나 외장 디스크를 연결하세요.'
        k_same          = '백업 위치가 복구할 Windows와 같은 드라이브입니다. 다른 드라이브를 선택하세요.'
        fw_uefi         = 'UEFI'
        fw_bios         = 'BIOS（레거시）'
    }
}

function L([string]$Key) {
    $t = $script:Str[$script:Lang][$Key]
    if ($null -eq $t) { $t = $script:Str['ja'][$Key] }
    if ($null -eq $t) { return $Key }
    return ([string]$t).Replace('`n', "`n")
}

# 作業の名前（ログ・PC管理への記録用。こちらは日本語で固定）
$script:ActNames = @{
    auto = 'おまかせ修復'; revert = '途中の更新の取り消し'; removepkg = '更新プログラムの削除'; boot = '起動の仕組みの再作成'
    chkdsk = 'ディスクのエラーチェック'; repair = 'システムファイルの修復'; safe = 'セーフモードの切り替え'
    backup = 'データの退避'; logs = 'ログの保存'; unlock = 'BitLocker の解除'
    imgsave = 'イメージの保存'; imgrestore = 'イメージからの復元'; pwreset = 'ローカルパスワードの消去'
    bootloop = '自動修復ループの停止と原因調査'; regfix = 'レジストリの修復'; freespace = '空き容量の確保'
    smart = 'ディスクの健康状態'; driver = 'ドライバーの削除'; adminon = '管理者の有効化'
    scan = 'PC の状態の調査'; memtest = 'メモリ診断の予約'
    wufix = 'Windows Update の修復'; recycle = 'ごみ箱から取り出し'; hunt = '写真・書類の救出'; photorec = '消えたファイルの復元'; rescue = '壊れかけのディスクから救出'
}

# -----------------------------------------------------
# USB のパーティション（データ用・起動用）とログの置き場所
# -----------------------------------------------------
function Find-TaggedDrive([string]$Tag) {
    foreach ($d in [System.IO.DriveInfo]::GetDrives()) {
        try {
            if (-not $d.IsReady) { continue }
            if (Test-Path -LiteralPath (Join-Path $d.RootDirectory.FullName $Tag)) { return $d.Name.Substring(0, 2) }
        } catch {}
    }
    return $null
}
# v1.3.0：Ventoy の USB から ISO で起動したとき。データ用パーティションの代わりに、Ventoy のパーティションの
#   PCRecovery フォルダー（PCRecovery\PCRecoveryData.tag）を使う。フォルダーが無ければ作る（ISO を置いただけでも動く）
$script:IsVentoy = $false
function Find-VentoyDataDir {
    foreach ($d in [System.IO.DriveInfo]::GetDrives()) {
        try {
            if (-not $d.IsReady) { continue }
            $l = $d.Name.Substring(0, 2)
            if ($l -eq 'X:') { continue }
            $dir = Join-Path $l 'PCRecovery'
            if (Test-Path -LiteralPath (Join-Path $dir 'PCRecoveryData.tag')) { return $dir }
        } catch {}
    }
    # 目印が無ければ、ラベルが Ventoy のパーティションに作る
    foreach ($d in [System.IO.DriveInfo]::GetDrives()) {
        try {
            if (-not $d.IsReady -or $d.VolumeLabel -ne 'Ventoy') { continue }
            $dir = Join-Path $d.Name.Substring(0, 2) 'PCRecovery'
            New-Item -ItemType Directory -Path $dir -Force | Out-Null
            [System.IO.File]::WriteAllText((Join-Path $dir 'PCRecoveryData.tag'), 'PC Recovery data folder (Ventoy)')
            return $dir
        } catch {}
    }
    return $null
}
# Ventoy は .wim・.iso を起動メニューに出すので、イメージ・ログ・退避のフォルダーには .ventoyignore を置いて隠す
function Set-VentoyIgnore([string]$Dir) {
    try {
        if (-not (Test-Path -LiteralPath $Dir)) { New-Item -ItemType Directory -Path $Dir -Force | Out-Null }
        $f = Join-Path $Dir '.ventoyignore'
        if (-not (Test-Path -LiteralPath $f)) { [System.IO.File]::WriteAllText($f, '') }
    } catch {}
}
function Test-VentoyDrive([string]$Letter) {
    try { return ((New-Object System.IO.DriveInfo($Letter)).VolumeLabel -eq 'Ventoy') } catch { return $false }
}
$script:DataDrive = Find-TaggedDrive 'PCRecoveryData.tag'
$script:BootDrive = Find-TaggedDrive 'PCRecoveryBoot.tag'
if (-not $script:DataDrive) {
    $vd = Find-VentoyDataDir
    if ($vd) {
        $script:DataDrive = $vd; $script:IsVentoy = $true
        foreach ($sub in @('sources', 'PCRecoveryLogs', 'Backup', 'scratch')) { Set-VentoyIgnore (Join-Path $vd $sub) }
    }
}
# ISO で起動したときの「起動用」は読み取り専用の CD なので、純正の回復環境への切り替えには使わない
if ($script:BootDrive) {
    try { if ((New-Object System.IO.DriveInfo($script:BootDrive)).DriveType -eq 'CDRom') { $script:BootDrive = $null } } catch {}
}
$script:SessionStamp = Get-Date -Format 'yyyyMMdd_HHmmss'
$logRoot = if ($script:DataDrive) { Join-Path $script:DataDrive 'PCRecoveryLogs' } else { 'X:\PCRecoveryLogs' }
$script:SessionDir = Join-Path $logRoot $script:SessionStamp
try { New-Item -ItemType Directory -Path $script:SessionDir -Force | Out-Null } catch {}
$script:ActionLogFile = Join-Path $script:SessionDir 'actions.log'
$script:Actions = New-Object System.Collections.ArrayList   # PC管理へ送る短い記録（日本語）
$script:Busy = $false

# -----------------------------------------------------
# 画面へのログ
# -----------------------------------------------------
$script:LogBox = $null
$script:ProgressLabel = $null
function Write-Act {
    param([string]$Text, [string]$Level = 'Info')
    $line = '[{0}] {1}' -f (Get-Date -Format 'HH:mm:ss'), $Text
    try {
        if (-not $script:ActWriter) {
            $fs = New-Object System.IO.FileStream($script:ActionLogFile, [System.IO.FileMode]::Append, [System.IO.FileAccess]::Write, [System.IO.FileShare]::ReadWrite)
            $script:ActWriter = New-Object System.IO.StreamWriter($fs, (New-Object System.Text.UTF8Encoding($true)))
            $script:ActWriter.AutoFlush = $true
        }
        $script:ActWriter.WriteLine($line)
    } catch { $script:ActWriter = $null }
    if ($script:LogBox) {
        $color = switch ($Level) {
            'OK'    { [System.Drawing.Color]::ForestGreen }
            'Warn'  { [System.Drawing.Color]::DarkOrange }
            'Error' { [System.Drawing.Color]::Firebrick }
            'Cmd'   { [System.Drawing.Color]::SteelBlue }
            'Out'   { [System.Drawing.Color]::DimGray }
            default { [System.Drawing.Color]::Black }
        }
        $script:LogBox.SelectionStart = $script:LogBox.TextLength
        $script:LogBox.SelectionLength = 0
        $script:LogBox.SelectionColor = $color
        $script:LogBox.AppendText($line + "`n")
        $script:LogBox.ScrollToCaret()
        [System.Windows.Forms.Application]::DoEvents()
    }
}
function Set-ProgressText([string]$Text) {
    if ($script:ProgressLabel) { $script:ProgressLabel.Text = $Text; [System.Windows.Forms.Application]::DoEvents() }
}
function Add-ActionRecord([string]$Key, [string]$Result) {
    [void]$script:Actions.Add(('{0}：{1}' -f $script:ActNames[$Key], $Result))
}

function Show-Msg([string]$Text, [string]$TitleKey = 'done_title', [string]$Icon = 'Information', [string]$Buttons = 'OK') {
    return [System.Windows.Forms.MessageBox]::Show($script:MainForm, $Text, (L $TitleKey), $Buttons, $Icon)
}
function Confirm-Yes([string]$Text) {
    return ((Show-Msg $Text 'confirm_title' 'Question' 'YesNo') -eq [System.Windows.Forms.DialogResult]::Yes)
}

# -----------------------------------------------------
# 外部コマンドを動かし、出力を画面に流す（画面は固まらないように少しずつ読む）
# -----------------------------------------------------
$script:OemEnc = [System.Text.Encoding]::GetEncoding([System.Globalization.CultureInfo]::CurrentCulture.TextInfo.OEMCodePage)
function Invoke-Tool {
    param(
        [string]$File,
        [string]$Arguments,
        [System.Text.Encoding]$Encoding = $script:OemEnc,
        [string]$LogArguments = $null    # 回復キーなど、ログに残さない引数のときに代わりの文字を渡す
    )
    $shown = if ($null -ne $LogArguments) { $LogArguments } else { $Arguments }
    Write-Act ('> {0} {1}' -f $File, $shown) 'Cmd'
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $File
    $psi.Arguments = $Arguments
    $psi.UseShellExecute = $false
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.CreateNoWindow = $true
    $psi.StandardOutputEncoding = $Encoding
    $psi.StandardErrorEncoding = $Encoding
    try { $p = [System.Diagnostics.Process]::Start($psi) } catch {
        Write-Act ('起動できませんでした：' + $_.Exception.Message) 'Error'
        return -1
    }
    $errTask = $p.StandardError.ReadToEndAsync()
    $task = $p.StandardOutput.ReadLineAsync()
    $lastProgress = ''
    while ($true) {
        if ($task.IsCompleted) {
            $line = $task.Result
            if ($null -eq $line) { break }
            $line = $line.Replace([string][char]0, '').TrimEnd()
            if ($line.Trim()) {
                # 「45.3%」のような進み具合の行は、ログに流さず下の1行だけ書き換える
                if ($line.Length -lt 140 -and $line -match '\d+(\.\d+)?\s*%') {
                    $t = $line.Trim()
                    if ($t -ne $lastProgress) { Set-ProgressText ((L 's_progress') -f $t); $lastProgress = $t }
                } else {
                    Write-Act ('  ' + $line.Trim()) 'Out'
                }
            }
            $task = $p.StandardOutput.ReadLineAsync()
        } else {
            [System.Windows.Forms.Application]::DoEvents()
            Start-Sleep -Milliseconds 40
        }
    }
    $p.WaitForExit()
    try {
        $err = ([string]$errTask.Result).Replace([string][char]0, '').Trim()
        if ($err) { foreach ($l in ($err -split "`r?`n")) { if ($l.Trim()) { Write-Act ('  ' + $l.Trim()) 'Warn' } } }
    } catch {}
    Set-ProgressText ''
    $code = $p.ExitCode
    Write-Act ((L 's_code') -f $code) $(if ($code -eq 0) { 'OK' } else { 'Warn' })
    return $code
}

# -----------------------------------------------------
# 直す Windows を探す（WinPE ではドライブ文字がずれるので、中身で見分ける）
# -----------------------------------------------------
function Get-OfflineWindowsInfo([string]$Letter) {
    $info = @{ Letter = $Letter; Product = 'Windows'; Build = ''; BuildNum = 0; Name = ''; Locked = $false; SizeGB = 0 }
    try {
        $di = New-Object System.IO.DriveInfo($Letter)
        $info.SizeGB = [Math]::Round($di.TotalSize / 1GB)
    } catch {}
    & reg.exe load 'HKLM\PCR_SOFT' (Join-Path $Letter 'Windows\System32\config\SOFTWARE') 2>$null | Out-Null
    if ($LASTEXITCODE -eq 0) {
        try {
            $cv = Get-ItemProperty -LiteralPath 'HKLM:\PCR_SOFT\Microsoft\Windows NT\CurrentVersion' -ErrorAction Stop
            if ($cv.CurrentBuild) {
                $info.BuildNum = [int]$cv.CurrentBuild
                $info.Build = $(if ($null -ne $cv.UBR) { '{0}.{1}' -f $cv.CurrentBuild, $cv.UBR } else { [string]$cv.CurrentBuild })
            }
            if ($cv.ProductName) {
                # Windows 11 でもレジストリには「Windows 10」と書かれているので直す
                $pn = [string]$cv.ProductName
                if ($info.BuildNum -ge 22000) { $pn = $pn -replace 'Windows 10', 'Windows 11' }
                $info.Product = $pn + $(if ($cv.DisplayVersion) { ' ' + $cv.DisplayVersion } else { '' })
            }
        } catch {} finally { $cv = $null; [gc]::Collect(); [gc]::WaitForPendingFinalizers(); & reg.exe unload 'HKLM\PCR_SOFT' 2>$null | Out-Null }
    }
    & reg.exe load 'HKLM\PCR_SYS' (Join-Path $Letter 'Windows\System32\config\SYSTEM') 2>$null | Out-Null
    if ($LASTEXITCODE -eq 0) {
        try {
            $cur = 1; try { $cur = [int](Get-ItemProperty -LiteralPath 'HKLM:\PCR_SYS\Select' -ErrorAction Stop).Current } catch {}
            $nm = (Get-ItemProperty -LiteralPath ('HKLM:\PCR_SYS\ControlSet{0:D3}\Control\ComputerName\ComputerName' -f $cur) -ErrorAction SilentlyContinue).ComputerName
            if ($nm) { $info.Name = [string]$nm }
        } catch {} finally { [gc]::Collect(); [gc]::WaitForPendingFinalizers(); & reg.exe unload 'HKLM\PCR_SYS' 2>$null | Out-Null }
    }
    return $info
}

function Get-LockedVolumes {
    $list = @()
    try {
        $vols = Get-CimInstance -Namespace 'root/cimv2/Security/MicrosoftVolumeEncryption' -ClassName Win32_EncryptableVolume -ErrorAction Stop
        foreach ($v in $vols) {
            if (-not $v.DriveLetter) { continue }
            try {
                $r = Invoke-CimMethod -InputObject $v -MethodName GetLockStatus -ErrorAction Stop
                if ([int]$r.LockStatus -eq 1) { $list += [string]$v.DriveLetter }
            } catch {}
        }
    } catch {}
    return $list
}

$script:Targets = @()
$script:LastTarget = $null   # 最後に作業した Windows（作業の記録はここに残す）
function Find-Targets {
    [void](Mount-LocalImagePartition)   # v1.2.0：PC の中の保存領域（PCIMAGES）があれば文字を割り当てる
    $found = @()
    foreach ($d in [System.IO.DriveInfo]::GetDrives()) {
        $letter = $d.Name.Substring(0, 2)
        if ($letter -eq 'X:') { continue }
        try {
            if (-not $d.IsReady) { continue }
            if (Test-Path -LiteralPath (Join-Path $letter 'Windows\System32\config\SYSTEM')) { $found += (Get-OfflineWindowsInfo $letter) }
        } catch {}
    }
    foreach ($lk in (Get-LockedVolumes)) {
        if (@($found | Where-Object { $_.Letter -eq $lk }).Count -eq 0) {
            $found += @{ Letter = $lk; Product = ''; Build = ''; BuildNum = 0; Name = ''; Locked = $true; SizeGB = 0 }
        }
    }
    $script:Targets = @($found)
}

function Format-Target($T) {
    if ($T.Locked) { return ('{0}  {1}' -f $T.Letter, (L 'locked_suffix')) }
    $s = '{0}  {1}' -f $T.Letter, $T.Product
    if ($T.Build) { $s += " ($($T.Build))" }
    if ($T.Name) { $s += "  [$($T.Name)]" }
    if ($T.SizeGB) { $s += "  $($T.SizeGB) GB" }
    return $s
}

function Get-SelectedTarget {
    if (-not $script:CmbTarget -or $script:CmbTarget.SelectedIndex -lt 0 -or $script:CmbTarget.SelectedIndex -ge $script:Targets.Count) {
        Show-Msg (L 'need_target') 'err_title' 'Warning' | Out-Null
        return $null
    }
    $t = $script:Targets[$script:CmbTarget.SelectedIndex]
    $script:LastTarget = $t
    if ($t.Locked) { Show-Msg (L 'need_unlock') 'err_title' 'Warning' | Out-Null; return $null }
    return $t
}

# DISM の作業場所（WinPE のメモリは小さいので、USB のデータ用か直す側のドライブに置く）
function Get-ScratchDir($T) {
    $base = if ($script:DataDrive) { Join-Path $script:DataDrive 'scratch' } else { Join-Path $T.Letter 'PCRecScratch' }
    try { New-Item -ItemType Directory -Path $base -Force | Out-Null } catch {}
    return $base
}

# -----------------------------------------------------
# 起動用のパーティション（UEFI＝EFI システム、BIOS＝アクティブ）を探して、文字を割り当てる
# -----------------------------------------------------
function Get-FirmwareType {
    try {
        $v = (Get-ItemProperty -Path 'HKLM:\System\CurrentControlSet\Control' -Name PEFirmwareType -ErrorAction Stop).PEFirmwareType
        if ([int]$v -eq 2) { return 'UEFI' }
        return 'BIOS'
    } catch { return 'UEFI' }
}

function Get-FreeLetter {
    $used = @([System.IO.DriveInfo]::GetDrives() | ForEach-Object { $_.Name.Substring(0, 1).ToUpper() })
    foreach ($c in @('S', 'T', 'R', 'Q', 'P', 'O', 'N', 'M', 'L', 'K')) { if ($used -notcontains $c) { return $c } }
    return $null
}

function Mount-SystemPartition($T) {
    # v2.2.0：USB をどちらで起動したかではなく、ディスクの形式（GPT＝UEFI／MBR＝BIOS）で決める
    $fw = Get-TargetFirmware $T
    $winPart = $null
    try { $winPart = Get-Partition -DriveLetter $T.Letter.Substring(0, 1) -ErrorAction Stop } catch {}
    $disks = @()
    if ($winPart) { $disks += $winPart.DiskNumber }
    try { $disks += @(Get-Disk -ErrorAction Stop | Where-Object { $disks -notcontains $_.Number } | ForEach-Object { $_.Number }) } catch {}
    $sys = $null
    foreach ($dn in $disks) {
        $parts = @()
        try { $parts = @(Get-Partition -DiskNumber $dn -ErrorAction Stop) } catch { continue }
        if ($fw -eq 'UEFI') {
            $sys = $parts | Where-Object { $_.GptType -eq '{c12a7328-f81f-11d2-ba4b-00a0c93ec93b}' -or $_.MbrType -eq 239 } | Select-Object -First 1
        } else {
            $sys = $parts | Where-Object { $_.IsActive } | Select-Object -First 1
        }
        if ($sys) { break }
    }
    if (-not $sys -and $fw -eq 'BIOS' -and $winPart) { $sys = $winPart }   # システム予約が無い PC は Windows のパーティションそのもの
    if (-not $sys) { return $null }
    $letter = $null
    $existing = @($sys.AccessPaths | Where-Object { $_ -match '^[A-Z]:\\$' })
    if ($existing.Count) {
        $letter = $existing[0].Substring(0, 2); $added = $false
    } else {
        $c = Get-FreeLetter
        if (-not $c) { return $null }
        try {
            Add-PartitionAccessPath -DiskNumber $sys.DiskNumber -PartitionNumber $sys.PartitionNumber -AccessPath "$($c):\" -ErrorAction Stop
            $letter = "$($c):"; $added = $true
        } catch { return $null }
    }
    return @{ Firmware = $fw; Letter = $letter; Disk = $sys.DiskNumber; Part = $sys.PartitionNumber; Added = $added; Partition = $sys }
}

function Dismount-SystemPartition($S) {
    if ($S -and $S.Added) {
        try { Remove-PartitionAccessPath -DiskNumber $S.Disk -PartitionNumber $S.Part -AccessPath "$($S.Letter)\" -ErrorAction Stop } catch {}
    }
}

function Get-BcdStorePath($S) {
    if ($S.Firmware -eq 'UEFI') { return (Join-Path $S.Letter 'EFI\Microsoft\Boot\BCD') }
    return (Join-Path $S.Letter 'Boot\BCD')
}

# =====================================================
# 各作業
# =====================================================

# ----- 2. 途中で止まった更新を取り消す -----
function Invoke-RevertPending($T) {
    $img = $T.Letter + '\'
    $scr = Get-ScratchDir $T
    $code = Invoke-Tool 'dism.exe' ('/Image:{0} /ScratchDir:"{1}" /Cleanup-Image /RevertPendingActions' -f $img, $scr)
    $pending = Join-Path $T.Letter 'Windows\WinSxS\pending.xml'
    if (Test-Path -LiteralPath $pending) {
        $bak = $pending + '.bak_' + (Get-Date -Format 'yyyyMMddHHmmss')
        try { Rename-Item -LiteralPath $pending -NewName (Split-Path $bak -Leaf) -ErrorAction Stop; Write-Act ((L 's_pending_bak') -f $bak) 'Info' } catch {}
    }
    if ($code -eq 0) { Add-ActionRecord 'revert' '正常' }
    else { Add-ActionRecord 'revert' ("失敗（コード $code）") }
    return $code
}

# ----- 3. 最近の更新プログラムを外す -----
function Show-PackagePicker($Pkgs) {
    $d = New-Object System.Windows.Forms.Form
    $d.Text = L 'p_title'; $d.ClientSize = New-Object System.Drawing.Size(860, 500); $d.StartPosition = 'CenterParent'
    $d.Font = $script:UiFont; $d.MinimizeBox = $false; $d.MaximizeBox = $false
    $hint = New-Object System.Windows.Forms.Label
    $hint.Text = L 'p_hint'; $hint.SetBounds(12, 10, 836, 22)
    $lv = New-Object System.Windows.Forms.ListView
    $lv.View = 'Details'; $lv.CheckBoxes = $true; $lv.FullRowSelect = $true; $lv.GridLines = $true
    $lv.SetBounds(12, 36, 836, 404)
    [void]$lv.Columns.Add((L 'p_when'), 140); [void]$lv.Columns.Add((L 'p_type'), 110)
    [void]$lv.Columns.Add((L 'p_name'), 470); [void]$lv.Columns.Add((L 'p_state'), 100)
    foreach ($p in $Pkgs) {
        $it = New-Object System.Windows.Forms.ListViewItem([string]$p.When)
        [void]$it.SubItems.Add([string]$p.Type); [void]$it.SubItems.Add([string]$p.Name); [void]$it.SubItems.Add([string]$p.State)
        $it.Tag = [string]$p.Name
        [void]$lv.Items.Add($it)
    }
    $ok = New-Object System.Windows.Forms.Button
    $ok.Text = L 'p_remove'; $ok.SetBounds(560, 452, 180, 36); $ok.DialogResult = 'OK'
    $cn = New-Object System.Windows.Forms.Button
    $cn.Text = L 'cancel'; $cn.SetBounds(748, 452, 100, 36); $cn.DialogResult = 'Cancel'
    $d.Controls.AddRange(@($hint, $lv, $ok, $cn)); $d.AcceptButton = $ok; $d.CancelButton = $cn
    $sel = @()
    Set-FitToScreen $d
    if ($d.ShowDialog($script:MainForm) -eq [System.Windows.Forms.DialogResult]::OK) {
        $sel = @($lv.CheckedItems | ForEach-Object { [string]$_.Tag })
    }
    $d.Dispose()
    return $sel
}

function Invoke-RemoveUpdates($T) {
    $img = $T.Letter + '\'
    $scr = Get-ScratchDir $T
    Write-Act (L 's_pkg_loading') 'Info'
    [System.Windows.Forms.Application]::DoEvents()
    $pkgs = @()
    try {
        $all = Get-WindowsPackage -Path $img -ScratchDirectory $scr -ErrorAction Stop
        foreach ($p in $all) {
            $rt = [string]$p.ReleaseType
            if ($rt -notmatch 'Update|Hotfix|ServicePack|Security') { continue }
            $st = [string]$p.PackageState
            if ($st -notmatch 'Installed|InstallPending|Staged') { continue }
            $when = ''; $sortKey = [datetime]::MinValue
            try { if ($p.InstallTime) { $sortKey = [datetime]$p.InstallTime; $when = $sortKey.ToString('yyyy/MM/dd HH:mm') } } catch {}
            $pkgs += [pscustomobject]@{ Name = [string]$p.PackageName; Type = $rt; State = $st; When = $when; Sort = $sortKey }
        }
    } catch {
        Write-Act ('一覧を読めませんでした：' + $_.Exception.Message) 'Error'
        Add-ActionRecord 'removepkg' '一覧を読めず'
        return 1
    }
    $pkgs = @($pkgs | Sort-Object Sort -Descending | Select-Object -First 40)
    if ($pkgs.Count -eq 0) { Write-Act (L 's_pkg_none') 'Warn'; Show-Msg (L 's_pkg_none') 'done_title' 'Information' | Out-Null; return 0 }
    $sel = Show-PackagePicker $pkgs
    if ($sel.Count -eq 0) { return 0 }
    $worst = 0
    foreach ($name in $sel) {
        $code = Invoke-Tool 'dism.exe' ('/Image:{0} /ScratchDir:"{1}" /Remove-Package /PackageName:{2}' -f $img, $scr, $name)
        $short = ($name -split '~')[0]
        if ($code -eq 0) { Add-ActionRecord 'removepkg' ("$short 削除") }
        else {
            Add-ActionRecord 'removepkg' ("$short 失敗（コード $code）"); $worst = $code
            if ($code -eq -2146498523 -or $code -eq 2148468773) { Write-Act (L 's_pkg_perm') 'Warn' }
        }
    }
    return $worst
}

# ----- ESP（EFI システムパーティション）が無い PC に、C を少し縮めて作る（v1.4.0） -----
function New-EspPartition($T) {
    $wp = Get-Partition -DriveLetter $T.Letter.Substring(0, 1) -ErrorAction Stop
    $disk = Get-Disk -Number $wp.DiskNumber -ErrorAction Stop
    if ($disk.PartitionStyle -ne 'GPT') { throw (L 'b_esp_notgpt') }
    if (-not (Confirm-Typed ((L 'b_esp_confirm') -f $T.Letter) 'YES')) { throw 'cancel' }
    $espBytes = 300MB
    $sup = Get-PartitionSupportedSize -DiskNumber $wp.DiskNumber -PartitionNumber $wp.PartitionNumber -ErrorAction Stop
    if (($wp.Size - $sup.SizeMin) -lt ($espBytes + 32MB)) { throw (L 'b_esp_nospace') }
    $newC = [int64]([Math]::Floor(($wp.Size - $espBytes - 2MB) / 1MB) * 1MB)
    Write-Act ((L 'i_loc_shrink') -f $T.Letter, [Math]::Round($wp.Size / 1GB, 1), [Math]::Round($newC / 1GB, 1)) 'Cmd'
    Resize-Partition -DiskNumber $wp.DiskNumber -PartitionNumber $wp.PartitionNumber -Size $newC -ErrorAction Stop
    $offset = [int64]$wp.Offset + $newC
    $np = New-Partition -DiskNumber $wp.DiskNumber -Offset $offset -Size $espBytes -GptType '{c12a7328-f81f-11d2-ba4b-00a0c93ec93b}' -ErrorAction Stop
    Format-Volume -Partition $np -FileSystem FAT32 -NewFileSystemLabel 'SYSTEM' -Force -Confirm:$false -ErrorAction Stop | Out-Null
    $c = Get-FreeLetter
    if (-not $c) { throw 'no letter' }
    Add-PartitionAccessPath -DiskNumber $np.DiskNumber -PartitionNumber $np.PartitionNumber -AccessPath "$($c):\" -ErrorAction Stop
    Write-Act ((L 'b_esp_made') -f "$($c):") 'OK'
    return @{ Firmware = 'UEFI'; Letter = "$($c):"; Disk = $np.DiskNumber; Part = $np.PartitionNumber; Added = $true; Partition = $np }
}

# ----- 4. 起動の仕組みを作り直す（v1.4.0 で強化） -----
# ・起動用パーティションが無い：UEFI は ESP を作る／BIOS は Windows をアクティブにする
# ・セーフモードで止まっている（safeboot）を解除する
# ・BCD が壊れていたら、退避してから作り直す
function Invoke-RebuildBoot($T, [switch]$NoAsk) {
    $S = Mount-SystemPartition $T
    if (-not $S) {
        $fw = Get-TargetFirmware $T
        if ($fw -eq 'UEFI') {
            Write-Act (L 'b_esp_missing') 'Warn'
            if ($NoAsk -or (Confirm-Yes (L 'b_esp_make'))) {
                try { $S = New-EspPartition $T } catch { if ("$($_.Exception.Message)" -ne 'cancel') { Write-Act ((L 'b_esp_ng') + ' ' + $_.Exception.Message) 'Error' } }
            }
        } else {
            # BIOS：システム予約が無い PC は、Windows のパーティションをアクティブにして使う
            try {
                $wp = Get-Partition -DriveLetter $T.Letter.Substring(0, 1) -ErrorAction Stop
                if ((Get-Disk -Number $wp.DiskNumber).PartitionStyle -eq 'MBR') {
                    $wp | Set-Partition -IsActive $true -ErrorAction SilentlyContinue
                    Write-Act (L 'b_set_active') 'Info'
                    $S = Mount-SystemPartition $T
                }
            } catch {}
        }
        if (-not $S) { Write-Act (L 's_sys_none') 'Error'; Add-ActionRecord 'boot' '起動用パーティションが見つからない'; return 1 }
    }
    try {
        Write-Act ((L 's_fw') -f $(if ($S.Firmware -eq 'UEFI') { L 'fw_uefi' } else { L 'fw_bios' })) 'Info'
        Write-Act ((L 's_sys_part') -f $S.Disk, $S.Part, $S.Letter) 'Info'
        # 今の BCD を残す。壊れていたら退避してから作り直す。セーフモードで止まっているのを解除する
        $bcd = Get-BcdStorePath $S
        if (Test-Path -LiteralPath $bcd) {
            $save = Join-Path $script:SessionDir ('BCD_backup_' + (Get-Date -Format 'HHmmss'))
            try { & bcdedit.exe /export $save 2>$null | Out-Null } catch {}
            try { Copy-Item -LiteralPath $bcd -Destination ($save + '_file') -Force -ErrorAction Stop } catch {}
            $enumOk = $false
            try { $null = (& bcdedit.exe /store $bcd /enum '{default}' 2>&1); $enumOk = ($LASTEXITCODE -eq 0) } catch {}
            if ($enumOk) {
                try { (& bcdedit.exe /store $bcd /enum all 2>&1) | Out-File -FilePath ($save + '.txt') -Encoding UTF8 } catch {}
                Write-Act ((L 's_bcd_saved') -f $save) 'Info'
                & bcdedit.exe /store $bcd /deletevalue '{default}' safeboot 2>$null | Out-Null
                & bcdedit.exe /store $bcd /deletevalue '{default}' safebootalternateshell 2>$null | Out-Null
                Write-Act (L 'b_safeboot') 'Info'
            } else {
                $bad = $bcd + '.bad_' + (Get-Date -Format 'HHmmss')
                try { Rename-Item -LiteralPath $bcd -NewName (Split-Path $bad -Leaf) -Force -ErrorAction Stop; Write-Act (L 'b_bcd_corrupt') 'Warn' } catch {}
            }
        }
        $loc = ''
        foreach ($c in @('ja-JP', 'ko-KR', 'en-US')) { if (Test-Path -LiteralPath (Join-Path $T.Letter "Windows\Boot\EFI\$c")) { $loc = " /l $($c.ToLower())"; break } }
        $fwArg = if ($S.Firmware -eq 'UEFI') { 'UEFI' } else { 'BIOS' }
        $code = Invoke-Tool 'bcdboot.exe' ('{0}\Windows /s {1} /f {2}{3}' -f $T.Letter, $S.Letter, $fwArg, $loc)
        if ($code -ne 0 -and $S.Firmware -eq 'UEFI' -and -not $NoAsk) {
            if (Confirm-Yes ((L 'c_esp_format') -f $code)) {
                try {
                    Write-Act ('> Format-Volume ' + $S.Letter + ' FAT32') 'Cmd'
                    Format-Volume -DriveLetter $S.Letter.Substring(0, 1) -FileSystem FAT32 -NewFileSystemLabel 'SYSTEM' -Force -Confirm:$false -ErrorAction Stop | Out-Null
                    $code = Invoke-Tool 'bcdboot.exe' ('{0}\Windows /s {1} /f UEFI{2}' -f $T.Letter, $S.Letter, $loc)
                } catch { Write-Act ('フォーマットできませんでした：' + $_.Exception.Message) 'Error' }
            }
        }
        if ($code -eq 0 -and $S.Firmware -eq 'BIOS') {
            # ブートセクター（VBR・MBR）も書き直す。アクティブにもしておく
            try { Set-Partition -DiskNumber $S.Disk -PartitionNumber $S.Part -IsActive $true -ErrorAction SilentlyContinue } catch {}
            $bs = Join-Path $script:Here 'bin\bootsect.exe'
            if (-not (Test-Path -LiteralPath $bs)) { $bs = 'bootsect.exe' }
            [void](Invoke-Tool $bs ('/nt60 {0} /mbr /force' -f $S.Letter))
        }
        Add-ActionRecord 'boot' $(if ($code -eq 0) { '正常' } else { "失敗（コード $code）" })
        return $code
    } finally { Dismount-SystemPartition $S }
}

# ----- 5. ディスクのエラーチェック -----
function Invoke-DiskCheck($T, [bool]$Thorough) {
    $arg = if ($Thorough) { '/r /x' } else { '/f /x' }
    $code = Invoke-Tool 'chkdsk.exe' ('{0} {1}' -f $T.Letter, $arg)
    Write-Act (L 's_chk_codes') 'Info'
    $res = switch ($code) { 0 { '問題なし' } 1 { '直した' } 2 { '片付けをした' } default { "直せなかった（コード $code）" } }
    Add-ActionRecord 'chkdsk' ($res + $(if ($Thorough) { '（念入り）' } else { '' }))
    if ($code -le 2) { return 0 }
    return $code
}

# ----- 6. システムファイルの修復（DISM → SFC） -----
function Get-RepairSource {
    # 探す順：USB のデータ用（PCRECOVERY／Ventoy の PCRecovery）→ 起動した ISO の中（v2.0.2。build-iso.cmd で Windows の ISO を使ったとき）
    $roots = @()
    if ($script:DataDrive) { $roots += $script:DataDrive }
    foreach ($d in @(Get-PSDrive -PSProvider FileSystem -ErrorAction SilentlyContinue)) {
        $r = $d.Root
        if (-not $r -or $r -like 'X:*') { continue }
        try { if (Test-Path -LiteralPath (Join-Path $r 'PCRecoveryMedia.tag') -ErrorAction Stop) { $roots += $r } } catch {}
    }
    foreach ($root in @($roots | Select-Object -Unique)) {
        foreach ($n in @('sources\install.wim', 'sources\install.esd')) {
            $p = Join-Path $root $n
            if (Test-Path -LiteralPath $p) {
                $build = 0
                try { $img = Get-WindowsImage -ImagePath $p -Index 1 -ErrorAction Stop; $build = [int]([version]$img.Version).Build } catch {}
                return @{ Path = $p; Kind = $(if ($n -like '*.esd') { 'esd' } else { 'wim' }); Build = $build }
            }
        }
    }
    return $null
}

function Invoke-SystemFileRepair($T, [switch]$NoAsk) {
    $src = Get-RepairSource
    if (-not $NoAsk) {
        if (-not $src) { if (-not (Confirm-Yes (L 'c6_nosrc'))) { return 0 } }
        elseif ($src.Build -and $T.BuildNum -and $src.Build -ne $T.BuildNum) {
            if (-not (Confirm-Yes ((L 'c6_mismatch') -f $src.Build, $T.BuildNum))) { return 0 }
        }
    }
    $img = $T.Letter + '\'
    $scr = Get-ScratchDir $T
    $srcArg = ''
    if ($src) {
        Write-Act ((L 's_src') -f $src.Path, $src.Build) 'Info'
        $srcArg = ' /Source:{0}:"{1}":1 /LimitAccess' -f $src.Kind, $src.Path
    }
    $c1 = Invoke-Tool 'dism.exe' ('/Image:{0} /ScratchDir:"{1}" /Cleanup-Image /RestoreHealth{2}' -f $img, $scr, $srcArg)
    $c2 = Invoke-Tool 'sfc.exe' ('/scannow /offbootdir={0}\ /offwindir={0}\Windows' -f $T.Letter) -Encoding ([System.Text.Encoding]::Unicode)
    Write-Act (L 's_sfc_codes') 'Info'
    Add-ActionRecord 'repair' ('DISM ' + $(if ($c1 -eq 0) { '正常' } else { "失敗（コード $c1）" }) + '・SFC ' + $(if ($c2 -eq 0) { '終了' } else { "コード $c2" }))
    if ($c1 -ne 0) { return $c1 }
    return $c2
}

# ----- 7. セーフモードの切り替え -----
function Invoke-SafeModeToggle($T) {
    $S = Mount-SystemPartition $T
    if (-not $S) { Write-Act (L 's_sys_none') 'Error'; return 1 }
    try {
        $bcd = Get-BcdStorePath $S
        $cur = (& bcdedit.exe /store $bcd /enum '{default}' 2>&1) -join "`n"
        $on = $cur -match '(?im)^\s*safeboot\s+'
        if ($on) {
            if (-not (Confirm-Yes (L 'c7_off'))) { return 0 }
            $code = Invoke-Tool 'bcdedit.exe' ('/store "{0}" /deletevalue {{default}} safeboot' -f $bcd)
            if ($code -eq 0) { Write-Act (L 's_safe_off') 'OK'; Add-ActionRecord 'safe' '通常の起動に戻した' }
        } else {
            if (-not (Confirm-Yes (L 'c7_on'))) { return 0 }
            $code = Invoke-Tool 'bcdedit.exe' ('/store "{0}" /set {{default}} safeboot network' -f $bcd)
            if ($code -eq 0) { Write-Act (L 's_safe_on') 'OK'; Add-ActionRecord 'safe' 'セーフモードにした' }
        }
        return $code
    } finally { Dismount-SystemPartition $S }
}

# ----- 8. データを退避する -----
function Get-BackupDestinations([string]$Exclude) {
    $list = @()
    foreach ($d in [System.IO.DriveInfo]::GetDrives()) {
        try {
            if (-not $d.IsReady) { continue }
            $l = $d.Name.Substring(0, 2)
            if ($l -eq 'X:' -or $l -eq $Exclude -or $l -eq $script:BootDrive) { continue }
            if ($d.DriveType -ne 'Fixed' -and $d.DriveType -ne 'Removable') { continue }
            $list += @{ Letter = $l; FreeGB = [Math]::Round($d.AvailableFreeSpace / 1GB, 1); Label = $d.VolumeLabel }
        } catch {}
    }
    # USB のデータ用パーティションを先頭に
    return @($list | Sort-Object @{ Expression = { if ($script:DataDrive -and $_.Letter -eq $script:DataDrive.Substring(0, 2)) { 0 } else { 1 } } }, @{ Expression = { $_.Letter } })
}

# robocopy で退避する（ファイル名を指定しなければフォルダーの直下、-Tree なら下の階層も）
# 隠し・システム属性は外す（退避先のエクスプローラーで見えるように）
function Invoke-BackupCopy([string]$S, [string]$D, [string[]]$Files = @(), [switch]$Tree) {
    if (-not (Test-Path -LiteralPath $S)) { return 0 }
    $f = (@($Files) | ForEach-Object { '"{0}"' -f $_ }) -join ' '
    $opt = if ($Tree) { '/E /XJ' } else { '' }
    $code = Invoke-Tool 'robocopy.exe' ('"{0}" "{1}" {2} {3} {5} /NP /NFL /NDL /NJH /NJS /COPY:DAT /DCOPY:T /A-:SH /LOG+:"{4}"' -f $S, $D, $f, $opt, $script:BkLog, $(if ($script:BkRetry) { $script:BkRetry } else { '/R:1 /W:1' }))
    if ($code -ge 8 -and $code -gt $script:BkWorst) { $script:BkWorst = $code }
    return $code
}

# Chromium（Edge・Chrome）の Bookmarks（JSON）を、どのブラウザーでも読み込める HTML にする
function Add-BookmarkNode($Sb, $Node) {
    if (-not $Node) { return }
    $name = [System.Net.WebUtility]::HtmlEncode([string]$Node.name)
    if ($Node.type -eq 'folder') {
        [void]$Sb.AppendLine("<DT><H3>$name</H3>")
        [void]$Sb.AppendLine('<DL><p>')
        foreach ($c in @($Node.children)) { Add-BookmarkNode $Sb $c }
        [void]$Sb.AppendLine('</DL><p>')
    } elseif ($Node.type -eq 'url') {
        $u = [System.Net.WebUtility]::HtmlEncode([string]$Node.url)
        [void]$Sb.AppendLine("<DT><A HREF=`"$u`">$name</A>")
    }
}
function Export-BookmarksHtml([string]$JsonPath, [string]$OutPath) {
    try {
        $j = [System.IO.File]::ReadAllText($JsonPath, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
        $sb = New-Object System.Text.StringBuilder
        [void]$sb.AppendLine('<!DOCTYPE NETSCAPE-Bookmark-file-1>')
        [void]$sb.AppendLine('<META HTTP-EQUIV="Content-Type" CONTENT="text/html; charset=UTF-8">')
        [void]$sb.AppendLine('<TITLE>Bookmarks</TITLE>')
        [void]$sb.AppendLine('<H1>Bookmarks</H1>')
        [void]$sb.AppendLine('<DL><p>')
        foreach ($r in @($j.roots.bookmark_bar, $j.roots.other, $j.roots.synced)) { if ($r -and @($r.children).Count) { Add-BookmarkNode $sb $r } }
        [void]$sb.AppendLine('</DL><p>')
        New-Item -ItemType Directory -Path (Split-Path $OutPath -Parent) -Force | Out-Null
        [System.IO.File]::WriteAllText($OutPath, $sb.ToString(), (New-Object System.Text.UTF8Encoding($false)))
        return $true
    } catch { return $false }
}

function Backup-Browsers([string]$Src, [string]$Root) {
    $out = Join-Path $Root 'Browser'
    $found = @()
    $chromium = @(
        @{ N = 'Edge'; P = 'AppData\Local\Microsoft\Edge\User Data' },
        @{ N = 'Chrome'; P = 'AppData\Local\Google\Chrome\User Data' },
        @{ N = 'Brave'; P = 'AppData\Local\BraveSoftware\Brave-Browser\User Data' }
    )
    # お気に入り・パスワード・自動入力・履歴・設定（キャッシュやクッキーは入れない）
    $files = @('Bookmarks', 'Bookmarks.bak', 'Login Data', 'Login Data For Account', 'Web Data', 'Preferences', 'Secure Preferences', 'Favicons', 'History', 'Shortcuts', 'Top Sites')
    foreach ($b in $chromium) {
        $ud = Join-Path $Src $b.P
        if (-not (Test-Path -LiteralPath $ud)) { continue }
        $bd = Join-Path $out $b.N
        [void](Invoke-BackupCopy $ud $bd @('Local State'))   # パスワードの暗号化キーが入っている
        foreach ($prof in @(Get-ChildItem -LiteralPath $ud -Directory -Force -ErrorAction SilentlyContinue | Where-Object { $_.Name -eq 'Default' -or $_.Name -like 'Profile *' })) {
            [void](Invoke-BackupCopy $prof.FullName (Join-Path $bd $prof.Name) $files)
            $bm = Join-Path $prof.FullName 'Bookmarks'
            if (Test-Path -LiteralPath $bm) {
                [void](Export-BookmarksHtml $bm (Join-Path $out ('お気に入り_{0}_{1}.html' -f $b.N, ($prof.Name -replace '\s', ''))))
            }
            $found += ('{0}（{1}）' -f $b.N, $prof.Name)
        }
    }
    # Firefox はパスワードも Windows の暗号化を使わないので、別の PC にも持っていける
    $ff = Join-Path $Src 'AppData\Roaming\Mozilla\Firefox'
    if (Test-Path -LiteralPath $ff) {
        $fd = Join-Path $out 'Firefox'
        [void](Invoke-BackupCopy $ff $fd @('profiles.ini', 'installs.ini'))
        foreach ($prof in @(Get-ChildItem -LiteralPath (Join-Path $ff 'Profiles') -Directory -Force -ErrorAction SilentlyContinue)) {
            $pd = Join-Path $fd ('Profiles\' + $prof.Name)
            [void](Invoke-BackupCopy $prof.FullName $pd @('places.sqlite', 'favicons.sqlite', 'logins.json', 'key4.db', 'cert9.db', 'formhistory.sqlite', 'prefs.js', 'handlers.json', 'search.json.mozlz4'))
            [void](Invoke-BackupCopy (Join-Path $prof.FullName 'bookmarkbackups') (Join-Path $pd 'bookmarkbackups') -Tree)
            $found += ('Firefox（{0}）' -f $prof.Name)
        }
    }
    return $found
}

function Backup-Mail([string]$Src, [string]$WinDrive, [string]$Root) {
    $out = Join-Path $Root 'Mail'
    $found = @()
    $ol = Join-Path $Src 'AppData\Local\Microsoft\Outlook'
    # 古い Outlook は PST をここに置く（ドキュメントの「Outlook ファイル」はドキュメントの退避に入る）
    if (@(Get-ChildItem -LiteralPath $ol -Filter '*.pst' -File -Force -ErrorAction SilentlyContinue).Count) {
        [void](Invoke-BackupCopy $ol (Join-Path $out 'Outlook_PST') @('*.pst')); $found += 'Outlook（PST）'
    }
    if (Test-Path -LiteralPath (Join-Path $ol 'RoamCache')) {
        [void](Invoke-BackupCopy (Join-Path $ol 'RoamCache') (Join-Path $out 'Outlook_Autocomplete') @('Stream_Autocomplete*.dat'))
    }
    $sig = Join-Path $Src 'AppData\Roaming\Microsoft\Signatures'
    if (Test-Path -LiteralPath $sig) { [void](Invoke-BackupCopy $sig (Join-Path $out 'Outlook_Signatures') -Tree); $found += 'Outlook の署名' }
    $more = @(
        @{ N = 'Thunderbird'; S = (Join-Path $Src 'AppData\Roaming\Thunderbird') },
        @{ N = 'Becky'; S = (Join-Path $Src 'AppData\Roaming\RimArts') },
        @{ N = 'Becky_C'; S = (Join-Path $WinDrive 'Becky!') },
        @{ N = 'WindowsLiveMail'; S = (Join-Path $Src 'AppData\Local\Microsoft\Windows Live Mail') }
    )
    foreach ($m in $more) {
        if (Test-Path -LiteralPath $m.S) { [void](Invoke-BackupCopy $m.S (Join-Path $out $m.N) -Tree); $found += $m.N }
    }
    return $found
}

# 資格情報マネージャー・証明書の元データ（Windows の暗号化がユーザーに結びついているので、同じ PC の同じユーザーにだけ戻せる）
function Backup-Credentials([string]$Src, [string]$Root) {
    $out = Join-Path $Root 'Credentials'
    $n = 0
    foreach ($p in @('AppData\Roaming\Microsoft\Credentials', 'AppData\Local\Microsoft\Credentials', 'AppData\Roaming\Microsoft\Protect',
            'AppData\Local\Microsoft\Vault', 'AppData\Roaming\Microsoft\Vault', 'AppData\Roaming\Microsoft\Crypto', 'AppData\Roaming\Microsoft\SystemCertificates')) {
        $s = Join-Path $Src $p
        if (Test-Path -LiteralPath $s) { [void](Invoke-BackupCopy $s (Join-Path $out $p) -Tree); $n++ }
    }
    return $n
}

function Backup-Misc([string]$Src, [string]$Root) {
    $out = Join-Path $Root 'Other'
    $found = @()
    $list = @(
        @{ N = 'StickyNotes'; L = '付箋'; S = 'AppData\Local\Packages\Microsoft.MicrosoftStickyNotes_8wekyb3d8bbwe\LocalState' },
        @{ N = 'StickyNotes_old'; L = '付箋（古い版）'; S = 'AppData\Roaming\Microsoft\Sticky Notes' },
        @{ N = 'IME_JP'; L = 'Microsoft IME の辞書'; S = 'AppData\Roaming\Microsoft\IME\15.0\IMEJP' },
        @{ N = 'GoogleJapaneseInput'; L = 'Google 日本語入力の辞書'; S = 'AppData\LocalLow\Google\Google Japanese Input' }
    )
    foreach ($m in $list) {
        $s = Join-Path $Src $m.S
        if (Test-Path -LiteralPath $s) { [void](Invoke-BackupCopy $s (Join-Path $out $m.N) -Tree); $found += $m.L }
    }
    return $found
}

# Windows 8 以降の DigitalProductId からプロダクトキーを取り出す
function ConvertFrom-DigitalProductId($Id) {
    if (-not ($Id -is [byte[]]) -or $Id.Length -lt 67) { return $null }
    $k = [byte[]]$Id.Clone()
    $isWin8 = [int]([Math]::Floor($k[66] / 6)) -band 1
    $k[66] = [byte](($k[66] -band 0xF7) -bor (($isWin8 -band 2) * 4))
    $chars = 'BCDFGHJKMPQRTVWXY2346789'
    $out = ''; $last = 0
    for ($j = 24; $j -ge 0; $j--) {
        $cur = 0
        for ($y = 14; $y -ge 0; $y--) {
            $cur = $cur * 256 + $k[$y + 52]
            $k[$y + 52] = [byte][Math]::Floor($cur / 24)
            $cur = $cur % 24
        }
        $out = [string]$chars[$cur] + $out
        $last = $cur
    }
    if ($isWin8 -eq 1) { $out = $out.Substring(1).Insert($last, 'N') }
    return ('{0}-{1}-{2}-{3}-{4}' -f $out.Substring(0, 5), $out.Substring(5, 5), $out.Substring(10, 5), $out.Substring(15, 5), $out.Substring(20, 5))
}

# レジストリの下のキーを読んで、値をまとめて返す（読み終わったら閉じる）
function Get-SubkeyValues([string]$Path, [string[]]$Names) {
    $res = @()
    foreach ($k in @(Get-ChildItem -LiteralPath $Path -ErrorAction SilentlyContinue)) {
        try {
            $h = [ordered]@{ Key = $k.PSChildName }
            foreach ($n in $Names) { $h[$n] = $k.GetValue($n) }
            $res += [pscustomobject]$h
        } finally { $k.Close() }
    }
    return $res
}

# ソフト一覧・プロダクトキー・プリンター・ネットワークドライブ・アカウント・Wi-Fi の記録
function Export-PcInventory($T, [string]$User, [string]$Root) {
    $cfg = Join-Path $T.Letter 'Windows\System32\config'
    $hives = @(
        @{ K = 'HKLM\PCR_BKSW'; F = (Join-Path $cfg 'SOFTWARE') },
        @{ K = 'HKLM\PCR_BKSY'; F = (Join-Path $cfg 'SYSTEM') },
        @{ K = 'HKLM\PCR_BKU'; F = (Join-Path $T.Letter ('Users\{0}\NTUSER.DAT' -f $User)) }
    )
    $loaded = @()
    foreach ($h in $hives) {
        if (-not (Test-Path -LiteralPath $h.F)) { continue }
        & reg.exe load $h.K $h.F 2>$null | Out-Null
        if ($LASTEXITCODE -eq 0) { $loaded += $h.K }
    }
    if ($loaded -notcontains 'HKLM\PCR_BKSW') {
        foreach ($l in $loaded) { & reg.exe unload $l 2>$null | Out-Null }
        Write-Act ((L 's_bk_hive_ng') -f $cfg) 'Warn'
        return -1
    }
    $lines = New-Object System.Collections.Generic.List[string]
    $apps = @()
    try {
        # --- Windows ---
        $cv = Get-ItemProperty -LiteralPath 'HKLM:\PCR_BKSW\Microsoft\Windows NT\CurrentVersion' -ErrorAction SilentlyContinue
        $pn = [string]$cv.ProductName
        if ([int]$cv.CurrentBuild -ge 22000) { $pn = $pn -replace 'Windows 10', 'Windows 11' }
        $pcName = ''; $cur = 1
        if ($loaded -contains 'HKLM\PCR_BKSY') {
            try { $cur = [int](Get-ItemProperty -LiteralPath 'HKLM:\PCR_BKSY\Select' -ErrorAction Stop).Current } catch {}
            try { $pcName = [string](Get-ItemProperty -LiteralPath ('HKLM:\PCR_BKSY\ControlSet{0:D3}\Control\ComputerName\ComputerName' -f $cur) -ErrorAction Stop).ComputerName } catch {}
        }
        $key = ConvertFrom-DigitalProductId $cv.DigitalProductId
        $generic = @('VK7JG-NPHTM-C97JM-9MPGT-3V66T', 'YTMG3-N6DKC-DKB77-7M9GH-8HVX7', 'BBBBB-BBBBB-BBBBB-BBBBB-BBBBB', 'W269N-WFGWX-YVC9B-4J6C9-T83GX', 'TX9XD-98N7V-6WMQ6-BX7FG-H8Q99')
        $lines.Add('==== PC の情報 ====')
        $lines.Add(('作成日時　　　：{0}' -f (Get-Date -Format 'yyyy/MM/dd HH:mm')))
        $lines.Add(('コンピューター名：{0}' -f $pcName))
        $lines.Add(('ユーザー　　　：{0}' -f $User))
        $lines.Add(('Windows　　 　：{0} {1}（ビルド {2}.{3}）' -f $pn, $cv.DisplayVersion, $cv.CurrentBuild, $cv.UBR))
        $lines.Add(('所有者　　　　：{0} {1}' -f $cv.RegisteredOwner, $cv.RegisteredOrganization))
        if ($key) {
            $note = if ($generic -contains $key) { '（汎用キー：デジタルライセンスか BIOS のキーで認証されている。再インストールすれば自動で認証される）' } else { '' }
            $lines.Add(('プロダクトキー：{0}{1}' -f $key, $note))
        } else { $lines.Add('プロダクトキー：（読み取れませんでした。BIOS に入っているキーは、再インストールで自動で使われる）') }
        $lines.Add('')

        # --- アカウント ---
        if ($loaded -contains 'HKLM\PCR_BKU') {
            $ms = @(Get-SubkeyValues 'HKLM:\PCR_BKU\Software\Microsoft\IdentityCRL\UserExtendedProperties' @() | ForEach-Object { $_.Key })
            $of = @(Get-SubkeyValues 'HKLM:\PCR_BKU\Software\Microsoft\Office\16.0\Common\Identity\Identities' @('EmailAddress') | ForEach-Object { $_.EmailAddress } | Where-Object { $_ } | Sort-Object -Unique)
            $lines.Add('==== サインインしていたアカウント ====')
            $lines.Add(('Microsoft アカウント：{0}' -f $(if ($ms) { $ms -join '、' } else { '（なし）' })))
            $lines.Add(('Office のアカウント ：{0}' -f $(if ($of) { $of -join '、' } else { '（なし）' })))
            $lines.Add('')
            # --- ネットワークドライブ ---
            $nd = @(Get-SubkeyValues 'HKLM:\PCR_BKU\Network' @('RemotePath'))
            $lines.Add('==== ネットワークドライブ ====')
            if ($nd) { foreach ($x in $nd) { $lines.Add(('{0}:  {1}' -f $x.Key.ToUpper(), $x.RemotePath)) } } else { $lines.Add('（なし）') }
            $lines.Add('')
        }

        # --- プリンター ---
        if ($loaded -contains 'HKLM\PCR_BKSY') {
            $pr = @(Get-SubkeyValues ('HKLM:\PCR_BKSY\ControlSet{0:D3}\Control\Print\Printers' -f $cur) @('Port', 'Printer Driver'))
            $lines.Add('==== プリンター ====')
            if ($pr) { foreach ($x in $pr) { $lines.Add(('{0}　［ポート：{1}］［ドライバー：{2}］' -f $x.Key, $x.Port, $x.'Printer Driver')) } } else { $lines.Add('（なし）') }
            $lines.Add('')
        }

        # --- Wi-Fi（パスワードは PC ごとに暗号化されているので名前だけ） ---
        $wifi = @()
        foreach ($xf in @(Get-ChildItem -LiteralPath (Join-Path $T.Letter 'ProgramData\Microsoft\Wlansvc\Profiles\Interfaces') -Recurse -Filter '*.xml' -File -Force -ErrorAction SilentlyContinue)) {
            try {
                $x = [xml][System.IO.File]::ReadAllText($xf.FullName)
                $wifi += ('{0}　［{1}］' -f $x.WLANProfile.name, $x.WLANProfile.MSM.security.authEncryption.authentication)
                [void](Invoke-BackupCopy $xf.DirectoryName (Join-Path $Root 'Other\WiFi') @($xf.Name))
            } catch {}
        }
        $lines.Add('==== Wi-Fi（つないだことのあるネットワーク） ====')
        if ($wifi) { foreach ($w in ($wifi | Sort-Object -Unique)) { $lines.Add($w) } } else { $lines.Add('（なし）') }
        $lines.Add('')

        # --- ソフト ---
        $roots = @(
            @{ P = 'HKLM:\PCR_BKSW\Microsoft\Windows\CurrentVersion\Uninstall'; S = '64bit' },
            @{ P = 'HKLM:\PCR_BKSW\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall'; S = '32bit' }
        )
        if ($loaded -contains 'HKLM\PCR_BKU') { $roots += @{ P = 'HKLM:\PCR_BKU\Software\Microsoft\Windows\CurrentVersion\Uninstall'; S = 'ユーザー' } }
        foreach ($r in $roots) {
            foreach ($x in @(Get-SubkeyValues $r.P @('DisplayName', 'DisplayVersion', 'Publisher', 'InstallDate', 'EstimatedSize', 'SystemComponent', 'ParentKeyName', 'ReleaseType'))) {
                $name = ([string]$x.DisplayName).Trim()
                if (-not $name -or $x.SystemComponent -eq 1 -or $x.ParentKeyName -or ([string]$x.ReleaseType -match 'Update|Hotfix')) { continue }
                $date = [string]$x.InstallDate
                if ($date -match '^(\d{4})(\d{2})(\d{2})$') { $date = '{0}/{1}/{2}' -f $Matches[1], $Matches[2], $Matches[3] }
                $mb = if ($x.EstimatedSize) { [Math]::Round([double]$x.EstimatedSize / 1024, 1) } else { '' }
                $apps += [pscustomobject][ordered]@{ '名前' = $name; 'バージョン' = [string]$x.DisplayVersion; '発行元' = [string]$x.Publisher; 'インストール日' = $date; 'サイズ(MB)' = $mb; '種類' = $r.S }
            }
        }
        $apps = @($apps | Sort-Object '名前', 'バージョン' -Unique)
        $store = @(Get-ChildItem -LiteralPath (Join-Path $T.Letter 'Program Files\WindowsApps') -Directory -Force -ErrorAction SilentlyContinue |
            ForEach-Object { ($_.Name -split '_')[0] } |
            Where-Object { $_ -and $_ -notmatch '^(Microsoft\.(VCLibs|NET|UI\.Xaml|Services\.Store|WindowsAppRuntime|DesktopAppInstaller|Advertising|DirectX|Windows\.)|MicrosoftWindows\.|Deleted)' } |
            Sort-Object -Unique)
        foreach ($s in $store) { $apps += [pscustomobject][ordered]@{ '名前' = $s; 'バージョン' = ''; '発行元' = ''; 'インストール日' = ''; 'サイズ(MB)' = ''; '種類' = 'ストアアプリ' } }

        $lines.Add(('==== インストールしているソフト（{0} 件。くわしくは ソフト一覧.csv） ====' -f $apps.Count))
        foreach ($a in $apps) { $lines.Add(('{0}　{1}　［{2}］' -f $a.'名前', $a.'バージョン', $a.'発行元').TrimEnd()) }
    } catch {
        Write-Act ('記録の作成中にエラー：' + $_.Exception.Message) 'Warn'
    } finally {
        [gc]::Collect(); [gc]::WaitForPendingFinalizers()
        foreach ($l in $loaded) { & reg.exe unload $l 2>$null | Out-Null }
    }
    New-Item -ItemType Directory -Path $Root -Force | Out-Null
    $bom = New-Object System.Text.UTF8Encoding($true)
    [System.IO.File]::WriteAllText((Join-Path $Root 'PC情報とソフト一覧.txt'), ($lines -join "`r`n"), $bom)
    # Excel で文字化けしないよう BOM 付き UTF-8
    $csv = @($apps | ConvertTo-Csv -NoTypeInformation)
    [System.IO.File]::WriteAllText((Join-Path $Root 'ソフト一覧.csv'), ($csv -join "`r`n"), $bom)
    return $apps.Count
}

# 退避先に、何がどこにあって、どう戻すかの説明を置く
function Write-BackupReadme([string]$Root, [hashtable]$Done) {
    $t = New-Object System.Collections.Generic.List[string]
    $t.Add('PC 回復 USB で退避したデータ（戻し方のメモ）')
    $t.Add(('作成：{0}' -f (Get-Date -Format 'yyyy/MM/dd HH:mm')))
    $t.Add('')
    $t.Add('■ Desktop・Documents など … そのまま新しい PC の同じフォルダーにコピーする。')
    if ($Done.Browser) {
        $t.Add('')
        $t.Add('■ Browser（ブラウザー）')
        $t.Add('・お気に入り_*.html … どの PC・どのブラウザーでも読み込める。Edge：設定 →「お気に入りのインポート」→「お気に入りまたはブックマークの HTML ファイル」。Chrome：ブックマーク マネージャー →「ブックマークをインポート」。')
        $t.Add('・Edge／Chrome のパスワード・自動入力 … Windows の暗号化で守られているので、戻せるのは「同じ PC の同じユーザー」だけ。ブラウザーを閉じて、Browser\Edge（Chrome）の中身を')
        $t.Add('　%LOCALAPPDATA%\Microsoft\Edge\User Data（Chrome は %LOCALAPPDATA%\Google\Chrome\User Data）に上書きコピーする。')
        $t.Add('　新しい PC へ持っていくときは、ブラウザーの同期（Microsoft／Google アカウント）を使うか、直った PC でブラウザーの「パスワードのエクスポート（CSV）」を使う。')
        $t.Add('・Firefox … パスワードも含めて別の PC にも戻せる。Firefox を閉じて、Profiles の中のフォルダーの中身を、新しい PC の Firefox のプロファイルフォルダー（about:profiles で確認）に上書きコピーする。')
    }
    if ($Done.Mail) {
        $t.Add('')
        $t.Add('■ Mail（メール）')
        $t.Add('・Outlook_PST … Outlook の「ファイル → 開く／エクスポート → Outlook データ ファイルを開く」で開く。')
        $t.Add('・Outlook_Signatures … %APPDATA%\Microsoft\Signatures にコピーする。')
        $t.Add('・Outlook_Autocomplete … 宛先の候補。同じ版の Outlook なら %LOCALAPPDATA%\Microsoft\Outlook\RoamCache に上書きで戻る（Outlook を閉じて）。')
        $t.Add('・Thunderbird … Thunderbird を閉じて %APPDATA%\Thunderbird に上書きコピーする。Becky … RimArts は %APPDATA%\RimArts、Becky_C は C:\Becky! に戻す。')
    }
    if ($Done.Cred) {
        $t.Add('')
        $t.Add('■ Credentials（Windows の資格情報・証明書）')
        $t.Add('・資格情報マネージャー（共有フォルダー・社内システムなどの保存パスワード）と、ユーザーの証明書の元データ。')
        $t.Add('・戻せるのは「同じ PC の同じユーザー（パスワードも同じ）」だけ。Windows を作り直した・別の PC・ユーザーを作り直した場合は使えない（Windows の暗号化のため）。')
        $t.Add('・戻すときは、そのユーザーでサインインしていない状態（ほかの管理者でサインインするか、回復 USB から）で、')
        $t.Add('　Credentials の中の AppData フォルダーを C:\Users\（ユーザー名）\AppData に上書きコピーする。')
        $t.Add('・別の PC に持っていける「.crd」形式のバックアップは、Windows が起動する状態で、そのユーザーでサインインして')
        $t.Add('　「コントロール パネル → 資格情報マネージャー → Windows 資格情報 → 資格情報のバックアップ」で作る（回復 USB では作れない）。')
    }
    if ($Done.Info) {
        $t.Add('')
        $t.Add('■ PC情報とソフト一覧.txt・ソフト一覧.csv')
        $t.Add('・入っていたソフト・Windows のプロダクトキー・サインインしていたアカウント・プリンター・ネットワークドライブ・Wi-Fi の一覧。入れ直しの確認に使う。')
        $t.Add('・Other\WiFi … Wi-Fi の設定。パスワードは PC ごとに暗号化されているので、新しい PC では名前を見てパスワードを入れ直す。')
    }
    if ($Done.Misc) {
        $t.Add('')
        $t.Add('■ Other')
        $t.Add('・StickyNotes … 付箋アプリを閉じて %LOCALAPPDATA%\Packages\Microsoft.MicrosoftStickyNotes_8wekyb3d8bbwe\LocalState に上書きコピーする（plum.sqlite）。')
        $t.Add('・IME_JP … Microsoft IME のユーザー辞書。IME の「ユーザー辞書ツール → ツール → Microsoft IME 辞書からの登録」で UserDict\imjp15cu.dic を選ぶ。')
        $t.Add('・GoogleJapaneseInput … Google 日本語入力を終了して %USERPROFILE%\AppData\LocalLow\Google\Google Japanese Input に上書きコピーする。')
    }
    $t.Add('')
    $t.Add('※ パスワードなどが入っているので、作業が終わったらこの退避データは消すか、お客様にお返しする。')
    New-Item -ItemType Directory -Path $Root -Force | Out-Null
    [System.IO.File]::WriteAllText((Join-Path $Root '戻し方.txt'), ($t -join "`r`n"), (New-Object System.Text.UTF8Encoding($true)))
}

function Invoke-Backup($T, [switch]$Rescue) {
    $users = @()
    try {
        $users = @(Get-ChildItem -LiteralPath (Join-Path $T.Letter 'Users') -Directory -Force -ErrorAction Stop |
            Where-Object { $_.Name -notin @('Public', 'Default', 'Default User', 'All Users', 'defaultuser0', 'WDAGUtilityAccount') -and -not ($_.Attributes -band [System.IO.FileAttributes]::ReparsePoint) } |
            ForEach-Object { $_.Name })
    } catch {}
    $dests = Get-BackupDestinations $T.Letter
    if ($dests.Count -eq 0) { Show-Msg (L 'k_no_dest') 'err_title' 'Warning' | Out-Null; return 1 }

    $d = New-Object System.Windows.Forms.Form
    $d.Text = $(if ($Rescue) { J '壊れかけのディスクから救出する' '고장 나는 디스크에서 구출' } else { L 'k_title' }); $d.ClientSize = New-Object System.Drawing.Size(620, 500); $d.StartPosition = 'CenterParent'
    $d.Font = $script:UiFont; $d.MinimizeBox = $false; $d.MaximizeBox = $false; $d.FormBorderStyle = 'FixedDialog'
    $l1 = New-Object System.Windows.Forms.Label; $l1.Text = L 'k_user'; $l1.SetBounds(16, 18, 120, 24)
    $cu = New-Object System.Windows.Forms.ComboBox; $cu.DropDownStyle = 'DropDownList'; $cu.SetBounds(140, 14, 460, 26)
    foreach ($u in $users) { [void]$cu.Items.Add($u) }
    if ($cu.Items.Count) { $cu.SelectedIndex = 0 }
    $l2 = New-Object System.Windows.Forms.Label; $l2.Text = L 'k_dest'; $l2.SetBounds(16, 56, 120, 24)
    $cd = New-Object System.Windows.Forms.ComboBox; $cd.DropDownStyle = 'DropDownList'; $cd.SetBounds(140, 52, 460, 26)
    foreach ($x in $dests) { [void]$cd.Items.Add(('{0}  {1}  （{2}）' -f $x.Letter, $x.Label, ((L 'k_free') -f $x.FreeGB))) }
    $cd.SelectedIndex = 0
    $l3 = New-Object System.Windows.Forms.Label; $l3.Text = L 'k_folders'; $l3.SetBounds(16, 92, 300, 24)
    $folders = @('Desktop', 'Documents', 'Pictures', 'Downloads', 'Videos', 'Music', 'Favorites', 'Contacts')
    $checks = @{}
    $y = 118
    $i = 0
    foreach ($fo in $folders) {
        $cb = New-Object System.Windows.Forms.CheckBox
        $cb.Text = $fo; $cb.Checked = ($fo -notin @('Videos', 'Music'))
        $cb.SetBounds((30 + ($i % 2) * 280), $y, 270, 24)
        $d.Controls.Add($cb); $checks[$fo] = $cb
        if ($i % 2 -eq 1) { $y += 28 }
        $i++
    }
    $y += 8
    $l4 = New-Object System.Windows.Forms.Label; $l4.Text = L 'k_apps_head'; $l4.SetBounds(16, $y, 300, 24); $y += 26
    $opts = [ordered]@{}
    foreach ($o in @(@('Browser', 'k_bookmarks', $true), @('Mail', 'k_mail', $true), @('Cred', 'k_cred', $true), @('Info', 'k_info', $true), @('Misc', 'k_misc', $true), @('OneDrive', 'k_onedrive', $false))) {
        $cb = New-Object System.Windows.Forms.CheckBox
        $cb.Text = L $o[1]; $cb.Checked = $o[2]; $cb.SetBounds(30, $y, 580, 24)
        $d.Controls.Add($cb); $opts[$o[0]] = $cb; $y += 28
    }
    $ok = New-Object System.Windows.Forms.Button; $ok.Text = L 'k_start'; $ok.SetBounds(360, ($y + 14), 140, 36); $ok.DialogResult = 'OK'
    $cn = New-Object System.Windows.Forms.Button; $cn.Text = L 'cancel'; $cn.SetBounds(508, ($y + 14), 96, 36); $cn.DialogResult = 'Cancel'
    $d.ClientSize = New-Object System.Drawing.Size(620, ($y + 64))
    $d.Controls.AddRange(@($l1, $cu, $l2, $cd, $l3, $l4, $ok, $cn)); $d.AcceptButton = $ok; $d.CancelButton = $cn
    Set-FitToScreen $d
    $res = $d.ShowDialog($script:MainForm)
    $user = [string]$cu.SelectedItem
    $dest = $dests[$cd.SelectedIndex]
    $selFolders = @($folders | Where-Object { $checks[$_].Checked })
    $want = @{}
    foreach ($k in $opts.Keys) { $want[$k] = $opts[$k].Checked }
    $d.Dispose()
    if ($res -ne [System.Windows.Forms.DialogResult]::OK -or -not $user) { return 0 }
    if ($dest.Letter -eq $T.Letter) { Show-Msg (L 'k_same') 'err_title' 'Warning' | Out-Null; return 1 }

    $pcName = if ($T.Name) { $T.Name } else { 'PC' }
    $root = Join-Path $dest.Letter ('Backup\{0}_{1}\{2}' -f $pcName, (Get-Date -Format 'yyyyMMdd_HHmm'), $user)
    if (Test-VentoyDrive $dest.Letter) { Set-VentoyIgnore (Join-Path $dest.Letter 'Backup') }
    $src = Join-Path $T.Letter ('Users\' + $user)
    $script:BkLog = Join-Path $script:SessionDir ('robocopy_' + $user + '.log')
    $script:BkWorst = 0
    # 救出モード：読めないファイルで待たない（再試行なし）・同時に読まない（壊れかけのディスクに負担をかけない）
    $script:BkRetry = if ($Rescue) { '/R:0 /W:0' } else { '/R:1 /W:1' }
    $mt = if ($Rescue) { '' } else { '/MT:8' }
    if ($Rescue) { Write-Act (J '救出モード：読めないファイルは飛ばして先へ進みます。終わったら、読めなかった数を表示します' '구출 모드：읽을 수 없는 파일은 건너뜁니다. 끝나면 읽지 못한 수를 표시합니다') 'Info' }
    $items = @()
    foreach ($fo in $selFolders) { $items += @{ S = (Join-Path $src $fo); D = (Join-Path $root $fo) } }
    if ($want.OneDrive) {
        foreach ($od in @(Get-ChildItem -LiteralPath $src -Directory -Force -ErrorAction SilentlyContinue | Where-Object { $_.Name -like 'OneDrive*' })) {
            $items += @{ S = $od.FullName; D = (Join-Path $root $od.Name) }
        }
    }
    foreach ($it in $items) {
        if (-not (Test-Path -LiteralPath $it.S)) { continue }
        $code = Invoke-Tool 'robocopy.exe' ('"{0}" "{1}" /E /XJ {2} {3} /NP /NFL /NDL /COPY:DAT /DCOPY:T /TEE /LOG+:"{4}"' -f $it.S, $it.D, $script:BkRetry, $mt, $script:BkLog)
        if ($code -ge 8 -and $code -gt $script:BkWorst) { $script:BkWorst = $code }
    }
    $done = @{}
    $parts = @()
    if ($want.Browser) {
        $b = @(Backup-Browsers $src $root)
        if ($b.Count) { $done.Browser = $true; $parts += 'ブラウザー'; Write-Act ((L 's_bk_browser') -f ($b -join '、')) 'OK' }
    }
    if ($want.Mail) {
        $m = @(Backup-Mail $src $T.Letter $root)
        if ($m.Count) { $done.Mail = $true; $parts += 'メール'; Write-Act ((L 's_bk_mail') -f ($m -join '、')) 'OK' }
    }
    if ($want.Cred) {
        if ((Backup-Credentials $src $root) -gt 0) { $done.Cred = $true; $parts += '資格情報'; Write-Act (L 's_bk_cred') 'OK' }
    }
    if ($want.Info) {
        $n = Export-PcInventory $T $user $root
        if ($n -ge 0) { $done.Info = $true; $parts += "ソフト一覧（$n 件）"; Write-Act ((L 's_bk_info') -f $n, (Join-Path $root 'PC情報とソフト一覧.txt')) 'OK' }
    }
    if ($want.Misc) {
        $o = @(Backup-Misc $src $root)
        if ($o.Count) { $done.Misc = $true; $parts += ($o -join '・'); Write-Act ((L 's_bk_misc') -f ($o -join '、')) 'OK' }
    }
    Write-BackupReadme $root $done
    $script:BkRetry = $null
    $extra = if ($parts) { '（' + ($parts -join '・') + '）' } else { '' }
    if ($Rescue) {
        $nf = 0; try { $nf = @(Select-String -LiteralPath $script:BkLog -Pattern 'ERROR \d+ \(0x' -ErrorAction Stop).Count } catch {}
        if ($nf) { Write-Act (J ('読めなかったファイル：{0} 個（一覧は {1}）。大事なファイルが含まれていたら、「消えたファイルを復元」や専門業者を検討' -f $nf, $script:BkLog) ('읽지 못한 파일：{0}개（목록은 {1}）' -f $nf, $script:BkLog)) 'Warn' }
        else { Write-Act (J '読めなかったファイルはありません' '읽지 못한 파일이 없습니다') 'OK' }
        $extra += "（救出モード・読めなかった $nf 個）"
    }
    $worst = $script:BkWorst
    if ($worst -ge 8) {
        Write-Act ((L 's_backup_ng') -f $worst) 'Warn'
        Add-ActionRecord 'backup' ("$user → $($dest.Letter) 一部失敗（robocopy $worst）$extra")
    } else {
        Write-Act ((L 's_backup_ok') -f $root) 'OK'
        Add-ActionRecord 'backup' ("$user → $root$extra")
    }
    return $(if ($worst -ge 8) { $worst } else { 0 })
}

# ----- 9. ログを保存する -----
function Invoke-CollectLogs($T) {
    $pcName = if ($T.Name) { $T.Name } else { 'PC' }
    $dst = Join-Path $script:SessionDir ('logs_' + $pcName)
    try { New-Item -ItemType Directory -Path $dst -Force | Out-Null } catch {}
    $W = $T.Letter
    $files = @(
        'Windows\Logs\CBS\CBS.log', 'Windows\Logs\DISM\dism.log', 'Windows\System32\LogFiles\Srt\SrtTrail.txt',
        'Windows\Panther\setupact.log', 'Windows\Panther\setuperr.log', 'Windows\INF\setupapi.dev.log',
        'Windows\SoftwareDistribution\ReportingEvents.log', '$WINDOWS.~BT\Sources\Panther\setupact.log',
        '$WINDOWS.~BT\Sources\Panther\setuperr.log', 'Windows\System32\winevt\Logs\System.evtx',
        'Windows\System32\winevt\Logs\Setup.evtx', 'Windows\System32\winevt\Logs\Application.evtx',
        'Windows\System32\winevt\Logs\Microsoft-Windows-WindowsUpdateClient%4Operational.evtx'
    )
    foreach ($f in $files) {
        $p = Join-Path $W $f
        if (Test-Path -LiteralPath $p) {
            $name = ($f -replace '[\\$~%]', '_')
            try { Copy-Item -LiteralPath $p -Destination (Join-Path $dst $name) -Force -ErrorAction Stop } catch { Write-Act ('コピーできませんでした：' + $f) 'Warn' }
        }
    }
    # 古い CBS ログ・ミニダンプは新しいものから少しだけ
    foreach ($g in @(@{ D = 'Windows\Logs\CBS'; F = 'CbsPersist_*.log'; N = 3 }, @{ D = 'Windows\Minidump'; F = '*.dmp'; N = 5 })) {
        try {
            Get-ChildItem -LiteralPath (Join-Path $W $g.D) -Filter $g.F -File -ErrorAction Stop | Sort-Object LastWriteTime -Descending | Select-Object -First $g.N |
                ForEach-Object { Copy-Item -LiteralPath $_.FullName -Destination (Join-Path $dst $_.Name) -Force -ErrorAction SilentlyContinue }
        } catch {}
    }
    # ディスク・パーティション・起動の構成
    try {
        $sb = New-Object System.Text.StringBuilder
        [void]$sb.AppendLine('===== Disk ====='); [void]$sb.AppendLine((Get-Disk | Format-Table -AutoSize Number, FriendlyName, PartitionStyle, OperationalStatus, HealthStatus, @{ N = 'GB'; E = { [Math]::Round($_.Size / 1GB) } } | Out-String -Width 200))
        [void]$sb.AppendLine('===== Partition ====='); [void]$sb.AppendLine((Get-Partition | Format-Table -AutoSize DiskNumber, PartitionNumber, DriveLetter, Type, GptType, IsActive, @{ N = 'GB'; E = { [Math]::Round($_.Size / 1GB, 1) } } | Out-String -Width 250))
        [void]$sb.AppendLine('===== Volume ====='); [void]$sb.AppendLine((Get-Volume | Format-Table -AutoSize DriveLetter, FileSystemLabel, FileSystem, HealthStatus, @{ N = 'FreeGB'; E = { [Math]::Round($_.SizeRemaining / 1GB, 1) } } | Out-String -Width 200))
        [System.IO.File]::WriteAllText((Join-Path $dst 'disk_layout.txt'), $sb.ToString(), (New-Object System.Text.UTF8Encoding($true)))
    } catch {}
    $S = Mount-SystemPartition $T
    if ($S) {
        try { (& bcdedit.exe /store (Get-BcdStorePath $S) /enum all 2>&1) | Out-File -FilePath (Join-Path $dst 'bcd.txt') -Encoding UTF8 } catch {}
        Dismount-SystemPartition $S
    }
    Write-Act ((L 's_logs_ok') -f $dst) 'OK'
    Add-ActionRecord 'logs' $dst
    return 0
}

# ----- 10. 純正の回復環境で再起動 -----
function Invoke-BootWinRE {
    if (-not $script:BootDrive) { Show-Msg $(if ($script:IsVentoy) { L 's_winre_ventoy' } else { L 's_winre_none' }) 'err_title' 'Warning' | Out-Null; return }
    $idFile = Join-Path $script:BootDrive 'PCRecoveryWinRE.txt'
    if (-not (Test-Path -LiteralPath $idFile)) { Show-Msg (L 's_winre_none') 'err_title' 'Warning' | Out-Null; return }
    if (-not (Confirm-Yes (L 'c10'))) { return }
    $ids = @{}
    foreach ($l in [System.IO.File]::ReadAllLines($idFile)) { if ($l -match '^(\w+)=(\{[0-9a-fA-F-]+\})') { $ids[$Matches[1]] = $Matches[2] } }
    $fw = Get-FirmwareType
    $store = if ($fw -eq 'UEFI') { Join-Path $script:BootDrive 'EFI\Microsoft\Boot\BCD' } else { Join-Path $script:BootDrive 'Boot\BCD' }
    $id = if ($fw -eq 'UEFI') { $ids['UEFI'] } else { $ids['BIOS'] }
    if (-not $id) { Show-Msg (L 's_winre_none') 'err_title' 'Warning' | Out-Null; return }
    $code = Invoke-Tool 'bcdedit.exe' ('/store "{0}" /bootsequence {1}' -f $store, $id)
    if ($code -eq 0) { Complete-Session; & wpeutil.exe reboot }
}

# ----- 11・12. イメージの保存と復元（代替機の貸出前に保存 → 返却後に戻す） -----
# DISM で Windows のドライブを丸ごと WIM に保存し、返ってきたらその時点に戻す。
# 保存先：<ドライブ>\PCImages\<シリアル>\<日時>\image.wim と info.txt（PC名・シリアル・版・メモ）
# 戻すとき：Windows のドライブをフォーマット → DISM /Apply-Image → bcdboot（起動の仕組みも作り直す）。
# EFI・回復パーティションはそのまま。同じ PC（シリアル）のイメージだけを戻すのが前提（違えば強く止める）。
function Get-PcSerial {
    try {
        $s = [string](Get-CimInstance -ClassName Win32_BIOS -ErrorAction Stop).SerialNumber
        $s = $s.Trim()
        if ($s -and $s -notmatch '^(To be filled|Default string|System Serial|None|0+)$') { return $s }
    } catch {}
    return ''
}

function ConvertTo-SafeName([string]$s) { return (($s -replace '[\\/:*?"<>|\s]', '_').Trim('_')) }

# NTFS か exFAT のドライブだけ（FAT32 は 4GB を超えるファイルを置けない）
function Get-ImageDestinations([string]$Exclude) {
    $out = @()
    foreach ($x in (Get-BackupDestinations $Exclude)) {
        try {
            $di = New-Object System.IO.DriveInfo($x.Letter)
            if ($di.DriveFormat -in @('NTFS', 'exFAT')) { $out += $x }
        } catch {}
    }
    return $out
}

function Read-ImageInfo([string]$Path) {
    $h = @{}
    try {
        foreach ($l in [System.IO.File]::ReadAllLines($Path)) { if ($l -match '^(\w+)=(.*)$') { $h[$Matches[1]] = $Matches[2] } }
    } catch {}
    return $h
}

# 打ち込んで確かめる（消える作業の前に。押し間違いを防ぐ）
function Confirm-Typed([string]$Text, [string]$Word) {
    $d = New-Object System.Windows.Forms.Form
    $d.Text = L 'confirm_title'; $d.ClientSize = New-Object System.Drawing.Size(560, 300); $d.StartPosition = 'CenterParent'
    $d.Font = $script:UiFont; $d.FormBorderStyle = 'FixedDialog'; $d.MinimizeBox = $false; $d.MaximizeBox = $false
    $l = New-Object System.Windows.Forms.Label; $l.Text = $Text; $l.SetBounds(16, 14, 528, 180); $l.ForeColor = [System.Drawing.Color]::Firebrick
    $l2 = New-Object System.Windows.Forms.Label; $l2.Text = ((L 'i_type') -f $Word); $l2.SetBounds(16, 200, 528, 24)
    $tb = New-Object System.Windows.Forms.TextBox; $tb.SetBounds(16, 226, 200, 26)
    $ok = New-Object System.Windows.Forms.Button; $ok.Text = L 'ok'; $ok.SetBounds(336, 254, 100, 36); $ok.DialogResult = 'OK'
    $cn = New-Object System.Windows.Forms.Button; $cn.Text = L 'cancel'; $cn.SetBounds(444, 254, 100, 36); $cn.DialogResult = 'Cancel'
    $d.Controls.AddRange(@($l, $l2, $tb, $ok, $cn)); $d.AcceptButton = $ok; $d.CancelButton = $cn
    Set-FitToScreen $d
    $res = $d.ShowDialog($script:MainForm)
    $typed = $tb.Text.Trim()
    $d.Dispose()
    return ($res -eq [System.Windows.Forms.DialogResult]::OK -and $typed -ceq $Word)
}

# ----- PC の中の保存領域（HDD / SSD が1台だけの PC 用。v1.2.0） -----
# C ドライブを縮めて、空いたところに NTFS のパーティション（ラベル PCIMAGES）を作る。
# Windows からはドライブ文字を付けない（エクスプローラーに出ない）。WinPE では見つけたら文字を割り当てる。
# 同じディスクなので、ディスクが壊れたときはイメージも失われる（代替機を元に戻すための置き場所）。
$script:LocalImgLabel = 'PCIMAGES'
$script:LocalImgLetter = $null
$script:CKeepFreeGB = 15   # 縮めたあとも C に残す空き（お客様が使う分）

function Get-LocalImagePartition {
    try {
        foreach ($p in @(Get-Partition -ErrorAction Stop)) {
            try {
                $v = $p | Get-Volume -ErrorAction Stop
                if ($v -and $v.FileSystemLabel -eq $script:LocalImgLabel) { return $p }
            } catch {}
        }
    } catch {}
    return $null
}

# 見つけたら文字を割り当てて、保存先・イメージ探しに出てくるようにする
function Mount-LocalImagePartition {
    $p = Get-LocalImagePartition
    if (-not $p) { $script:LocalImgLetter = $null; return $null }
    $existing = @($p.AccessPaths | Where-Object { $_ -match '^[A-Z]:\\$' })
    if ($existing.Count) { $script:LocalImgLetter = $existing[0].Substring(0, 2); return $script:LocalImgLetter }
    $c = Get-FreeLetter
    if (-not $c) { return $null }
    try {
        Add-PartitionAccessPath -DiskNumber $p.DiskNumber -PartitionNumber $p.PartitionNumber -AccessPath "$($c):\" -ErrorAction Stop
        $script:LocalImgLetter = "$($c):"
    } catch { $script:LocalImgLetter = $null }
    return $script:LocalImgLetter
}

# C をどこまで縮められるか（GB）。0 なら作れない
function Get-LocalImageMaxGB($T) {
    try {
        $cp = Get-Partition -DriveLetter $T.Letter.Substring(0, 1) -ErrorAction Stop
        $sup = Get-PartitionSupportedSize -DiskNumber $cp.DiskNumber -PartitionNumber $cp.PartitionNumber -ErrorAction Stop
        $di = New-Object System.IO.DriveInfo($T.Letter)
        $used = $di.TotalSize - $di.AvailableFreeSpace
        $byMin = $cp.Size - $sup.SizeMin
        $byFree = $cp.Size - $used - ($script:CKeepFreeGB * 1GB)
        $max = [Math]::Min($byMin, $byFree)
        if ($max -le 0) { return 0 }
        return [Math]::Floor($max / 1GB)
    } catch { return 0 }
}

function New-LocalImagePartition($T, [int]$SizeGB) {
    $cp = Get-Partition -DriveLetter $T.Letter.Substring(0, 1) -ErrorAction Stop
    $sizeBytes = [int64]$SizeGB * 1GB
    $newC = [int64]([Math]::Floor(($cp.Size - $sizeBytes) / 1MB) * 1MB)
    Write-Act ((L 'i_loc_shrink') -f $T.Letter, [Math]::Round($cp.Size / 1GB, 1), [Math]::Round($newC / 1GB, 1)) 'Cmd'
    Resize-Partition -DiskNumber $cp.DiskNumber -PartitionNumber $cp.PartitionNumber -Size $newC -ErrorAction Stop
    $offset = [int64]$cp.Offset + $newC
    $disk = Get-Disk -Number $cp.DiskNumber -ErrorAction Stop
    $np = $null
    if ($disk.PartitionStyle -eq 'GPT') {
        $np = New-Partition -DiskNumber $cp.DiskNumber -Offset $offset -Size ($sizeBytes - 1MB) -GptType '{ebd0a0a2-b9e5-4433-87c0-68b6b72699c7}' -ErrorAction Stop
    } else {
        $np = New-Partition -DiskNumber $cp.DiskNumber -Offset $offset -Size ($sizeBytes - 1MB) -MbrType IFS -ErrorAction Stop
    }
    Format-Volume -Partition $np -FileSystem NTFS -NewFileSystemLabel $script:LocalImgLabel -Force -Confirm:$false -ErrorAction Stop | Out-Null
    # Windows ではドライブ文字を付けない（お客様に見せない・触らせない）
    try { Set-Partition -DiskNumber $np.DiskNumber -PartitionNumber $np.PartitionNumber -NoDefaultDriveLetter $true -ErrorAction Stop }
    catch { Write-Act (L 'i_loc_nodl_ng') 'Warn' }
    $letter = Mount-LocalImagePartition
    if (-not $letter) { throw 'no drive letter' }
    try {
        [System.IO.File]::WriteAllText((Join-Path $letter 'README_PCIMAGES.txt'), "PC 回復 USB（PCInfoTool）の代替機イメージの保存領域です。消さないでください。`r`n消すときは、ディスクの管理でこのボリュームを削除し、C ドライブを拡張します。", (New-Object System.Text.UTF8Encoding($true)))
    } catch {}
    Write-Act ((L 'i_loc_made') -f $SizeGB, $letter) 'OK'
    return $letter
}

# 保存先の空きが足りないとき、同じ PC の古いイメージを消して空ける
function Remove-OldImages([string]$Letter, [string]$Key, [double]$NeedGB) {
    $dir = Join-Path $Letter ('PCImages\' + $Key)
    if (-not (Test-Path -LiteralPath $dir)) { return $false }
    $olds = @(Get-ChildItem -LiteralPath $dir -Directory -ErrorAction SilentlyContinue | Sort-Object Name)
    if ($olds.Count -eq 0) { return $false }
    if (-not (Confirm-Yes ((L 'i_old_delete') -f $olds.Count, ($olds | ForEach-Object { $_.Name }) -join ', '))) { return $false }
    foreach ($o in $olds) {
        try { Remove-Item -LiteralPath $o.FullName -Recurse -Force -ErrorAction Stop; Write-Act ((L 'i_old_deleted') -f $o.Name) 'Info' } catch {}
        $free = [Math]::Round((New-Object System.IO.DriveInfo($Letter)).AvailableFreeSpace / 1GB, 1)
        if ($free -ge $NeedGB) { break }
    }
    return $true
}

function Invoke-ImageCapture($T) {
    [void](Mount-LocalImagePartition)
    $dests = @(Get-ImageDestinations $T.Letter)
    $usedGB = 0
    try { $di = New-Object System.IO.DriveInfo($T.Letter); $usedGB = [Math]::Round(($di.TotalSize - $di.AvailableFreeSpace) / 1GB, 1) } catch {}
    $needGB = [Math]::Ceiling($usedGB * 0.7)
    # PC の中の保存領域がまだ無ければ、「作る」を選べるようにする
    $canMake = (-not $script:LocalImgLetter)
    $maxGB = if ($canMake) { Get-LocalImageMaxGB $T } else { 0 }
    if ($dests.Count -eq 0 -and $maxGB -lt $needGB) { Show-Msg ((L 'i_no_dest') + "`n`n" + ((L 'i_loc_cannot') -f $maxGB, $needGB)) 'err_title' 'Warning' | Out-Null; return 1 }

    $d = New-Object System.Windows.Forms.Form
    $d.Text = L 'i_cap_title'; $d.ClientSize = New-Object System.Drawing.Size(560, 330); $d.StartPosition = 'CenterParent'
    $d.Font = $script:UiFont; $d.FormBorderStyle = 'FixedDialog'; $d.MinimizeBox = $false; $d.MaximizeBox = $false
    $l0 = New-Object System.Windows.Forms.Label; $l0.Text = ((L 'i_cap_size') -f $usedGB, $needGB); $l0.SetBounds(16, 14, 528, 44)
    $l1 = New-Object System.Windows.Forms.Label; $l1.Text = L 'i_dest'; $l1.SetBounds(16, 66, 120, 24)
    $cd = New-Object System.Windows.Forms.ComboBox; $cd.DropDownStyle = 'DropDownList'; $cd.SetBounds(140, 62, 404, 26)
    foreach ($x in $dests) {
        $nm = if ($x.Letter -eq $script:LocalImgLetter) { L 'i_loc_name' } else { $x.Label }
        [void]$cd.Items.Add(('{0}  {1}  （{2}）' -f $x.Letter, $nm, ((L 'k_free') -f $x.FreeGB)))
    }
    $makeIdx = -1
    if ($canMake -and $maxGB -ge $needGB) { $makeIdx = $cd.Items.Add((L 'i_loc_make')) }
    # 外付けを優先。無ければ PC の中
    $best = 0
    for ($i = 0; $i -lt $dests.Count; $i++) { if ($dests[$i].FreeGB -gt $dests[$best].FreeGB) { $best = $i } }
    $cd.SelectedIndex = $(if ($dests.Count) { $best } else { $makeIdx })
    $lsz = New-Object System.Windows.Forms.Label; $lsz.Text = ((L 'i_loc_size') -f $maxGB); $lsz.SetBounds(30, 100, 330, 24)
    $nsz = New-Object System.Windows.Forms.NumericUpDown; $nsz.SetBounds(364, 98, 90, 26)
    $mn = [double][Math]::Max(1, [double]$needGB); $mx = [double][Math]::Max($mn, [double]$maxGB)
    $nsz.Maximum = [decimal]$mx; $nsz.Minimum = [decimal]$mn
    $nsz.Value = [decimal][Math]::Min($mx, [Math]::Max($mn, [Math]::Ceiling([double]$needGB * 1.3)))
    $lgb = New-Object System.Windows.Forms.Label; $lgb.Text = 'GB'; $lgb.SetBounds(460, 100, 40, 24)
    $showSize = { $on = ($cd.SelectedIndex -eq $makeIdx -and $makeIdx -ge 0); $lsz.Visible = $on; $nsz.Visible = $on; $lgb.Visible = $on }
    $cd.Add_SelectedIndexChanged($showSize); & $showSize
    $l2 = New-Object System.Windows.Forms.Label; $l2.Text = L 'i_memo'; $l2.SetBounds(16, 140, 120, 24)
    $tm = New-Object System.Windows.Forms.TextBox; $tm.SetBounds(140, 136, 404, 26); $tm.Text = L 'i_memo_default'
    $l3 = New-Object System.Windows.Forms.Label; $l3.Text = L 'i_cap_hint'; $l3.SetBounds(16, 172, 528, 100); $l3.ForeColor = [System.Drawing.Color]::DimGray
    $ok = New-Object System.Windows.Forms.Button; $ok.Text = L 'i_cap_start'; $ok.SetBounds(300, 282, 140, 36); $ok.DialogResult = 'OK'
    $cn = New-Object System.Windows.Forms.Button; $cn.Text = L 'cancel'; $cn.SetBounds(448, 282, 96, 36); $cn.DialogResult = 'Cancel'
    $d.Controls.AddRange(@($l0, $l1, $cd, $lsz, $nsz, $lgb, $l2, $tm, $l3, $ok, $cn)); $d.AcceptButton = $ok; $d.CancelButton = $cn
    Set-FitToScreen $d
    $res = $d.ShowDialog($script:MainForm)
    $sel = $cd.SelectedIndex
    $sizeGB = [int]$nsz.Value
    $memo = ($tm.Text -replace '["\r\n]', ' ').Trim()
    $d.Dispose()
    if ($res -ne [System.Windows.Forms.DialogResult]::OK -or $sel -lt 0) { return 0 }

    $serial = Get-PcSerial
    $pcName = if ($T.Name) { $T.Name } else { 'PC' }
    $key = ConvertTo-SafeName $(if ($serial) { $serial } else { $pcName })

    if ($sel -eq $makeIdx) {
        # C を縮めて保存領域を作る（打ち込んで確かめる）
        if (-not (Confirm-Typed ((L 'i_loc_confirm') -f $T.Letter, $sizeGB, $script:CKeepFreeGB) 'YES')) { return 0 }
        try { $letter = New-LocalImagePartition $T $sizeGB }
        catch {
            Write-Act ((L 'i_loc_ng') + ' ' + $_.Exception.Message) 'Error'
            Add-ActionRecord 'imgsave' 'PC の中の保存領域を作れず中止'
            return 1
        }
        $destLetter = $letter
        $destFree = [Math]::Round((New-Object System.IO.DriveInfo($letter)).AvailableFreeSpace / 1GB, 1)
    } else {
        $destLetter = $dests[$sel].Letter
        $destFree = $dests[$sel].FreeGB
    }
    if ($destFree -lt $needGB) {
        [void](Remove-OldImages $destLetter $key $needGB)
        $destFree = [Math]::Round((New-Object System.IO.DriveInfo($destLetter)).AvailableFreeSpace / 1GB, 1)
        if ($destFree -lt $needGB -and -not (Confirm-Yes ((L 'i_cap_low') -f $destFree, $needGB))) { return 0 }
    }

    $stamp = Get-Date -Format 'yyyyMMdd_HHmm'
    $dir = Join-Path $destLetter ('PCImages\{0}\{1}' -f $key, $stamp)
    Set-VentoyIgnore (Join-Path $destLetter 'PCImages')   # Ventoy のメニューに image.wim を出さない（Ventoy 以外では何もしないのと同じ）
    try { New-Item -ItemType Directory -Path $dir -Force | Out-Null } catch { Write-Act ('フォルダーを作れませんでした：' + $_.Exception.Message) 'Error'; return 1 }
    $wim = Join-Path $dir 'image.wim'
    Write-Act ((L 'i_cap_to') -f $wim) 'Info'
    $name = ('{0} {1}' -f $pcName, $stamp)
    $code = Invoke-Tool 'dism.exe' ('/Capture-Image /ImageFile:"{0}" /CaptureDir:{1}\ /Name:"{2}" /Description:"{3}" /Compress:fast /CheckIntegrity /ScratchDir:"{4}"' -f $wim, $T.Letter, $name, $memo, (Get-ScratchDir $T))
    if ($code -ne 0 -or -not (Test-Path -LiteralPath $wim)) {
        try { Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue } catch {}
        Add-ActionRecord 'imgsave' "失敗（コード $code）"
        return $(if ($code -ne 0) { $code } else { 1 })
    }
    $imgGB = 0
    try { $imgGB = [Math]::Round((Get-Item -LiteralPath $wim).Length / 1GB, 1) } catch {}
    $where = if ($destLetter -eq $script:LocalImgLetter) { 'PC内' } else { $destLetter }
    $info = @(
        "Serial=$serial", "PCName=$pcName", "Product=$($T.Product)", "Build=$($T.Build)", "Date=$(Get-Date -Format 'yyyy/MM/dd HH:mm')",
        "UsedGB=$usedGB", "ImageGB=$imgGB", "VolumeGB=$($T.SizeGB)", "Firmware=$(Get-FirmwareType)", "Memo=$memo"
    )
    try { [System.IO.File]::WriteAllLines((Join-Path $dir 'info.txt'), $info, (New-Object System.Text.UTF8Encoding($true))) } catch {}
    Write-Act ((L 'i_cap_ok') -f $wim, $imgGB) 'OK'
    Add-ActionRecord 'imgsave' ("$stamp（$memo）→ $where $imgGB GB")
    return 0
}

# つながっているドライブから、保存したイメージを探す（同じ PC のものを上に）
function Find-SavedImages([string]$Exclude) {
    $serial = Get-PcSerial
    $list = @()
    foreach ($drv in [System.IO.DriveInfo]::GetDrives()) {
        try {
            if (-not $drv.IsReady) { continue }
            $l = $drv.Name.Substring(0, 2)
            if ($l -eq 'X:' -or $l -eq $Exclude) { continue }
            $root = Join-Path $l 'PCImages'
            if (-not (Test-Path -LiteralPath $root)) { continue }
            foreach ($inf in @(Get-ChildItem -LiteralPath $root -Recurse -Filter 'info.txt' -File -ErrorAction SilentlyContinue)) {
                $wim = Join-Path $inf.DirectoryName 'image.wim'
                if (-not (Test-Path -LiteralPath $wim)) { continue }
                $h = Read-ImageInfo $inf.FullName
                $h['Wim'] = $wim
                if ($l -eq $script:LocalImgLetter) { $h['Where'] = (L 'i_loc_name') } else { $h['Where'] = $wim }
                $h['Match'] = [bool]($serial -and $h['Serial'] -and ($h['Serial'] -eq $serial))
                $list += $h
            }
        } catch {}
    }
    return @($list | Sort-Object @{ Expression = { if ($_['Match']) { 0 } else { 1 } } }, @{ Expression = { [string]$_['Date'] }; Descending = $true })
}

function Invoke-ImageRestore($T) {
    $imgs = @(Find-SavedImages $T.Letter)
    if ($imgs.Count -eq 0) { Show-Msg (L 'i_none') 'err_title' 'Warning' | Out-Null; return 1 }
    $serial = Get-PcSerial

    $d = New-Object System.Windows.Forms.Form
    $d.Text = L 'i_res_title'; $d.ClientSize = New-Object System.Drawing.Size(820, 420); $d.StartPosition = 'CenterParent'
    $d.Font = $script:UiFont; $d.FormBorderStyle = 'FixedDialog'; $d.MinimizeBox = $false; $d.MaximizeBox = $false
    $lh = New-Object System.Windows.Forms.Label; $lh.Text = ((L 'i_res_hint') -f $(if ($serial) { $serial } else { '?' })); $lh.SetBounds(16, 12, 788, 40)
    $lv = New-Object System.Windows.Forms.ListView
    $lv.View = 'Details'; $lv.FullRowSelect = $true; $lv.MultiSelect = $false; $lv.HideSelection = $false
    $lv.SetBounds(16, 56, 788, 300)
    foreach ($c in @(@('i_col_date', 130), @('i_col_pc', 120), @('i_col_serial', 130), @('i_col_memo', 180), @('i_col_size', 70), @('i_col_path', 150))) { [void]$lv.Columns.Add((L $c[0]), $c[1]) }
    foreach ($h in $imgs) {
        $it = New-Object System.Windows.Forms.ListViewItem([string]$h['Date'])
        foreach ($v in @($h['PCName'], $h['Serial'], $h['Memo'], ("$($h['ImageGB']) GB"), $h['Where'])) { [void]$it.SubItems.Add([string]$v) }
        if (-not $h['Match']) { $it.ForeColor = [System.Drawing.Color]::Gray }
        [void]$lv.Items.Add($it)
    }
    if ($lv.Items.Count) { $lv.Items[0].Selected = $true }
    $ok = New-Object System.Windows.Forms.Button; $ok.Text = L 'i_res_start'; $ok.SetBounds(560, 370, 140, 36); $ok.DialogResult = 'OK'
    $ok.BackColor = [System.Drawing.Color]::FromArgb(255, 235, 230)
    $cn = New-Object System.Windows.Forms.Button; $cn.Text = L 'cancel'; $cn.SetBounds(708, 370, 96, 36); $cn.DialogResult = 'Cancel'
    $d.Controls.AddRange(@($lh, $lv, $ok, $cn)); $d.CancelButton = $cn
    Set-FitToScreen $d
    $res = $d.ShowDialog($script:MainForm)
    $idx = if ($lv.SelectedIndices.Count) { $lv.SelectedIndices[0] } else { -1 }
    $d.Dispose()
    if ($res -ne [System.Windows.Forms.DialogResult]::OK -or $idx -lt 0) { return 0 }
    $img = $imgs[$idx]

    # ほかの PC のイメージは戻さないのが原則（ドライバー・ライセンスが合わない）
    if (-not $img['Match']) {
        $msg = if ($serial -and $img['Serial']) { (L 'i_res_other') -f $img['Serial'], $serial } else { L 'i_res_noserial' }
        if (-not (Confirm-Yes $msg)) { return 0 }
    }
    # 入りきるか
    $volGB = 0
    try { $volGB = [Math]::Round((New-Object System.IO.DriveInfo($T.Letter)).TotalSize / 1GB, 1) } catch {}
    if ($img['UsedGB'] -and $volGB -and ([double]$img['UsedGB'] -gt $volGB * 0.98)) {
        Show-Msg ((L 'i_res_small') -f $img['UsedGB'], $volGB) 'err_title' 'Warning' | Out-Null
        return 1
    }
    if (-not (Confirm-Typed ((L 'i_res_confirm') -f $T.Letter, (Format-Target $T), $img['Date'], $img['Memo']) 'YES')) { return 0 }

    # 1) Windows のドライブをフォーマット
    $vl = $T.Letter.Substring(0, 1)
    try {
        Write-Act ('> Format-Volume ' + $T.Letter + ' NTFS') 'Cmd'
        Format-Volume -DriveLetter $vl -FileSystem NTFS -NewFileSystemLabel 'Windows' -Force -Confirm:$false -ErrorAction Stop | Out-Null
        Write-Act (L 'i_res_formatted') 'OK'
    } catch {
        Write-Act ((L 'i_res_format_ng') + ' ' + $_.Exception.Message) 'Error'
        Add-ActionRecord 'imgrestore' 'フォーマットできず中止（Windows はそのまま）'
        return 1
    }
    # 2) イメージを戻す
    $code = Invoke-Tool 'dism.exe' ('/Apply-Image /ImageFile:"{0}" /Index:1 /ApplyDir:{1}\ /CheckIntegrity /ScratchDir:"{2}"' -f $img['Wim'], $T.Letter, (Get-ScratchDir $T))
    if ($code -ne 0) {
        Write-Act (L 'i_res_apply_ng') 'Error'
        Add-ActionRecord 'imgrestore' "イメージを戻せなかった（コード $code）"
        return $code
    }
    # 3) 起動の仕組みを作り直す
    $bc = @(Invoke-RebuildBoot $T -NoAsk)[-1]
    if ([int]$bc -ne 0) { Write-Act (L 'i_res_boot_ng') 'Warn' }
    Write-Act ((L 'i_res_ok') -f $img['Date']) 'OK'
    Add-ActionRecord 'imgrestore' ("$($img['Date'])（$($img['Memo'])）に戻した")
    Find-Targets; Update-TargetList
    return $(if ([int]$bc -ne 0) { $bc } else { 0 })
}

# ----- 13. ローカルアカウントのパスワードを消す（パスワードを忘れたお客様用。v1.4.0） -----
# ログイン画面に穴を残す方法（utilman すり替え）ではなく、次に Windows が起動したときに
# いちど SYSTEM 権限でパスワードを空にする小さなスクリプトを流す方法を使う（終わると自分を消す）。
#   ・オフラインの SAM から、ローカルアカウントの名前を読む（SAM\...\Users\Names のサブキー）
#   ・選んだアカウントについて、起動時に net user "<名前>" "" を流す .ps1 を Windows\Temp に置く
#   ・オフラインの SYSTEM に Setup\CmdLine と SetupType=2 を書く（Windows が最初の起動で SYSTEM として実行）
# Microsoft アカウント（オンライン）のサインインには効かない（ローカルのパスワードのみ）。
function Get-LocalAccounts($T) {
    # Get-ChildItem（レジストリプロバイダー）で読むと、名前が日本語でも文字化けしない
    $hs = 'HKLM\PCR_SAM'
    $names = @()
    try {
        & reg.exe load $hs (Join-Path $T.Letter 'Windows\System32\config\SAM') 2>$null | Out-Null
        $base = 'HKLM:\PCR_SAM\SAM\Domains\Account\Users\Names'
        foreach ($k in (Get-ChildItem -LiteralPath $base -ErrorAction SilentlyContinue)) { $names += $k.PSChildName }
    } catch {} finally { [gc]::Collect(); & reg.exe unload $hs 2>$null | Out-Null }
    return @($names)
}

function Invoke-PasswordClear($T) {
    $names = @(Get-LocalAccounts $T)
    if ($names.Count -eq 0) { Show-Msg (L 'pw_none') 'err_title' 'Warning' | Out-Null; return 1 }
    $special = @('Guest', 'DefaultAccount', 'WDAGUtilityAccount', 'defaultuser0', 'Administrator')

    $d = New-Object System.Windows.Forms.Form
    $d.Text = L 'pw_title'; $d.ClientSize = New-Object System.Drawing.Size(560, 420); $d.StartPosition = 'CenterParent'
    $d.Font = $script:UiFont; $d.FormBorderStyle = 'FixedDialog'; $d.MinimizeBox = $false; $d.MaximizeBox = $false
    $l1 = New-Object System.Windows.Forms.Label; $l1.Text = L 'pw_pick'; $l1.SetBounds(16, 14, 528, 24)
    $clb = New-Object System.Windows.Forms.CheckedListBox; $clb.SetBounds(16, 42, 528, 230); $clb.CheckOnClick = $true
    foreach ($n in $names) { $i = $clb.Items.Add($n); if ($special -notcontains $n) { $clb.SetItemChecked($i, $true) } }
    $l2 = New-Object System.Windows.Forms.Label; $l2.Text = L 'pw_hint'; $l2.SetBounds(16, 280, 528, 84); $l2.ForeColor = [System.Drawing.Color]::DimGray
    $ok = New-Object System.Windows.Forms.Button; $ok.Text = L 'pw_start'; $ok.SetBounds(300, 374, 140, 36); $ok.DialogResult = 'OK'
    $ok.BackColor = [System.Drawing.Color]::FromArgb(255, 236, 225)
    $cn = New-Object System.Windows.Forms.Button; $cn.Text = L 'cancel'; $cn.SetBounds(448, 374, 96, 36); $cn.DialogResult = 'Cancel'
    $d.Controls.AddRange(@($l1, $clb, $l2, $ok, $cn)); $d.AcceptButton = $ok; $d.CancelButton = $cn
    Set-FitToScreen $d
    $res = $d.ShowDialog($script:MainForm)
    $sel = @($clb.CheckedItems | ForEach-Object { [string]$_ })
    $d.Dispose()
    if ($res -ne [System.Windows.Forms.DialogResult]::OK -or $sel.Count -eq 0) { return 0 }
    if (-not (Confirm-Typed ((L 'pw_confirm') -f ($sel -join '、')) 'YES')) { return 0 }

    $lines = @()
    foreach ($u in $sel) {
        $q = $u.Replace('''', '''''')
        $lines += ('try { $e = New-Object System.Security.SecureString; Set-LocalUser -Name ''' + $q + ''' -Password $e; Enable-LocalUser -Name ''' + $q + ''' } catch {}')
        $lines += ('cmd.exe /c ''net user "' + $u.Replace('"', '') + '" ""'' | Out-Null')
    }
    if (Set-FirstBootScript $T $lines) {
        Write-Act ((L 'pw_ok') -f ($sel -join '、')) 'OK'
        Add-ActionRecord 'pwreset' ('パスワードを空にする予約：' + ($sel -join '、'))
        Show-Msg (L 'pw_done') 'done_title' 'Information' | Out-Null
        return 0
    }
    Write-Act (L 'pw_ng') 'Error'; Add-ActionRecord 'pwreset' '設定できず'
    return 1
}

# =====================================================
# 次の起動で一度だけ SYSTEM として走らせる仕掛け（パスワード消去・管理者有効化で共用。v2.0.0）
# =====================================================
# Windows\Temp\pcfix_firstboot.ps1 に処理を書き、SYSTEM\Setup の CmdLine と SetupType=2 で
# 最初の起動時に SYSTEM として実行させる。スクリプトは最後に自分と仕掛けを消す。
function Set-FirstBootScript($T, [string[]]$Lines) {
    $tmp = Join-Path $T.Letter 'Windows\Temp'
    try { New-Item -ItemType Directory -Path $tmp -Force | Out-Null } catch {}
    $ps1 = Join-Path $tmp 'pcfix_firstboot.ps1'
    $all = New-Object System.Collections.ArrayList
    [void]$all.Add('$ErrorActionPreference = ''SilentlyContinue''')
    foreach ($l in $Lines) { [void]$all.Add($l) }
    [void]$all.Add('try { reg.exe add "HKLM\SYSTEM\Setup" /v SetupType /t REG_DWORD /d 0 /f | Out-Null } catch {}')
    [void]$all.Add('try { reg.exe delete "HKLM\SYSTEM\Setup" /v CmdLine /f | Out-Null } catch {}')
    [void]$all.Add('try { Remove-Item -LiteralPath $MyInvocation.MyCommand.Path -Force } catch {}')
    try { [System.IO.File]::WriteAllText($ps1, ($all -join "`r`n") + "`r`n", (New-Object System.Text.UTF8Encoding($true))) }
    catch { return $false }

    $hy = 'HKLM\PCR_FBSYS'
    $ok = $false
    try {
        & reg.exe load $hy (Join-Path $T.Letter 'Windows\System32\config\SYSTEM') 2>$null | Out-Null
        $cmd = 'cmd.exe /c powershell.exe -NoProfile -ExecutionPolicy Bypass -File %SystemRoot%\Temp\pcfix_firstboot.ps1'
        & reg.exe add "$hy\Setup" /v CmdLine /t REG_SZ /d $cmd /f 2>$null | Out-Null
        $r1 = $LASTEXITCODE
        & reg.exe add "$hy\Setup" /v SetupType /t REG_DWORD /d 2 /f 2>$null | Out-Null
        $ok = ($r1 -eq 0 -and $LASTEXITCODE -eq 0)
    } catch {} finally { [gc]::Collect(); & reg.exe unload $hy 2>$null | Out-Null }
    if (-not $ok) { try { Remove-Item -LiteralPath $ps1 -Force -ErrorAction SilentlyContinue } catch {} }
    return $ok
}

# =====================================================
# 空き容量を作る（C が満杯で起動しない・更新できない PC 用。v2.0.0）
# =====================================================
function Remove-TreeContents([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path)) { return }
    try {
        Get-ChildItem -LiteralPath $Path -Force -ErrorAction SilentlyContinue |
            ForEach-Object { try { Remove-Item -LiteralPath $_.FullName -Recurse -Force -ErrorAction SilentlyContinue } catch {} }
    } catch {}
}

function Invoke-FreeSpace($T) {
    $W = $T.Letter
    $items = @(
        @{ Key = 'fs_winold';   Checked = $true;  Path = (Join-Path $W 'Windows.old');            Whole = $true },
        @{ Key = 'fs_upgrade';  Checked = $true;  Path = (Join-Path $W '$WINDOWS.~BT');            Whole = $true },
        @{ Key = 'fs_upgrade2'; Checked = $true;  Path = (Join-Path $W '$WINDOWS.~WS');            Whole = $true },
        @{ Key = 'fs_wu';       Checked = $true;  Path = (Join-Path $W 'Windows\SoftwareDistribution\Download'); Whole = $false },
        @{ Key = 'fs_wintemp';  Checked = $true;  Path = (Join-Path $W 'Windows\Temp');            Whole = $false },
        @{ Key = 'fs_recycle';  Checked = $true;  Path = (Join-Path $W '$Recycle.Bin');            Whole = $false },
        @{ Key = 'fs_usertemp'; Checked = $true;  Path = '*USERTEMP*';                              Whole = $false }
    )
    $before = $null
    try { $before = [Math]::Round((New-Object System.IO.DriveInfo($W)).AvailableFreeSpace / 1GB, 2) } catch {}

    $d = New-Object System.Windows.Forms.Form
    $d.Text = L 'fs_title'; $d.ClientSize = New-Object System.Drawing.Size(560, 360); $d.StartPosition = 'CenterParent'
    $d.Font = $script:UiFont; $d.FormBorderStyle = 'FixedDialog'; $d.MinimizeBox = $false; $d.MaximizeBox = $false
    $l0 = New-Object System.Windows.Forms.Label; $l0.Text = ((L 'fs_free_now') -f $before); $l0.SetBounds(16, 12, 528, 24)
    $clb = New-Object System.Windows.Forms.CheckedListBox; $clb.SetBounds(16, 42, 528, 220); $clb.CheckOnClick = $true
    foreach ($it in $items) { $i = $clb.Items.Add((L $it.Key)); $clb.SetItemChecked($i, $it.Checked) }
    $note = New-Object System.Windows.Forms.Label; $note.Text = L 'fs_note'; $note.SetBounds(16, 270, 528, 40); $note.ForeColor = [System.Drawing.Color]::DimGray
    $ok = New-Object System.Windows.Forms.Button; $ok.Text = L 'fs_start'; $ok.SetBounds(316, 316, 140, 36); $ok.DialogResult = 'OK'
    $cn = New-Object System.Windows.Forms.Button; $cn.Text = L 'cancel'; $cn.SetBounds(464, 316, 80, 36); $cn.DialogResult = 'Cancel'
    $d.Controls.AddRange(@($l0, $clb, $note, $ok, $cn)); $d.AcceptButton = $ok; $d.CancelButton = $cn
    Set-FitToScreen $d
    $res = $d.ShowDialog($script:MainForm)
    $chosen = @(); for ($i = 0; $i -lt $items.Count; $i++) { if ($clb.GetItemChecked($i)) { $chosen += $items[$i] } }
    $d.Dispose()
    if ($res -ne [System.Windows.Forms.DialogResult]::OK -or $chosen.Count -eq 0) { return 0 }

    foreach ($it in $chosen) {
        if ($it.Path -eq '*USERTEMP*') {
            Write-Act ((L 'fs_doing') -f (L $it.Key)) 'Info'
            foreach ($u in @(Get-ChildItem -LiteralPath (Join-Path $W 'Users') -Directory -Force -ErrorAction SilentlyContinue)) {
                Remove-TreeContents (Join-Path $u.FullName 'AppData\Local\Temp')
            }
            continue
        }
        if (-not (Test-Path -LiteralPath $it.Path)) { continue }
        Write-Act ((L 'fs_doing') -f (L $it.Key)) 'Info'
        [System.Windows.Forms.Application]::DoEvents()
        if ($it.Whole) {
            try { & takeown.exe /F $it.Path /R /D Y 2>&1 | Out-Null } catch {}
            try { & icacls.exe $it.Path /grant '*S-1-5-32-544:F' /T /C 2>&1 | Out-Null } catch {}
            try { Remove-Item -LiteralPath $it.Path -Recurse -Force -ErrorAction Stop }
            catch { & cmd.exe /c ('rd /s /q "{0}"' -f $it.Path) 2>&1 | Out-Null }
        } else {
            Remove-TreeContents $it.Path
        }
    }
    $after = $null
    try { $after = [Math]::Round((New-Object System.IO.DriveInfo($W)).AvailableFreeSpace / 1GB, 2) } catch {}
    if ($null -ne $before -and $null -ne $after) {
        $freed = [Math]::Round($after - $before, 2)
        Write-Act ((L 'fs_done') -f $before, $after, $freed) 'OK'
        Add-ActionRecord 'freespace' ("空き {0}GB → {1}GB（+{2}GB）" -f $before, $after, $freed)
    } else { Add-ActionRecord 'freespace' '実行' }
    return 0
}

# =====================================================
# 自動修復ループを止めて、原因（最後のブルースクリーン）を調べる（v2.0.0）
# =====================================================
$script:BugCheckNames = @{
    0x0A = 'IRQL_NOT_LESS_OR_EQUAL'; 0x1E = 'KMODE_EXCEPTION_NOT_HANDLED'; 0x19 = 'BAD_POOL_HEADER';
    0x3B = 'SYSTEM_SERVICE_EXCEPTION'; 0x4E = 'PFN_LIST_CORRUPT'; 0x50 = 'PAGE_FAULT_IN_NONPAGED_AREA';
    0x7B = 'INACCESSIBLE_BOOT_DEVICE'; 0x7E = 'SYSTEM_THREAD_EXCEPTION_NOT_HANDLED'; 0x8E = 'KERNEL_MODE_EXCEPTION_NOT_HANDLED';
    0x9F = 'DRIVER_POWER_STATE_FAILURE'; 0xC2 = 'BAD_POOL_CALLER'; 0xC4 = 'DRIVER_VERIFIER_DETECTED_VIOLATION';
    0xC5 = 'DRIVER_CORRUPTED_EXPOOL'; 0xD1 = 'DRIVER_IRQL_NOT_LESS_OR_EQUAL'; 0xEF = 'CRITICAL_PROCESS_DIED';
    0xF4 = 'CRITICAL_OBJECT_TERMINATION'; 0x116 = 'VIDEO_TDR_ERROR'; 0x124 = 'WHEA_UNCORRECTABLE_ERROR';
    0x133 = 'DPC_WATCHDOG_VIOLATION'; 0x139 = 'KERNEL_SECURITY_CHECK_FAILURE'; 0x1A = 'MEMORY_MANAGEMENT';
    0x24 = 'NTFS_FILE_SYSTEM'; 0x6B = 'PROCESS1_INITIALIZATION_FAILED'; 0x77 = 'KERNEL_STACK_INPAGE_ERROR';
    0x7A = 'KERNEL_DATA_INPAGE_ERROR'; 0xED = 'UNMOUNTABLE_BOOT_VOLUME'; 0x154 = 'UNEXPECTED_STORE_EXCEPTION';
    0xC000021A = 'STATUS_SYSTEM_PROCESS_TERMINATED'
}
function Get-LastBugCheck($T) {
    $r = @(Get-RecentBugChecks $T 1)
    if ($r.Count) { return $r[0] }
    return $null
}

function Invoke-StopRepairLoop($T) {
    # 1) 自動修復ループを止める（デスクトップまで起動させて、原因を見られるようにする）
    [void](Invoke-LoopOff $T)

    # 2) 最後のブルースクリーンの原因を調べる
    $bc = Get-LastBugCheck $T
    if (-not $bc) { Write-Act (L 'd_nodump') 'Info' }
    else {
        if ($null -ne $bc.Code) {
            $hex = '0x{0:X8}' -f [uint32]$bc.Code
            $nm = if ($bc.Name) { $bc.Name } else { L 'd_unknown' }
            Write-Act ((L 'd_bugcheck') -f $bc.When, $hex, $nm) 'Warn'
            $p = ($bc.Params | ForEach-Object { '0x{0:X}' -f [uint64]$_ }) -join '  '
            Write-Act ('  ' + (L 'd_params') + ' ' + $p) 'Out'
        } else {
            Write-Act ((L 'd_dumponly') -f $bc.When, $bc.File) 'Warn'
        }
    }
    # 3) 最近入ったドライバー（怪しい順の手がかり）
    $drv = Join-Path $T.Letter 'Windows\System32\drivers'
    if (Test-Path -LiteralPath $drv) {
        $recent = @(Get-ChildItem -LiteralPath $drv -Filter '*.sys' -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 8)
        if ($recent.Count) {
            Write-Act (L 'd_recent_drv') 'Info'
            foreach ($r in $recent) { Write-Act ('  {0}  {1}' -f $r.LastWriteTime.ToString('yyyy/MM/dd'), $r.Name) 'Out' }
        }
    }
    return 0
}

# =====================================================
# ディスクの健康状態（SMART）を見る（v2.0.0）
# =====================================================
function Invoke-DiskHealth {
    $disks = @()
    try { $disks = @(Get-PhysicalDisk -ErrorAction Stop) } catch {}
    if ($disks.Count -eq 0) {
        try { $disks = @(Get-Disk -ErrorAction Stop) } catch {}
        foreach ($d in $disks) { Write-Act ('{0}  {1}  {2}GB  {3}' -f $d.Number, $d.FriendlyName, [Math]::Round($d.Size / 1GB), $d.HealthStatus) 'Info' }
        return 0
    }
    # WMI の故障予測（SMART の総合判定）
    $predict = @{}
    try {
        foreach ($s in @(Get-CimInstance -Namespace 'root\wmi' -ClassName MSStorageDriver_FailurePredictStatus -ErrorAction Stop)) {
            $predict[([string]$s.InstanceName)] = [bool]$s.PredictFailure
        }
    } catch {}
    foreach ($pd in $disks) {
        $warn = $false
        $head = '{0}  {1}GB  {2}  ({3})' -f $pd.FriendlyName, [Math]::Round($pd.Size / 1GB), $pd.HealthStatus, $pd.MediaType
        if ("$($pd.HealthStatus)" -notmatch 'Healthy') { $warn = $true }
        Write-Act $head $(if ($warn) { 'Warn' } else { 'OK' })
        try {
            $rc = $pd | Get-StorageReliabilityCounter -ErrorAction Stop
            if ($rc) {
                $parts = @()
                if ($null -ne $rc.Wear) { $parts += ((L 'sm_wear') -f $rc.Wear); if ([int]$rc.Wear -ge 80) { $warn = $true } }
                if ($null -ne $rc.Temperature) { $parts += ((L 'sm_temp') -f $rc.Temperature) }
                if ($null -ne $rc.ReadErrorsUncorrected -and [int64]$rc.ReadErrorsUncorrected -gt 0) { $parts += ((L 'sm_readerr') -f $rc.ReadErrorsUncorrected); $warn = $true }
                if ($null -ne $rc.PowerOnHours) { $parts += ((L 'sm_hours') -f $rc.PowerOnHours) }
                if ($parts.Count) { Write-Act ('  ' + ($parts -join '  ')) $(if ($warn) { 'Warn' } else { 'Out' }) }
            }
        } catch {}
        $pf = $null
        foreach ($k in $predict.Keys) { if ($k -match [regex]::Escape(([string]$pd.SerialNumber).Trim())) { $pf = $predict[$k] } }
        if ($predict.Count -eq 1 -and $null -eq $pf) { $pf = ($predict.Values | Select-Object -First 1) }
        if ($pf -eq $true) { Write-Act ('  ' + (L 'sm_predictfail')) 'Error'; $warn = $true }
        if ($warn) { Write-Act ('  ' + (L 'sm_adivise')) 'Warn' }
    }
    Add-ActionRecord 'smart' 'ディスクの健康状態を確認'
    return 0
}

# =====================================================
# レジストリの破損を直す（RegBack から戻す。v2.0.0）
# =====================================================
function Invoke-RegistryRepair($T) {
    $cfg = Join-Path $T.Letter 'Windows\System32\config'
    $back = Join-Path $cfg 'RegBack'
    $hives = @('SYSTEM', 'SOFTWARE', 'SAM', 'SECURITY', 'DEFAULT')
    $usable = @()
    foreach ($h in $hives) {
        $bp = Join-Path $back $h
        if ((Test-Path -LiteralPath $bp) -and ((Get-Item -LiteralPath $bp -Force).Length -gt 0)) { $usable += $h }
    }
    if ($usable.Count -eq 0) {
        Show-Msg (L 'rg_empty') 'err_title' 'Warning' | Out-Null
        Write-Act (L 'rg_empty') 'Warn'
        return 1
    }
    if (-not (Confirm-Yes ((L 'rg_confirm') -f ($usable -join ', ')))) { return 0 }
    $bakDir = Join-Path $script:SessionDir 'config_before_regfix'
    try { New-Item -ItemType Directory -Path $bakDir -Force | Out-Null } catch {}
    $done = 0
    foreach ($h in $usable) {
        $cur = Join-Path $cfg $h
        $bp = Join-Path $back $h
        try {
            if (Test-Path -LiteralPath $cur) { Copy-Item -LiteralPath $cur -Destination (Join-Path $bakDir $h) -Force -ErrorAction SilentlyContinue }
            Copy-Item -LiteralPath $bp -Destination $cur -Force -ErrorAction Stop
            Write-Act ((L 'rg_restored') -f $h) 'OK'
            $done++
        } catch { Write-Act ((L 'rg_fail') -f $h, $_.Exception.Message) 'Error' }
    }
    Add-ActionRecord 'regfix' ("RegBack から復元：{0} 個（元は {1}）" -f $done, $bakDir)
    return $(if ($done -gt 0) { 0 } else { 1 })
}

# =====================================================
# 問題ドライバーを外す（直近に入ったサードパーティの .sys。v2.0.0）
# =====================================================
function Invoke-DriverRemove($T) {
    $img = $T.Letter + '\'
    $scr = Get-ScratchDir $T
    Write-Act (L 'dr_loading') 'Info'
    [System.Windows.Forms.Application]::DoEvents()
    $drivers = @()
    try {
        $all = Get-WindowsDriver -Path $img -ScratchDirectory $scr -ErrorAction Stop
        foreach ($dv in $all) {
            $when = ''; $sort = [datetime]::MinValue
            try { if ($dv.Date) { $sort = [datetime]$dv.Date; $when = $sort.ToString('yyyy/MM/dd') } } catch {}
            $drivers += [pscustomobject]@{ Inf = [string]$dv.Driver; Orig = [string]$dv.OriginalFileName; Provider = [string]$dv.ProviderName; Class = [string]$dv.ClassName; Boot = [bool]$dv.BootCritical; When = $when; Sort = $sort }
        }
    } catch {
        Write-Act ((L 'dr_loadng') + ' ' + $_.Exception.Message) 'Error'
        return 1
    }
    $drivers = @($drivers | Sort-Object Sort -Descending)
    if ($drivers.Count -eq 0) { Show-Msg (L 'dr_none') 'done_title' 'Information' | Out-Null; return 0 }

    $d = New-Object System.Windows.Forms.Form
    $d.Text = L 'dr_title'; $d.ClientSize = New-Object System.Drawing.Size(860, 500); $d.StartPosition = 'CenterParent'
    $d.Font = $script:UiFont; $d.MinimizeBox = $false; $d.MaximizeBox = $false
    $hint = New-Object System.Windows.Forms.Label; $hint.Text = L 'dr_hint'; $hint.SetBounds(12, 10, 836, 22)
    $lv = New-Object System.Windows.Forms.ListView; $lv.View = 'Details'; $lv.CheckBoxes = $true; $lv.FullRowSelect = $true; $lv.GridLines = $true
    $lv.SetBounds(12, 36, 836, 404)
    foreach ($c in @(@('dr_when', 110), @('dr_provider', 180), @('dr_class', 130), @('dr_file', 220), @('dr_inf', 120))) { [void]$lv.Columns.Add((L $c[0]), $c[1]) }
    foreach ($dv in $drivers) {
        $it = New-Object System.Windows.Forms.ListViewItem([string]$dv.When)
        foreach ($v in @($dv.Provider, $dv.Class, (Split-Path $dv.Orig -Leaf), $dv.Inf)) { [void]$it.SubItems.Add([string]$v) }
        if ($dv.Boot) { $it.ForeColor = [System.Drawing.Color]::Gray }
        $it.Tag = $dv
        [void]$lv.Items.Add($it)
    }
    $ok = New-Object System.Windows.Forms.Button; $ok.Text = L 'dr_remove'; $ok.SetBounds(560, 452, 180, 36); $ok.DialogResult = 'OK'
    $cn = New-Object System.Windows.Forms.Button; $cn.Text = L 'cancel'; $cn.SetBounds(748, 452, 100, 36); $cn.DialogResult = 'Cancel'
    $d.Controls.AddRange(@($hint, $lv, $ok, $cn)); $d.AcceptButton = $ok; $d.CancelButton = $cn
    $sel = @()
    Set-FitToScreen $d
    if ($d.ShowDialog($script:MainForm) -eq [System.Windows.Forms.DialogResult]::OK) { $sel = @($lv.CheckedItems | ForEach-Object { $_.Tag }) }
    $d.Dispose()
    if ($sel.Count -eq 0) { return 0 }
    if (@($sel | Where-Object { $_.Boot }).Count -gt 0) {
        if (-not (Confirm-Yes (L 'dr_bootwarn'))) { return 0 }
    }
    $worst = 0
    foreach ($dv in $sel) {
        $code = Invoke-Tool 'dism.exe' ('/Image:{0} /ScratchDir:"{1}" /Remove-Driver /Driver:{2}' -f $img, $scr, $dv.Inf)
        if ($code -eq 0) { Write-Act ((L 'dr_removed') -f (Split-Path $dv.Orig -Leaf)) 'OK'; Add-ActionRecord 'driver' ((Split-Path $dv.Orig -Leaf) + ' 削除') }
        else { Write-Act ((L 'dr_removeng') -f $dv.Inf) 'Error'; $worst = $code }
    }
    return $worst
}

# =====================================================
# 組み込みの管理者（Administrator）を有効にする（管理者が居なくなった PC 用。v2.0.0）
# =====================================================
function Invoke-EnableAdmin($T) {
    if (-not (Confirm-Yes (L 'ad_confirm'))) { return 0 }
    $lines = @(
        'try { Enable-LocalUser -Name ''Administrator'' } catch {}',
        'cmd.exe /c ''net user Administrator /active:yes'' | Out-Null'
    )
    if (Set-FirstBootScript $T $lines) {
        Write-Act (L 'ad_ok') 'OK'
        Add-ActionRecord 'adminon' '管理者（Administrator）を有効化する予約'
        Show-Msg (L 'ad_done') 'done_title' 'Information' | Out-Null
        return 0
    }
    Write-Act (L 'ad_ng') 'Error'
    return 1
}

# ----- BitLocker の解除 -----
function Invoke-Unlock {
    $locked = @(Get-LockedVolumes)
    if ($locked.Count -eq 0) { Find-Targets; Update-TargetList; return }
    $d = New-Object System.Windows.Forms.Form
    $d.Text = L 'u_title'; $d.ClientSize = New-Object System.Drawing.Size(560, 260); $d.StartPosition = 'CenterParent'
    $d.Font = $script:UiFont; $d.FormBorderStyle = 'FixedDialog'; $d.MinimizeBox = $false; $d.MaximizeBox = $false
    $l1 = New-Object System.Windows.Forms.Label; $l1.Text = L 'u_drive'; $l1.SetBounds(16, 18, 120, 24)
    $cv = New-Object System.Windows.Forms.ComboBox; $cv.DropDownStyle = 'DropDownList'; $cv.SetBounds(140, 14, 120, 26)
    foreach ($v in $locked) { [void]$cv.Items.Add($v) }
    $cv.SelectedIndex = 0
    $l2 = New-Object System.Windows.Forms.Label; $l2.Text = L 'u_keyid'; $l2.SetBounds(16, 54, 530, 40)
    $tid = New-Object System.Windows.Forms.TextBox; $tid.ReadOnly = $true; $tid.SetBounds(16, 96, 528, 26)
    $l3 = New-Object System.Windows.Forms.Label; $l3.Text = L 'u_key'; $l3.SetBounds(16, 134, 530, 24)
    $tk = New-Object System.Windows.Forms.TextBox; $tk.SetBounds(16, 160, 528, 26); $tk.Font = New-Object System.Drawing.Font('Consolas', 11)
    $ok = New-Object System.Windows.Forms.Button; $ok.Text = L 'ok'; $ok.SetBounds(336, 208, 100, 36); $ok.DialogResult = 'OK'
    $cn = New-Object System.Windows.Forms.Button; $cn.Text = L 'cancel'; $cn.SetBounds(444, 208, 100, 36); $cn.DialogResult = 'Cancel'
    $showId = {
        $tid.Text = ''
        try {
            $out = & manage-bde.exe -protectors -get $cv.SelectedItem -Type RecoveryPassword 2>&1
            $ids = @($out | ForEach-Object { if ($_ -match '(\{[0-9A-Fa-f-]{36}\})') { $Matches[1] } } | Select-Object -Unique)
            $tid.Text = ($ids -join '  ')
        } catch {}
    }
    $cv.Add_SelectedIndexChanged($showId)
    $d.Controls.AddRange(@($l1, $cv, $l2, $tid, $l3, $tk, $ok, $cn)); $d.AcceptButton = $ok; $d.CancelButton = $cn
    $d.Add_Shown($showId)
    Set-FitToScreen $d
    $res = $d.ShowDialog($script:MainForm)
    $drive = [string]$cv.SelectedItem
    $key = ($tk.Text -replace '[^\d-]', '').Trim()
    $d.Dispose()
    if ($res -ne [System.Windows.Forms.DialogResult]::OK -or -not $key) { return }
    $code = Invoke-Tool 'manage-bde.exe' ('-unlock {0} -RecoveryPassword {1}' -f $drive, $key) -LogArguments ('-unlock {0} -RecoveryPassword ******' -f $drive)
    if ($code -eq 0) { Write-Act ((L 's_unlock_ok') -f $drive) 'OK'; Add-ActionRecord 'unlock' "$drive 解除" }
    else { Write-Act ((L 's_unlock_ng') -f $drive) 'Error' }
    Find-Targets; Update-TargetList
}

# -----------------------------------------------------
# 作業の記録を、直した PC に残す（次に PCInfoTool が動くと PC管理へ送る）
# -----------------------------------------------------
$script:SessionCompleted = $false
function Complete-Session {
    if ($script:SessionCompleted) { return }
    $script:SessionCompleted = $true
    if ($script:Actions.Count -eq 0) { return }
    $marks = @()
    if ($script:LastTarget -and -not $script:LastTarget.Locked) { $marks = @($script:LastTarget) }
    foreach ($t in $marks) {
        try {
            $dir = Join-Path $t.Letter 'ProgramData\PCInfoTool'
            $ldir = Join-Path $dir 'Logs'
            New-Item -ItemType Directory -Path $ldir -Force | Out-Null
            $summary = '回復USB（{0}）：{1}' -f (Get-Date -Format 'yyyy/MM/dd HH:mm'), ($script:Actions -join '、')
            [System.IO.File]::WriteAllText((Join-Path $dir 'recovery_last.txt'), $summary, (New-Object System.Text.UTF8Encoding($true)))
            if ($script:ActWriter) { try { $script:ActWriter.Dispose() } catch {}; $script:ActWriter = $null }   # 開いたままだとコピーできない
            if (Test-Path -LiteralPath $script:ActionLogFile) {
                Copy-Item -LiteralPath $script:ActionLogFile -Destination (Join-Path $ldir ('recovery_{0}.log' -f $script:SessionStamp)) -Force -ErrorAction SilentlyContinue
            }
            Write-Act (L 's_marker') 'Info'
        } catch {}
    }
    # DISM の作業場所を片付ける
    foreach ($t in $script:Targets) { try { $p = Join-Path $t.Letter 'PCRecScratch'; if (Test-Path -LiteralPath $p) { Remove-Item -LiteralPath $p -Recurse -Force -ErrorAction SilentlyContinue } } catch {} }
}

# =====================================================
# 画面
# =====================================================
# 画面より大きい窓は、画面に収まる大きさにしてスクロールバーを出す
# （Hyper-V や古い PC の WinPE は 1024x768・800x600 で起動することがある）
function Set-FitToScreen($w) {
    try {
        $wa = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
        if ($w.Width -le $wa.Width -and $w.Height -le $wa.Height) { return }
        $w.AutoScroll = $true
        $w.StartPosition = 'Manual'
        $w.Location = $wa.Location
        $w.Size = New-Object System.Drawing.Size([Math]::Min($w.Width, $wa.Width), [Math]::Min($w.Height, $wa.Height))
    } catch {}
}

function Get-UiFontName {
    $names = @()
    try { $names = @((New-Object System.Drawing.Text.InstalledFontCollection).Families | ForEach-Object { $_.Name }) } catch {}
    $prefer = if ($script:Lang -eq 'ko') { @('Malgun Gothic', 'Gulim', 'Meiryo UI', 'Yu Gothic UI', 'Segoe UI') } else { @('Yu Gothic UI', 'Meiryo UI', 'MS UI Gothic', 'Meiryo', 'Segoe UI') }
    foreach ($p in $prefer) { if ($names -contains $p) { return $p } }
    return 'Segoe UI'
}

$script:MainForm = $null
$script:CmbTarget = $null
$script:ActionButtons = @()

function Update-TargetList {
    if (-not $script:CmbTarget) { return }
    $script:CmbTarget.Items.Clear()
    foreach ($t in $script:Targets) { [void]$script:CmbTarget.Items.Add((Format-Target $t)) }
    if ($script:Targets.Count) {
        $first = 0
        for ($i = 0; $i -lt $script:Targets.Count; $i++) { if (-not $script:Targets[$i].Locked) { $first = $i; break } }
        $script:CmbTarget.SelectedIndex = $first
        foreach ($t in $script:Targets) {
            if ($t.Locked) { Write-Act ((L 'found_locked') -f $t.Letter) 'Warn' } else { Write-Act ((L 'found_win') -f (Format-Target $t)) 'OK' }
        }
    } else {
        [void]$script:CmbTarget.Items.Add((L 'no_windows'))
        $script:CmbTarget.SelectedIndex = 0
        Write-Act (L 'found_none') 'Warn'
    }
    $script:BtnUnlock.Visible = (@($script:Targets | Where-Object { $_.Locked }).Count -gt 0)
}

function Set-Busy([bool]$On) {
    $script:Busy = $On
    foreach ($b in $script:ActionButtons) { $b.Enabled = -not $On }
    $script:CmbTarget.Enabled = -not $On
    $script:BtnRescan.Enabled = -not $On
    $script:BtnUnlock.Enabled = -not $On
    $script:CmbLang.Enabled = -not $On
    $script:MainForm.Cursor = $(if ($On) { [System.Windows.Forms.Cursors]::WaitCursor } else { [System.Windows.Forms.Cursors]::Default })
}

# ボタンから作業を動かす共通の入口（確認 → 実行 → 結果）
function Start-Action([string]$Key, [scriptblock]$Body) {
    if ($script:Busy) { Show-Msg (L 'busy') 'err_title' 'Warning' | Out-Null; return }
    Set-Busy $true
    try {
        Write-Act ((L 's_start') -f $script:ActNames[$Key]) 'Info'
        $code = & $Body
        if ($null -eq $code) { $code = 0 }
        $code = @($code)[-1]
        if ([int]$code -eq 0) { Write-Act ((L 's_end_ok') -f $script:ActNames[$Key]) 'OK' }
        else { Write-Act ((L 's_end_ng') -f $script:ActNames[$Key], $code) 'Warn' }
    } catch {
        Write-Act ('エラー：' + $_.Exception.Message) 'Error'
    } finally {
        Set-Busy $false
        Set-ProgressText ''
    }
}

# =====================================================
# 詳しい診断と、診断にもとづくおまかせ修復（v2.2.0）
# =====================================================
function J([string]$Ja, [string]$Ko) { if ($script:Lang -eq 'ko') { return $Ko } return $Ja }

# 停止コードを、表のキー（16 進の数字。0x80000000 以上はマイナスの int）にそろえる
function ConvertTo-BugKey($Code) { return [System.BitConverter]::ToInt32([System.BitConverter]::GetBytes([uint32]$Code), 0) }

# 停止コードごとの原因の目安と、効きそうな修復
$script:BugAdvice = @{
    0x7B       = @{ Ja = 'Windows の入ったディスクを読めない。BIOS の SATA モード（AHCI／RAID・Intel RST）の変更、ストレージやフィルタードライバーの不具合、ディスク故障が多い'; Ko = 'Windows 디스크를 읽을 수 없음. BIOS SATA 모드（AHCI／RAID・Intel RST）변경, 스토리지・필터 드라이버 문제, 디스크 고장이 많음'; Fix = @('chkdsk', 'boot') }
    0xED       = @{ Ja = '起動ボリュームを開けない（ファイルシステムの破損・ディスクの不良）'; Ko = '부팅 볼륨을 열 수 없음（파일 시스템 손상・디스크 불량）'; Fix = @('chkdsk') }
    0x24       = @{ Ja = 'NTFS（ファイルシステム）の破損'; Ko = 'NTFS（파일 시스템）손상'; Fix = @('chkdsk') }
    0x7A       = @{ Ja = 'ディスクから読み込めなかった（不良セクター・ケーブル・寿命。メモリのこともある）'; Ko = '디스크에서 읽지 못함（불량 섹터・케이블・수명. 메모리일 수도 있음）'; Fix = @('chkdsk', 'memtest') }
    0x77       = @{ Ja = 'ディスクから読み込めなかった（不良セクター・ケーブル・寿命）'; Ko = '디스크에서 읽지 못함（불량 섹터・케이블・수명）'; Fix = @('chkdsk') }
    0x154      = @{ Ja = 'ストレージ（SSD）の異常'; Ko = '스토리지（SSD）이상'; Fix = @('chkdsk') }
    0xEF       = @{ Ja = '大事な Windows のプロセスが落ちた（システムファイル・更新・レジストリの破損）'; Ko = '중요한 Windows 프로세스 종료（시스템 파일・업데이트・레지스트리 손상）'; Fix = @('wufix', 'sfc') }
    0xF4       = @{ Ja = '大事な Windows のプロセスが落ちた（システムファイルの破損・ディスク）'; Ko = '중요한 Windows 프로세스 종료（시스템 파일 손상・디스크）'; Fix = @('sfc', 'chkdsk') }
    0xC000021A = @{ Ja = 'Windows の中心のプロセスが落ちた（更新の失敗・システムファイルの破損）'; Ko = 'Windows 핵심 프로세스 종료（업데이트 실패・시스템 파일 손상）'; Fix = @('wufix', 'removepkg', 'sfc') }
    0x6B       = @{ Ja = 'Windows の起動の初期化に失敗（システムファイル・更新の破損）'; Ko = 'Windows 부팅 초기화 실패（시스템 파일・업데이트 손상）'; Fix = @('wufix', 'sfc') }
    0x1A       = @{ Ja = 'メモリ管理のエラー（メモリの故障かドライバー）'; Ko = '메모리 관리 오류（메모리 고장 또는 드라이버）'; Fix = @('memtest', 'driver') }
    0x4E       = @{ Ja = 'メモリの異常（メモリの故障かドライバー）'; Ko = '메모리 이상（메모리 고장 또는 드라이버）'; Fix = @('memtest', 'driver') }
    0x50       = @{ Ja = 'メモリやドライバーの不具合'; Ko = '메모리・드라이버 문제'; Fix = @('memtest', 'driver') }
    0x124      = @{ Ja = 'ハードウェアのエラー（CPU・メモリ・電源・熱）'; Ko = '하드웨어 오류（CPU・메모리・전원・발열）'; Fix = @('memtest') }
    0x9F       = @{ Ja = 'ドライバーの電源管理の不具合'; Ko = '드라이버 전원 관리 문제'; Fix = @('driver') }
    0xD1       = @{ Ja = 'ドライバーの不具合'; Ko = '드라이버 문제'; Fix = @('driver') }
    0x0A       = @{ Ja = 'ドライバーの不具合（メモリのこともある）'; Ko = '드라이버 문제（메모리일 수도 있음）'; Fix = @('driver', 'memtest') }
    0x1E       = @{ Ja = 'ドライバーの不具合'; Ko = '드라이버 문제'; Fix = @('driver') }
    0x3B       = @{ Ja = 'ドライバーやシステムファイルの不具合'; Ko = '드라이버・시스템 파일 문제'; Fix = @('driver', 'sfc') }
    0x7E       = @{ Ja = 'ドライバーの不具合'; Ko = '드라이버 문제'; Fix = @('driver') }
    0x8E       = @{ Ja = 'ドライバーの不具合（メモリのこともある）'; Ko = '드라이버 문제（메모리일 수도 있음）'; Fix = @('driver', 'memtest') }
    0x133      = @{ Ja = 'ドライバー（ストレージ・グラフィックが多い）の応答なし'; Ko = '드라이버（스토리지・그래픽이 많음）응답 없음'; Fix = @('driver') }
    0x139      = @{ Ja = 'ドライバーやシステムファイルの不具合'; Ko = '드라이버・시스템 파일 문제'; Fix = @('driver', 'sfc') }
    0x116      = @{ Ja = 'グラフィックドライバーの不具合'; Ko = '그래픽 드라이버 문제'; Fix = @('driver') }
}

# 修復の順番と名前
$script:FixOrder = @('hiber', 'filters', 'stordrv', 'regfix', 'wufix', 'freespace', 'chkdsk', 'boot', 'loopoff', 'sfc', 'removepkg', 'driver', 'memtest')
$script:FixNames = @{
    hiber     = @('休止状態（高速スタートアップ）を解除する', '최대 절전（빠른 시작）해제')
    filters   = @('ディスクのフィルターから、無いドライバーの登録を外す', '디스크 필터에서 없는 드라이버 등록 제거')
    stordrv   = @('ストレージドライバー（AHCI・NVMe）を起動時に読み込むようにする', '스토리지 드라이버（AHCI・NVMe）를 부팅 시 로드하도록 설정')
    regfix    = @('レジストリをバックアップ（RegBack）から戻す', '레지스트리를 백업（RegBack）에서 되돌리기')
    wufix     = @('Windows Update の失敗を片付ける（止まった更新の取り消しを含む）', 'Windows Update 실패 정리（중단된 업데이트 취소 포함）')
    freespace = @('空き容量を作る（消すものを選ぶ）', '빈 공간 확보（지울 항목 선택）')
    chkdsk    = @('ディスクのエラーチェック（chkdsk /f）', '디스크 오류 검사（chkdsk /f）')
    boot      = @('起動の仕組みを作り直す', '부팅 구성 다시 만들기')
    loopoff   = @('自動修復ループを止める（ブルースクリーンの内容を見えるように）', '자동 복구 루프 중지（블루스크린 내용이 보이도록）')
    sfc       = @('システムファイルを直す（30〜60 分）', '시스템 파일 복구（30〜60분）')
    removepkg = @('最近の更新プログラムを外す（選んで外す）', '최근 업데이트 제거（골라서 제거）')
    driver    = @('最近のドライバーを外す（選んで外す）', '최근 드라이버 제거（골라서 제거）')
    memtest   = @('次の起動でメモリ診断をする', '다음 부팅 시 메모리 진단')
}
function Get-FixName([string]$K) { $n = $script:FixNames[$K]; if ($script:Lang -eq 'ko') { return $n[1] } return $n[0] }

# ディスクのパーティション形式から、Windows が起動する方式を決める（USB をどちらで起動したかではなく）
function Get-TargetFirmware($T) {
    try {
        $wp = Get-Partition -DriveLetter $T.Letter.Substring(0, 1) -ErrorAction Stop
        $st = "$((Get-Disk -Number $wp.DiskNumber -ErrorAction Stop).PartitionStyle)"
        if ($st -eq 'GPT') { return 'UEFI' }
        if ($st -eq 'MBR') {
            if (@(Get-Partition -DiskNumber $wp.DiskNumber -ErrorAction SilentlyContinue | Where-Object { $_.MbrType -eq 239 }).Count) { return 'UEFI' }
            return 'BIOS'
        }
    } catch {}
    return (Get-FirmwareType)
}

function New-Dx { return @{ Findings = New-Object System.Collections.ArrayList; Rec = @{}; Human = New-Object System.Collections.ArrayList; DiskBad = $false; FilterFix = @(); StorFix = @(); RegUsable = $false; Err = 0; Warn = 0; Pc = ''; CompFlags = @() } }
function Add-Dx($Dx, [string]$Level, [string]$Text, [string]$Fix = '', [string]$Reason = '') {
    [void]$Dx.Findings.Add(('[{0}] {1}' -f $Level, $Text))
    if ($Level -eq 'Error') { $Dx.Err++ } elseif ($Level -eq 'Warn') { $Dx.Warn++ }
    Write-Act $Text $Level
    if ($Fix) { Add-DxRec $Dx $Fix $(if ($Reason) { $Reason } else { $Text }) }
}
function Add-DxRec($Dx, [string]$Fix, [string]$Reason) {
    if (-not $Dx.Rec.ContainsKey($Fix)) { $Dx.Rec[$Fix] = New-Object System.Collections.ArrayList }
    if ($Reason -and -not $Dx.Rec[$Fix].Contains($Reason)) { [void]$Dx.Rec[$Fix].Add($Reason) }
}
function Add-DxHuman($Dx, [string]$Text) { if (-not $Dx.Human.Contains($Text)) { [void]$Dx.Human.Add($Text) } }
function Add-DxSec($Dx, [string]$Title) { [void]$Dx.Findings.Add('[Sec] ' + $Title); Write-Act ('■ ' + $Title) 'Info' }

function Read-MiniDump($File) {
    $info = @{ File = $File.Name; When = $File.LastWriteTime.ToString('yyyy/MM/dd HH:mm'); Code = $null; Name = ''; Params = @() }
    try {
        $fs = [System.IO.File]::Open($File.FullName, 'Open', 'Read', 'ReadWrite')
        try {
            $buf = New-Object byte[] 96
            [void]$fs.Read($buf, 0, 96)
            $sig = [System.Text.Encoding]::ASCII.GetString($buf, 0, 8)
            if ($sig -eq 'PAGEDU64') {
                $info.Code = [System.BitConverter]::ToUInt32($buf, 0x38)
                $info.Params = @([System.BitConverter]::ToUInt64($buf, 0x40), [System.BitConverter]::ToUInt64($buf, 0x48), [System.BitConverter]::ToUInt64($buf, 0x50), [System.BitConverter]::ToUInt64($buf, 0x58))
            } elseif ($sig -eq 'PAGEDUMP') {
                $info.Code = [System.BitConverter]::ToUInt32($buf, 0x38)
                $info.Params = @([System.BitConverter]::ToUInt32($buf, 0x3C), [System.BitConverter]::ToUInt32($buf, 0x40), [System.BitConverter]::ToUInt32($buf, 0x44), [System.BitConverter]::ToUInt32($buf, 0x48))
            }
        } finally { $fs.Close() }
    } catch {}
    if ($null -ne $info.Code) {
        $n = $script:BugCheckNames[(ConvertTo-BugKey $info.Code)]
        if ($n) { $info.Name = $n }
    }
    return $info
}
function Get-RecentBugChecks($T, [int]$Count = 3) {
    $md = Join-Path $T.Letter 'Windows\Minidump'
    return @(Get-ChildItem -LiteralPath $md -Filter '*.dmp' -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First $Count | ForEach-Object { Read-MiniDump $_ })
}

# 休止状態（高速スタートアップを含む）のまま止まっているか（hiberfil.sys の先頭が hibr／HIBR）
function Test-Hibernated($T) {
    $h = Join-Path $T.Letter 'hiberfil.sys'
    if (-not (Test-Path -LiteralPath $h)) { return $false }
    try {
        $fs = [System.IO.File]::Open($h, 'Open', 'Read', 'ReadWrite')
        try { $b = New-Object byte[] 4; [void]$fs.Read($b, 0, 4) } finally { $fs.Close() }
        $s = [System.Text.Encoding]::ASCII.GetString($b)
        return ($s -ceq 'hibr' -or $s -ceq 'HIBR')
    } catch { return $false }
}

function Get-OfflineImageFile([string]$WinDrive, [string]$ImagePath, [string]$Name) {
    $p = [string]$ImagePath
    if (-not $p) { $p = "System32\drivers\$Name.sys" }
    $p = $p -replace '^\\\?\?\\', '' -replace '^\\SystemRoot\\', '' -replace '^%SystemRoot%\\', '' -replace '^%windir%\\', ''
    if ($p -match '^[A-Za-z]:\\') { return (Join-Path $WinDrive $p.Substring(3)) }
    if ($p -match '^(?i)system32\\') { return (Join-Path $WinDrive ('Windows\' + $p)) }
    if ($p -match '^(?i)windows\\') { return (Join-Path $WinDrive $p) }
    return (Join-Path $WinDrive ('Windows\' + $p))
}

# ----- 起動の設定を確かめる（診断と、修復のあとの確認で使う） -----
function Test-BootConfig($T, $Dx) {
    $ok = $true
    $fw = Get-TargetFirmware $T
    $pe = Get-FirmwareType
    Add-Dx $Dx 'Info' (J ('起動の方式：このディスクは {0}（USB は {1} で起動）' -f $fw, $pe) ('부팅 방식：이 디스크는 {0}（USB는 {1}로 부팅）' -f $fw, $pe))
    if ($fw -ne $pe) {
        $m = J ('ディスクは {0} で起動する形なのに、この PC は今 {1} で起動しています。BIOS 設定の起動モード（CSM／レガシー）が変わったせいで起動しないことがよくあります。BIOS 設定で {0} 起動にしてください。' -f $fw, $pe) ('디스크는 {0} 부팅 형식인데, 이 PC는 지금 {1}로 부팅하고 있습니다. BIOS의 부팅 모드（CSM／레거시）가 바뀌어 부팅되지 않는 경우가 많습니다. BIOS 설정에서 {0} 부팅으로 바꾸세요.' -f $fw, $pe)
        Add-Dx $Dx 'Warn' $m
        Add-DxHuman $Dx $m
    }
    $S = Mount-SystemPartition $T
    if (-not $S) {
        Add-Dx $Dx 'Error' (J '起動用のパーティション（EFI／システム予約）が見つかりません' '부팅용 파티션（EFI／시스템 예약）을 찾을 수 없습니다') 'boot'
        return $false
    }
    try {
        if ($S.Firmware -eq 'UEFI') {
            try {
                $v = Get-Volume -Partition $S.Partition -ErrorAction Stop
                if ("$($v.FileSystem)" -ne 'FAT32') { $ok = $false; Add-Dx $Dx 'Error' (J ('EFI パーティションが FAT32 ではありません（{0}）' -f $v.FileSystem) ('EFI 파티션이 FAT32가 아닙니다（{0}）' -f $v.FileSystem)) 'boot' }
                $freeMB = [Math]::Round($v.SizeRemaining / 1MB)
                if ($freeMB -lt 10) { Add-Dx $Dx 'Warn' (J ('EFI パーティションの空きが {0}MB しかありません。起動の作り直しが失敗することがあります' -f $freeMB) ('EFI 파티션 여유 공간이 {0}MB뿐입니다. 부팅 구성 재작성이 실패할 수 있습니다' -f $freeMB)) }
            } catch {}
            if (-not (Test-Path -LiteralPath (Join-Path $S.Letter 'EFI\Microsoft\Boot\bootmgfw.efi'))) { $ok = $false; Add-Dx $Dx 'Error' (J 'Windows のブートマネージャー（bootmgfw.efi）がありません' 'Windows 부팅 관리자（bootmgfw.efi）가 없습니다') 'boot' }
            if (-not (Test-Path -LiteralPath (Join-Path $S.Letter 'EFI\Boot\bootx64.efi'))) { Add-Dx $Dx 'Warn' (J '予備の起動ファイル（EFI\Boot\bootx64.efi）がありません。機種によってはこれが無いと起動しません' '예비 부팅 파일（EFI\Boot\bootx64.efi）이 없습니다. 기종에 따라 이 파일이 없으면 부팅되지 않습니다') 'boot' }
        } else {
            if (-not (Test-Path -LiteralPath (Join-Path $S.Letter 'bootmgr'))) { $ok = $false; Add-Dx $Dx 'Error' (J 'ブートマネージャー（bootmgr）がありません' '부팅 관리자（bootmgr）가 없습니다') 'boot' }
            if (-not $S.Partition.IsActive) { $ok = $false; Add-Dx $Dx 'Error' (J '起動用のパーティションがアクティブになっていません' '부팅용 파티션이 활성 상태가 아닙니다') 'boot' }
        }
        $bcd = Get-BcdStorePath $S
        if (-not (Test-Path -LiteralPath $bcd)) {
            $ok = $false; Add-Dx $Dx 'Error' (J '起動の設定（BCD）がありません' '부팅 설정（BCD）이 없습니다') 'boot'
        } else {
            $out = @(& bcdedit.exe /store $bcd /enum '{default}' 2>&1)
            if ($LASTEXITCODE -ne 0) {
                $ok = $false; Add-Dx $Dx 'Error' (J '起動の設定（BCD）が壊れていて読めません' '부팅 설정（BCD）이 손상되어 읽을 수 없습니다') 'boot'
            } else {
                $txt = ($out | ForEach-Object { [string]$_ }) -join "`n"
                $want = 'partition=' + $T.Letter
                foreach ($el in @('device', 'osdevice')) {
                    if ($txt -match ('(?m)^' + $el + '\s+(\S.*)$')) {
                        $val = $Matches[1].Trim()
                        if ($val -notlike "$want*") { $ok = $false; Add-Dx $Dx 'Error' (J ('起動の設定の {0} が、この Windows（{1}）ではなく「{2}」を指しています' -f $el, $T.Letter, $val) ('부팅 설정의 {0}이 이 Windows（{1}）가 아니라「{2}」를 가리킵니다' -f $el, $T.Letter, $val)) 'boot' }
                    } else { $ok = $false; Add-Dx $Dx 'Error' (J ('起動の設定に {0} がありません' -f $el) ('부팅 설정에 {0}이 없습니다' -f $el)) 'boot' }
                }
                $wl = if ($S.Firmware -eq 'UEFI') { 'winload.efi' } else { 'winload.exe' }
                if ($txt -match '(?m)^path\s+(\S.*)$') {
                    $pth = $Matches[1].Trim()
                    if ($pth -notmatch [regex]::Escape($wl) -or -not (Test-Path -LiteralPath (Join-Path $T.Letter $pth.TrimStart('\')))) { $ok = $false; Add-Dx $Dx 'Error' (J ('起動の設定の読み込み先（{0}）が、この PC の方式（{1}）に合わないか、ファイルがありません' -f $pth, $wl) ('부팅 설정의 로더（{0}）가 이 PC 방식（{1}）과 맞지 않거나 파일이 없습니다' -f $pth, $wl)) 'boot' }
                }
                if ($txt -match '(?m)^safeboot\s') { $ok = $false; Add-Dx $Dx 'Warn' (J 'セーフモードで起動する設定のまま（これで毎回セーフモードになることがある）' '안전 모드 부팅 설정이 남아 있음（매번 안전 모드로 부팅될 수 있음）') 'boot' }
                if ($txt -match '(?m)^recoveryenabled\s+No') { Add-Dx $Dx 'Info' (J '自動修復は止めてある（recoveryenabled No）' '자동 복구가 꺼져 있음（recoveryenabled No）') }
            }
        }
        if ($ok) { Add-Dx $Dx 'OK' (J '起動の設定：問題なし' '부팅 설정：문제 없음') }
    } finally { Dismount-SystemPartition $S }
    return $ok
}

function Invoke-Diagnose($T) {
    Clear-PcrHives   # 前の作業で外れなかったレジストリが残っていると「壊れている」と誤判定する
    $dx = New-Dx
    $cfg = Join-Path $T.Letter 'Windows\System32\config'
    $lastRun = $null
    try { $lastRun = (Get-Item -LiteralPath (Join-Path $cfg 'SYSTEM') -Force -ErrorAction Stop).LastWriteTime } catch {}

    # ---- PC ----
    Add-DxSec $dx (J 'PC' 'PC')
    try {
        $cs = Get-CimInstance Win32_ComputerSystem -ErrorAction Stop
        $bios = Get-CimInstance Win32_BIOS -ErrorAction SilentlyContinue
        $dx.Pc = '{0} {1}  ／ RAM {2}GB' -f $cs.Manufacturer, $cs.Model, [Math]::Round($cs.TotalPhysicalMemory / 1GB)
        Add-Dx $dx 'Info' ('{0} {1}  ／ RAM {2}GB ／ BIOS {3}（{4}）' -f $cs.Manufacturer, $cs.Model, [Math]::Round($cs.TotalPhysicalMemory / 1GB), $bios.SMBIOSBIOSVersion, $(if ($bios.ReleaseDate) { ([datetime]$bios.ReleaseDate).ToString('yyyy/MM/dd') } else { '-' }))
    } catch {}
    Add-Dx $dx 'Info' ('Windows：{0} {1}' -f $T.Product, $T.Build)
    $dx.Pc = (($dx.Pc, ('{0} {1}' -f $T.Product, $T.Build)) | Where-Object { $_ }) -join '  ／ '
    if ($lastRun) { Add-Dx $dx 'Info' (J ('最後に Windows が動いた日時（目安）：{0}' -f $lastRun.ToString('yyyy/MM/dd HH:mm')) ('마지막으로 Windows가 동작한 시각（참고）：{0}' -f $lastRun.ToString('yyyy/MM/dd HH:mm'))) }

    # ---- ディスク ----
    Add-DxSec $dx (J 'ディスク' '디스크')
    $disk = $null
    try { $wp = Get-Partition -DriveLetter $T.Letter.Substring(0, 1) -ErrorAction Stop; $disk = Get-Disk -Number $wp.DiskNumber -ErrorAction Stop } catch {}
    if ($disk) {
        Add-Dx $dx 'Info' ('{0}（{1}GB・{2}・{3}）' -f $disk.FriendlyName, [Math]::Round($disk.Size / 1GB), $disk.BusType, $disk.PartitionStyle)
        $pds = @(); try { $pds = @(Get-PhysicalDisk -ErrorAction Stop) } catch {}
        $pd = $pds | Where-Object { "$($_.DeviceId)" -eq "$($disk.Number)" } | Select-Object -First 1
        if ($pd) {
            if ("$($pd.HealthStatus)" -notmatch 'Healthy') { $dx.DiskBad = $true; Add-Dx $dx 'Error' (J ('ディスクの状態が「{0}」です（故障の疑い）' -f $pd.HealthStatus) ('디스크 상태가「{0}」입니다（고장 의심）' -f $pd.HealthStatus)) }
            try {
                $rc = $pd | Get-StorageReliabilityCounter -ErrorAction Stop
                if ($null -ne $rc.ReadErrorsUncorrected -and [int64]$rc.ReadErrorsUncorrected -gt 0) { $dx.DiskBad = $true; Add-Dx $dx 'Error' (J ('直せない読み込みエラーが {0} 回記録されています（故障の疑い）' -f $rc.ReadErrorsUncorrected) ('수정 불가 읽기 오류가 {0}회 기록되어 있습니다（고장 의심）' -f $rc.ReadErrorsUncorrected)) }
                if ($null -ne $rc.Wear) {
                    if ([int]$rc.Wear -ge 90) { $dx.DiskBad = $true; Add-Dx $dx 'Error' (J ('SSD の寿命をほぼ使い切っています（消耗 {0}%）' -f $rc.Wear) ('SSD 수명을 거의 다 썼습니다（소모 {0}%）' -f $rc.Wear)) }
                    elseif ([int]$rc.Wear -ge 70) { Add-Dx $dx 'Warn' (J ('SSD の消耗が進んでいます（{0}%）' -f $rc.Wear) ('SSD 소모가 진행되었습니다（{0}%）' -f $rc.Wear)) }
                }
                if ($null -ne $rc.Temperature -and [int]$rc.Temperature -ge 70) { Add-Dx $dx 'Warn' (J ('ディスクの温度が高い（{0}℃）' -f $rc.Temperature) ('디스크 온도가 높음（{0}℃）' -f $rc.Temperature)) }
            } catch {}
        }
        try {
            $bad = @(Get-CimInstance -Namespace 'root\wmi' -ClassName MSStorageDriver_FailurePredictStatus -ErrorAction Stop | Where-Object { $_.PredictFailure })
            if ($bad.Count) {
                if ($pds.Count -le 1) { $dx.DiskBad = $true; Add-Dx $dx 'Error' (J 'SMART がディスクの故障を予告しています' 'SMART가 디스크 고장을 예고하고 있습니다') }
                else { Add-Dx $dx 'Warn' (J 'SMART が故障を予告しているディスクがあります（どのディスクかは「ディスクの健康状態を見る」で確認）' 'SMART가 고장을 예고하는 디스크가 있습니다（「디스크 건강 상태 보기」로 확인）') }
            }
        } catch {}
        if (-not $dx.DiskBad) { Add-Dx $dx 'OK' (J 'ディスクの健康状態：大きな問題なし' '디스크 건강 상태：큰 문제 없음') }
    }
    if ($dx.DiskBad) { Add-DxHuman $dx (J 'ディスクが壊れかけています。修復より先に「データを退避する」をして、ディスクの交換を考えてください。' '디스크가 고장 나고 있습니다. 복구보다 먼저「데이터 백업」을 하고 디스크 교체를 검토하세요.') }
    $dirty = (& fsutil.exe dirty query $T.Letter 2>&1 | Out-String)
    if ($dirty -match 'NOT Dirty|ダーティではありません|더티 상태가 아닙니다') { }
    elseif ($dirty -match 'Dirty|ダーティ|더티') { Add-Dx $dx 'Warn' (J 'ファイルシステムに「チェックが必要」の印（ダーティ）が付いています' '파일 시스템에「검사 필요」표시（더티）가 있습니다') 'chkdsk' }
    try {
        $di = New-Object System.IO.DriveInfo($T.Letter)
        $freeGB = [Math]::Round($di.AvailableFreeSpace / 1GB, 1)
        if ($freeGB -lt 2) { Add-Dx $dx 'Error' (J ('{0} の空きが {1}GB しかありません（更新や起動に失敗する）' -f $T.Letter, $freeGB) ('{0}의 여유 공간이 {1}GB뿐입니다（업데이트・부팅 실패）' -f $T.Letter, $freeGB)) 'freespace' }
        elseif ($freeGB -lt 10) { Add-Dx $dx 'Warn' (J ('{0} の空きが少ない（{1}GB）' -f $T.Letter, $freeGB) ('{0}의 여유 공간이 적음（{1}GB）' -f $T.Letter, $freeGB)) 'freespace' }
        else { Add-Dx $dx 'OK' (J ('{0} の空き：{1}GB' -f $T.Letter, $freeGB) ('{0} 여유 공간：{1}GB' -f $T.Letter, $freeGB)) }
    } catch {}

    # ---- 起動の設定 ----
    Add-DxSec $dx (J '起動の設定' '부팅 설정')
    [void](Test-BootConfig $T $dx)

    # ---- Windows の状態 ----
    Add-DxSec $dx (J 'Windows の状態' 'Windows 상태')
    if (Test-Hibernated $T) { Add-Dx $dx 'Warn' (J '休止状態（高速スタートアップ）のまま止まっています。このまま直しても、次の起動で休止状態から戻ると直した内容が消えることがあります' '최대 절전（빠른 시작）상태로 멈춰 있습니다. 이대로 복구해도 다음 부팅 때 최대 절전에서 복귀하면 복구 내용이 사라질 수 있습니다') 'hiber' }
    $wl = if ((Get-TargetFirmware $T) -eq 'UEFI') { 'winload.efi' } else { 'winload.exe' }
    $missing = @()
    foreach ($f in @("System32\$wl", 'System32\ntoskrnl.exe', 'System32\hal.dll', 'System32\ci.dll', 'System32\smss.exe', 'System32\csrss.exe', 'System32\wininit.exe', 'System32\winlogon.exe', 'System32\services.exe', 'System32\lsass.exe', 'System32\drivers\ntfs.sys', 'System32\drivers\disk.sys', 'System32\drivers\classpnp.sys', 'System32\drivers\volmgr.sys', 'System32\drivers\partmgr.sys')) {
        $p = Join-Path $T.Letter ('Windows\' + $f)
        try { if (-not (Test-Path -LiteralPath $p) -or (Get-Item -LiteralPath $p -Force).Length -eq 0) { $missing += $f } } catch { $missing += $f }
    }
    if ($missing.Count) { Add-Dx $dx 'Error' (J ('起動に必要なファイルが無い／壊れている：{0}' -f ($missing -join '、')) ('부팅에 필요한 파일이 없음／손상：{0}' -f ($missing -join ', '))) 'sfc' }
    else { Add-Dx $dx 'OK' (J '起動に必要な主なファイル：そろっている' '부팅에 필요한 주요 파일：모두 있음') }

    # レジストリ（読み込めるか）
    $back = Join-Path $cfg 'RegBack'
    $dx.RegUsable = ((Test-Path -LiteralPath (Join-Path $back 'SYSTEM')) -and ((Get-Item -LiteralPath (Join-Path $back 'SYSTEM') -Force -ErrorAction SilentlyContinue).Length -gt 0))
    $badHive = @()
    foreach ($h in @('SYSTEM', 'SOFTWARE', 'SAM', 'SECURITY', 'DEFAULT')) {
        $hp = Join-Path $cfg $h
        if (-not (Test-Path -LiteralPath $hp) -or (Get-Item -LiteralPath $hp -Force).Length -eq 0) { $badHive += $h; continue }
        & reg.exe load 'HKLM\PCR_DX' $hp 2>$null | Out-Null
        if ($LASTEXITCODE -ne 0) { $badHive += $h } else { & reg.exe unload 'HKLM\PCR_DX' 2>$null | Out-Null }
    }
    if ($badHive.Count) {
        if ($dx.RegUsable) { Add-Dx $dx 'Error' (J ('レジストリが読めません：{0}' -f ($badHive -join '、')) ('레지스트리를 읽을 수 없습니다：{0}' -f ($badHive -join ', '))) 'regfix' }
        else {
            Add-Dx $dx 'Error' (J ('レジストリが読めません：{0}（バックアップ RegBack が空なので自動では戻せません）' -f ($badHive -join '、')) ('레지스트리를 읽을 수 없습니다：{0}（백업 RegBack이 비어 있어 자동으로 되돌릴 수 없습니다）' -f ($badHive -join ', ')))
            Add-DxHuman $dx (J 'レジストリが壊れていてバックアップもありません。Windows RE の「システムの復元」か、データを退避してから初期化・再インストールを考えてください。' '레지스트리가 손상되었고 백업도 없습니다. Windows RE의「시스템 복원」또는 데이터 백업 후 초기화・재설치를 검토하세요.')
        }
    } else { Add-Dx $dx 'OK' (J 'レジストリ：読み込める' '레지스트리：읽기 가능') }

    # SYSTEM の中身：ストレージドライバー・ディスクのフィルター・高速スタートアップ
    if ($badHive -notcontains 'SYSTEM') {
        & reg.exe load 'HKLM\PCR_DXS' (Join-Path $cfg 'SYSTEM') 2>$null | Out-Null
        if ($LASTEXITCODE -eq 0) {
            try {
                $cur = 1; try { $cur = [int](Get-ItemProperty -LiteralPath 'HKLM:\PCR_DXS\Select' -ErrorAction Stop).Current } catch {}
                $csk = 'HKLM:\PCR_DXS\ControlSet{0:D3}' -f $cur
                $svc = Join-Path $csk 'Services'
                # ストレージドライバー：WinPE から見えている接続の種類に合うドライバーが、起動時に読み込まれる設定か
                $need = switch ("$($disk.BusType)") { 'SATA' { 'storahci' } 'NVMe' { 'stornvme' } default { '' } }
                if ($need) {
                    $st = $null; try { $st = [int](Get-ItemProperty -LiteralPath (Join-Path $svc $need) -ErrorAction Stop).Start } catch {}
                    $ov = Test-Path -LiteralPath (Join-Path $svc "$need\StartOverride")
                    if ($null -ne $st -and ($st -ne 0 -or $ov)) {
                        $dx.StorFix = @($need)
                        Add-Dx $dx 'Error' (J ('ディスクは {0} でつながっているのに、Windows はそのドライバー（{1}）を起動時に読み込まない設定です。BIOS の SATA モード（RAID／Intel RST ⇔ AHCI）が変わったときの「INACCESSIBLE_BOOT_DEVICE」の原因です' -f $disk.BusType, $need) ('디스크는 {0}로 연결되어 있는데 Windows가 해당 드라이버（{1}）를 부팅 시 로드하지 않는 설정입니다. BIOS SATA 모드（RAID／Intel RST ⇔ AHCI）변경 시「INACCESSIBLE_BOOT_DEVICE」의 원인입니다' -f $disk.BusType, $need)) 'stordrv'
                        Add-DxHuman $dx (J 'BIOS の SATA モードが変わっていないかも確認してください（元が RAID／Intel RST なら、BIOS を元に戻すだけで起動することもあります）。' 'BIOS SATA 모드가 바뀌지 않았는지도 확인하세요（원래 RAID／Intel RST라면 BIOS를 되돌리기만 해도 부팅될 수 있습니다）.')
                    } elseif ($null -ne $st) { Add-Dx $dx 'OK' (J ('ストレージドライバー（{0}）：起動時に読み込む設定' -f $need) ('스토리지 드라이버（{0}）：부팅 시 로드 설정' -f $need)) }
                }
                # ディスク・ボリュームのフィルター：無いドライバーが登録されていると起動できない（INACCESSIBLE_BOOT_DEVICE）
                $classes = @{
                    '{4d36e967-e325-11ce-bfc1-08002be10318}' = J 'ディスク' '디스크'
                    '{71a27cdd-812a-11d0-bec7-08002be2092f}' = J 'ボリューム' '볼륨'
                    '{4d36e96a-e325-11ce-bfc1-08002be10318}' = J 'ディスクコントローラー' '디스크 컨트롤러'
                    '{4d36e97b-e325-11ce-bfc1-08002be10318}' = J 'ストレージコントローラー' '스토리지 컨트롤러'
                    '{533c5b84-ec70-11d2-9505-00c04f79deaf}' = J 'ボリュームのスナップショット' '볼륨 스냅샷'
                }
                $ff = @()
                foreach ($g in $classes.Keys) {
                    $ck = Join-Path $csk "Control\Class\$g"
                    $props = Get-ItemProperty -LiteralPath $ck -ErrorAction SilentlyContinue
                    if (-not $props) { continue }
                    foreach ($vn in @('UpperFilters', 'LowerFilters')) {
                        foreach ($fn in @($props.$vn)) {
                            if (-not $fn) { continue }
                            $sk = Join-Path $svc $fn
                            $okf = $false
                            if (Test-Path -LiteralPath $sk) {
                                $ip = (Get-ItemProperty -LiteralPath $sk -ErrorAction SilentlyContinue).ImagePath
                                $okf = Test-Path -LiteralPath (Get-OfflineImageFile $T.Letter $ip $fn)
                            }
                            if (-not $okf) {
                                $ff += @{ Class = $g; Value = $vn; Name = $fn }
                                Add-Dx $dx 'Error' (J ('{0}のフィルター（{1}）に、無いドライバー「{2}」が登録されています（ソフトを消したときの残り。起動できなくなる原因）' -f $classes[$g], $vn, $fn) ('{0} 필터（{1}）에 없는 드라이버「{2}」가 등록되어 있습니다（프로그램 삭제 후 남은 것. 부팅 실패 원인）' -f $classes[$g], $vn, $fn)) 'filters'
                            }
                        }
                    }
                }
                $dx.FilterFix = $ff
                if (-not $ff.Count) { Add-Dx $dx 'OK' (J 'ディスクのフィルタードライバー：問題なし' '디스크 필터 드라이버：문제 없음') }
                # 起動時に読み込むドライバーのうち、ファイルが無いもの
                $lost = @()
                foreach ($k in @(Get-ChildItem -LiteralPath $svc -ErrorAction SilentlyContinue)) {
                    try {
                        $sv = $k.GetValue('Start'); $ty = $k.GetValue('Type')
                        if ($null -ne $sv -and [int]$sv -eq 0 -and $null -ne $ty -and ([int]$ty -band 3)) {
                            if (-not (Test-Path -LiteralPath (Get-OfflineImageFile $T.Letter $k.GetValue('ImagePath') $k.PSChildName))) { $lost += $k.PSChildName }
                        }
                    } catch {} finally { $k.Close() }
                }
                if ($lost.Count) { Add-Dx $dx 'Warn' (J ('起動時に読み込む設定なのにファイルが無いドライバー：{0}' -f (($lost | Select-Object -First 10) -join '、')) ('부팅 시 로드 설정인데 파일이 없는 드라이버：{0}' -f (($lost | Select-Object -First 10) -join ', '))) }
                $hb = (Get-ItemProperty -LiteralPath (Join-Path $csk 'Control\Session Manager\Power') -ErrorAction SilentlyContinue).HiberbootEnabled
                if ($hb -eq 1) { Add-Dx $dx 'Info' (J '高速スタートアップ：オン' '빠른 시작：켜짐') }
            } catch {} finally {
                [gc]::Collect(); [gc]::WaitForPendingFinalizers()
                & reg.exe unload 'HKLM\PCR_DXS' 2>$null | Out-Null
            }
        }
    }

    # ---- Windows Update（v2.3.0） ----
    Test-WindowsUpdateState $T $dx

    # ---- 最近の出来事 ----
    Add-DxSec $dx (J '不具合の手がかり' '문제 단서')
    $bcs = @(Get-RecentBugChecks $T 3)
    if ($bcs.Count) {
        foreach ($bc in $bcs) {
            if ($null -eq $bc.Code) { Add-Dx $dx 'Warn' (J ('ブルースクリーンの記録：{0}（{1}）' -f $bc.When, $bc.File) ('블루스크린 기록：{0}（{1}）' -f $bc.When, $bc.File)); continue }
            $key = ConvertTo-BugKey $bc.Code
            $hex = '0x{0:X8}' -f [uint32]$bc.Code
            $adv = $script:BugAdvice[$key]
            $why = if ($adv) { J $adv.Ja $adv.Ko } else { J '（原因の目安なし）' '（원인 정보 없음）' }
            Add-Dx $dx 'Warn' (J ('ブルースクリーン {0}：{1} {2} … {3}' -f $bc.When, $hex, $bc.Name, $why) ('블루스크린 {0}：{1} {2} … {3}' -f $bc.When, $hex, $bc.Name, $why))
            if ($adv) { foreach ($fx in $adv.Fix) { Add-DxRec $dx $fx (J ('停止コード {0}' -f $hex) ('정지 코드 {0}' -f $hex)) } }
            if ($key -eq 0x124) { Add-DxHuman $dx (J 'ハードウェアのエラー（0x124）が出ています。メモリ診断・CPU と電源の温度・電源ユニットを確認してください。' '하드웨어 오류（0x124）가 있습니다. 메모리 진단・CPU와 전원 온도・파워를 확인하세요.') }
        }
    } else { Add-Dx $dx 'Info' (J 'ブルースクリーンの記録（ミニダンプ）はありません' '블루스크린 기록（미니덤프）이 없습니다') }
    $srt = Join-Path $T.Letter 'Windows\System32\LogFiles\Srt\SrtTrail.txt'
    if (Test-Path -LiteralPath $srt) {
        try {
            $sl = [System.IO.File]::ReadAllLines($srt)
            $hits = @($sl | Where-Object { $_ -match 'Root cause|根本原因|근본 원인|Repair action|修復操作|복구 작업' } | Select-Object -Last 4)
            if ($hits.Count) {
                Add-Dx $dx 'Info' (J ('Windows の自動修復の記録（{0}）：' -f (Get-Item -LiteralPath $srt -Force).LastWriteTime.ToString('yyyy/MM/dd HH:mm')) ('Windows 자동 복구 기록（{0}）：' -f (Get-Item -LiteralPath $srt -Force).LastWriteTime.ToString('yyyy/MM/dd HH:mm')))
                foreach ($h in $hits) { Write-Act ('  ' + $h.Trim()) 'Out'; [void]$dx.Findings.Add('  ' + $h.Trim()) }
                $all = $hits -join ' '
                if ($all -match '(?i)boot|ブート|부팅') { Add-DxRec $dx 'boot' (J '自動修復の記録' '자동 복구 기록') }
                if ($all -match '(?i)patch|update|更新|패치|업데이트') { Add-DxRec $dx 'wufix' (J '自動修復の記録（更新）' '자동 복구 기록（업데이트）'); Add-DxRec $dx 'removepkg' (J '自動修復の記録（更新）' '자동 복구 기록（업데이트）') }
                if ($all -match '(?i)driver|ドライバー|드라이버') { Add-DxRec $dx 'driver' (J '自動修復の記録（ドライバー）' '자동 복구 기록（드라이버）') }
                if ($all -match '(?i)disk|file system|ディスク|ファイル システム|디스크|파일 시스템') { Add-DxRec $dx 'chkdsk' (J '自動修復の記録（ディスク）' '자동 복구 기록（디스크）') }
            }
        } catch {}
    }
    if ($lastRun) {
        $mum = @(Get-ChildItem -LiteralPath (Join-Path $T.Letter 'Windows\servicing\Packages') -Filter '*.mum' -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 1)
        if ($mum.Count -and ($lastRun - $mum[0].LastWriteTime).TotalDays -le 3) { Add-Dx $dx 'Warn' (J ('不具合の直前（{0}）に更新プログラムが入っています' -f $mum[0].LastWriteTime.ToString('yyyy/MM/dd')) ('문제 직전（{0}）에 업데이트가 설치되었습니다' -f $mum[0].LastWriteTime.ToString('yyyy/MM/dd'))) 'removepkg' }
        $inf = @(Get-ChildItem -LiteralPath (Join-Path $T.Letter 'Windows\INF') -Filter 'oem*.inf' -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 1)
        if ($inf.Count -and ($lastRun - $inf[0].LastWriteTime).TotalDays -le 3) { Add-Dx $dx 'Warn' (J ('不具合の直前（{0}）にドライバーが入っています' -f $inf[0].LastWriteTime.ToString('yyyy/MM/dd')) ('문제 직전（{0}）에 드라이버가 설치되었습니다' -f $inf[0].LastWriteTime.ToString('yyyy/MM/dd'))) 'driver' }
    }
    # イベントログ（読めれば）
    $evtx = Join-Path $T.Letter 'Windows\System32\winevt\Logs\System.evtx'
    if (Test-Path -LiteralPath $evtx) {
        try {
            $xp = "*[System[Provider[@Name='disk' or @Name='Ntfs' or @Name='Microsoft-Windows-Ntfs' or @Name='Microsoft-Windows-Kernel-Power' or @Name='Microsoft-Windows-WHEA-Logger' or @Name='Service Control Manager' or @Name='storahci' or @Name='stornvme' or @Name='Microsoft-Windows-StorPort' or @Name='iaStorA' or @Name='iaStorAC' or @Name='Microsoft-Windows-WER-SystemErrorReporting'] and (Level=1 or Level=2 or Level=3)]]"
            $ev = @(Get-WinEvent -Path $evtx -FilterXPath $xp -MaxEvents 2000 -ErrorAction Stop)
            if ($lastRun) { $since = $lastRun.AddDays(-14); $ev = @($ev | Where-Object { $_.TimeCreated -ge $since }) }
            $cnt = { param($cond) @($ev | Where-Object $cond).Count }
            $nDisk = & $cnt { $_.ProviderName -eq 'disk' -and $_.Id -in 7, 51, 153, 154 }
            $nNtfs = & $cnt { $_.ProviderName -match 'Ntfs' -and $_.Id -in 55, 98, 130, 137 -and $_.Level -le 2 }
            $nPow = & $cnt { $_.ProviderName -eq 'Microsoft-Windows-Kernel-Power' -and $_.Id -eq 41 }
            $nWhea = & $cnt { $_.ProviderName -eq 'Microsoft-Windows-WHEA-Logger' }
            $nStor = & $cnt { $_.ProviderName -match 'storahci|stornvme|StorPort|iaStor' -and $_.Level -le 2 }
            $nBsod = & $cnt { $_.ProviderName -eq 'Microsoft-Windows-WER-SystemErrorReporting' -and $_.Id -eq 1001 }
            Add-Dx $dx 'Info' (J ('イベントログ（直近 2 週間）を確認：{0} 件' -f $ev.Count) ('이벤트 로그（최근 2주）확인：{0}건' -f $ev.Count))
            if ($nDisk) { Add-Dx $dx 'Warn' (J ('ディスクの読み書きエラーが {0} 件（不良セクター・ケーブル・寿命）' -f $nDisk) ('디스크 읽기/쓰기 오류 {0}건（불량 섹터・케이블・수명）' -f $nDisk)) 'chkdsk'; Add-DxHuman $dx (J 'イベントログにディスクのエラーが出ています。ディスクの交換やケーブルの差し直しも考えてください。' '이벤트 로그에 디스크 오류가 있습니다. 디스크 교체나 케이블 재연결도 검토하세요.') }
            if ($nNtfs) { Add-Dx $dx 'Warn' (J ('ファイルシステムの破損の記録が {0} 件' -f $nNtfs) ('파일 시스템 손상 기록 {0}건' -f $nNtfs)) 'chkdsk' }
            if ($nStor) { Add-Dx $dx 'Warn' (J ('ストレージの通信エラーが {0} 件（SSD・ケーブル・ドライバー）' -f $nStor) ('스토리지 통신 오류 {0}건（SSD・케이블・드라이버）' -f $nStor)) 'chkdsk' }
            if ($nPow) { Add-Dx $dx 'Warn' (J ('予期しない電源断が {0} 回（電源・バッテリー・熱・強制終了）' -f $nPow) ('예기치 않은 전원 차단 {0}회（전원・배터리・발열・강제 종료）' -f $nPow)); if ($nPow -ge 3) { Add-DxHuman $dx (J '予期しない電源断が何度もあります。電源アダプター・バッテリー・内部のほこり（熱）を確認してください。' '예기치 않은 전원 차단이 여러 번 있습니다. 전원 어댑터・배터리・내부 먼지（발열）를 확인하세요.') } }
            if ($nWhea) { Add-Dx $dx 'Warn' (J ('ハードウェアのエラー（WHEA）が {0} 件' -f $nWhea) ('하드웨어 오류（WHEA）{0}건' -f $nWhea)) 'memtest'; Add-DxHuman $dx (J 'ハードウェアのエラー（WHEA）が出ています。メモリ診断・温度・電源を確認してください。' '하드웨어 오류（WHEA）가 있습니다. 메모리 진단・온도・전원을 확인하세요.') }
            if ($nBsod) { Add-Dx $dx 'Info' (J ('ブルースクリーンの記録が {0} 回' -f $nBsod) ('블루스크린 기록 {0}회' -f $nBsod)) }
            $scm = @($ev | Where-Object { $_.ProviderName -eq 'Service Control Manager' -and $_.Id -eq 7026 } | Select-Object -First 1)
            if ($scm.Count) { try { Add-Dx $dx 'Info' (J ('起動時に読み込めなかったドライバー：{0}' -f (($scm[0].Properties[0].Value -split "`r?`n" | Where-Object { $_.Trim() }) -join '、')) ('부팅 시 로드하지 못한 드라이버：{0}' -f (($scm[0].Properties[0].Value -split "`r?`n" | Where-Object { $_.Trim() }) -join ', '))) } catch {} }
        } catch { Add-Dx $dx 'Info' (J 'イベントログは読めませんでした（この WinPE では読めないことがあります）' '이벤트 로그를 읽을 수 없습니다（이 WinPE에서는 읽지 못할 수 있습니다）') }
    }

    # ---- まとめ ----
    # 起動しない修理で基本になる 2 つは、いつもおすすめに入れる
    Add-DxRec $dx 'boot' (J '起動しないときの基本' '부팅 안 될 때의 기본')
    if (-not $dx.DiskBad) { Add-DxRec $dx 'chkdsk' (J '念のため（ファイルシステムの傷を直す）' '만약을 위해（파일 시스템 손상 복구）') }
    if ($dx.Err -eq 0 -and -not $dx.Rec.ContainsKey('sfc')) { Add-DxRec $dx 'sfc' (J 'はっきりした原因が見つからないので、システムファイルも確かめる' '명확한 원인이 없어 시스템 파일도 확인') }
    if ($dx.DiskBad) { foreach ($k in @('chkdsk', 'sfc')) { if ($dx.Rec.ContainsKey($k)) { $dx.Rec.Remove($k) } } }
    Add-DxSec $dx (J 'まとめ' '요약')
    Add-Dx $dx $(if ($dx.Err) { 'Error' } elseif ($dx.Warn) { 'Warn' } else { 'OK' }) (J ('エラー {0} 件・注意 {1} 件' -f $dx.Err, $dx.Warn) ('오류 {0}건・주의 {1}건' -f $dx.Err, $dx.Warn))
    $recs = @($script:FixOrder | Where-Object { $dx.Rec.ContainsKey($_) } | ForEach-Object { Get-FixName $_ })
    if ($recs.Count) { Write-Act ((J 'おすすめの修復：' '권장 복구：') + ($recs -join ' → ')) 'Info' }
    foreach ($h in $dx.Human) { Write-Act ((J '人が確認すること：' '사람이 확인할 것：') + $h) 'Warn' }
    return $dx
}

function Show-RepairPlan($Dx) {
    $d = New-Object System.Windows.Forms.Form
    $d.Text = J 'おまかせ修復：やること' '자동 복구：할 일'
    $d.ClientSize = New-Object System.Drawing.Size(700, 640); $d.StartPosition = 'CenterParent'
    $d.Font = $script:UiFont; $d.MinimizeBox = $false; $d.MaximizeBox = $false; $d.FormBorderStyle = 'FixedDialog'
    $sum = New-Object System.Windows.Forms.Label
    $sum.Text = J ('調べた結果：エラー {0} 件・注意 {1} 件。原因に合う修復に印を付けました。くわしくは左のログか診断レポートを見てください。' -f $Dx.Err, $Dx.Warn) ('조사 결과：오류 {0}건・주의 {1}건. 원인에 맞는 복구에 표시했습니다. 자세한 내용은 왼쪽 로그나 진단 보고서를 보세요.' -f $Dx.Err, $Dx.Warn)
    $sum.SetBounds(16, 12, 668, 44)
    $d.Controls.Add($sum)
    $y0 = 60
    if ($Dx.DiskBad) {
        $wb = New-Object System.Windows.Forms.Label
        $wb.Text = J 'ディスクが壊れかけています。書き込みの多い修復（チェック・システムファイルの修復）は外しました。先に「データを退避する」をおすすめします。' '디스크가 고장 나고 있습니다. 쓰기가 많은 복구（검사・시스템 파일 복구）는 제외했습니다. 먼저「데이터 백업」을 권장합니다.'
        $wb.ForeColor = [System.Drawing.Color]::White; $wb.BackColor = [System.Drawing.Color]::Firebrick
        $wb.SetBounds(16, $y0, 668, 48); $d.Controls.Add($wb); $y0 += 56
    }
    $pn = New-Object System.Windows.Forms.Panel
    $pn.AutoScroll = $true; $pn.BorderStyle = 'FixedSingle'; $pn.SetBounds(16, $y0, 668, (580 - $y0))
    $d.Controls.Add($pn)
    $checks = @{}
    $y = 8
    $gray = [System.Drawing.Color]::DimGray
    foreach ($k in $script:FixOrder) {
        $rec = $Dx.Rec.ContainsKey($k)
        $cb = New-Object System.Windows.Forms.CheckBox
        $cb.Text = Get-FixName $k; $cb.Checked = $rec; $cb.SetBounds(8, $y, 620, 24)
        if ($rec) { $cb.Font = New-Object System.Drawing.Font($script:UiFont, [System.Drawing.FontStyle]::Bold) }
        $pn.Controls.Add($cb); $checks[$k] = $cb; $y += 24
        $why = if ($rec) { ($Dx.Rec[$k] | Select-Object -First 3) -join ' ／ ' } else { J '（今回は必要なさそう）' '（이번에는 필요 없어 보임）' }
        if ($why) {
            $lb = New-Object System.Windows.Forms.Label
            $lb.Text = $why; $lb.ForeColor = $gray; $lb.AutoSize = $false
            $h = [Math]::Max(20, $lb.GetPreferredSize((New-Object System.Drawing.Size(600, 0))).Height)
            $lb.MaximumSize = New-Object System.Drawing.Size(600, 0)
            $lb.SetBounds(30, $y, 600, $h)
            $pn.Controls.Add($lb); $y += $h
        }
        $y += 8
    }
    $ok = New-Object System.Windows.Forms.Button; $ok.Text = J 'この内容で直す' '이 내용으로 복구'; $ok.SetBounds(440, 592, 140, 36); $ok.DialogResult = 'OK'
    $cn = New-Object System.Windows.Forms.Button; $cn.Text = L 'cancel'; $cn.SetBounds(588, 592, 96, 36); $cn.DialogResult = 'Cancel'
    $d.Controls.AddRange(@($ok, $cn)); $d.AcceptButton = $ok; $d.CancelButton = $cn
    Set-FitToScreen $d
    $res = $d.ShowDialog($script:MainForm)
    $sel = @($script:FixOrder | Where-Object { $checks[$_].Checked })
    $d.Dispose()
    if ($res -ne [System.Windows.Forms.DialogResult]::OK) { return $null }
    return , $sel
}

# ----- 個別の修復 -----
function Invoke-FixHiber($T) {
    $h = Join-Path $T.Letter 'hiberfil.sys'
    try {
        if (Test-Path -LiteralPath $h) { Remove-Item -LiteralPath $h -Force -ErrorAction Stop }
        Write-Act (J '休止状態のファイル（hiberfil.sys）を消しました。次は普通に起動します' '최대 절전 파일（hiberfil.sys）을 삭제했습니다. 다음에는 일반 부팅합니다') 'OK'
    } catch { Write-Act ((J '消せませんでした：' '삭제하지 못했습니다：') + $_.Exception.Message) 'Error'; return 1 }
    # 高速スタートアップを切って、同じことが起きにくくする
    & reg.exe load 'HKLM\PCR_FX' (Join-Path $T.Letter 'Windows\System32\config\SYSTEM') 2>$null | Out-Null
    if ($LASTEXITCODE -eq 0) {
        try {
            $cur = 1; try { $cur = [int](Get-ItemProperty -LiteralPath 'HKLM:\PCR_FX\Select' -ErrorAction Stop).Current } catch {}
            Set-ItemProperty -LiteralPath ('HKLM:\PCR_FX\ControlSet{0:D3}\Control\Session Manager\Power' -f $cur) -Name 'HiberbootEnabled' -Value 0 -Type DWord -ErrorAction Stop
            Write-Act (J '高速スタートアップをオフにしました' '빠른 시작을 껐습니다') 'OK'
        } catch {} finally { [gc]::Collect(); [gc]::WaitForPendingFinalizers(); & reg.exe unload 'HKLM\PCR_FX' 2>$null | Out-Null }
    }
    Add-ActionRecord 'auto' '休止状態を解除・高速スタートアップをオフ'
    return 0
}

function Invoke-FixFilters($T, $Dx) {
    if (-not $Dx.FilterFix.Count) { return 0 }
    & reg.exe load 'HKLM\PCR_FX' (Join-Path $T.Letter 'Windows\System32\config\SYSTEM') 2>$null | Out-Null
    if ($LASTEXITCODE -ne 0) { Write-Act (J 'レジストリを読み込めませんでした' '레지스트리를 불러오지 못했습니다') 'Error'; return 1 }
    $done = @()
    try {
        $cur = 1; try { $cur = [int](Get-ItemProperty -LiteralPath 'HKLM:\PCR_FX\Select' -ErrorAction Stop).Current } catch {}
        foreach ($g in @($Dx.FilterFix | ForEach-Object { $_.Class } | Select-Object -Unique)) {
            $rk = 'HKLM\PCR_FX\ControlSet{0:D3}\Control\Class\{1}' -f $cur, $g
            & reg.exe export $rk (Join-Path $script:SessionDir ('class_{0}_before.reg' -f $g.Trim('{}'))) /y 2>$null | Out-Null
            $pk = 'HKLM:\PCR_FX\ControlSet{0:D3}\Control\Class\{1}' -f $cur, $g
            foreach ($vn in @('UpperFilters', 'LowerFilters')) {
                $rm = @($Dx.FilterFix | Where-Object { $_.Class -eq $g -and $_.Value -eq $vn } | ForEach-Object { $_.Name })
                if (-not $rm.Count) { continue }
                $now = @((Get-ItemProperty -LiteralPath $pk -ErrorAction SilentlyContinue).$vn)
                $keep = @($now | Where-Object { $_ -and $rm -notcontains $_ })
                if ($keep.Count) { Set-ItemProperty -LiteralPath $pk -Name $vn -Value ([string[]]$keep) -Type MultiString -ErrorAction Stop }
                else { Remove-ItemProperty -LiteralPath $pk -Name $vn -ErrorAction Stop }
                $done += $rm
                Write-Act (J ('{0} から外しました：{1}（元の設定は {2}）' -f $vn, ($rm -join '、'), $script:SessionDir) ('{0}에서 제거했습니다：{1}（원래 설정은 {2}）' -f $vn, ($rm -join ', '), $script:SessionDir)) 'OK'
            }
        }
    } catch { Write-Act ((J '書き換えに失敗：' '수정 실패：') + $_.Exception.Message) 'Error' } finally {
        [gc]::Collect(); [gc]::WaitForPendingFinalizers(); & reg.exe unload 'HKLM\PCR_FX' 2>$null | Out-Null
    }
    if ($done.Count) { Add-ActionRecord 'auto' ('無いフィルタードライバーの登録を外した：' + ($done -join '、')); return 0 }
    return 1
}

function Invoke-FixStorDrv($T, $Dx) {
    if (-not $Dx.StorFix.Count) { return 0 }
    & reg.exe load 'HKLM\PCR_FX' (Join-Path $T.Letter 'Windows\System32\config\SYSTEM') 2>$null | Out-Null
    if ($LASTEXITCODE -ne 0) { Write-Act (J 'レジストリを読み込めませんでした' '레지스트리를 불러오지 못했습니다') 'Error'; return 1 }
    $code = 1
    try {
        $cur = 1; try { $cur = [int](Get-ItemProperty -LiteralPath 'HKLM:\PCR_FX\Select' -ErrorAction Stop).Current } catch {}
        foreach ($n in $Dx.StorFix) {
            $rk = 'HKLM\PCR_FX\ControlSet{0:D3}\Services\{1}' -f $cur, $n
            & reg.exe export $rk (Join-Path $script:SessionDir ("service_{0}_before.reg" -f $n)) /y 2>$null | Out-Null
            $pk = 'HKLM:\PCR_FX\ControlSet{0:D3}\Services\{1}' -f $cur, $n
            Set-ItemProperty -LiteralPath $pk -Name 'Start' -Value 0 -Type DWord -ErrorAction Stop
            if (Test-Path -LiteralPath "$pk\StartOverride") { Remove-Item -LiteralPath "$pk\StartOverride" -Recurse -Force -ErrorAction Stop }
            Write-Act (J ('{0} を起動時に読み込むようにしました' -f $n) ('{0}를 부팅 시 로드하도록 설정했습니다' -f $n)) 'OK'
            Add-ActionRecord 'auto' ("$n を起動時に読み込む設定にした")
        }
        $code = 0
    } catch { Write-Act ((J '書き換えに失敗：' '수정 실패：') + $_.Exception.Message) 'Error' } finally {
        [gc]::Collect(); [gc]::WaitForPendingFinalizers(); & reg.exe unload 'HKLM\PCR_FX' 2>$null | Out-Null
    }
    return $code
}

function Invoke-LoopOff($T) {
    $S = Mount-SystemPartition $T
    if (-not $S) { Write-Act (L 's_sys_none') 'Warn'; return 1 }
    try {
        $bcd = Get-BcdStorePath $S
        [void](Invoke-Tool 'bcdedit.exe' ('/store "{0}" /set {{default}} recoveryenabled No' -f $bcd))
        [void](Invoke-Tool 'bcdedit.exe' ('/store "{0}" /set {{default}} bootstatuspolicy IgnoreAllFailures' -f $bcd))
        & bcdedit.exe /store $bcd /deletevalue '{default}' safeboot 2>$null | Out-Null
        Write-Act (L 'd_loop_off') 'OK'
        Add-ActionRecord 'bootloop' '自動修復ループを止めた'
        return 0
    } finally { Dismount-SystemPartition $S }
}

function Invoke-MemTest($T) {
    $S = Mount-SystemPartition $T
    if (-not $S) { Write-Act (L 's_sys_none') 'Warn'; return 1 }
    try {
        $bcd = Get-BcdStorePath $S
        & bcdedit.exe /store $bcd /enum '{memdiag}' 2>$null | Out-Null
        if ($LASTEXITCODE -ne 0) { Write-Act (J 'メモリ診断の項目がありません。先に「起動の仕組みを直す」をすると入ります' '메모리 진단 항목이 없습니다. 먼저「부팅 구성 복구」를 하면 추가됩니다') 'Warn'; return 1 }
        $code = Invoke-Tool 'bcdedit.exe' ('/store "{0}" /bootsequence {{memdiag}}' -f $bcd)
        if ($code -eq 0) {
            Write-Act (J '次の 1 回だけ、Windows の代わりにメモリ診断が起動します（10〜20 分）。「問題が検出されました」と出たらメモリの故障です' '다음 1회만 Windows 대신 메모리 진단이 실행됩니다（10〜20분）.「문제가 감지되었습니다」가 나오면 메모리 고장입니다') 'OK'
            Add-ActionRecord 'memtest' '次の起動でメモリ診断'
        }
        return $code
    } finally { Dismount-SystemPartition $S }
}

# ----- 調べるだけ -----
function Invoke-Scan($T) {
    $dx = Invoke-Diagnose $T
    Save-DxReport $T $dx
    Add-ActionRecord 'scan' ("エラー {0}・注意 {1}" -f $dx.Err, $dx.Warn)
    return 0
}

# ----- おまかせ修復：調べる → 計画 → 直す → 確かめる -----
function Invoke-AutoRepair($T) {
    $dx = Invoke-Diagnose $T
    $sel = Show-RepairPlan $dx
    if ($null -eq $sel -or $sel.Count -eq 0) { Save-DxReport $T $dx; Write-Act (J 'おまかせ修復をやめました（調べた結果は診断レポートに残っています）' '자동 복구를 취소했습니다（조사 결과는 진단 보고서에 있습니다）') 'Info'; return 0 }
    $results = [ordered]@{}
    $i = 0
    foreach ($k in $sel) {
        $i++
        Write-Act ('━━ {0}/{1}  {2} ━━' -f $i, $sel.Count, (Get-FixName $k)) 'Info'
        $code = 0
        try {
            $code = switch ($k) {
                'hiber'     { Invoke-FixHiber $T }
                'filters'   { Invoke-FixFilters $T $dx }
                'stordrv'   { Invoke-FixStorDrv $T $dx }
                'regfix'    { Invoke-RegistryRepair $T }
                'wufix'     { Invoke-WuFix $T $dx }
                'freespace' { Invoke-FreeSpace $T }
                'chkdsk'    { Invoke-DiskCheck $T $false }
                'boot'      { Invoke-RebuildBoot $T -NoAsk }
                'loopoff'   { Invoke-LoopOff $T }
                'sfc'       { Invoke-SystemFileRepair $T -NoAsk }
                'removepkg' { Invoke-RemoveUpdates $T }
                'driver'    { Invoke-DriverRemove $T }
                'memtest'   { Invoke-MemTest $T }
            }
        } catch { Write-Act ('エラー：' + $_.Exception.Message) 'Error'; $code = -1 }
        $code = @($code)[-1]; if ($null -eq $code) { $code = 0 }
        $results[$k] = [int]$code
    }
    Write-Act (J '■ 直ったか確かめています' '■ 복구되었는지 확인 중') 'Info'
    $v = New-Dx
    $bootOk = Test-BootConfig $T $v
    foreach ($k in $results.Keys) {
        $okk = ($results[$k] -eq 0)
        $line = '{0}：{1}' -f (Get-FixName $k), $(if ($okk) { J 'OK' 'OK' } else { (J 'うまくいかなかった（コード {0}）' '실패（코드 {0}）') -f $results[$k] })
        Write-Act $line $(if ($okk) { 'OK' } else { 'Warn' })
    }
    $bl = if ($bootOk) { J '起動の設定：問題なし。USB を抜いて再起動してみてください' '부팅 설정：문제 없음. USB를 빼고 재시작해 보세요' } else { J '起動の設定にまだ問題があります（上のログを確認）' '부팅 설정에 아직 문제가 있습니다（위 로그 확인）' }
    Write-Act $bl $(if ($bootOk) { 'OK' } else { 'Warn' })
    foreach ($h in $dx.Human) { Write-Act ((J '人が確認すること：' '사람이 확인할 것：') + $h) 'Warn' }
    Save-DxReport $T $dx $results $bl -ToTarget
    $ng = @($results.Keys | Where-Object { $results[$_] -ne 0 })
    Add-ActionRecord 'auto' ("診断 エラー{0}・注意{1}／実行：{2}{3}" -f $dx.Err, $dx.Warn, (($results.Keys | ForEach-Object { Get-FixName $_ }) -join '・'), $(if ($ng.Count) { "／失敗あり" } else { '' }))
    if ($ng.Count) { return $results[$ng[0]] }
    return 0
}

# =====================================================
# v2.3.0：Windows Update の失敗・HTML レポート・データ救出・共通の部品
# =====================================================

# 残ったまま読み込まれているレジストリ（HKLM\PCR_*）を外す。残っていると次の読み込みが失敗して「壊れている」と誤判定するため
function Clear-PcrHives {
    $names = @(Get-ChildItem -LiteralPath 'HKLM:\' -ErrorAction SilentlyContinue | Where-Object { $_.PSChildName -like 'PCR_*' } | ForEach-Object { $_.PSChildName })
    if (-not $names.Count) { return }
    [gc]::Collect(); [gc]::WaitForPendingFinalizers()
    foreach ($n in $names) { & reg.exe unload "HKLM\$n" 2>$null | Out-Null }
}

# 大きいログの最後の部分だけ読む（CBS.log は 100MB を超えることがある）
function Read-FileTail([string]$Path, [int]$Bytes = 1MB) {
    try {
        $fs = [System.IO.File]::Open($Path, 'Open', 'Read', 'ReadWrite')
        try {
            $len = $fs.Length; $n = [int][Math]::Min($len, $Bytes)
            [void]$fs.Seek($len - $n, 'Begin')
            $buf = New-Object byte[] $n
            [void]$fs.Read($buf, 0, $n)
        } finally { $fs.Close() }
        $enc = if ($n -ge 2 -and $buf[1] -eq 0) { [System.Text.Encoding]::Unicode } else { [System.Text.Encoding]::UTF8 }
        return ($enc.GetString($buf) -split "`r?`n")
    } catch { return @() }
}

# Windows Update・大型アップデートのエラーコードの意味と、効く修復
$script:WuCodes = @{
    '0x800F0922' = @{ Ja = '更新の取り付けに失敗（システム予約・回復パーティションの空き不足、.NET・ネットワーク）'; Ko = '업데이트 설치 실패（시스템 예약・복구 파티션 공간 부족, .NET・네트워크）'; Fix = @('wufix') }
    '0x800F081F' = @{ Ja = '修復の材料が見つからない（部品ストアの破損）'; Ko = '복구 재료를 찾을 수 없음（구성 요소 저장소 손상）'; Fix = @('sfc') }
    '0x80073712' = @{ Ja = '部品ストア（WinSxS）の破損'; Ko = '구성 요소 저장소（WinSxS）손상'; Fix = @('sfc', 'wufix') }
    '0x8007000D' = @{ Ja = '更新のデータが壊れている'; Ko = '업데이트 데이터 손상'; Fix = @('wufix', 'sfc') }
    '0x80070002' = @{ Ja = '更新に必要なファイルが無い'; Ko = '업데이트에 필요한 파일이 없음'; Fix = @('wufix') }
    '0x80070003' = @{ Ja = '更新に必要なフォルダーが無い'; Ko = '업데이트에 필요한 폴더가 없음'; Fix = @('wufix') }
    '0x80070070' = @{ Ja = 'ディスクの空き不足'; Ko = '디스크 공간 부족'; Fix = @('freespace') }
    '0x800F0831' = @{ Ja = '前提の更新が無い・部品ストアの不整合'; Ko = '선행 업데이트 없음・구성 요소 저장소 불일치'; Fix = @('wufix', 'sfc') }
    '0x80070005' = @{ Ja = 'アクセス拒否（権限・セキュリティソフト）'; Ko = '액세스 거부（권한・보안 프로그램）'; Fix = @('wufix') }
    '0x8024A105' = @{ Ja = 'Windows Update の部品の不具合'; Ko = 'Windows Update 구성 요소 문제'; Fix = @('wufix') }
    '0x80240034' = @{ Ja = '更新のダウンロードに失敗'; Ko = '업데이트 다운로드 실패'; Fix = @('wufix') }
    '0xC1900101' = @{ Ja = '大型アップデートがドライバーのせいで失敗して元に戻った'; Ko = '대형 업데이트가 드라이버 때문에 실패하여 되돌아감'; Fix = @('driver') }
    '0xC1900208' = @{ Ja = '大型アップデートを止める互換性のないソフトがある'; Ko = '대형 업데이트를 막는 호환되지 않는 프로그램이 있음'; Fix = @() }
    '0xC1900200' = @{ Ja = 'PC が大型アップデートの条件を満たしていない'; Ko = 'PC가 대형 업데이트 조건을 충족하지 않음'; Fix = @() }
    '0xC1900107' = @{ Ja = '前回の大型アップデートの片付けが終わっていない'; Ko = '이전 대형 업데이트 정리가 끝나지 않음'; Fix = @('freespace') }
}

function Find-WuErrorCodes([string[]]$Lines) {
    $h = @{}
    foreach ($l in $Lines) {
        if ($l -notmatch '(?i)error|fail|失敗') { continue }
        foreach ($m in [regex]::Matches($l, '0x[0-9A-Fa-f]{8}')) {
            $c = $m.Value.ToUpper().Replace('0X', '0x')
            if ($c -eq '0x00000000' -or $c -eq '0x00000001') { continue }
            $h[$c] = 1 + [int]$h[$c]
        }
    }
    return @($h.GetEnumerator() | Sort-Object Value -Descending)
}

# ----- 診断：Windows Update -----
function Test-WindowsUpdateState($T, $Dx) {
    Add-DxSec $Dx 'Windows Update'
    $found = $false
    if (Test-Path -LiteralPath (Join-Path $T.Letter 'Windows\WinSxS\pending.xml')) {
        $found = $true
        Add-Dx $Dx 'Warn' (J '途中で止まった更新があります（pending.xml）。「更新を構成できませんでした」のくり返しの原因になる' '중단된 업데이트가 있습니다（pending.xml）.「업데이트를 구성할 수 없습니다」반복의 원인') 'wufix'
    }
    # COMPONENTS の「処理中」の印（RevertPendingActions で取れないときの定番の原因）
    $comp = Join-Path $T.Letter 'Windows\System32\config\COMPONENTS'
    if (Test-Path -LiteralPath $comp) {
        & reg.exe load 'HKLM\PCR_DXC' $comp 2>$null | Out-Null
        if ($LASTEXITCODE -eq 0) {
            try {
                $p = Get-ItemProperty -LiteralPath 'HKLM:\PCR_DXC' -ErrorAction SilentlyContinue
                $flags = @(@('PendingXmlIdentifier', 'NextQueueEntryIndex', 'AdvancedInstallersNeedResolving') | Where-Object { $null -ne $p.$_ })
                if ($flags.Count) {
                    $found = $true; $Dx.CompFlags = $flags
                    Add-Dx $Dx 'Warn' (J ('更新の処理が途中のままの印が残っています（{0}）' -f ($flags -join '・')) ('업데이트 처리 중 표시가 남아 있습니다（{0}）' -f ($flags -join '・'))) 'wufix'
                }
            } catch {} finally { [gc]::Collect(); [gc]::WaitForPendingFinalizers(); & reg.exe unload 'HKLM\PCR_DXC' 2>$null | Out-Null }
        }
    }
    # CBS.log・setuperr.log のエラーコード
    # CBS.log には普段から出る無害なエラー（ファイルが無い 0x80070002 など）が多いので、更新の失敗に結びつくものだけ見る
    $cbsOnly = @('0x800F0922', '0x800F081F', '0x80073712', '0x8007000D', '0x800F0831', '0x80070070')
    $logs = @(
        @{ P = (Join-Path $T.Letter 'Windows\Logs\CBS\CBS.log'); N = 'CBS.log'; Only = $cbsOnly },
        @{ P = (Join-Path $T.Letter 'Windows\Panther\setuperr.log'); N = 'setuperr.log' },
        @{ P = (Join-Path $T.Letter '$WINDOWS.~BT\Sources\Panther\setuperr.log'); N = 'setuperr.log（大型アップデート）' }
    )
    foreach ($lg in $logs) {
        if (-not (Test-Path -LiteralPath $lg.P)) { continue }
        $codes = @(Find-WuErrorCodes (Read-FileTail $lg.P 1MB) | Where-Object { -not $lg.Only -or $lg.Only -contains $_.Key } | Select-Object -First 3)
        foreach ($c in $codes) {
            $w = $script:WuCodes[$c.Key]
            if (-not $w) { continue }   # 意味の分かるものだけ出す（CBS.log には無害なコードも多い）
            $found = $true
            Add-Dx $Dx 'Warn' (J ('{0} にエラー {1}（{2} 回）：{3}' -f $lg.N, $c.Key, $c.Value, $w.Ja) ('{0}에 오류 {1}（{2}회）：{3}' -f $lg.N, $c.Key, $c.Value, $w.Ko))
            foreach ($fx in $w.Fix) { Add-DxRec $Dx $fx (J ('エラー {0}' -f $c.Key) ('오류 {0}' -f $c.Key)) }
        }
    }
    $bt = Join-Path $T.Letter '$WINDOWS.~BT'
    if (Test-Path -LiteralPath $bt) {
        $d = (Get-Item -LiteralPath $bt -Force).LastWriteTime.ToString('yyyy/MM/dd')
        Add-Dx $Dx 'Info' (J ('大型アップデートの作業フォルダーが残っています（{0}）。失敗して元に戻ったときにも残る' -f $d) ('대형 업데이트 작업 폴더가 남아 있습니다（{0}）. 실패 후 되돌아갔을 때도 남음' -f $d))
    }
    if (-not $found) { Add-Dx $Dx 'OK' (J 'Windows Update：途中で止まった更新は見つからない' 'Windows Update：중단된 업데이트 없음') }
}

# ----- 修復：Windows Update の失敗を片付ける -----
function Invoke-WuFix($T, $Dx) {
    $done = @()
    # 1) 途中で止まった更新を取り消す
    $c = @(Invoke-RevertPending $T)[-1]
    if ($c -eq 0) { $done += '途中の更新の取り消し' }
    # 2) COMPONENTS の「処理中」の印を消す（1 で取れなかったときの定番の直し方）
    $comp = Join-Path $T.Letter 'Windows\System32\config\COMPONENTS'
    if (Test-Path -LiteralPath $comp) {
        & reg.exe load 'HKLM\PCR_FXC' $comp 2>$null | Out-Null
        if ($LASTEXITCODE -eq 0) {
            try {
                $p = Get-ItemProperty -LiteralPath 'HKLM:\PCR_FXC' -ErrorAction SilentlyContinue
                $rm = @()
                foreach ($n in @('PendingXmlIdentifier', 'NextQueueEntryIndex', 'AdvancedInstallersNeedResolving')) {
                    if ($null -ne $p.$n) {
                        $v = $p.$n; if ($v -is [byte[]]) { $v = [System.BitConverter]::ToString($v) }
                        Add-Content -LiteralPath (Join-Path $script:SessionDir 'components_before.txt') -Value ('{0} = {1}' -f $n, $v) -Encoding UTF8
                        Remove-ItemProperty -LiteralPath 'HKLM:\PCR_FXC' -Name $n -ErrorAction Stop
                        $rm += $n
                    }
                }
                if ($rm.Count) { $done += '処理中の印を削除'; Write-Act (J ('更新の処理中の印を消しました：{0}' -f ($rm -join '・')) ('업데이트 처리 중 표시를 삭제했습니다：{0}' -f ($rm -join '・'))) 'OK' }
            } catch { Write-Act ((J '印を消せませんでした：' '표시를 삭제하지 못했습니다：') + $_.Exception.Message) 'Warn' } finally {
                [gc]::Collect(); [gc]::WaitForPendingFinalizers(); & reg.exe unload 'HKLM\PCR_FXC' 2>$null | Out-Null
            }
        }
    }
    # 3) 更新のダウンロード置き場と署名の置き場を作り直させる（名前を変えるだけ。Windows が作り直す）
    $stamp = Get-Date -Format 'yyyyMMddHHmm'
    foreach ($d in @('Windows\SoftwareDistribution', 'Windows\System32\catroot2')) {
        $p = Join-Path $T.Letter $d
        if (-not (Test-Path -LiteralPath $p)) { continue }
        try {
            Rename-Item -LiteralPath $p -NewName ((Split-Path $p -Leaf) + '.old_' + $stamp) -ErrorAction Stop
            $done += (Split-Path $p -Leaf) + ' をリセット'
            Write-Act (J ('{0} をリセットしました（元は {0}.old_{1}）' -f (Split-Path $p -Leaf), $stamp) ('{0}을 재설정했습니다（원본은 {0}.old_{1}）' -f (Split-Path $p -Leaf), $stamp)) 'OK'
        } catch { Write-Act ((J '名前を変えられませんでした：' '이름을 바꾸지 못했습니다：') + $p) 'Warn' }
    }
    Add-ActionRecord 'wufix' $(if ($done.Count) { $done -join '・' } else { '変更なし' })
    if ($done.Count) { return 0 }
    return 1
}

# ----- 診断レポート（テキストと HTML） -----
function ConvertTo-HtmlText([string]$s) { return [System.Net.WebUtility]::HtmlEncode($s) }
function Save-DxReport($T, $Dx, $Results = $null, [string]$BootLine = '', [switch]$ToTarget) {
    $stamp = Get-Date -Format 'HHmmss'
    $now = Get-Date -Format 'yyyy/MM/dd HH:mm'
    # --- テキスト ---
    try {
        $lines = @(('PC Recovery Tool v{0}  {1}  {2}' -f $script:RecVersion, (J '診断レポート' '진단 보고서'), $now), ((J '対象：' '대상：') + (Format-Target $T)), '')
        foreach ($f in $Dx.Findings) { $lines += $(if ($f -like '`[Sec`]*') { '■ ' + $f.Substring(6) } else { $f }) }
        if ($Dx.Human.Count) { $lines += ''; $lines += '■ ' + (J '人が確認すること' '사람이 확인할 것'); $lines += @($Dx.Human | ForEach-Object { '・' + $_ }) }
        if ($Results) {
            $lines += ''; $lines += '■ ' + (J 'おまかせ修復の結果' '자동 복구 결과')
            foreach ($k in $Results.Keys) { $lines += ('{0}：{1}' -f (Get-FixName $k), $(if ($Results[$k] -eq 0) { 'OK' } else { 'NG（' + $Results[$k] + '）' })) }
            if ($BootLine) { $lines += $BootLine }
        }
        $tp = Join-Path $script:SessionDir ('診断レポート_{0}.txt' -f $stamp)
        [System.IO.File]::WriteAllText($tp, ($lines -join "`r`n"), (New-Object System.Text.UTF8Encoding($true)))
    } catch {}
    # --- HTML（お客様に見せられる形） ---
    try {
        $icon = @{ Error = '✖'; Warn = '!'; OK = '✔'; Info = 'i' }
        $sb = New-Object System.Text.StringBuilder
        $title = if ($Results) { J 'PC 修理レポート' 'PC 수리 보고서' } else { J 'PC 診断レポート' 'PC 진단 보고서' }
        [void]$sb.Append('<!DOCTYPE html><html lang="' + $(if ($script:Lang -eq 'ko') { 'ko' } else { 'ja' }) + '"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>' + (ConvertTo-HtmlText $title) + '</title><style>')
        [void]$sb.Append('body{font-family:"Yu Gothic UI","Meiryo","Malgun Gothic",sans-serif;margin:24px auto;max-width:980px;color:#222;padding:0 16px}h1{font-size:24px;margin:0}.meta{color:#666;font-size:13px;margin-top:4px}')
        [void]$sb.Append('.cards{display:flex;gap:12px;margin:18px 0;flex-wrap:wrap}.card{flex:1;min-width:150px;border-radius:10px;padding:12px 16px;color:#fff}.card b{display:block;font-size:26px}.e{background:#c62828}.w{background:#ef6c00}.o{background:#2e7d32}.b{background:#1565c0}')
        [void]$sb.Append('h2{font-size:17px;border-left:5px solid #1565c0;padding-left:8px;margin:26px 0 8px}table{width:100%;border-collapse:collapse}td{padding:7px 8px;border-bottom:1px solid #eee;vertical-align:top;font-size:14px}td.i{width:26px;text-align:center;font-weight:bold}')
        [void]$sb.Append('tr.Error td.i{color:#c62828}tr.Warn td.i{color:#ef6c00}tr.OK td.i{color:#2e7d32}tr.Info td.i{color:#1565c0}tr.Error td{background:#fff5f5}tr.Warn td{background:#fffaf2}tr.sub td{color:#666;font-size:12px}')
        [void]$sb.Append('.human{background:#fff8e1;border:1px solid #ffcc80;border-radius:8px;padding:10px 18px}.human li{margin:5px 0}.foot{color:#999;font-size:12px;margin-top:30px}@media print{body{margin:0}.card{-webkit-print-color-adjust:exact;print-color-adjust:exact}}</style></head><body>')
        [void]$sb.Append('<h1>' + (ConvertTo-HtmlText $title) + '</h1><div class="meta">' + (ConvertTo-HtmlText ($now + '　' + (Format-Target $T))) + $(if ($Dx.Pc) { '<br>' + (ConvertTo-HtmlText $Dx.Pc) } else { '' }) + '</div>')
        [void]$sb.Append('<div class="cards"><div class="card ' + $(if ($Dx.Err) { 'e' } else { 'o' }) + '">' + (J 'エラー' '오류') + '<b>' + $Dx.Err + '</b></div><div class="card ' + $(if ($Dx.Warn) { 'w' } else { 'o' }) + '">' + (J '注意' '주의') + '<b>' + $Dx.Warn + '</b></div>')
        if ($Results) {
            $ng = @($Results.Keys | Where-Object { $Results[$_] -ne 0 }).Count
            [void]$sb.Append('<div class="card ' + $(if ($ng) { 'w' } else { 'b' }) + '">' + (J '実施した修復' '실시한 복구') + '<b>' + $Results.Count + $(if ($ng) { (J '（うち失敗 ' '（실패 ') + $ng + '）' } else { '' }) + '</b></div>')
        }
        [void]$sb.Append('</div>')
        if ($Results) {
            [void]$sb.Append('<h2>' + (J '実施した修復' '실시한 복구') + '</h2><table>')
            foreach ($k in $Results.Keys) {
                $ok = ($Results[$k] -eq 0)
                [void]$sb.Append('<tr class="' + $(if ($ok) { 'OK' } else { 'Warn' }) + '"><td class="i">' + $(if ($ok) { '✔' } else { '!' }) + '</td><td>' + (ConvertTo-HtmlText (Get-FixName $k)) + '</td><td>' + $(if ($ok) { (J '完了' '완료') } else { (J 'うまくいかなかった' '실패') }) + '</td></tr>')
            }
            if ($BootLine) { [void]$sb.Append('<tr class="Info"><td class="i">i</td><td colspan="2">' + (ConvertTo-HtmlText $BootLine) + '</td></tr>') }
            [void]$sb.Append('</table>')
        }
        if ($Dx.Human.Count) {
            [void]$sb.Append('<h2>' + (J '確認・ご相談が必要なこと' '확인・상담이 필요한 사항') + '</h2><ul class="human">')
            foreach ($h in $Dx.Human) { [void]$sb.Append('<li>' + (ConvertTo-HtmlText $h) + '</li>') }
            [void]$sb.Append('</ul>')
        }
        $open = $false
        foreach ($f in $Dx.Findings) {
            if ($f -match '^\[Sec\] (.*)$') {
                if ($open) { [void]$sb.Append('</table>') }
                [void]$sb.Append('<h2>' + (ConvertTo-HtmlText $Matches[1]) + '</h2><table>'); $open = $true
            } elseif ($f -match '^\[(Error|Warn|OK|Info)\] (.*)$') {
                if (-not $open) { [void]$sb.Append('<table>'); $open = $true }
                [void]$sb.Append('<tr class="' + $Matches[1] + '"><td class="i">' + $icon[$Matches[1]] + '</td><td>' + (ConvertTo-HtmlText $Matches[2]) + '</td></tr>')
            } elseif ($f.Trim()) {
                if (-not $open) { [void]$sb.Append('<table>'); $open = $true }
                [void]$sb.Append('<tr class="sub"><td></td><td>' + (ConvertTo-HtmlText $f.Trim()) + '</td></tr>')
            }
        }
        if ($open) { [void]$sb.Append('</table>') }
        [void]$sb.Append('<div class="foot">PC Recovery Tool v' + $script:RecVersion + '</div></body></html>')
        $html = $sb.ToString()
        $hp = Join-Path $script:SessionDir ('診断レポート_{0}.html' -f $stamp)
        [System.IO.File]::WriteAllText($hp, $html, (New-Object System.Text.UTF8Encoding($true)))
        Write-Act ((J '診断レポートを保存しました：' '진단 보고서를 저장했습니다：') + $hp) 'Info'
        if ($ToTarget) {
            # 直した PC にも残す（次に Windows が起動したら、お客様に見せられる）
            $td = Join-Path $T.Letter 'ProgramData\PCInfoTool\RecoveryReports'
            New-Item -ItemType Directory -Path $td -Force | Out-Null
            $tp2 = Join-Path $td ('PC修理レポート_{0}.html' -f (Get-Date -Format 'yyyyMMdd_HHmm'))
            [System.IO.File]::WriteAllText($tp2, $html, (New-Object System.Text.UTF8Encoding($true)))
            Write-Act ((J 'PC の中にも保存しました：' 'PC 안에도 저장했습니다：') + $tp2) 'Info'
        }
    } catch { Write-Act ('レポートの保存に失敗：' + $_.Exception.Message) 'Warn' }
}

# ----- 選ぶだけの画面（大きいボタンを縦に並べる） -----
function Show-Choice([string]$Title, [array]$Items) {
    $d = New-Object System.Windows.Forms.Form
    $d.Text = $Title; $d.StartPosition = 'CenterParent'; $d.Font = $script:UiFont
    $d.MinimizeBox = $false; $d.MaximizeBox = $false; $d.FormBorderStyle = 'FixedDialog'; $d.BackColor = [System.Drawing.Color]::White
    $script:ChoiceResult = $null
    $y = 14
    foreach ($it in $Items) {
        $b = New-Object System.Windows.Forms.Button
        $b.Text = '  ' + $it.T + "`r`n  " + $it.D
        $b.TextAlign = 'MiddleLeft'; $b.FlatStyle = 'Flat'; $b.Tag = $it.K
        $b.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(190, 200, 210)
        $b.BackColor = $(if ($it.C) { $it.C } else { [System.Drawing.Color]::FromArgb(246, 248, 250) })
        $b.SetBounds(14, $y, 600, 62)
        $b.Add_Click({ param($s, $e) $script:ChoiceResult = [string]$s.Tag; $s.FindForm().Close() })
        $d.Controls.Add($b); $y += 70
    }
    $cn = New-Object System.Windows.Forms.Button; $cn.Text = L 'cancel'; $cn.SetBounds(518, ($y + 4), 96, 34); $cn.DialogResult = 'Cancel'
    $d.Controls.Add($cn); $d.CancelButton = $cn
    $d.ClientSize = New-Object System.Drawing.Size(628, ($y + 50))
    Set-FitToScreen $d
    [void]$d.ShowDialog($script:MainForm)
    $d.Dispose()
    return $script:ChoiceResult
}

# ----- データ救出：ごみ箱から取り出す -----
function Get-RecycleItems($T) {
    $items = @()
    foreach ($sd in @(Get-ChildItem -LiteralPath (Join-Path $T.Letter '$Recycle.Bin') -Directory -Force -ErrorAction SilentlyContinue)) {
        foreach ($i in @(Get-ChildItem -LiteralPath $sd.FullName -Filter '$I*' -File -Force -ErrorAction SilentlyContinue)) {
            try {
                $r = Join-Path $sd.FullName ('$R' + $i.Name.Substring(2))
                if (-not (Test-Path -LiteralPath $r)) { continue }
                $b = [System.IO.File]::ReadAllBytes($i.FullName)
                if ($b.Length -lt 28) { continue }
                $ver = [System.BitConverter]::ToInt64($b, 0)
                if ($ver -eq 2) { $len = [System.BitConverter]::ToInt32($b, 24); if ($len -lt 2) { continue }; $name = [System.Text.Encoding]::Unicode.GetString($b, 28, [Math]::Min(($len - 1) * 2, $b.Length - 28)) }
                else { $name = [System.Text.Encoding]::Unicode.GetString($b, 24, [Math]::Min(520, $b.Length - 24)).Split([char]0)[0] }
                $when = $i.LastWriteTime
                try { $when = [DateTime]::FromFileTime([System.BitConverter]::ToInt64($b, 16)) } catch {}
                $items += @{ Name = $name.TrimEnd([char]0); Size = [System.BitConverter]::ToInt64($b, 8); When = $when; Path = $r; IsDir = (Test-Path -LiteralPath $r -PathType Container) }
            } catch {}
        }
    }
    return @($items | Sort-Object { $_.When } -Descending)
}
function Format-Size([double]$B) { if ($B -ge 1GB) { '{0:N1} GB' -f ($B / 1GB) } elseif ($B -ge 1MB) { '{0:N1} MB' -f ($B / 1MB) } else { '{0:N0} KB' -f [Math]::Ceiling($B / 1KB) } }

function Invoke-RecycleRestore($T) {
    $items = Get-RecycleItems $T
    if (-not $items.Count) { Show-Msg (J 'ごみ箱は空です（取り出せるファイルがありません）' '휴지통이 비어 있습니다') 'done_title' | Out-Null; return 0 }
    $dests = Get-BackupDestinations $T.Letter
    if ($dests.Count -eq 0) { Show-Msg (L 'k_no_dest') 'err_title' 'Warning' | Out-Null; return 1 }
    $d = New-Object System.Windows.Forms.Form
    $d.Text = J ('ごみ箱から戻す（{0} 件）' -f $items.Count) ('휴지통에서 되돌리기（{0}건）' -f $items.Count)
    $d.ClientSize = New-Object System.Drawing.Size(860, 520); $d.StartPosition = 'CenterParent'; $d.Font = $script:UiFont
    $d.MinimizeBox = $false; $d.MaximizeBox = $false; $d.FormBorderStyle = 'FixedDialog'
    $lv = New-Object System.Windows.Forms.ListView
    $lv.View = 'Details'; $lv.CheckBoxes = $true; $lv.FullRowSelect = $true; $lv.SetBounds(12, 12, 836, 400)
    [void]$lv.Columns.Add((J '元の場所' '원래 위치'), 520); [void]$lv.Columns.Add((J '消した日時' '삭제 일시'), 160); [void]$lv.Columns.Add((J 'サイズ' '크기'), 120)
    $lv.BeginUpdate()
    foreach ($it in $items) {
        $li = New-Object System.Windows.Forms.ListViewItem($(if ($it.IsDir) { $it.Name + '\' } else { $it.Name }))
        [void]$li.SubItems.Add($it.When.ToString('yyyy/MM/dd HH:mm')); [void]$li.SubItems.Add((Format-Size $it.Size)); $li.Tag = $it
        [void]$lv.Items.Add($li)
    }
    $lv.EndUpdate()
    $ba = New-Object System.Windows.Forms.Button; $ba.Text = J '全部選ぶ' '전체 선택'; $ba.SetBounds(12, 420, 110, 32)
    $ba.Add_Click({ foreach ($x in $lv.Items) { $x.Checked = $true } })
    $l2 = New-Object System.Windows.Forms.Label; $l2.Text = L 'k_dest'; $l2.SetBounds(140, 426, 80, 24)
    $cd = New-Object System.Windows.Forms.ComboBox; $cd.DropDownStyle = 'DropDownList'; $cd.SetBounds(220, 422, 400, 26)
    foreach ($x in $dests) { [void]$cd.Items.Add(('{0}  {1}  （{2}）' -f $x.Letter, $x.Label, ((L 'k_free') -f $x.FreeGB))) }
    $cd.SelectedIndex = 0
    $ok = New-Object System.Windows.Forms.Button; $ok.Text = J '選んだものを取り出す' '선택한 항목 꺼내기'; $ok.SetBounds(600, 472, 150, 36); $ok.DialogResult = 'OK'
    $cn = New-Object System.Windows.Forms.Button; $cn.Text = L 'cancel'; $cn.SetBounds(756, 472, 92, 36); $cn.DialogResult = 'Cancel'
    $d.Controls.AddRange(@($lv, $ba, $l2, $cd, $ok, $cn)); $d.CancelButton = $cn
    Set-FitToScreen $d
    $res = $d.ShowDialog($script:MainForm)
    $sel = @($lv.CheckedItems | ForEach-Object { $_.Tag }); $dest = $dests[$cd.SelectedIndex]
    $d.Dispose()
    if ($res -ne [System.Windows.Forms.DialogResult]::OK -or -not $sel.Count) { return 0 }
    $pcName = if ($T.Name) { $T.Name } else { 'PC' }
    $root = Join-Path $dest.Letter ('Recovered\{0}_{1}\RecycleBin' -f $pcName, (Get-Date -Format 'yyyyMMdd_HHmm'))
    if (Test-VentoyDrive $dest.Letter) { Set-VentoyIgnore (Join-Path $dest.Letter 'Recovered') }
    $script:BkLog = Join-Path $script:SessionDir 'recycle_restore.log'; $script:BkWorst = 0
    $n = 0
    foreach ($it in $sel) {
        $rel = ($it.Name -replace '^[A-Za-z]:\\', '' -replace '^\\+', '')
        $to = Join-Path $root $rel
        try {
            if ($it.IsDir) { [void](Invoke-BackupCopy $it.Path $to -Tree) }
            else {
                New-Item -ItemType Directory -Path (Split-Path $to -Parent) -Force | Out-Null
                if (Test-Path -LiteralPath $to) { $to = Join-Path (Split-Path $to -Parent) ('{0}_{1}{2}' -f [IO.Path]::GetFileNameWithoutExtension($to), (Get-Random -Maximum 9999), [IO.Path]::GetExtension($to)) }
                Copy-Item -LiteralPath $it.Path -Destination $to -Force -ErrorAction Stop
            }
            $n++
        } catch { Write-Act ((J '取り出せませんでした：' '꺼내지 못했습니다：') + $it.Name) 'Warn' }
    }
    Write-Act (J ('{0} 件をごみ箱から取り出しました：{1}' -f $n, $root) ('{0}건을 휴지통에서 꺼냈습니다：{1}' -f $n, $root)) 'OK'
    Add-ActionRecord 'recycle' ("$n 件 → $root")
    return 0
}

# ----- データ救出：写真・書類などを、場所を問わず探してコピー -----
function Invoke-FileHunt($T) {
    $dests = Get-BackupDestinations $T.Letter
    if ($dests.Count -eq 0) { Show-Msg (L 'k_no_dest') 'err_title' 'Warning' | Out-Null; return 1 }
    $types = [ordered]@{
        Photos    = @{ T = (J '写真（jpg・png・heic・RAW など。小さなアイコンは除く）' '사진（jpg・png・heic・RAW 등. 작은 아이콘 제외）'); P = '*.jpg *.jpeg *.png *.heic *.heif *.gif *.bmp *.tif *.tiff *.webp *.cr2 *.cr3 *.nef *.arw *.orf *.rw2 *.dng'; Min = 30000; On = $true }
        Videos    = @{ T = (J '動画（mp4・mov・avi など）' '동영상（mp4・mov・avi 등）'); P = '*.mp4 *.mov *.avi *.wmv *.mts *.m2ts *.mkv *.3gp *.mpg *.mpeg'; Min = 200000; On = $false }
        Documents = @{ T = (J '書類（Word・Excel・PowerPoint・PDF・一太郎・テキスト）' '문서（Word・Excel・PowerPoint・PDF・한글・텍스트）'); P = '*.doc *.docx *.docm *.xls *.xlsx *.xlsm *.ppt *.pptx *.pdf *.txt *.rtf *.csv *.odt *.ods *.odp *.jtd *.jtdc *.hwp *.hwpx *.one'; Min = 0; On = $true }
        Mail      = @{ T = (J 'メール（pst・eml・msg）' '메일（pst・eml・msg）'); P = '*.pst *.eml *.msg *.mbox *.dbx'; Min = 0; On = $true }
    }
    $d = New-Object System.Windows.Forms.Form
    $d.Text = J '写真・書類を探して救出する' '사진・문서를 찾아서 구출'
    $d.ClientSize = New-Object System.Drawing.Size(640, 400); $d.StartPosition = 'CenterParent'; $d.Font = $script:UiFont
    $d.MinimizeBox = $false; $d.MaximizeBox = $false; $d.FormBorderStyle = 'FixedDialog'
    $info = New-Object System.Windows.Forms.Label
    $info.Text = J ('{0} の中を、Windows やソフトのフォルダーを除いて全部探し、見つかったものを元のフォルダー構成のままコピーします。デスクトップ以外（C:\データ など）に保存していたお客様向け。' -f $T.Letter) ('{0} 안을 Windows・프로그램 폴더를 제외하고 모두 찾아, 찾은 파일을 원래 폴더 구조 그대로 복사합니다.' -f $T.Letter)
    $info.SetBounds(14, 10, 612, 60); $d.Controls.Add($info)
    $y = 76; $cbs = @{}
    foreach ($k in $types.Keys) {
        $cb = New-Object System.Windows.Forms.CheckBox; $cb.Text = $types[$k].T; $cb.Checked = $types[$k].On; $cb.SetBounds(24, $y, 600, 26)
        $d.Controls.Add($cb); $cbs[$k] = $cb; $y += 30
    }
    $lx = New-Object System.Windows.Forms.Label; $lx.Text = J 'そのほか（例：*.fwd *.kdx）：' '그 외（예：*.abc）：'; $lx.SetBounds(24, ($y + 4), 230, 24)
    $tx = New-Object System.Windows.Forms.TextBox; $tx.SetBounds(256, $y, 368, 26); $y += 40
    $l2 = New-Object System.Windows.Forms.Label; $l2.Text = L 'k_dest'; $l2.SetBounds(24, ($y + 4), 90, 24)
    $cd = New-Object System.Windows.Forms.ComboBox; $cd.DropDownStyle = 'DropDownList'; $cd.SetBounds(120, $y, 504, 26)
    foreach ($x in $dests) { [void]$cd.Items.Add(('{0}  {1}  （{2}）' -f $x.Letter, $x.Label, ((L 'k_free') -f $x.FreeGB))) }
    $cd.SelectedIndex = 0
    $ok = New-Object System.Windows.Forms.Button; $ok.Text = J '探してコピーする' '찾아서 복사'; $ok.SetBounds(384, 350, 140, 36); $ok.DialogResult = 'OK'
    $cn = New-Object System.Windows.Forms.Button; $cn.Text = L 'cancel'; $cn.SetBounds(530, 350, 96, 36); $cn.DialogResult = 'Cancel'
    $d.Controls.AddRange(@($lx, $tx, $l2, $cd, $ok, $cn)); $d.AcceptButton = $ok; $d.CancelButton = $cn
    Set-FitToScreen $d
    $res = $d.ShowDialog($script:MainForm)
    $pick = @($types.Keys | Where-Object { $cbs[$_].Checked }); $extra = $tx.Text.Trim(); $dest = $dests[$cd.SelectedIndex]
    $d.Dispose()
    if ($res -ne [System.Windows.Forms.DialogResult]::OK) { return 0 }
    $jobs = @(); foreach ($k in $pick) { $jobs += @{ N = $k; P = $types[$k].P; Min = $types[$k].Min } }
    $ex = @($extra -split '[\s,、]+' | Where-Object { $_ -match '^\*\.[\w~$-]+$' })
    if ($ex.Count) { $jobs += @{ N = 'Other'; P = ($ex -join ' '); Min = 0 } }
    if (-not $jobs.Count) { return 0 }
    $L = $T.Letter   # 下の除外リストで何度も使うので短い名前にしている
    $root = Join-Path $dest.Letter ('Recovered\{0}_{1}\FileHunt' -f $(if ($T.Name) { $T.Name } else { 'PC' }), (Get-Date -Format 'yyyyMMdd_HHmm'))
    if (Test-VentoyDrive $dest.Letter) { Set-VentoyIgnore (Join-Path $dest.Letter 'Recovered') }
    # Windows・ソフト・一時ファイルの置き場は探さない（Windows.old の中のユーザーのファイルは探す）
    $xd = @("$L\Windows", "$L\Program Files", "$L\Program Files (x86)", "$L\ProgramData", "$L\Recovery", "$L\PCRecScratch", "$L\`$WINDOWS.~BT", "$L\`$WINDOWS.~WS", "$L\`$Recycle.Bin", "$L\System Volume Information", "$L\Windows.old\Windows", "$L\Windows.old\Program Files", "$L\Windows.old\Program Files (x86)", "$L\Windows.old\ProgramData") |
        ForEach-Object { '"{0}"' -f $_ }
    $xdn = @('AppData', 'node_modules', '.git', 'OneDriveTemp', '$RECYCLE.BIN') | ForEach-Object { '"{0}"' -f $_ }
    $log = Join-Path $script:SessionDir 'filehunt.log'
    foreach ($j in $jobs) {
        Write-Act (J ('{0} を探しています…' -f $j.N) ('{0} 찾는 중…' -f $j.N)) 'Info'
        $min = if ($j.Min) { "/MIN:$($j.Min)" } else { '' }
        [void](Invoke-Tool 'robocopy.exe' ('"{0}\." "{1}" {2} /S /XJ /R:0 /W:0 /MT:8 /NP /NFL /NDL /COPY:DAT /DCOPY:T {3} /XD {4} {5} /LOG+:"{6}"' -f $L, (Join-Path $root $j.N), $j.P, $min, ($xd -join ' '), ($xdn -join ' '), $log))
    }
    $cnt = @(Get-ChildItem -LiteralPath $root -Recurse -File -ErrorAction SilentlyContinue).Count
    Write-Act (J ('{0} 個のファイルをコピーしました：{1}' -f $cnt, $root) ('{0}개 파일을 복사했습니다：{1}' -f $cnt, $root)) 'OK'
    Add-ActionRecord 'hunt' ("$cnt 個（$($pick -join '・')）→ $root")
    return 0
}

# ----- データ救出：完全に消えたファイルを探す（PhotoRec を入れているとき） -----
function Find-PhotoRec {
    $roots = @((Join-Path $script:Here 'Tools'))
    if ($script:DataDrive) { $roots += (Join-Path $script:DataDrive 'Tools') }
    foreach ($r in $roots) {
        if (-not (Test-Path -LiteralPath $r)) { continue }
        $f = @(Get-ChildItem -LiteralPath $r -Recurse -Filter 'photorec_win.exe' -File -ErrorAction SilentlyContinue | Select-Object -First 1)
        if ($f.Count) { return $f[0].FullName }
    }
    return $null
}
function Invoke-PhotoRec {
    $exe = Find-PhotoRec
    if (-not $exe) {
        Show-Msg (J "PhotoRec（無料の復元ソフト）が入っていません。`n`n入れ方：TestDisk & PhotoRec の Windows 版（64bit）の ZIP を公式サイトから落として展開し、フォルダーごと`n・回復 USB を作る前に RecoveryUSB\Tools に置く（ISO の中に入る）か`n・USB のデータ用（PCRECOVERY、Ventoy なら PCRecovery フォルダー）の Tools に置く`nと、このボタンから起動できます。" "PhotoRec（무료 복구 프로그램）이 없습니다.`n`nTestDisk & PhotoRec Windows판（64bit）ZIP을 공식 사이트에서 받아 압축을 풀고, 폴더째`n・복구 USB를 만들기 전에 RecoveryUSB\Tools에 두거나`n・USB 데이터용（PCRECOVERY, Ventoy라면 PCRecovery 폴더）의 Tools에 두면`n이 버튼으로 실행할 수 있습니다.") 'err_title' 'Information' | Out-Null
        return 1
    }
    Show-Msg (J "PhotoRec を別の黒い画面で起動します（キーボードで操作）。`n`n1. 探すディスクを選ぶ → Proceed`n2. パーティションを選ぶ → Search（「Free」だと空き領域だけ＝消したファイル）`n3. ファイルシステムは「Other」（NTFS・FAT・exFAT）`n4. 保存先を選ぶ：必ず別のディスク（USB・外付け）にする。同じディスクに保存すると、消えたファイルを上書きしてしまう`n5. 終わるまで待つ（数時間かかることがある）。ファイル名は元に戻らない（recup_dir.1 などに入る）" "PhotoRec을 별도의 검은 화면에서 실행합니다（키보드로 조작）.`n`n1. 찾을 디스크 선택 → Proceed`n2. 파티션 선택 → Search（「Free」는 빈 영역만＝삭제한 파일）`n3. 파일 시스템은「Other」`n4. 저장 위치는 반드시 다른 디스크（USB・외장）. 같은 디스크에 저장하면 덮어쓰게 됨`n5. 끝날 때까지 대기（몇 시간 걸릴 수 있음）. 파일 이름은 복원되지 않음") 'done_title' | Out-Null
    try {
        Start-Process -FilePath 'cmd.exe' -ArgumentList ('/k "{0}"' -f $exe) -WorkingDirectory (Split-Path $exe -Parent)
        Add-ActionRecord 'photorec' 'PhotoRec を起動'
        return 0
    } catch { Write-Act ('起動できませんでした：' + $_.Exception.Message) 'Error'; return 1 }
}


# ----- 「データの退避・救出」「代替機のイメージ」の選択画面 -----
function Invoke-DataMenu($T) {
    $pr = if (Find-PhotoRec) { J '入っています' '설치됨' } else { J '使うには PhotoRec を入れておく（押すと入れ方が出る）' '사용하려면 PhotoRec 필요（누르면 방법 표시）' }
    $k = Show-Choice (L 'lbl_data') @(
        @{ K = 'backup';   T = (J 'データを退避する（ふつうのバックアップ）' '데이터 백업（일반）'); D = (J 'デスクトップ・書類・ブラウザー・メール・ソフト一覧などを USB・外付けへ' '바탕 화면・문서・브라우저・메일・프로그램 목록 등을 USB・외장으로'); C = [System.Drawing.Color]::FromArgb(232, 245, 233) }
        @{ K = 'rescue';   T = (J '壊れかけのディスクから救出する' '고장 나는 디스크에서 구출'); D = (J '読めないファイルは飛ばして、読めるものを急いでコピー（SMART 異常・カチカチ音のとき）' '읽을 수 없는 파일은 건너뛰고 읽을 수 있는 것을 빠르게 복사') }
        @{ K = 'recycle';  T = (J 'ごみ箱から戻す' '휴지통에서 되돌리기'); D = (J 'ごみ箱に入っているファイルを、元の名前のまま USB・外付けへ取り出す' '휴지통의 파일을 원래 이름 그대로 USB・외장으로 꺼냄') }
        @{ K = 'hunt';     T = (J '写真・書類を探して救出する' '사진・문서를 찾아서 구출'); D = (J 'ユーザーフォルダー以外（C:\データ など）に置いていたファイルも、種類で探してコピー' '사용자 폴더 외（C:\데이터 등）의 파일도 종류로 찾아서 복사') }
        @{ K = 'photorec'; T = (J '消えたファイルを復元する（PhotoRec）' '사라진 파일 복원（PhotoRec）'); D = $pr }
    )
    switch ($k) {
        'backup'   { Start-Action 'backup' { Invoke-Backup $T } }
        'rescue'   { Start-Action 'rescue' { Invoke-Backup $T -Rescue } }
        'recycle'  { Start-Action 'recycle' { Invoke-RecycleRestore $T } }
        'hunt'     { Start-Action 'hunt' { Invoke-FileHunt $T } }
        'photorec' { Start-Action 'photorec' { Invoke-PhotoRec } }
    }
}
function Invoke-LoanerMenu($T) {
    $k = Show-Choice (L 'lbl_loaner') @(
        @{ K = 'imgsave';    T = (L 'lbl_imgsave');    D = (L 'tip_imgsave') }
        @{ K = 'imgrestore'; T = (L 'lbl_imgrestore'); D = (L 'tip_imgrestore') }
    )
    switch ($k) {
        'imgsave'    { Start-Action 'imgsave' { Invoke-ImageCapture $T } }
        'imgrestore' { Start-Action 'imgrestore' { Invoke-ImageRestore $T } }
    }
}

# 画面に並べるメニュー（見出し sec と、ボタン k）
$script:Menu = @(
    @{ sec = 'first' },
    @{ k = 'auto'; big = $true }, @{ k = 'scan'; big = $true }, @{ k = 'data'; big = $true }, @{ k = 'loaner'; big = $true },
    @{ toggle = $true },
    @{ sec = 'boot'; adv = $true },
    @{ k = 'boot'; adv = $true }, @{ k = 'diag'; adv = $true }, @{ k = 'wufix'; adv = $true }, @{ k = 'removepkg'; adv = $true }, @{ k = 'regfix'; adv = $true }, @{ k = 'safe'; adv = $true }, @{ k = 'winre'; adv = $true },
    @{ sec = 'disk'; adv = $true },
    @{ k = 'chkdsk'; adv = $true }, @{ k = 'sfc'; adv = $true }, @{ k = 'freespace'; adv = $true }, @{ k = 'smart'; adv = $true }, @{ k = 'memtest'; adv = $true }, @{ k = 'driver'; adv = $true },
    @{ sec = 'acct'; adv = $true },
    @{ k = 'pwreset'; adv = $true }, @{ k = 'adminon'; adv = $true }, @{ k = 'logs'; adv = $true }
)

function New-MainForm {
    $fontName = Get-UiFontName
    $script:UiFont = New-Object System.Drawing.Font($fontName, 10)
    $fontBold = New-Object System.Drawing.Font($fontName, 10, [System.Drawing.FontStyle]::Bold)
    $fontHead = New-Object System.Drawing.Font($fontName, 9, [System.Drawing.FontStyle]::Bold)

    $f = New-Object System.Windows.Forms.Form
    $f.Text = '{0}  v{1}' -f (L 'title'), $script:RecVersion
    $f.ClientSize = New-Object System.Drawing.Size(1040, 720)
    $f.StartPosition = 'CenterScreen'
    $f.Font = $script:UiFont
    $f.BackColor = [System.Drawing.Color]::White
    $f.FormBorderStyle = 'FixedSingle'; $f.MaximizeBox = $false
    $script:MainForm = $f

    $hd = New-Object System.Windows.Forms.Label
    $hd.Text = '  ' + (L 'title')
    $hd.Font = New-Object System.Drawing.Font($fontName, 15, [System.Drawing.FontStyle]::Bold)
    $hd.ForeColor = [System.Drawing.Color]::White
    $hd.BackColor = [System.Drawing.Color]::FromArgb(33, 47, 61)
    $hd.TextAlign = 'MiddleLeft'
    $hd.SetBounds(0, 0, 1040, 50)
    $f.Controls.Add($hd)

    $script:CmbLang = New-Object System.Windows.Forms.ComboBox
    $script:CmbLang.DropDownStyle = 'DropDownList'
    [void]$script:CmbLang.Items.AddRange(@('日本語', '한국어'))
    $script:CmbLang.SelectedIndex = $(if ($script:Lang -eq 'ko') { 1 } else { 0 })
    $script:CmbLang.SetBounds(920, 12, 104, 26)
    $f.Controls.Add($script:CmbLang); $script:CmbLang.BringToFront()

    # 直す Windows の選択
    $lt = New-Object System.Windows.Forms.Label
    $lt.Text = L 'target'; $lt.Font = $fontBold; $lt.SetBounds(14, 64, 120, 24)
    $f.Controls.Add($lt)
    $script:CmbTarget = New-Object System.Windows.Forms.ComboBox
    $script:CmbTarget.DropDownStyle = 'DropDownList'
    $script:CmbTarget.SetBounds(140, 60, 560, 28)
    $f.Controls.Add($script:CmbTarget)
    $script:BtnRescan = New-Object System.Windows.Forms.Button
    $script:BtnRescan.Text = L 'rescan'; $script:BtnRescan.SetBounds(710, 58, 96, 30)
    $f.Controls.Add($script:BtnRescan)
    $script:BtnUnlock = New-Object System.Windows.Forms.Button
    $script:BtnUnlock.Text = L 'unlock'; $script:BtnUnlock.SetBounds(812, 58, 130, 30)
    $script:BtnUnlock.BackColor = [System.Drawing.Color]::FromArgb(255, 243, 224)
    $f.Controls.Add($script:BtnUnlock)

    # 左：カテゴリごとのメニュー（多いのでスクロールできる）
    $flow = New-Object System.Windows.Forms.FlowLayoutPanel
    $flow.SetBounds(12, 100, 366, 566)
    $flow.FlowDirection = 'TopDown'; $flow.WrapContents = $false; $flow.AutoScroll = $true
    $flow.BorderStyle = 'FixedSingle'; $flow.BackColor = [System.Drawing.Color]::FromArgb(248, 249, 250)
    $f.Controls.Add($flow)

    $tip = New-Object System.Windows.Forms.ToolTip
    $tip.AutoPopDelay = 20000; $tip.InitialDelay = 400
    $script:ActionButtons = @()
    $script:AdvControls = @(); $script:AdvShown = $false
    foreach ($m in $script:Menu) {
        if ($m.toggle) {
            $tg = New-Object System.Windows.Forms.Button
            $tg.Text = L 'adv_show'; $tg.FlatStyle = 'Flat'; $tg.Size = New-Object System.Drawing.Size(340, 30)
            $tg.FlatAppearance.BorderSize = 0; $tg.ForeColor = [System.Drawing.Color]::FromArgb(33, 94, 120); $tg.BackColor = [System.Drawing.Color]::FromArgb(236, 240, 243)
            $tg.Margin = New-Object System.Windows.Forms.Padding(4, 14, 2, 2)
            $tg.Add_Click({
                param($sender, $e)
                $show = -not $script:AdvShown; $script:AdvShown = $show
                $sender.Parent.SuspendLayout()
                foreach ($c in $script:AdvControls) { $c.Visible = $show }
                $sender.Parent.ResumeLayout()
                $sender.Text = L $(if ($show) { 'adv_hide' } else { 'adv_show' })
            })
            $flow.Controls.Add($tg)
            continue
        }
        if ($m.sec) {
            $hl = New-Object System.Windows.Forms.Label
            $hl.Text = L ('sec_' + $m.sec)
            $hl.Font = $fontHead; $hl.ForeColor = [System.Drawing.Color]::FromArgb(33, 94, 120)
            $hl.AutoSize = $false; $hl.Size = New-Object System.Drawing.Size(338, 22)
            $hl.TextAlign = 'BottomLeft'
            $hl.Margin = New-Object System.Windows.Forms.Padding(4, 8, 2, 0)
            if ($m.adv) { $hl.Visible = $false; $script:AdvControls += $hl }
            $flow.Controls.Add($hl)
            continue
        }
        $k = $m.k
        $b = New-Object System.Windows.Forms.Button
        $b.Text = $(if ($m.big) { '  ' + (L ('lbl_' + $k)) + "`r`n  " + (L ('sub_' + $k)) } else { '  ' + (L ('lbl_' + $k)) })
        $b.Tag = $k
        $b.AutoSize = $false
        $b.Size = New-Object System.Drawing.Size(340, $(if ($m.big) { 62 } else { 32 }))
        $b.TextAlign = 'MiddleLeft'
        $b.FlatStyle = 'Flat'
        $b.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(205, 210, 215)
        $b.Margin = New-Object System.Windows.Forms.Padding(4, 2, 2, 1)
        $b.BackColor = [System.Drawing.Color]::White
        if ($m.big) { $b.Margin = New-Object System.Windows.Forms.Padding(4, 4, 2, 3) }
        if ($k -eq 'auto') {
            $b.BackColor = [System.Drawing.Color]::FromArgb(67, 160, 71); $b.ForeColor = [System.Drawing.Color]::White; $b.Font = $fontBold
        } elseif ($k -eq 'scan') {
            $b.BackColor = [System.Drawing.Color]::FromArgb(232, 245, 233)
        } elseif ($k -eq 'data') {
            $b.BackColor = [System.Drawing.Color]::FromArgb(255, 248, 225)
        } elseif ($k -eq 'loaner') {
            $b.BackColor = [System.Drawing.Color]::FromArgb(232, 240, 250)
        } elseif ($k -eq 'pwreset' -or $k -eq 'adminon') {
            $b.BackColor = [System.Drawing.Color]::FromArgb(255, 238, 228)
        }
        $tip.SetToolTip($b, (L ('tip_' + $k)))
        $b.Add_Click({ param($sender, $e) Invoke-MenuAction ([string]$sender.Tag) })
        if ($m.adv) { $b.Visible = $false; $script:AdvControls += $b }
        $flow.Controls.Add($b)
        $script:ActionButtons += $b
    }

    # 右：ログ
    $script:LogBox = New-Object System.Windows.Forms.RichTextBox
    $script:LogBox.ReadOnly = $true
    $script:LogBox.BackColor = [System.Drawing.Color]::FromArgb(250, 250, 250)
    $script:LogBox.SetBounds(390, 100, 636, 520)
    $script:LogBox.Font = New-Object System.Drawing.Font($fontName, 9)
    $f.Controls.Add($script:LogBox)
    $script:ProgressLabel = New-Object System.Windows.Forms.Label
    $script:ProgressLabel.ForeColor = [System.Drawing.Color]::FromArgb(30, 110, 200)
    $script:ProgressLabel.SetBounds(390, 626, 636, 22)
    $f.Controls.Add($script:ProgressLabel)

    # 下：コマンド・再起動・電源
    $bCmd = New-Object System.Windows.Forms.Button
    $bCmd.Text = L 'cmd'; $bCmd.SetBounds(14, 676, 170, 36)
    $bCmd.Add_Click({ try { Start-Process -FilePath 'cmd.exe' -WorkingDirectory 'X:\' } catch {} })
    $bReboot = New-Object System.Windows.Forms.Button
    $bReboot.Text = L 'reboot'; $bReboot.SetBounds(816, 676, 104, 36)
    $bReboot.Add_Click({ if ($script:Busy) { return }; Complete-Session; & wpeutil.exe reboot })
    $bOff = New-Object System.Windows.Forms.Button
    $bOff.Text = L 'shutdown'; $bOff.SetBounds(924, 676, 104, 36)
    $bOff.Add_Click({ if ($script:Busy) { return }; Complete-Session; & wpeutil.exe shutdown })
    $f.Controls.AddRange(@($bCmd, $bReboot, $bOff))

    $script:BtnRescan.Add_Click({ $script:LogBox.Clear(); Find-Targets; Update-TargetList })
    $script:BtnUnlock.Add_Click({ if (-not $script:Busy) { Set-Busy $true; try { Invoke-Unlock } finally { Set-Busy $false } } })
    $script:CmbLang.Add_SelectedIndexChanged({
        $new = $(if ($script:CmbLang.SelectedIndex -eq 1) { 'ko' } else { 'ja' })
        if ($new -ne $script:Lang) { $script:Lang = $new; $script:MainForm.Tag = 'relang'; $script:MainForm.Close() }
    })

    $f.Add_FormClosing({
        param($sender, $e)
        if ($script:Busy) { $e.Cancel = $true; return }
        if ($script:MainForm.Tag -ne 'relang') { Complete-Session }
    })
    $f.Add_Shown({
        Write-Act ('{0} v{1}' -f (L 'title'), $script:RecVersion) 'Info'
        if ($script:IsVentoy) { Write-Act ((L 'data_ventoy') -f $script:DataDrive) 'Info' }
        elseif ($script:DataDrive) { Write-Act ((L 'data_part') -f $script:DataDrive) 'Info' } else { Write-Act (L 'data_none') 'Warn' }
        Clear-PcrHives
        Find-Targets
        Update-TargetList
        Write-Act (L 'ready') 'Info'
    })
    Set-FitToScreen $f
    return $f
}

# ボタンが押されたときの振り分け
function Invoke-MenuAction([string]$k) {
    if ($script:Busy) { Show-Msg (L 'busy') 'err_title' 'Warning' | Out-Null; return }
    if ($k -eq 'winre') { Invoke-BootWinRE; return }
    $T = Get-SelectedTarget
    if (-not $T) { return }
    switch ($k) {
        'auto'      { Start-Action 'auto' { Invoke-AutoRepair $T } }   # v2.2.0：調べる → 計画を見せる → 直す → 確かめる
        'scan'      { Start-Action 'scan' { Invoke-Scan $T } }
        'memtest'   { Start-Action 'memtest' { Invoke-MemTest $T } }
        'data'      { Invoke-DataMenu $T }      # v2.3.0：退避・救出はまとめて 1 つのボタンから選ぶ
        'loaner'    { Invoke-LoanerMenu $T }
        'wufix'     { if (Confirm-Yes (L 'tip_wufix')) { Start-Action 'wufix' { $wdx = New-Dx; Invoke-WuFix $T $wdx } } }
        'boot'      { if (Confirm-Yes (L 'c4')) { Start-Action 'boot' { Invoke-RebuildBoot $T } } }
        'diag'      { if (Confirm-Yes (L 'd_confirm')) { Start-Action 'bootloop' { Invoke-StopRepairLoop $T } } }
        'regfix'    { Start-Action 'regfix' { Invoke-RegistryRepair $T } }
        'revert'    { if (Confirm-Yes (L 'c2')) { Start-Action 'revert' { Invoke-RevertPending $T } } }
        'removepkg' { Start-Action 'removepkg' { Invoke-RemoveUpdates $T } }
        'chkdsk' {
            $ans = Show-Msg (L 'c5') 'confirm_title' 'Question' 'YesNoCancel'
            if ($ans -eq [System.Windows.Forms.DialogResult]::Yes) { Start-Action 'chkdsk' { Invoke-DiskCheck $T $false } }
            elseif ($ans -eq [System.Windows.Forms.DialogResult]::No) { Start-Action 'chkdsk' { Invoke-DiskCheck $T $true } }
        }
        'sfc'       { if (Confirm-Yes (L 'c6')) { Start-Action 'repair' { Invoke-SystemFileRepair $T } } }
        'freespace' { Start-Action 'freespace' { Invoke-FreeSpace $T } }
        'smart'     { Start-Action 'smart' { Invoke-DiskHealth } }
        'driver'    { Start-Action 'driver' { Invoke-DriverRemove $T } }
        'logs'      { Start-Action 'logs' { Invoke-CollectLogs $T } }
        'backup'    { Start-Action 'backup' { Invoke-Backup $T } }
        'pwreset'   { Start-Action 'pwreset' { Invoke-PasswordClear $T } }
        'adminon'   { Start-Action 'adminon' { Invoke-EnableAdmin $T } }
        'safe'      { Start-Action 'safe' { Invoke-SafeModeToggle $T } }
        'imgsave'   { Start-Action 'imgsave' { Invoke-ImageCapture $T } }
        'imgrestore' { Start-Action 'imgrestore' { Invoke-ImageRestore $T } }
    }
}

# =====================================================
# 起動（言語を切り替えたら画面を作り直す）
# =====================================================
do {
    $form = New-MainForm
    [void]$form.ShowDialog()
    $again = ($form.Tag -eq 'relang')
    $form.Dispose()
    $script:LogBox = $null; $script:ProgressLabel = $null
} while ($again)
