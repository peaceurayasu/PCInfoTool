# PC 回復 USB（RecoveryUSB）

Windows が起動しなくなった PC（Windows Update の失敗で起動しない、など）を、USB から起動した WinPE の中で直すためのツール。Windows ADK の WinPE に、日本語／韓国語の回復メニューを入れて USB に書き込む。

## 作り方（技術者の PC で 1 回だけ）

1. [Windows ADK](https://learn.microsoft.com/windows-hardware/get-started/adk-install) と、同じ版の「Windows PE アドオン」を入れる（ADK は「展開ツール」だけで足りる）
2. Windows 11 の ISO を用意する（直す PC と同じ版ほど、修復の材料として合う）
3. USB メモリを差す（16GB 以上。install.wim を入れるので 32GB 以上がおすすめ）
4. PowerShell を**管理者で**開いて実行する

```powershell
cd <このフォルダー>
Set-ExecutionPolicy -Scope Process Bypass
.\Build-RecoveryUsb.ps1 -IsoPath D:\ISO\Win11_24H2_Japanese_x64.iso
```

USB の番号を聞かれるので入れ、確認で `YES` と入れる（**USB の中身はすべて消える**）。30〜60 分ほどで終わる。

| オプション | 意味 |
|---|---|
| `-IsoPath` | Windows 11 の ISO。修復の材料（install.wim）と純正の回復環境（winre.wim）を取り出す |
| `-UsbDiskNumber 2` | 書き込む USB のディスク番号（省くと一覧から選ぶ） |
| `-Edition Pro` | install.wim から取り出すエディション（既定 Pro。Home の PC 用なら `Home`） |
| `-Lang ko` | メニューの最初の言語（既定 `ja`。メニューの右上でも切り替えられる） |
| `-IsoOnly` | USB に書かず、起動用 ISO だけ作る（install.wim は入らない） |
| `-SkipInstallWim` / `-SkipWinRE` | install.wim／純正の回復環境を入れない（小さい USB 用） |

### USB の中身

| パーティション | 中身 |
|---|---|
| PCRECBOOT（FAT32・4GB） | WinPE（回復メニュー入り）、純正の回復環境（winre.wim）。UEFI・BIOS どちらでも起動できる |
| PCRECOVERY（NTFS・残り） | `sources\install.wim`（修復の材料）、`PCRecoveryLogs\`（作業記録・ログ）、`Backup\`（データの退避先） |

## 使い方（直したい PC で）

1. USB を差して、起動メニュー（F12・F11・Esc など。メーカーで違う）から USB を選ぶ
2. 起動メニューで **PC Recovery Tool** を選ぶ（**Windows RE** は Microsoft 純正の回復環境）
3. 回復メニューが開くので、上の「直す Windows」を確かめてから、左のボタンを押す

| ボタン | やること |
|---|---|
| 1. おまかせ修復 | 2 → 4 → 5（標準）→ 6 の順にまとめて行う。更新失敗で起動しないときは、まずこれ |
| 2. 途中で止まった更新を取り消す | `DISM /RevertPendingActions`。起動のたびに「更新を元に戻しています」を繰り返すときに |
| 3. 最近の更新プログラムを外す | 入った日時の新しい順に一覧を出し、チェックしたものを `DISM /Remove-Package` で外す |
| 4. 起動の仕組みを作り直す | EFI（BIOS ならシステム予約）パーティションを自動で見つけて `bcdboot`。今の BCD は USB に保存してから。だめなら EFI パーティションをフォーマットして作り直すか聞く |
| 5. ディスクのエラーチェック | `chkdsk /f`（念入りなら `/r`） |
| 6. システムファイルの修復 | USB の install.wim を材料に `DISM /RestoreHealth` → オフラインの `SFC`。版が違うときは確認を出す |
| 7. セーフモードの切り替え | 次の起動からセーフモード（ネットワークあり）にする／通常の起動に戻す |
| 8. データを退避する | ユーザーを選んで、デスクトップ・ドキュメント・写真などとブラウザーのお気に入りを USB や外付けディスクへコピー（robocopy） |
| 9. ログを保存する | CBS.log・dism.log・SrtTrail.txt・Panther・イベントログ・ミニダンプ・ディスク構成・BCD を USB に集める |
| 10. 純正の回復環境で再起動 | USB の中の Windows RE で起動し直す（スタートアップ修復・システムの復元・「最新の品質更新プログラムをアンインストール」など） |

- **BitLocker** でロックされているときは「BitLocker 解除」ボタンが出る。回復キー ID が表示されるので、その ID のキー（48 桁）を Microsoft アカウントや管理者に確かめて入れる。キーはログに残さない。
- 作業の記録は USB の `PCRecoveryLogs\日時\actions.log` に残る。直した PC の `ProgramData\PCInfoTool\recovery_last.txt` にも短い記録を残すので、次に Windows が起動して PCInfoTool が動くと、「前回メンテナンス」に付けて PC管理へ送られる（PCInfoTool v1.26.0〜）。
- メニューを閉じても、黒い画面で `menu` と打てばもう一度開ける。

## 注意

- 作ったあと、まず仮想マシン（Hyper-V など）か手元の PC で起動できるか確かめる。
- セキュアブートで起動できないときは、ADK と ISO を新しい版にして作り直す。
- Windows のイメージは自社の保守作業に使うためのもの。USB をお客様に渡したり配ったりしない。
- 修復の材料（install.wim）は、直す PC と同じ版（ビルド）ほどよく効く。版がかなり違う PC では DISM が材料を使えないことがある。
