# PC 回復 USB（RecoveryUSB）

Windows が起動しなくなった PC（Windows Update の失敗で起動しない、など）を、USB から起動した WinPE の中で直すためのツール。Windows ADK の WinPE に、日本語／韓国語の回復メニューを入れて USB に書き込む。

## かんたん手順（はじめて作る人向け）

技術者の PC（Windows 10 / 11）で、上から順にやる。全部で 1〜2 時間（ほとんどはダウンロードと待ち時間）。

### 手順 1：Windows ADK を入れる（1 回だけ）

1. ブラウザーで「Windows ADK ダウンロード」と検索し、Microsoft の [ADK のページ](https://learn.microsoft.com/windows-hardware/get-started/adk-install) を開く
2. 「Windows ADK をダウンロード」（`adksetup.exe`）を落として実行する
   - 場所はそのまま → 「次へ」
   - **機能の選択では「Deployment Tools（展開ツール）」だけにチェック**（ほかは外してよい）→「インストール」
3. 同じページの「**Windows PE アドオン**」（`adkwinpesetup.exe`）を落として実行する（ADK と同じ版のもの）→ そのまま「インストール」

確かめ方：`C:\Program Files (x86)\Windows Kits\10\Assessment and Deployment Kit\Windows Preinstallation Environment` フォルダーがあれば OK。

### 手順 2：Windows 11 の ISO を落とす（版が新しくなったら取り直す）

1. 「Windows 11 ダウンロード」で検索し、Microsoft の「Windows 11 をダウンロードする」ページを開く
2. 「**Windows 11 ディスク イメージ (ISO) をダウンロードする**」で「Windows 11 (multi-edition ISO)」を選ぶ →「今すぐダウンロード」
3. 言語は「**日本語**」（韓国のお客様用なら「한국어」）→「64-bit ダウンロード」
4. `Win11_xxH2_Japanese_x64.iso` のようなファイル（約 6GB）ができる。置き場所（例：`D:\ISO`）を覚えておく

### 手順 3：このツールを落とす

1. ブラウザーで次を開くと ZIP が落ちる  
   `https://github.com/peaceurayasu/PCInfoTool/archive/refs/heads/claude/epic-knuth-8rymdj.zip`
2. ZIP を右クリック →「すべて展開」→ 例：`C:\Tools\PCInfoTool` に展開する
3. 中の `RecoveryUSB` フォルダーに `Build-RecoveryUsb.ps1` があることを確かめる

### 手順 4：USB メモリを差す

- **32GB 以上**がおすすめ（install.wim を入れないなら 8GB でも作れる）
- **中身はすべて消える**ので、要るものは先によそへ移す
- ほかの USB メモリ・外付けディスクは抜いておく（間違えないように）

### 手順 5：作成スクリプトを動かす

1. スタートボタンを右クリック →「**ターミナル（管理者）**」（または「Windows PowerShell（管理者）」）→「はい」
2. 次を 1 行ずつ貼って Enter（パスは自分の置き場所に合わせる）

```powershell
cd C:\Tools\PCInfoTool\RecoveryUSB
Set-ExecutionPolicy -Scope Process Bypass -Force
.\Build-RecoveryUsb.ps1 -IsoPath D:\ISO\Win11_24H2_Japanese_x64.iso
```

3. 画面の問いかけに答える
   - `ディスク 2：SanDisk ... 57.3 GB` のように USB の一覧が出る → **その番号**を入れて Enter
   - 「中身はすべて消えます」→ 確かめて `YES`（大文字）と入れて Enter
4. あとは待つだけ（30〜60 分）。水色の「==== 1. ～ ====」が 7 まで進み、緑の「**完成しました。**」が出たら終わり

お客様の PC が Home ばかりなら、最後に ` -Edition Home` を付けて作る（修復の材料を Home にする）。

### 手順 6：試す（最初の 1 回だけ）

いきなりお客様の PC で使わず、手元で起動を確かめる。

- **手元の PC で**：USB を差したまま再起動 → 起動メニュー（F12・F11・Esc など、メーカーで違う）で USB を選ぶ →「PC Recovery Tool」→ 回復メニューが日本語で出て、「直す Windows」にその PC の C: が出れば OK。何もせず「再起動」を押して USB を抜けば元に戻る
- **仮想マシン（Hyper-V）で**：`-IsoOnly` を付けて ISO を作り（`C:\PCRecoveryBuild\PCRecovery_日付.iso`）、第 2 世代の仮想マシンの DVD に入れて起動する

### うまくいかないとき

| 出たメッセージ | すること |
|---|---|
| 「スクリプトの実行が無効」 | 手順 5 の `Set-ExecutionPolicy` の行を先に実行する |
| 「Windows ADK（展開ツール）が見つかりません」「WinPE アドオンが見つかりません」 | 手順 1 をやり直す（ADK と WinPE アドオンの両方） |
| 「USB メモリが見つかりません」 | 差し直す。USB ハブではなく PC 本体に差す |
| 「USB の容量が足りません」 | 大きい USB を使うか、最後に ` -SkipInstallWim` を付ける |
| USB から起動しない（セキュアブートの警告など） | ADK と ISO を新しい版にして作り直す。だめなら BIOS でセキュアブートを一時的に切る |
| 回復メニューで文字が □ になる | 作成時に「FontSupport が見つかりません」と出ていないか確かめ、WinPE アドオンを入れ直して作り直す |

## ISO だけ作る（いちばん簡単）

`RecoveryUSB\build-iso.cmd` をダブルクリックするだけ。管理者の許可を1回求めたあと、`PCRecovery_日付.iso` ができて、**デスクトップに置かれ、エクスプローラーで開く**。

**おすすめ：Windows 11 の ISO を `build-iso.cmd` と同じフォルダー（`RecoveryUSB`）に置いてから実行する**（v2.0.2〜）。

```
RecoveryUSB\
  build-iso.cmd
  Build-RecoveryUsb.ps1
  Win11_25H2_Japanese_x64.iso   ← ここに置く（名前は何でもいい）
```

- 置いた ISO を自動で見つけて、修復の材料（install.wim。Pro のエディション）と純正の回復環境（winre.wim）を取り出し、**回復 ISO の中に入れる**。ISO 1つをコピーするだけで、「システムファイルを直す」が USB の材料を使えるようになる。
- できる ISO は約 6〜8GB（Windows の版で変わる）。時間は 30〜50 分くらい。作業フォルダー（`C:\PCRecoveryBuild`）のドライブに 20GB ほど空きが要る。
- 途中でウィンドウを閉じて止めても、次に実行したとき残ったマウントを自動で外してから作り直す（v2.0.2〜）。外せないと出たときは、PC を再起動してからもう一度実行する。
- ISO が複数あるときは、いちばん新しいものを使う（できあがりの `PCRecovery_*.iso` は無視する）。Windows 11 の新しい版が出たら、古い ISO と入れ替えて作り直す。
- Windows の ISO を置かなければ、今までどおり材料無しの小さい ISO（約 0.5GB・10〜20 分）を作る。修復は PC の中の部品だけで行う。
- できた ISO は Ventoy の USB の好きなフォルダーにコピーすれば Ventoy から起動できる（Hyper-V の DVD にも使える）。Ventoy で起動したとき、ISO の中の install.wim が見つからないと出たら、下の `-Ventoy` で作る（install.wim を USB の `PCRecovery\sources` に置く方式）。
- `*.iso` は `.gitignore` 済みなので、Git で管理していても ISO がコミットされることはない。

## Ventoy で使う（v1.3.0〜）

Ventoy の USB をもう使っているなら、専用の USB を作らなくてよい。回復メニューを ISO にして、Ventoy の USB に置く。**Ventoy の USB の中身は消さない。**

1. Ventoy の USB を差す（ラベルが `Ventoy` のまま）
2. 管理者の PowerShell で、`-Ventoy` を付けて作成スクリプトを動かす

```powershell
cd C:\Tools\PCInfoTool\RecoveryUSB
Set-ExecutionPolicy -Scope Process Bypass -Force
.\Build-RecoveryUsb.ps1 -IsoPath D:\ISO\Win11_24H2_Japanese_x64.iso -Ventoy
```

3. Ventoy の USB に次ができる（Ventoy の USB が複数あるときは `-VentoyDrive E:` で指定）

| 場所 | 中身 |
|---|---|
| `PCRecovery\PCRecovery_日付.iso` | 回復メニューの ISO。Ventoy のメニューでこれを選ぶ（前の版の ISO は消して置き換える） |
| `PCRecovery\sources\install.wim` | システムファイル修復の材料 |
| `PCRecovery\PCRecoveryLogs\`・`Backup\`・`scratch\` | 作業記録・ログ、データの退避先、DISM の作業場所 |

4. 直したい PC で Ventoy から起動し、`PCRecovery_日付.iso` を選ぶ（モードを聞かれたら「通常モード」）。あとは専用 USB と同じ回復メニューが開く。

- ISO だけを Ventoy の USB にコピーしても動く（最初の起動で、回復メニューがラベル `Ventoy` のパーティションに `PCRecovery` フォルダーを作る）。ただし install.wim が無いので、修復は PC の中の部品だけで行う。
- Ventoy は `.wim`・`.iso` も起動メニューに出すので、ログ・退避・イメージ（`PCImages`）のフォルダーには `.ventoyignore` を置いて、メニューに出ないようにしている。
- 代替機のイメージ（保存・戻す）は Ventoy の USB にも保存できる（exFAT なので 4GB を超えても大丈夫）。容量が足りなければ外付けディスクか、PC の中の保存領域を使う。
- 「純正の回復環境で再起動」ボタンは Ventoy では使えない。Ventoy で Windows 11 のインストール ISO を起動して「コンピューターを修復する」を選べば、同じ回復環境が使える。
- セキュアブートの PC では、Ventoy の初回起動で鍵の登録（Enroll Key）が要る（Ventoy の説明どおり）。

## 作り方（オプションの説明）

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
| `-Ventoy` / `-VentoyDrive E:` | Ventoy の USB に ISO と PCRecovery フォルダー（install.wim など）を置く。USB の中身は消さない |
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

ボタンは **やりたいこと別のグループ**に分けて並べてある（v2.0.0〜）。上から順に見て、近いものを押せばいい。各ボタンの下に短い説明が出る。迷ったら、いちばん上の「おまかせ修復」から。

**まず試す**

| ボタン | やること |
|---|---|
| おまかせ修復（まずこれ） | 止まった更新の取り消し → 起動の仕組み → エラーチェック → システムファイルの修復 を順にまとめて行う。更新失敗で起動しないときは、まずこれ |

**起動しない・ループする**

| ボタン | やること |
|---|---|
| 起動の仕組みを直す | EFI（BIOS ならシステム予約）パーティションを自動で見つけて `bcdboot`。今の BCD は USB に保存してから。**EFI パーティションが無い PC は C を約 300MB 縮めて作り直す**、セーフモードで止まる設定（safeboot）を解除、BCD が壊れていたら退避して作り直し、BIOS はアクティブ化と `bootsect` も行う。だめなら EFI パーティションをフォーマットして作り直すか聞く |
| 自動修復ループを止めて原因を見る | 「自動修復を準備しています」をくり返して進まないのを止める（`bcdedit` で自動修復と再起動の繰り返しを切る）。あわせて**最後のブルースクリーンの停止コード**（意味付き）と、最近入ったドライバーを表示して、原因の当たりを付ける |
| レジストリの破損を直す | 「レジストリを読み込めません／壊れています」等のとき、バックアップ（`RegBack`）からレジストリを戻す。戻す前の分は退避する |
| 止まった更新を取り消す | `DISM /RevertPendingActions`。起動のたびに「更新を元に戻しています」を繰り返すときに |
| 更新プログラムを外す | 入った日時の新しい順に一覧を出し、チェックしたものを `DISM /Remove-Package` で外す |

**ディスク・ファイル**

| ボタン | やること |
|---|---|
| ディスクのエラーチェック | `chkdsk /f`（念入りなら `/r`） |
| システムファイルを直す | USB の install.wim を材料に `DISM /RestoreHealth` → オフラインの `SFC`。版が違うときは確認を出す |
| 空き容量を作る | C が満杯で起動・更新できないとき、前の Windows（`Windows.old`）・更新の残骸・一時ファイル・各ユーザーの Temp・ごみ箱をチェックで選んで消す。消す前に目安の容量を出す |
| ディスクの健康状態を見る | ディスクの SMART 情報（代替処理済みセクタ・寿命など）を読む。危ないなら「修復より交換」の判断材料に |

**ドライバー・ログ**

| ボタン | やること |
|---|---|
| 問題のドライバーを外す | 最近入ったサードパーティのドライバーを一覧（日付・提供元つき）で出し、選んだものを `DISM /Remove-Driver` でオフラインで外す。ドライバー原因のブルースクリーンに |
| ログを保存する | CBS.log・dism.log・SrtTrail.txt・Panther・イベントログ・ミニダンプ・ディスク構成・BCD を USB に集める |

**データ・アカウント**

| ボタン | やること |
|---|---|
| データを退避する | ユーザーを選んで、デスクトップ・ドキュメント・写真などを USB や外付けディスクへコピー（robocopy）。v2.1.0〜：ブラウザー（お気に入り・パスワード）・メール・Windows の資格情報・ソフト一覧／プロダクトキー・付箋／IME 辞書もまとめて退避できる。→ 下の「データの退避でとれるもの」 |
| パスワードを消す（ローカル） | ローカルアカウントのパスワードを忘れたお客様用。選んだアカウントのパスワードを**次の起動で空にする**（ログイン画面に穴は残さない）。→ 下の「ローカルパスワードを忘れたとき」 |
| 管理者を有効にする | 組み込みの管理者（`Administrator`）が無効で、他に管理者が居なくなったとき、次の起動で有効にする（同じく SYSTEM 権限の初回起動スクリプト方式） |

**セーフモード・回復環境**

| ボタン | やること |
|---|---|
| セーフモードの切り替え | 次の起動からセーフモード（ネットワークあり）にする／通常の起動に戻す |
| 純正の回復環境で再起動 | USB の中の Windows RE で起動し直す（スタートアップ修復・システムの復元・「最新の品質更新プログラムをアンインストール」など）。**Ventoy で起動したときはこのボタンは使えない**（下の「Ventoy で使う」参照） |

**代替機（貸し出し）**

| ボタン | やること |
|---|---|
| イメージを保存（貸出前） | Windows のドライブを丸ごと `DISM /Capture-Image` で WIM にして、外付けディスクなどの `PCImages\シリアル\日時\image.wim` に保存する（メモ付き） |
| イメージから戻す（返却後） | 保存したイメージを選び、Windows のドライブをフォーマット → `DISM /Apply-Image` → `bcdboot` で、保存した時点に戻す |

- **BitLocker** でロックされているときは「BitLocker 解除」ボタンが出る。回復キー ID が表示されるので、その ID のキー（48 桁）を Microsoft アカウントや管理者に確かめて入れる。キーはログに残さない。
- 作業の記録は USB の `PCRecoveryLogs\日時\actions.log` に残る。直した PC の `ProgramData\PCInfoTool\recovery_last.txt` にも短い記録を残すので、次に Windows が起動して PCInfoTool が動くと、「前回メンテナンス」に付けて PC管理へ送られる（PCInfoTool v1.26.0〜）。
- メニューを閉じても、黒い画面で `menu` と打てばもう一度開ける。

## 代替機のイメージ（貸出前に保存 → 返却後に戻す）

貸し出しのたびにソフトをアンインストールしなくても、貸出前の状態に丸ごと戻せる（回復メニュー v1.1.0〜）。

1. **準備**：代替機を、お客様に渡せる状態にする（Windows Update・Office のライセンス認証・PCInfoTool の「代替機の同期対策」まで）。
2. **保存**：回復 USB と、保存先の外付け SSD / HDD（NTFS か exFAT。使用量の 7 割くらいの空き）をつなぐ。Windows の「**再起動**」から USB で起動し（「シャットダウン」のあとだと高速スタートアップで正しく保存できないことがある）、「代替機（貸し出し）」の「イメージを保存」。メモ（例：貸出前）を付けて保存する。30 分〜1 時間ほど。回復 USB のデータ用パーティションにも置けるが、たいてい容量が足りないので外付けディスクがおすすめ。
3. **貸し出す**。
4. **返却されたら**：お客様のデータが残っていないか確かめる（要るなら「データを退避する」）。USB と外付けディスクをつないで起動し、「代替機（貸し出し）」の「イメージから戻す」。この PC（シリアル）のイメージが上に並ぶので選び、`YES` と入れると、フォーマット → イメージを戻す → 起動の仕組みの作り直しまで自動で進む。終わったら USB を抜いて再起動。

- **ディスクが1台だけで外付けが無いとき**（v1.2.0〜）：保存先で「（この PC の中に保存領域を作る）」を選ぶと、C ドライブを縮めて、空いたところに保存用のパーティション（ラベル `PCIMAGES`）を作って保存する。大きさは使用量から目安を出し（使用量の 7 割 × 1.3）、変えられる。C には 15 GB 以上の空きを残す。Windows ではドライブ文字を付けないので、エクスプローラーには出ない（お客様が消したり見たりしない）。回復 USB は起動のたびにこの領域を見つけて、保存先とイメージの一覧に「この PC の中の保存領域」として出す。2回目からは同じ領域に保存し、空きが足りなければ同じ PC の古いイメージを消すか聞く。**同じディスクなので、ディスクが壊れたときはイメージも失われる**（代替機を元に戻す置き場所と割り切る）。要らなくなったら、Windows のディスクの管理で `PCIMAGES` のボリュームを削除し、C を拡張する。
- ほかの PC のイメージ（シリアルが違う）は灰色で出て、選ぶと強く止める。ドライバー・ライセンスが合わないので、同じ PC のイメージだけを戻す。
- 戻すのは Windows のドライブ（C:）だけ。EFI・回復パーティションはそのまま。
- BitLocker でロックされていたら、先に「BitLocker 解除」をする。戻したあとは暗号化が外れた状態になる。
- 戻した記録は PC に残り、次に Windows が起動して PCInfoTool が動くと PC管理へ送られる。
- 回復 USB を作り直す（`Build-RecoveryUsb.ps1`）と、新しいメニューが入る。

## データの退避でとれるもの（v2.1.0〜）

「データ・アカウント」→「データを退避する」で、フォルダーに加えて次のものをチェックで選べる。退避先は `Backup\PC名_日時\ユーザー名\` で、中に **`戻し方.txt`**（何がどこにあって、どう戻すか）が一緒にできる。

| チェック | とれるもの | 新しい PC に持っていけるか |
|---|---|---|
| ブラウザー | Edge・Chrome・Brave：お気に入り・パスワード・自動入力・履歴・設定（プロファイルごと）。お気に入りは **HTML にも書き出す**。Firefox：お気に入り・パスワード・履歴など | お気に入りの HTML と Firefox は **持っていける**。Edge／Chrome のパスワードは**同じ PC の同じユーザーだけ**（下の注意） |
| メール | Outlook の PST（`AppData\Local\Microsoft\Outlook` にあるもの）・署名・宛先の候補、Thunderbird、Becky!、Windows Live メール | 持っていける（宛先の候補は同じ版の Outlook のみ） |
| Windows の資格情報 | 資格情報マネージャー（共有フォルダー・社内システムなどの保存パスワード）・ユーザーの証明書の元データ | **同じ PC の同じユーザーだけ** |
| ソフト一覧などの記録 | `PC情報とソフト一覧.txt`・`ソフト一覧.csv`（Excel で開ける）：入っていたソフト（ストアアプリも）、**Windows のプロダクトキー**、サインインしていた Microsoft／Office のアカウント、プリンター、ネットワークドライブ、Wi-Fi の名前 | 記録なのでそのまま使える。入れ直しの確認に |
| 付箋・IME の辞書 | 付箋（Sticky Notes）、Microsoft IME と Google 日本語入力のユーザー辞書 | 持っていける |

- **`.crd`（資格情報のバックアップ）は回復 USB では作れない**。`.crd` は、Windows が起動していて、そのユーザーでサインインしている状態でしか作れない（コントロール パネル → 資格情報マネージャー → Windows 資格情報 →「資格情報のバックアップ」）。回復 USB では、その元データ（Credentials・Vault・Protect）をコピーする。
- Edge／Chrome のパスワードと Windows の資格情報は、**Windows の暗号化がユーザー（とそのパスワード）に結びついている**ので、戻せるのは「同じ PC の同じユーザー」だけ。Windows の入れ直しや別の PC では使えない。新しい PC へは、ブラウザーの同期（Microsoft／Google アカウント）か、直った PC でブラウザーの「パスワードのエクスポート（CSV）」を使う。
- プロダクトキーが `VK7JG-…`（Pro）や `YTMG3-…`（Home）のときは汎用キー。デジタルライセンスか BIOS のキーで認証されているので、入れ直せば自動で認証される。
- Wi-Fi のパスワードは PC ごとに暗号化されているので、記録には名前（と暗号の種類）だけを出す。
- 退避データにはパスワードなどが入る。作業が終わったら消すか、お客様に返す。

## ローカルパスワードを忘れたとき（「データ・アカウント」→「パスワードを消す」）

パスワードを忘れたお客様の PC で使う。ログイン画面を書き換える方法（utilman のすり替え）だと穴が残るので、別の方法にしている。

1. 回復 USB で起動して「データ・アカウント」の「パスワードを消す（ローカル）」を押す
2. この PC のローカルアカウントが一覧で出る（Microsoft アカウント・特別なアカウントは外して表示）。空にするアカウントにチェックを付ける
3. `YES` と入れると、**次に Windows が起動したとき、いちど SYSTEM 権限でパスワードを空にする小さなスクリプト**を仕込む（`Windows\Temp\pcfix_firstboot.ps1`。`SYSTEM\Setup` の `CmdLine`／`SetupType=2` を使う。「管理者を有効にする」も同じ仕組み）
4. USB を抜いて Windows を起動する。黒い画面が少し出たあと、パスワードなしでサインインできる。スクリプトと仕掛けは実行後に自分で消える

- **ローカルアカウントのパスワードだけ**を空にする。Microsoft アカウント（メールでサインイン）・PIN・BitLocker には効かない。アカウント名が日本語でも大丈夫。
- BitLocker でロックされているときは、先に「BitLocker 解除」をする。
- やったことは PC に記録され、次に PCInfoTool が動くと PC管理へ送られる。

## Hyper-V で試す

作った ISO は、実機の前に Hyper-V で起動を確かめると早い（Windows 10/11 Pro 以上）。

1. Hyper-V が無効なら、管理者の PowerShell で `Enable-WindowsOptionalFeature -Online -FeatureName Microsoft-Hyper-V -All` を実行して再起動
2. 管理者の PowerShell で、テスト用の VM を作って ISO から起動する（ISO のパスは自分のものに置き換える）

   ```powershell
   New-VM -Name PCRecoveryTest -Generation 2 -MemoryStartupBytes 2GB -NewVHDPath C:\HyperV\PCRecoveryTest.vhdx -NewVHDSizeBytes 64GB
   Set-VMMemory PCRecoveryTest -DynamicMemoryEnabled $false
   Add-VMDvdDrive -VMName PCRecoveryTest -Path "$env:USERPROFILE\Desktop\PCRecovery_20261219.iso"
   Set-VMFirmware PCRecoveryTest -FirstBootDevice (Get-VMDvdDrive PCRecoveryTest)
   Start-VM PCRecoveryTest; vmconnect localhost PCRecoveryTest
   ```

3. 「Press any key to boot from CD or DVD」が出たらすぐキーを押す（遅れるとネットワーク起動に行って止まる。そのときは VM をリセット）

- メモリは 2GB 以上・動的メモリはオフにする（WinPE はメモリ上で動くので、少ないと回復メニューが開かない）。
- セキュアブートはオンのまま（テンプレート「Microsoft Windows」）で起動できる。**Ventoy の USB を VM で試すときは**、セキュアブートをオフにするか、テンプレートを「Microsoft UEFI 証明機関」にする。
- Hyper-V の画面は 1024x768 になることが多い。回復メニューは画面に入りきらないとき、自動でスクロールバー付きの大きさになる（v2.0.1〜）。
- **修復ボタンまで試すとき**は、同じ Hyper-V に Windows 11 の VM（第2世代・セキュリティで TPM を有効）を作り、**チェックポイントを取ってから**わざと壊して（例：`bcdedit /set {default} safeboot minimal`、C を空き容量ぎりぎりまで埋める）回復 ISO をつないで直す。終わったらチェックポイントに戻せば何度でも試せる。
- BIOS（古い PC）の動きは、第1世代の VM で試せる。

## 注意

- 作ったあと、まず仮想マシン（Hyper-V など）か手元の PC で起動できるか確かめる。
- セキュアブートで起動できないときは、ADK と ISO を新しい版にして作り直す。
- Windows のイメージは自社の保守作業に使うためのもの。USB をお客様に渡したり配ったりしない。
- 修復の材料（install.wim）は、直す PC と同じ版（ビルド）ほどよく効く。版がかなり違う PC では DISM が材料を使えないことがある。
