# PC情報取得ツール（PCInfoTool）

PCの情報を集めて PC管理パッケージ（[pc-package](https://github.com/peaceurayasu/pc-package)）へ送り、メンテナンス処理を行う Windows 用ツール。本体は `PCInfoTool.ps1` で、ps2exe で exe にして配る。

## exe の作り方と送信先URL（v1.10.0〜：build.ps1）

送信先のURLは exe の中に入れる。リポジトリは公開なので、`PCInfoTool.ps1` の URL はダミーのままにして、exe は `build.ps1` で作る。`build.ps1` が一時ファイルに本物のURLを入れてから ps2exe にかけるので、手で ps1 を書き換える必要はない。

```powershell
# 初回だけ
Install-Module ps2exe -Scope CurrentUser
```

```powershell
.\build.ps1 -GasUrl "https://script.google.com/macros/s/（デプロイID）/exec"
```

「デジタル署名されていません」で止まるとき（ネットから落としたファイルは実行を止められる）は、`build.cmd` をダブルクリックするか、コマンドプロンプトで `build.cmd -GasUrl "…"` と打つ。実行ポリシーを変えずに動き、ps1 のブロックも外す。

毎回URLを打たないなら、同じフォルダーに `build.local.json`（コミットしない・`.gitignore` 済み）を置いて `.\build.ps1` だけで作れる。

```json
{ "GasUrl": "https://script.google.com/macros/s/（デプロイID）/exec", "ApiToken": "" }
```

URLが入っていない（ダミーのまま）ときは作らずに止まる。exe は管理者で動く形（`-requireAdmin`）で作るので、起動し直し（昇格のための2回起動）が無くなり起動が速い。できた exe は PC管理の「収集ツールの配布」に登録すると、各PCが自動で更新する。

GAS を新しく「デプロイ」し直すとURLが変わる。URLを変えずに中身だけ更新するには、「デプロイを管理」→ 既存のデプロイを編集 →「新バージョン」にする。URLが変わったときは exe を作り直して配る。

## 送信先とトークンの扱い（基本は「トークンなしの仮受付」を開いた運用）

- 送信先は exe に入っているURLを使う。各PCの設定（`C:\ProgramData\PCInfoTool\config.json`）に古いURLが残っていても使わない。
- 設定画面の「送信先URL（上書き）」に入れたURLが届かない・PC管理ではない（旧受信GASなど）ときは、exe のURLで送り直し、届いたら上書きを自動で消す（v1.10.0）。
- APIトークンは空でよい（仮受付に入り、PC管理で本当の顧客へ移す）。登録済みのPCはトークンなしでもシリアルで元の機器に入る。
- 古いトークン（作り直した・顧客を無効にした）を断られたら、トークンなし（仮受付）で送り直し、届いたらこのPCのトークンを消す（v1.10.0）。仮受付を閉じているときは届かない。
- 送信先URLが入っていない exe を起動すると、画面に赤字で知らせる。

USB で持ち歩く `config.json`（exe と同じフォルダー。このPCに設定がまだ無いときだけ読む）に `GasUrl` を書いた場合は、その場で指定した上書きとして扱う。

## ファイルの保存形式

`PCInfoTool.ps1` は BOM 付き UTF-8・改行 CRLF で保存する。BOM が無いと、Windows PowerShell 5.1 で直接実行したときに日本語が文字化けして動かないことがある。`.gitattributes` で、Git が改行を書き換えないようにしてある。

## 古い版（v1.8.x）のPCを新しくする

v1.8.x は、APIトークンが空だと更新の問い合わせ自体をしない（画面には「最新バージョンです」と出る）。そのため、トークンなし（仮受付）で動かしている v1.8.x のPCは、サーバーで新しい版を配っても自動では入れ替わらない。この仕様は古い exe の中に入っているので、サーバー側からは変えられない。

1回だけ手で入れ替える。USB などに `update-pcinfotool.cmd` と新しい `PCInfoTool.exe` を同じフォルダーに入れ、そのPCで `update-pcinfotool.cmd` をダブルクリックする。スタートアップのタスク（`PCInfoTool_Startup`）から入っている場所を見つけて、古い exe を `.bak` に残してから入れ替える。設定（`C:\ProgramData\PCInfoTool`）はそのまま。v1.9.1 以降になれば、トークンなしでも自動で更新される。

## USBメモリから起動したとき（v1.12.0〜）

USBメモリ（USB接続のSSD/HDDも）の `PCInfoTool.exe` を起動すると、`C:\PCInfoTool\PCInfoTool.exe` にコピーして、そちらで起動し直す。ログ・自動起動・自動更新はすべて C の exe を使うので、USB を抜いても動き続ける。

- C の exe が同じか新しい版なら上書きしない（古い版に戻さない）。
- USB の同じフォルダーに `config.json`（設定の見本）があれば、一緒にコピーする。
- 自動起動のタスクが USB など別の場所を指していたら、C の exe に向け直す。
- コピーできなかったときは、そのまま USB で動く。
