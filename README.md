# PC情報取得ツール（PCInfoTool）

PCの情報を集めて PC管理パッケージ（[pc-package](https://github.com/peaceurayasu/pc-package)）へ送り、メンテナンス処理を行う Windows 用ツール。本体は `PCInfoTool.ps1` で、ps2exe で exe にして配る。

## 送信先URLについて（v1.9.0〜：exe に埋め込む）

送信先のURLは exe の中に入れる。`PCInfoTool.ps1` の上のほうにある次の行を、exe を作る前に手元で本物のウェブアプリURLへ差し替えてから ps2exe にかける。差し替えた ps1 はコミットしない（このリポジトリは公開なので、ここではダミーのままにしておく）。

```powershell
$script:BuiltInGasUrl   = "https://script.google.com/macros/s/ここにデプロイIDを入れる/exec"
$script:BuiltInApiToken = ""   # 顧客ごとに exe を作るなら、その顧客の受信トークンを入れてもよい
```

各PCの設定（`C:\ProgramData\PCInfoTool\config.json`）に古いURLが残っていても、exe に入っているURLが使われる。別のサーバーに送りたいPCだけ、設定画面の「送信先URL（上書き）」に入れる（空欄なら exe のURL）。

USB で持ち歩く `config.json`（exe と同じフォルダー。このPCに設定がまだ無いときだけ読む）に `GasUrl` を書いた場合は、その場で指定した上書きとして扱う。`config.json` には本物のURLやAPIトークンが入るので、リポジトリには入れない（`.gitignore` 済み）。

APIトークンは顧客ごとに違うので、ふだんは各PCの設定に保存する（`$script:BuiltInApiToken` は、PCの設定が空のときだけ使う）。

## ファイルの保存形式

`PCInfoTool.ps1` は BOM 付き UTF-8・改行 CRLF で保存する。BOM が無いと、Windows PowerShell 5.1 で直接実行したときに日本語が文字化けして動かないことがある。`.gitattributes` で、Git が改行を書き換えないようにしてある。
