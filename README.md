# PC情報取得ツール（PCInfoTool）

PCの情報を集めて PC管理パッケージ（[pc-package](https://github.com/peaceurayasu/pc-package)）へ送り、メンテナンス処理を行う Windows 用ツール。本体は `PCInfoTool.ps1` で、ps2exe で exe にして配る。

## 送信先URLについて

このリポジトリは公開なので、`PCInfoTool.ps1` の `GasUrl` はダミー（`ここにデプロイIDを入れる`）にしてある。exe を作る前に、手元で本物のウェブアプリURL（`https://script.google.com/macros/s/…/exec`）に差し替えること。差し替えた ps1 はコミットしない。

差し替えずに使う場合は、exe と同じフォルダーに `config.json` を置けば、そこに書いた `GasUrl` が使われる（このPCに設定がまだ無いときだけ）。`config.json` には本物のURLやAPIトークンが入るので、リポジトリには入れない（`.gitignore` 済み）。

## ファイルの保存形式

`PCInfoTool.ps1` は BOM 付き UTF-8・改行 CRLF で保存する。BOM が無いと、Windows PowerShell 5.1 で直接実行したときに日本語が文字化けして動かないことがある。`.gitattributes` で、Git が改行を書き換えないようにしてある。
