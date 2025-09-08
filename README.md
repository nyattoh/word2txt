Word（.docx/.docm）からTXTと画像を抽出（エクスプローラー右クリック）

できること
- エクスプローラーの右クリックメニューに「Extract Text+Images」を追加（.docx/.docm）。
- 同一フォルダにプレーンテキストを `<ファイル名>.txt` として保存。
- 同一フォルダに埋め込み画像（`word/media`）を `<ファイル名>_<画像名>.<拡張子>` として保存。
- Microsoft Word は不要（ZIP + XML 解析で実装）。

構成ファイル
- `scripts/extract-docx.ps1`: 抽出本体（単体実行も可能）。
- `scripts/register-context-menu.ps1`: 右クリックメニューを登録（ユーザー単位）。
- `scripts/unregister-context-menu.ps1`: 右クリックメニューを削除。

インストール（管理者不要）
1) PowerShell を開く。
2) 実行ポリシーを緩和: `Set-ExecutionPolicy -Scope CurrentUser -ExecutionPolicy Bypass -Force`
3) 右クリックメニューを登録: `.\scripts\register-context-menu.ps1`

使い方
- エクスプローラーで `.docx` または `.docm` を右クリック → `テキスト+画像を抽出`。
- 同じフォルダに `yourfile.txt` と `yourfile_image1.png` などが出力されます。
- 同名ファイルがある場合は `(1)` などの連番を自動付与します。

コマンドライン実行
- `powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\extract-docx.ps1 .\yourfile.docx`

注意点
- 対応拡張子: `.docx`, `.docm`（旧 `.doc` は非対応）。
- 段落や改行（`w:br`）、タブ（`w:tab`）は反映しますが、箇条書き番号や脚注、ヘッダー/フッターのテキスト等は簡易的な扱いです。
- 画像は `word/media` の実体をそのままコピーします。既存ファイルがある場合は自動的に重複回避します。

アンインストール
- `.\scripts\unregister-context-menu.ps1` を実行。
