# GitHub Releases 用 ZIP

ソース配布用 ZIP を作るには、ルートから次を実行します。Excel や GitHub へのログインは不要です。

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\Validate.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\Package.ps1
```

`VERSION` を元に、`dist` に以下を生成します。

- `LinuxLogFormatter-<バージョン>-source.zip`：ソース・設定・スクリプト・テスト・ドキュメント。
- 同名の `.zip.sha256`：ZIP 全体の SHA-256。
- `LinuxLogFormatter-<バージョン>-release-notes.md`：GitHub Releases の説明欄用テキスト。

ZIP は製品名とバージョンのフォルダーを一つ含みます。`.git`、`.build`、テスト実行結果、他の配布アーカイブは含めません。全ファイルの SHA-256 を `PACKAGE-MANIFEST.sha256` に記載し、ZIP 作成後に全エントリーを読み戻して検証します。ZIP 内のタイムスタンプを固定するため、同じソースと実行環境では同じアーカイブを再生成できます。

このスクリプトはソース配布専用で、`.xlam` を含めません。対象 Excel でのビルド・統合テストが完了するまでは、GitHub Releases で **Pre-release** とし、ソース配布版であることを明記してください。

GitHub のリポジトリで新しい Release を作成し、説明欄に生成されたリリース説明文を貼り付け、ZIP と `.sha256` を添付します。`Package.ps1` 自体はタグ作成、push、GitHub への公開を行いません。
