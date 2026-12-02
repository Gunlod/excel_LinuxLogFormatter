# 開発者向け情報

## 開発環境

VS Code、Git、Windows PowerShell 5.1 以降、Excel 2016 以降を使用します。実行時は Excel/VBA、Windows API、Windows 標準 COM だけを使用します。正規表現・ファイル操作は遅延バインディングです。ソースのバージョン管理を開始する場合は `git init` を実行します。

## 構成

| ファイル / モジュール | 責務 |
|---|---|
| `VERSION` | バージョンの唯一の入力元 |
| `config/default-rules.ini` | 標準ルールの唯一の入力元 |
| `modPromptDetector` / `clsPromptRule` | 正規表現・代替判定・継続状態・原文位置 |
| `modLogFormatter` | 対象範囲の抽出と Characters の着色 |
| `modClipboard` | Unicode クリップボード API・安全な貼り付け |
| `modUndo` / `clsUndoEntry` / `clsColorSpan` | 文字色の保存・検証・復元 |
| `clsUndoWatcher` | セル編集・ブック終了時の Undo 無効化 |
| `clsAppState` | Excel の一時的な状態変更と復元 |
| `modSettings` | スキーマ検査・設定読み込み・保存 |
| `frmSettings.frm` / `.layout.json` | UserForm コードとコントロール定義 |
| `modRibbon` / `customUI14.xml` | リボンのコールバックと UI |
| `scripts/Common.ps1` | 共通処理・標準モジュール生成・パッケージ検証 |

`modDefaults.bas` はビルド時に INI から生成します。`modMain.bas` の `@@VERSION@@` もビルド時に置換します。これらを手動で複製・編集しないでください。

## UserForm の再現

`.frm` の `'--CODE--` 以降がコード本体です。Build.ps1 は `VBComponents.Add(3)` でフォームを作成し、JSON に従ってデザイナーにコントロールを追加してからコードを挿入します。これにより `.frx` のバイナリを手動管理せず、テキストソースから同じフォームを再現できます。`.frm` だけを VBE の通常インポートで取り込む手順は想定していません。

イベントを追加したら JSON に同名のコントロールを定義してください。`Validate.ps1` が重複名、イベントの接続先、フォーム外へのはみ出しを検査します。フォント倍率・DPI の実表示は手動確認が必要です。

## 文字コード

Git 上の VBA / JSON / XML / INI は UTF-8 です。`.ps1` は Windows PowerShell 5.1 が正しく読むよう BOM を付けます。VBE への `.bas` / `.cls` インポートはシステム ANSI コードページへ変換します。損失が発生する場合は停止します。フォームコードの挿入は COM の Unicode 文字列で行います。

VBA の `Len` による UTF-16 位置と Excel の Characters のカウントが異なる環境では、サロゲートペアを数えて位置を変換します。未知の数え方なら誤った箇所へ着色せず中止します。対応 Excel での絵文字テストが必要です。

## ビルド

`Build.ps1` は対応 Excel の有無と VBProject アクセスを確認し、モジュール、クラス、フォームを構築します。Excel 形式55で一時的な `.xlam` を保存して COM を終了し、ZIP パッケージに RibbonX パートを追加します。

ルートの `_rels/.rels` に 2007 UI extensibility リレーションを追加し、`[Content_Types].xml` に XML パートの Content Type を追加します。XML、VBA パート、アドインの Content Type を検証してから `dist` へコピーします。失敗したビルドは成功と表示しません。診断用の `.build/<GUID>` は失敗時に残す場合があります。作業ログはそこに保存しません。

ビルドスクリプトは、対象ブック、マクロセキュリティ、既存の VBA 参照設定を変更しません。Excel 標準の VBA/Excel/Office と、フォーム生成時の MSForms 参照を使用します。COM の終了処理は成功・失敗の両経路で実行します。

## テスト

`Validate.ps1` は PowerShell 構文、UTF-8/ANSI 変換、モジュールの構造、フォームと RibbonX、実際の `VBScript.RegExp` と fixture の適合性を検査します。VBA コンパイラーではなく、Excel の書式操作も実行しません。

`Build.ps1 -IncludeTests` と `Test-Excel.ps1` は Excel 内の `RunAllTests` を実行します。データは合成ログのみ、ブックはテスト専用です。設定の保存テストも `tests/results` に限定します。テスト終了時に利用前のメモリー上の設定へ戻します。テストがダイアログで停止した場合は、マクロのブロックやコンパイルエラーを Excel で確認してください。

最終的な対象環境の確認は [Verification.md](Verification.md) に記録します。初回の開発環境は Excel 2010 のため統合テストを実行できていません。静的検証の成功を VBA の成功として扱わないでください。

## 設計上の判断

- 書式変更は文字色のみ。テーマ色と自動色は RGB へ単純化せず、元の種類と TintAndShade を保持します。
- 貼り付けの既存データ上書きは禁止します。別ブックへの Range.Copy は式の参照・名前・検証規則などの完全復元を保証できないため採用していません。
- Undo スナップショットはメモリー内のみです。永続ファイル、ログ、外部サービスに元データを置きません。
- Application.Calculation は変更しません。ScreenUpdating、EnableEvents、StatusBar、EnableCancelKey は元の値へ復元します。
- DoEvents は100セルごと。処理中は再入を禁止し、エラーと Esc は同じロールバック経路へ進みます。
- 行・列全体の選択でも UsedRange と文字列定数に絞り、空白や数式を総当たりしません。

## 参照資料

- [Range.Characters](https://learn.microsoft.com/en-us/office/vba/api/excel.range.characters)：部分文字列の書式変更。
- [CustomUI2](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-customui2/452a58ae-cb0a-4926-83f8-fb1cbaa6114c)：2009/07 名前空間と 2007 リレーション。
- [AddIns.Add](https://learn.microsoft.com/en-us/office/vba/api/excel.addins.add)、[AddIn.Installed](https://learn.microsoft.com/en-us/office/vba/api/excel.addin.installed)：アドインの登録と有効化・無効化。
