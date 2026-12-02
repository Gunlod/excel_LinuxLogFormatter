# Linux Log Formatter

Linux の作業ログを Excel に貼り付けた際、コマンド入力行だけを赤字にする VBA アドインです。標準出力・標準エラー出力の文字色や、既存の太字・罫線・背景色などを維持します。MIT License。

**現在の状態：ソースとビルドスクリプトを作成済み。標準正規表現のサンプル検証を実行済み。対象 Excel での VBA コンパイル・統合テスト・画面確認は未実施です。この環境の Excel は 2010 のため、`dist/LinuxLogFormatter.xlam` は未生成です。** [検証状況](docs/Verification.md)を参照してください。

## 主な機能

- 選択セル、複数行・列、非連続範囲、セル内改行、結合セルのコマンド行を `Range.Characters` で着色。
- SLES / openSUSE、RHEL / Rocky / AlmaLinux / CentOS、Ubuntu / Debian、FQDN、仮想環境名、日時付きプロンプトに対応。
- バックスラッシュによる継続行を判定。色・判定ルール・各種オプションを日本語 UserForm で設定。
- クリップボードの Unicode テキストを1行1セルで縦に貼り付け。タブはセル内に保持し、数式として評価しない。
- 直前の操作を独自に取り消し。編集後のセルには安全検査を実施。
- ログの保存・外部送信・テレメトリーは行わず、対象ブックも保存しません。

## 動作環境

Windows 10 / 11、デスクトップ版 Excel 2016 以降または Microsoft 365、32bit / 64bit を対象とします。Web 版 Excel と Mac は非対応です。ビルドには Windows PowerShell 5.1 以降と、対象バージョンの Excel が必要です。利用時に Python や追加ランタイムは不要です。

通常の判定は遅延バインディングの `VBScript.RegExp` を使用します。利用できない環境では標準3系統だけを簡易判定します。カスタム正規表現の保存・利用には正規表現エンジンが必要です。

## ビルドとインストール

Excel の［ファイル］→［オプション］→［トラスト センター］→［トラスト センターの設定］→［マクロの設定］で、ビルド時に **VBA プロジェクト オブジェクト モデルへのアクセスを信頼する** を有効にします。ビルドスクリプトはセキュリティ設定を変更しません。組織のポリシーで禁止されている場合は管理者の承認済みの手順に従ってください。

プロジェクトのルートで次を実行します。

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\Validate.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\Build.ps1
```

`dist/LinuxLogFormatter.xlam` が生成されたら、Excel をすべて終了してインストールします。

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\Install.ps1
```

保存先は `%APPDATA%\Microsoft\AddIns\LinuxLogFormatter.xlam` です。再起動した Excel に「Linux Log Formatter」タブが表示されます。手動登録、更新、マクロの許可方法は[インストール手順](docs/Installation.md)に記載しています。

## 使い方

1. ログが入ったセルを選択します。
2. リボンの［コマンド行を赤字化］を押します。
3. 取り消す場合はアドインの［元に戻す］を押します。

クリップボードから取り込む場合は、空のセルを選択して［貼り付けて整形］を押します。貼り付け先に既存の値・数式がある場合は上書きできません。完全な復元を保証できない状態での上書きを禁止する安全仕様です。

既存のログへの整形では値を変更しません。数式、エラー、空白、数値セルを除外します。保護シート・読み取り専用ブックは処理しません。結合範囲の全体が選択されていなければ、その結合セルをスキップします。

## プロンプトとルール

```text
server:~ # ls -la
server:/home/user> pwd
[root@server ~]# ls
[user@server tmp]$ hostname
user@server:/tmp$ pwd
(.venv) user@server:~$ python main.py
[2026-12-02 09:00:00] root@server:~# ls
```

［判定ルール設定］でルール名・正規表現・有効状態を指定し、［追加］または［編集を反映］します。上から順に判定します。正規表現は **行頭 `^` からプロンプト末尾とその後の空白まで** を一致させてください。後続のコマンド有無は別途確認します。例：独自の `CUSTOM> run` 用には `^CUSTOM>[ \t]*` を登録します。タイムスタンプは正規表現へ渡す前に取り除き、着色には含めます。

HEX（`#FF0000`）または RGB（`255,0,0`）で色を変更できます。サンプル欄の［判定テスト］で、保存前に判定結果を確認できます。不正な正規表現は無効状態のルールを含めて保存しません。設定は `%APPDATA%\LinuxLogFormatter\settings.ini` に保存します。ログやサンプル入力は保存しません。

## アンインストール

Excel をすべて終了し、次を実行します。

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\Uninstall.ps1
# 設定も削除する場合
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\Uninstall.ps1 -RemoveSettings
```

## 開発・テスト

ソースは UTF-8、PowerShell スクリプトは Windows PowerShell 5.1 用に BOM 付き UTF-8 です。ビルドはシステム ANSI コードページへ VBA ソースを変換します。日本語を表現できないコードページの場合は損失変換せず停止します。日本語システムロケールの Windows を推奨します。バージョン番号は `VERSION` が唯一の入力元です。

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\Build.ps1 -IncludeTests
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\Test-Excel.ps1
```

テスト用ビルドでセルの部分文字色、既存書式、数式除外、Unicode、取り消し、設定保存、10,000行、保護シート、エラー時のロールバックを検査します。テストでは一時的な検証用ブックを使用し、ユーザーのブックには触れません。配布用は `-IncludeTests` を外して再ビルドしてください。[開発手順](docs/Development.md)、[仕様](docs/Specification.md)、[手動確認表](docs/Verification.md)も参照してください。

GitHub Releases 向けのソース配布 ZIP は `scripts/Package.ps1` で作成できます。[リリース用 ZIP の手順](docs/Releasing.md)を参照してください。

## 制限とトラブルシューティング

- 出力がプロンプトと同じ形なら、入力と出力を完全に区別できません。検出結果を確認してください。
- 任意の PS1、ANSI エスケープシーケンス、複雑な引用符、ヒアドキュメント、対話型プログラム、リモート接続の多重プロンプトは非対応です。引用中・コメント・ヒアドキュメントを含む継続判定は保守的に停止します。
- 継続状態は同一セル内、または同じ列の連続して選択された通常セル間で引き継ぎます。空白・数式・非選択の行・結合セルをまたぎません。
- 簡易代替判定は ASCII のホスト名・ユーザー名・パスに制限されます。正規表現による標準判定は日本語パスも扱います。
- 貼り付けは空セルのみ。結合セル・テーブル・配列数式・スピル範囲への貼り付けを禁止します。最終改行に対応する余分な空セルは作らず、途中の空行は保持します。1行32,767文字、クリップボード32MBまでです。
- 独自 Undo は直前の1操作のみ、同じ Excel セッション内で利用できます。対象の値を編集したりブックを閉じたりすると無効です。他のマクロが Excel イベントを無効にしたまま同じ値を再入力したケースなど、すべての履歴の検出までは保証できません。
- 条件付き書式により表示色が優先される場合があります。アドインは条件付き書式を変更しません。
- ［元に戻す］はこのアドインの専用ボタンを使用してください。VBA の操作は Excel 標準の Undo 履歴を消すことがあります。
- ビルドで Excel のバージョンエラーが出る場合は Excel 2016 以降を使用してください。VBProject エラーは前述のアクセス許可を確認します。
- リボンが表示されない場合はアドイン登録とマクロの許可、ファイルのプロパティのブロック状態を確認します。［すべてのマクロを有効にする］への恒久的な変更は不要です。
- 設定が壊れている場合は警告して初期設定を使用します。設定画面から保存すると再作成します。

ライセンス全文は [LICENSE](LICENSE) を参照してください。
