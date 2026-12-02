# インストール手順

## 前提

Windows 10 / 11、デスクトップ版 Excel 2016 以降、Windows PowerShell 5.1 以降を使用します。管理者権限は不要です。現時点の開発環境では対象 Excel がなく、バイナリは未生成です。まず対応環境でビルドとテストを行ってください。

## ビルド

1. 作業フォルダーをローカルの書き込み可能な場所へ配置します。
2. Excel の［ファイル］→［オプション］→［トラスト センター］→［トラスト センターの設定］→［マクロの設定］で、［VBA プロジェクト オブジェクト モデルへのアクセスを信頼する］をビルド時に許可します。組織ポリシーに従ってください。
3. プロジェクトルートで次を実行します。

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\Validate.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\Build.ps1 -IncludeTests
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\Test-Excel.ps1
```

統合テストにはマクロを実行できる状態が必要です。VBA プロジェクトへのアクセス許可とマクロの実行許可は別の設定です。署名や信頼済みの場所など、利用組織で承認された方法を使用します。スクリプトはこれらを変更しません。

4. [確認表](Verification.md)に沿って画面と実機動作を確認します。
5. 配布用を生成します。

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\Build.ps1
```

成果物は `dist\LinuxLogFormatter.xlam` です。ビルド時だけ必要な VBProject アクセス許可は、作業後に元の状態へ戻せます。利用時には必要ありません。

## 自動登録

Excel をすべて終了して実行します。

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\Install.ps1
```

`%APPDATA%\Microsoft\AddIns\LinuxLogFormatter.xlam` にコピーし、Excel の AddIns コレクションへ登録して有効化します。Excel を再起動して「Linux Log Formatter」タブを確認します。`-WhatIf` で変更予定だけを表示できます。

## 手動登録

1. 生成した `.xlam` をユーザーの AddIns フォルダーへコピーします。
2. Excel の［ファイル］→［オプション］→［アドイン］で、管理対象を［Excel アドイン］にして［設定］を開きます。
3. ［参照］から `.xlam` を選び、有効にします。
4. マクロがブロックされる場合は、入手元と内容を確認したうえで組織の承認済みの手順で許可します。ファイルにインターネット由来のブロックがある場合は、ファイルのプロパティも確認します。

## 更新

Excel を終了し、新バージョンをビルドしてから `Install.ps1` を実行します。Excel が起動中、または配置先がロック中なら停止します。既存ファイルは更新処理中に退避します。設定ファイルは独立しているため更新時にも保持します。

更新に失敗した場合は元のファイルと有効状態の復元を試みます。復元に失敗して `.previous` ファイルが残った場合は、内容を確認して復旧するまで次の更新を停止します。

## 削除

Excel をすべて終了します。

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\Uninstall.ps1
```

アドインを無効化してファイルを削除します。設定も削除する場合は `-RemoveSettings` を付けます。削除対象はこの製品の既知の設定ファイル3件だけです。未知のファイルや設定ディレクトリ自体は削除しません。Excel のアドイン一覧に無効な項目が残る場合は、Excel の画面から該当項目を選択し、存在しない項目の削除確認に従います。

## エラーへの対処

| 症状 | 確認する内容 |
|---|---|
| Excel 2016 or later is required | COM に登録されている Excel のバージョン。複数の Office がある場合も対象版が起動することを確認 |
| VBA project access failed | VBProject アクセス許可と組織のポリシー |
| ANSI 変換で失敗 | Windows の非 Unicode プログラム用言語。CP932 を含む日本語対応コードページを使用 |
| リボンが出ない | 登録状態、マクロ許可、ファイルブロック、Excel の再起動 |
| 登録・コピーが失敗 | Excel の残存プロセス、ファイルロック、保存先のアクセス権 |
| Excel がブックを作成できない | 対応バージョン、Office の状態、一時フォルダー・ディスクの利用可否。ビルドは成功扱いにしない |
