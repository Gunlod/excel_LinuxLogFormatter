Attribute VB_Name = "modMain"
Option Explicit

Public Function AppVersion() As String
    ' VERSION ファイルを元にビルド時に置換する。
    AppVersion = "@@VERSION@@"
End Function

Public Sub ShowSettings()
    EnsureSettings
    frmSettings.Show
End Sub

Public Sub ShowHelp()
    MsgBox "1. ログのセル範囲を選択します。" & vbCrLf & _
        "2. ［コマンド行を赤字化］を押します。" & vbCrLf & _
        "3. 取り消す場合は［元に戻す］を押します。" & vbCrLf & vbCrLf & _
        "SLES、RHEL、Ubuntu形式、タイムスタンプ、仮想環境に対応します。" & vbCrLf & _
        "［貼り付けて整形］は空の範囲に1行1セルで貼り付けます。タブは保持します。" & vbCrLf & _
        "設定画面で色・正規表現・継続行を変更できます。" & vbCrLf & vbCrLf & _
        "プロンプトと同形の出力は区別できません。ヒアドキュメントや複雑なシェル構文は非対応です。" & _
        vbCrLf & "保護シート・読み取り専用ブックは処理しません。対象ブックは保存しません。" & vbCrLf & _
        "詳しくは同梱の README.md を参照してください。", vbInformation, "Linux Log Formatter の使い方"
End Sub

Public Sub ShowAbout()
    MsgBox "Linux Log Formatter" & vbCrLf & "Version " & AppVersion() & vbCrLf & _
        "MIT License", vbInformation, "バージョン情報"
End Sub
