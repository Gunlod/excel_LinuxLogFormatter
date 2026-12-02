# 実装計画

1. UTF-8 の VBA ソースと RibbonX を管理し、PowerShell が Office の ANSI コードページへ変換してインポートする。
2. 判定器は Excel に依存させず、行の開始位置と長さを返す。CRLF / LF / CR をそのまま走査する。継続状態は同じ列の連続する選択セル間だけ引き継ぐ。
3. Characters.Font.Color だけを変更する。変更前の RGB / テーマ色 / 自動色 / TintAndShade をメモリーに保持し、取り消し前に値・結合状態・変更箇所の色を検査する。
4. クリップボードは Unicode Windows API で取得する。空セルへの縦方向貼り付けのみ許可し、完全な復元を保証できない既存データの上書きは禁止する。
5. 設定はバージョン付き UTF-16 INI を APPDATA に保存する。UserForm のコントロールはビルド時に構築するため、環境依存の frx はソースに必要としない。
6. Excel COM によるビルド、OOXML 構造検査、Excel 内 VBA テストと環境に依存しない構造検査を用意する。
