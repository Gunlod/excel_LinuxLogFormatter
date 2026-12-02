Attribute VB_Name = "modClipboard"
Option Explicit

#If VBA7 Then
Private Declare PtrSafe Function OpenClipboard Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function CloseClipboard Lib "user32" () As Long
Private Declare PtrSafe Function GetClipboardData Lib "user32" (ByVal format As Long) As LongPtr
Private Declare PtrSafe Function GlobalLock Lib "kernel32" (ByVal handle As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalUnlock Lib "kernel32" (ByVal handle As LongPtr) As Long
Private Declare PtrSafe Function GlobalSize Lib "kernel32" (ByVal handle As LongPtr) As LongPtr
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" _
    (ByVal destination As LongPtr, ByVal source As LongPtr, ByVal bytes As LongPtr)
#Else
Private Declare Function OpenClipboard Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function CloseClipboard Lib "user32" () As Long
Private Declare Function GetClipboardData Lib "user32" (ByVal format As Long) As Long
Private Declare Function GlobalLock Lib "kernel32" (ByVal handle As Long) As Long
Private Declare Function GlobalUnlock Lib "kernel32" (ByVal handle As Long) As Long
Private Declare Function GlobalSize Lib "kernel32" (ByVal handle As Long) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" _
    (ByVal destination As Long, ByVal source As Long, ByVal bytes As Long)
#End If

Public Function ClipboardText() As String
#If VBA7 Then
    Dim handle As LongPtr, pointer As LongPtr, bytes As LongPtr
#Else
    Dim handle As Long, pointer As Long, bytes As Long
#End If
    Dim text As String, nullPos As Long, description As String, opened As Boolean
    On Error GoTo Failed
    If OpenClipboard(0) = 0 Then Err.Raise vbObjectError + 140, , "クリップボードを開けません。もう一度お試しください。"
    opened = True
    handle = GetClipboardData(13) ' CF_UNICODETEXT
    If handle = 0 Then Err.Raise vbObjectError + 141, , "クリップボードにプレーンテキストがありません。"
    bytes = GlobalSize(handle)
    If bytes < 2 Or bytes > 33554432 Then Err.Raise vbObjectError + 142, , "クリップボードのサイズが不正または32MBを超えています。"
    pointer = GlobalLock(handle)
    If pointer = 0 Then Err.Raise vbObjectError + 143, , "クリップボードを読み取れません。"
    text = String$(CLng(bytes \ 2), vbNullChar)
    CopyMemory StrPtr(text), pointer, (bytes \ 2) * 2
    GlobalUnlock handle
    pointer = 0
    CloseClipboard
    opened = False
    nullPos = InStr(text, vbNullChar)
    If nullPos > 0 Then text = Left$(text, nullPos - 1)
    ClipboardText = text
    Exit Function
Failed:
    description = Err.Description
    If pointer <> 0 Then GlobalUnlock handle
    If opened Then CloseClipboard
    Err.Raise vbObjectError + 144, , description
End Function

Public Sub PasteAndFormat()
    On Error GoTo Failed
    If TypeName(Application.Selection) <> "Range" Then Err.Raise vbObjectError + 145, , "貼り付け先セルを選択してください。"
    PasteText ClipboardText(), Application.ActiveCell, True
    Exit Sub
Failed:
    ShowError Err.Description
End Sub

Public Sub PasteText(ByVal text As String, ByVal origin As Excel.Range, Optional ByVal notify As Boolean = True)
    Dim lines As Collection, line As Variant, i As Long, count As Long, destination As Excel.Range
    Dim cell As Excel.Range, entry As clsUndoEntry, state As New clsAppState, started As Boolean
    Dim spans As Collection, span As Variant, continuation As Boolean, commands As Long
    Dim oldFormat As String, description As String, address As String, lastCell As Excel.Range
    Dim excelFirst As Long, excelCount As Long
    On Error GoTo Failed
    RequireWritable origin
    EnsureSettings
    If Len(text) = 0 Then Exit Sub
    Set lines = SplitLogLines(text)
    count = lines.Count
    ' 最後の改行は空セルを余分に追加しない。内部の空行は保持する。
    line = lines(count)
    If count > 1 And CLng(line(1)) = 0 Then count = count - 1
    If origin.Row + count - 1 > origin.Parent.Rows.Count Then Err.Raise vbObjectError + 146, , "貼り付け先がシートの最終行を超えます。"
    Set destination = origin.Cells(1, 1).Resize(count, 1)
    ' 値・数式・書式の完全復元を保証できない上書きは事前に禁止する。
    If Application.CountA(destination) > 0 Then
        If notify Then MsgBox "既存データがあります。完全な復元を保証するため、上書きはできません。空の範囲を選択してください。", _
            vbExclamation, "上書きの確認"
        Err.Raise vbObjectError + 147, , "既存データへの上書きは禁止されています。"
    End If
    For Each cell In destination.Cells
        address = cell.Address(External:=True)
        If cell.MergeCells Or cell.HasArray Or HasSpill(cell) Or InTable(cell) Then
            Err.Raise vbObjectError + 148, , "結合セル、配列数式、スピル範囲、テーブルには貼り付けできません。"
        End If
    Next
    state.Begin
    BeginUndo
    started = True
    For i = 1 To count
        line = lines(i)
        Set cell = destination.Cells(i, 1)
        address = cell.Address(External:=True)
        ' DoEvents 後に入力先が編集されていても上書きしない。
        RequireWritable cell
        If Not IsEmpty(cell.Value2) Or cell.HasFormula Or cell.MergeCells Or cell.HasArray _
            Or HasSpill(cell) Or InTable(cell) Then
            Err.Raise vbObjectError + 152, , "処理中に貼り付け先の状態が変わったため中止しました。"
        End If
        If CLng(line(1)) > 32767 Then Err.Raise vbObjectError + 149, , "1行の長さがExcelのセル上限32767文字を超えています。"
        If CLng(line(1)) > 0 Then
            Set entry = NewUndoEntry(cell, CStr(line(2)))
            entry.WasPaste = True
            entry.OriginalNumberFormat = CStr(cell.NumberFormat)
            Set entry.OriginalColor = New clsColorSpan
            entry.OriginalColor.Capture cell.Font
            entry.OriginalFontSignature = FontSignature(cell.Font)
            AddUndo entry
            ' 一時的に文字列書式を指定し、式としての評価を防ぐ。
            Set lastCell = cell
            oldFormat = CStr(cell.NumberFormat)
            cell.NumberFormat = "@"
            cell.Value2 = CStr(line(2))
            cell.NumberFormat = oldFormat
            Set lastCell = Nothing
            If cell.HasFormula Or StrComp(CStr(cell.Value2), CStr(line(2)), vbBinaryCompare) <> 0 Then
                Err.Raise vbObjectError + 150, , "文字列をそのまま貼り付けられないため中止しました。"
            End If
            Set spans = DetectText(CStr(line(2)), continuation)
            For Each span In spans
                CharacterSpan cell, CLng(span(0)), CLng(span(1)), excelFirst, excelCount
                entry.CaptureSpan excelFirst, excelCount
                With cell.Characters(excelFirst, excelCount).Font
                    .Color = SettingColor
                    .TintAndShade = 0
                End With
                entry.ExpectSpan excelFirst, excelCount
                commands = commands + 1
            Next
        Else
            continuation = False
        End If
        If i Mod 100 = 0 Then
            Application.StatusBar = "Linux Log Formatter: 貼り付け " & i & " / " & count & "（Escで中断）"
            DoEvents
        End If
    Next
    CommitUndo
    started = False
    state.Restore
    If notify And SettingCompletion Then ShowResult count, commands, 0
    Exit Sub
Failed:
    description = Err.Description
    If Err.Number = 18 Then description = "貼り付けを中断しました。変更を復元します。"
    If started Then
        Application.EnableCancelKey = xlDisabled
        On Error Resume Next
        If Not lastCell Is Nothing Then lastCell.NumberFormat = oldFormat
        RollbackUndo
        If Err.Number <> 0 Then description = description & vbCrLf & "復元に失敗しました: " & Err.Description
        On Error GoTo 0
    End If
    state.Restore
    If notify Then ShowError description, address Else Err.Raise vbObjectError + 151, , description
End Sub

Private Function HasSpill(ByVal cell As Excel.Range) As Boolean
    Dim value As Variant
    ' Excel 2016 には HasSpill がないため、このプロパティのみ遅延呼出する。
    On Error GoTo Unsupported
    value = CallByName(cell, "HasSpill", VbGet)
    If Not IsNull(value) Then HasSpill = CBool(value)
Unsupported:
End Function

Private Function InTable(ByVal cell As Excel.Range) As Boolean
    Dim table As Excel.ListObject
    For Each table In cell.Parent.ListObjects
        If Not Application.Intersect(cell, table.Range) Is Nothing Then
            InTable = True
            Exit Function
        End If
    Next
End Function
