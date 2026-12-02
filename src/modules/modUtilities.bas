Attribute VB_Name = "modUtilities"
Option Explicit

Public Function HasNonWhitespace(ByVal text As String) As Boolean
    HasNonWhitespace = (Len(Trim$(Replace(text, vbTab, " "))) > 0)
End Function

Public Function IsHorizontalSpace(ByVal ch As String) As Boolean
    IsHorizontalSpace = (ch = " " Or ch = vbTab)
End Function

Public Function TrimHorizontal(ByVal text As String) As String
    Do While Len(text) > 0
        If Not IsHorizontalSpace(Left$(text, 1)) Then Exit Do
        text = Mid$(text, 2)
    Loop
    Do While Len(text) > 0
        If Not IsHorizontalSpace(Right$(text, 1)) Then Exit Do
        text = Left$(text, Len(text) - 1)
    Loop
    TrimHorizontal = text
End Function

Public Function SplitLogLines(ByVal text As String) As Collection
    Dim result As New Collection, first As Long, i As Long, ch As String
    first = 1
    i = 1
    Do While i <= Len(text)
        ch = Mid$(text, i, 1)
        If ch = vbCr Or ch = vbLf Then
            result.Add Array(first, i - first, Mid$(text, first, i - first))
            If ch = vbCr And Mid$(text, i + 1, 1) = vbLf Then i = i + 1
            first = i + 1
        End If
        i = i + 1
    Loop
    result.Add Array(first, Len(text) - first + 1, Mid$(text, first))
    Set SplitLogLines = result
End Function

Public Sub RequireWritable(ByVal target As Excel.Range)
    If target.Parent.Parent.ReadOnly Then Err.Raise vbObjectError + 101, , "読み取り専用ブックには書き込めません。"
    If target.Parent.ProtectContents Then Err.Raise vbObjectError + 102, , "保護されたシートは処理できません。"
End Sub

Public Function FullySelected(ByVal target As Excel.Range, ByVal selectionRange As Excel.Range) As Boolean
    Dim overlap As Excel.Range
    Set overlap = Application.Intersect(target, selectionRange)
    If overlap Is Nothing Then Exit Function
    FullySelected = (overlap.CountLarge = target.CountLarge)
End Function

Public Sub ShowError(ByVal description As String, Optional ByVal address As String = "")
    If Len(address) > 0 Then description = description & vbCrLf & "対象セル: " & address
    MsgBox description, vbExclamation, "Linux Log Formatter"
End Sub

Public Function ColorHex(ByVal color As Long) As String
    ColorHex = "#" & Right$("0" & Hex$(color And 255), 2) & _
        Right$("0" & Hex$((color \ 256) And 255), 2) & Right$("0" & Hex$((color \ 65536) And 255), 2)
End Function

Public Function FontSignature(ByVal font As Object) As String
    FontSignature = CStr(font.Name) & vbNullChar & CStr(font.Size) & vbNullChar & _
        CStr(font.Bold) & vbNullChar & CStr(font.Italic) & vbNullChar & CStr(font.Underline) & vbNullChar & _
        CStr(font.Strikethrough) & vbNullChar & CStr(font.Superscript) & vbNullChar & _
        CStr(font.Subscript) & vbNullChar & CStr(font.ThemeFont)
End Function

Public Sub CharacterSpan(ByVal cell As Excel.Range, ByVal first As Long, ByVal count As Long, _
                         ByRef excelFirst As Long, ByRef excelCount As Long)
    Dim text As String, i As Long, pairsBefore As Long, pairsWithin As Long, pairs As Long
    Dim code As Long, nextCode As Long
    text = CStr(cell.Value2)
    excelFirst = first: excelCount = count
    If cell.Characters.Count = Len(text) Then Exit Sub
    i = 1
    Do While i < Len(text)
        code = AscW(Mid$(text, i, 1)) And &HFFFF&
        nextCode = AscW(Mid$(text, i + 1, 1)) And &HFFFF&
        If code >= &HD800& And code <= &HDBFF& And nextCode >= &HDC00& And nextCode <= &HDFFF& Then
            pairs = pairs + 1
            If i < first Then pairsBefore = pairsBefore + 1
            If i >= first And i < first + count Then pairsWithin = pairsWithin + 1
            i = i + 1
        End If
        i = i + 1
    Loop
    If cell.Characters.Count <> Len(text) - pairs Then
        Err.Raise vbObjectError + 104, , "Excelの文字位置を安全に変換できないため処理を中止しました。"
    End If
    excelFirst = first - pairsBefore
    excelCount = count - pairsWithin
End Sub

Public Function ParseColor(ByVal text As String) As Long
    Dim parts As Variant, r As Long, g As Long, b As Long, i As Long
    text = Trim$(text)
    If Left$(text, 1) = "#" Then
        If Len(text) <> 7 Then GoTo Invalid
        For i = 2 To 7
            If InStr(1, "0123456789ABCDEF", UCase$(Mid$(text, i, 1)), vbBinaryCompare) = 0 Then GoTo Invalid
        Next
        r = CLng("&H" & Mid$(text, 2, 2))
        g = CLng("&H" & Mid$(text, 4, 2))
        b = CLng("&H" & Mid$(text, 6, 2))
    Else
        parts = Split(text, ",")
        If UBound(parts) <> 2 Then GoTo Invalid
        For i = 0 To 2
            If Not IsNumeric(Trim$(parts(i))) Then GoTo Invalid
            If CDbl(parts(i)) <> Fix(CDbl(parts(i))) Then GoTo Invalid
            If CDbl(parts(i)) < 0 Or CDbl(parts(i)) > 255 Then GoTo Invalid
        Next
        r = CLng(parts(0)): g = CLng(parts(1)): b = CLng(parts(2))
    End If
    ParseColor = RGB(r, g, b)
    Exit Function
Invalid:
    Err.Raise vbObjectError + 103, , "色は #RRGGBB または 255,0,0 の形式で指定してください。"
End Function
