Attribute VB_Name = "TestLogFormatter"
Option Explicit

Public Sub RunFormatterTests()
    Dim book As Excel.Workbook, sheet As Excel.Worksheet, cell As Excel.Range, text As String
    Dim i As Long, outputStart As Long, expected As Long, originalColor As clsColorSpan, nowColor As clsColorSpan
    Dim oldScreen As Boolean, oldEvents As Boolean, oldStatus As Variant, oldCancel As XlEnableCancelKey
    Dim failed As Boolean, description As String, big() As Variant, started As Single
    On Error GoTo Failed
    Set book = Application.Workbooks.Add(xlWBATWorksheet)
    Set sheet = book.Worksheets(1)
    text = "root@server:~# echo 日本語" & vbCrLf & "結果 " & ChrW$(&H2603) & vbCr & "error" & vbLf & "> output"
    Set cell = sheet.Range("A1")
    cell.Value2 = text
    cell.Font.Name = "Arial": cell.Font.Size = 12: cell.Font.Bold = True
    cell.Font.Italic = True: cell.Font.Underline = xlUnderlineStyleSingle
    cell.Font.Color = RGB(0, 128, 0)
    cell.Interior.Color = RGB(240, 240, 210)
    outputStart = InStr(text, "結果")
    cell.Characters(outputStart, 2).Font.Color = RGB(0, 0, 255)
    cell.Characters(1, 1).Font.ThemeColor = xlThemeColorAccent1
    cell.Characters(1, 1).Font.TintAndShade = 0.4
    Set originalColor = New clsColorSpan
    originalColor.Capture cell.Characters(1, 1).Font
    sheet.Range("A2").Formula = "=1+1"
    sheet.Range("A4").Value = CVErr(xlErrNA)
    sheet.Range("A5").Value2 = 12
    oldScreen = Application.ScreenUpdating: oldEvents = Application.EnableEvents
    oldStatus = Application.StatusBar: oldCancel = Application.EnableCancelKey
    FormatRange sheet.Range("A1:A5"), False
    TestAssert cell.Value2 = text, "Original text and separators preserved"
    For i = 1 To Len(text)
        If i < InStr(text, vbCr) Then
            expected = RGB(255, 0, 0)
        ElseIf i >= outputStart And i < outputStart + 2 Then
            expected = RGB(0, 0, 255)
        Else
            expected = RGB(0, 128, 0)
        End If
        TestAssert cell.Characters(i, 1).Font.Color = expected, "Character color at " & i
        TestAssert cell.Characters(i, 1).Font.Bold, "Bold at " & i
        TestAssert cell.Characters(i, 1).Font.Italic, "Italic at " & i
        TestAssert cell.Characters(i, 1).Font.Underline = xlUnderlineStyleSingle, "Underline at " & i
        TestAssert cell.Characters(i, 1).Font.Size = 12, "Size at " & i
        TestAssert cell.Characters(i, 1).Font.Name = "Arial", "Font name at " & i
    Next
    TestAssert cell.Interior.Color = RGB(240, 240, 210), "Background preserved"
    TestAssert sheet.Range("A2").Formula = "=1+1", "Formula skipped"
    TestAssert IsEmpty(sheet.Range("A3").Value2), "Blank skipped"
    TestAssert IsError(sheet.Range("A4").Value2), "Error skipped"
    TestAssert sheet.Range("A5").Value2 = 12, "Numeric cell skipped"
    TestAssert Application.ScreenUpdating = oldScreen And Application.EnableEvents = oldEvents, "Application switches restored"
    TestAssert Application.StatusBar = oldStatus And Application.EnableCancelKey = oldCancel, "Application status restored"
    UndoLast
    Set nowColor = New clsColorSpan
    nowColor.Capture cell.Characters(1, 1).Font
    TestAssert originalColor.SameColor(nowColor), "Theme and tint restored"
    TestAssert cell.Characters(2, 1).Font.Color = RGB(0, 128, 0), "Original command color restored"
    TestAssert cell.Characters(outputStart, 1).Font.Color = RGB(0, 0, 255), "Output color after undo"
    sheet.Range("C1:D1").Merge
    sheet.Range("C1").Value2 = "server:~ # ls"
    FormatRange sheet.Range("C1:D1"), False
    TestAssert sheet.Range("C1").Characters(1, 1).Font.Color = RGB(255, 0, 0), "Merged cell"
    UndoLast
    sheet.Range("C1").Font.Color = RGB(0, 128, 0)
    FormatRange sheet.Range("D1"), False
    TestAssert sheet.Range("C1").Font.Color = RGB(0, 128, 0), "Partly selected merge skipped"
    sheet.Range("F1").Value2 = "user@host:~$ pwd"
    sheet.Range("F2").Value2 = "root@host:~# ls"
    sheet.Range("H2").Value2 = "server:~> ls"
    FormatRange Application.Union(sheet.Range("F1"), sheet.Range("H2")), False
    TestAssert sheet.Range("F1").Font.Color = RGB(255, 0, 0), "Disjoint first area"
    TestAssert sheet.Range("H2").Font.Color = RGB(255, 0, 0), "Disjoint second area"
    TestAssert sheet.Range("F2").Font.Color <> RGB(255, 0, 0), "Outside selection"
    UndoLast
    sheet.Range("J1").Value2 = "root@server:~# find /tmp \"
    sheet.Range("J2").Value2 = "> -type f"
    FormatRange sheet.Range("J1:J2"), False
    TestAssert sheet.Range("J2").Font.Color = RGB(255, 0, 0), "Adjacent continuation"
    UndoLast
    sheet.Range("J2").ClearContents
    sheet.Range("J3").Value2 = "> output"
    FormatRange sheet.Range("J1:J3"), False
    TestAssert sheet.Range("J3").Font.Color <> RGB(255, 0, 0), "Continuation stops at blank gap"
    UndoLast
    PasteText "=1+1" & vbCrLf & "+1" & vbLf & "-1" & vbCr & "@test" & vbLf & "'quote" & vbLf & "root@host:~# echo" & vbTab & "x", sheet.Range("L1"), False
    For i = 1 To 6
        TestAssert Not sheet.Cells(i, 12).HasFormula, "Pasted text is never a formula"
    Next
    TestAssert sheet.Range("L1").Value2 = "=1+1", "Equals preserved"
    TestAssert sheet.Range("L5").Value2 = "'quote", "Apostrophe preserved"
    TestAssert sheet.Range("L6").Value2 = "root@host:~# echo" & vbTab & "x", "Tab preserved"
    TestAssert IsEmpty(sheet.Range("M6").Value2), "No accidental column splitting"
    UndoLast
    TestAssert Application.CountA(sheet.Range("L1:L6")) = 0, "Paste undo"
    sheet.Range("L1").NumberFormat = "0.000"
    sheet.Range("L1").Font.ColorIndex = xlColorIndexAutomatic
    sheet.Range("L1").Font.Italic = True
    PasteText "root@host:~# ls", sheet.Range("L1"), False
    TestAssert CanRestoreUndo(), "Paste has valid undo snapshot"
    UndoLast
    TestAssert sheet.Range("L1").NumberFormat = "0.000", "Blank cell number format restored"
    TestAssert sheet.Range("L1").Font.ColorIndex = xlColorIndexAutomatic, "Automatic color restored"
    TestAssert sheet.Range("L1").Font.Italic, "Blank cell font restored"
    text = "output " & ChrW$(&HD83D) & ChrW$(&HDE00) & vbLf & "root@host:~# echo " & ChrW$(&HD83D) & ChrW$(&HDE00)
    sheet.Range("R1").Value2 = text
    FormatRange sheet.Range("R1"), False
    TestAssert sheet.Range("R1").Value2 = text, "Supplementary Unicode preserved"
    TestAssert sheet.Range("R1").Characters(1, 1).Font.Color <> RGB(255, 0, 0), "Unicode output untouched"
    TestAssert sheet.Range("R1").Characters(sheet.Range("R1").Characters.Count, 1).Font.Color = RGB(255, 0, 0), "Unicode command colored"
    UndoLast
    FormatRange sheet.Range("F1"), False
    sheet.Range("F1").Characters(1, 1).Font.Color = RGB(1, 2, 3)
    TestAssert Not CanRestoreUndo(), "Manual command color change refuses undo"
    failed = ExpectPasteFailure("new", sheet.Range("F1"))
    TestAssert failed And sheet.Range("F1").Value2 = "user@host:~$ pwd", "Overwrite prohibited"
    FormatRange sheet.Range("F1"), False
    sheet.Range("F1").Value2 = "edited"
    TestAssert Not HasUndo(), "Editing invalidates undo"
    sheet.Protect
    failed = ExpectFormatFailure(sheet.Range("F1"))
    TestAssert failed, "Protected sheet refusal"
    TestAssert Application.ScreenUpdating = oldScreen And Application.EnableEvents = oldEvents, "State preserved after refusal"
    sheet.Unprotect
    ' 不正なカスタムルールで処理途中に例外を起こし、既変更セルのロールバックを検査。
    TestFailureRollback sheet
    ReDim big(1 To 10000, 1 To 1)
    For i = 1 To 10000: big(i, 1) = "user@host:~$ pwd": Next
    sheet.Range("P1:P10000").Value2 = big
    started = Timer
    FormatRange sheet.Range("P:P"), False
    TestAssert sheet.Range("P10000").Characters(1, 1).Font.Color = RGB(255, 0, 0), "10000-row formatting"
    Debug.Print "10000-row formatting seconds: "; Timer - started
    UndoLast
    book.Close False
    Exit Sub
Failed:
    description = Err.Description
    If Not book Is Nothing Then book.Close False
    Err.Raise vbObjectError + 210, , description
End Sub

Private Function ExpectPasteFailure(ByVal text As String, ByVal target As Excel.Range) As Boolean
    On Error GoTo Expected
    PasteText text, target, False
    Exit Function
Expected:
    ExpectPasteFailure = True
End Function

Private Function ExpectFormatFailure(ByVal target As Excel.Range) As Boolean
    On Error GoTo Expected
    FormatRange target, False
    Exit Function
Expected:
    ExpectFormatFailure = True
End Function

Private Sub TestFailureRollback(ByVal sheet As Excel.Worksheet)
    Dim rule As New clsPromptRule, beforeColor As Long, oldStatus As Variant, oldEvents As Boolean
    Dim oldScreen As Boolean, failed As Boolean
    sheet.Range("N1").Value2 = "root@host:~# pwd"
    sheet.Range("N2").Value2 = "unmatched output"
    beforeColor = sheet.Range("N1").Font.Color
    oldStatus = Application.StatusBar: oldEvents = Application.EnableEvents: oldScreen = Application.ScreenUpdating
    rule.Name = "Invalid": rule.Pattern = "^[": rule.Enabled = True
    PromptRules.Add rule
    failed = ExpectFormatFailure(sheet.Range("N1:N2"))
    PromptRules.Remove PromptRules.Count
    TestAssert failed, "Runtime expression error"
    TestAssert sheet.Range("N1").Font.Color = beforeColor, "Error rolls back previous cells"
    TestAssert Application.StatusBar = oldStatus And Application.EnableEvents = oldEvents And _
        Application.ScreenUpdating = oldScreen, "State restored on runtime error"
End Sub
