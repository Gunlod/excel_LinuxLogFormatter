Attribute VB_Name = "modLogFormatter"
Option Explicit

Public Sub FormatSelection()
    If TypeName(Application.Selection) <> "Range" Then
        ShowError "処理するセルを選択してください。"
        Exit Sub
    End If
    FormatRange Application.Selection, True
End Sub

Public Sub FormatRange(ByVal target As Excel.Range, Optional ByVal notify As Boolean = True)
    Dim state As New clsAppState, cells As Collection, cell As Excel.Range, entry As clsUndoEntry
    Dim lastRow As Object, pending As Object, col As String, key As String, continuation As Boolean
    Dim spans As Collection, span As Variant, processed As Long, skipped As Double, commands As Long
    Dim address As String, message As String, started As Boolean
    Dim excelFirst As Long, excelCount As Long
    On Error GoTo Failed
    RequireWritable target
    EnsureSettings
    Set cells = CandidateCells(target)
    skipped = target.CountLarge - cells.Count
    If cells.Count = 0 Then
        If notify And SettingCompletion Then ShowResult 0, 0, skipped
        Exit Sub
    End If
    Set lastRow = CreateObject("Scripting.Dictionary")
    Set pending = CreateObject("Scripting.Dictionary")
    state.Begin
    BeginUndo
    started = True
    For Each cell In cells
        address = cell.Address(External:=True)
        processed = processed + 1
        col = CStr(cell.Column)
        continuation = False
        If lastRow.Exists(col) Then
            If CLng(lastRow(col)) + 1 = cell.Row Then continuation = CBool(pending(col))
        End If
        If cell.MergeCells Then continuation = False
        Set spans = DetectText(CStr(cell.Value2), continuation)
        If spans.Count > 0 Then
            Set entry = NewUndoEntry(cell, CStr(cell.Value2))
            AddUndo entry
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
        End If
        lastRow(col) = cell.Row
        pending(col) = continuation And Not cell.MergeCells
        If processed Mod 100 = 0 Then
            Application.StatusBar = "Linux Log Formatter: " & processed & " / " & cells.Count & " セル（Escで中断）"
            DoEvents
        End If
    Next
    CommitUndo
    started = False
    state.Restore
    If notify And SettingCompletion Then ShowResult processed, commands, skipped
    Exit Sub
Failed:
    message = Err.Description
    If Err.Number = 18 Then message = "処理を中断しました。変更を復元します。"
    If started Then
        ' エラー経路の復元中には再中断しない。
        Application.EnableCancelKey = xlDisabled
        On Error Resume Next
        RollbackUndo
        If Err.Number <> 0 Then message = message & vbCrLf & "復元に失敗しました: " & Err.Description
        On Error GoTo 0
    End If
    state.Restore
    If notify Then
        ShowError message, address
    Else
        Err.Raise vbObjectError + 130, , message
    End If
End Sub

Public Function CandidateCells(ByVal target As Excel.Range) As Collection
    Dim result As New Collection, bounded As Excel.Range, constants As Excel.Range, area As Excel.Range
    Dim cell As Excel.Range, anchor As Excel.Range, seen As Object, key As String
    Dim keys As Variant, i As Long, map As Object
    Set seen = CreateObject("Scripting.Dictionary")
    Set map = CreateObject("Scripting.Dictionary")
    Set bounded = Application.Intersect(target, target.Parent.UsedRange)
    If bounded Is Nothing Then
        Set CandidateCells = result
        Exit Function
    End If
    For Each area In bounded.Areas
        Set constants = Nothing
        ' SpecialCells の「該当セルなし」だけを局所的に吸収する。
        On Error Resume Next
        Set constants = area.SpecialCells(xlCellTypeConstants, xlTextValues)
        On Error GoTo 0
        If Not constants Is Nothing Then
            Set constants = Application.Intersect(constants, area)
            If Not constants Is Nothing Then
                For Each cell In constants.Cells
                    Set anchor = cell.MergeArea.Cells(1, 1)
                    key = anchor.Address
                    If Not seen.Exists(key) Then
                        seen.Add key, True
                        If FullySelected(anchor.MergeArea, target) And Not anchor.HasFormula Then
                            If Not IsError(anchor.Value2) And VarType(anchor.Value2) = vbString Then
                                If HasNonWhitespace(CStr(anchor.Value2)) Then
                                    ' 固定桁キーで行→列の順にソートする。
                                    key = Format$(anchor.Row, "0000000") & Format$(anchor.Column, "00000")
                                    map.Add key, anchor
                                End If
                            End If
                        End If
                    End If
                Next
            End If
        End If
    Next
    If map.Count > 0 Then
        keys = map.Keys
        SortKeys keys, LBound(keys), UBound(keys)
        For i = LBound(keys) To UBound(keys)
            result.Add map(keys(i))
        Next
    End If
    Set CandidateCells = result
End Function

Private Sub SortKeys(ByRef keys As Variant, ByVal first As Long, ByVal last As Long)
    Dim i As Long, j As Long, pivot As String, temp As String
    i = first: j = last
    pivot = keys((first + last) \ 2)
    Do While i <= j
        Do While keys(i) < pivot: i = i + 1: Loop
        Do While keys(j) > pivot: j = j - 1: Loop
        If i <= j Then
            temp = keys(i): keys(i) = keys(j): keys(j) = temp
            i = i + 1: j = j - 1
        End If
    Loop
    If first < j Then SortKeys keys, first, j
    If i < last Then SortKeys keys, i, last
End Sub

Public Sub ShowResult(ByVal processed As Long, ByVal commands As Long, ByVal skipped As Double)
    MsgBox "ログの整形が完了しました。" & vbCrLf & vbCrLf & _
        "処理対象セル数：" & processed & vbCrLf & "コマンド入力行数：" & commands & vbCrLf & _
        "スキップしたセル数：" & Format$(skipped, "0"), vbInformation, "Linux Log Formatter"
End Sub
