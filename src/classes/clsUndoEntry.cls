VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "clsUndoEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Cell As Excel.Range
Public ExpectedText As String
Public MergeAddress As String
Public OriginalAddress As String
Public WasPaste As Boolean
Public OriginalNumberFormat As String
Public OriginalColor As clsColorSpan
Public OriginalFontSignature As String
Public Before As Collection
Public After As Collection

Private Sub Class_Initialize()
    Set Before = New Collection
    Set After = New Collection
End Sub

Public Sub CaptureSpan(ByVal first As Long, ByVal count As Long)
    Dim i As Long, part As clsColorSpan, previous As clsColorSpan
    ' 同色の文字を連続区間にまとめ、復元時の COM 呼び出しを削減する。
    For i = first To first + count - 1
        Set part = New clsColorSpan
        part.Start = i
        part.Length = 1
        part.Capture Cell.Characters(i, 1).Font
        If Not previous Is Nothing Then
            If previous.Start + previous.Length = i And previous.SameColor(part) Then
                previous.Length = previous.Length + 1
            Else
                Before.Add part
                Set previous = part
            End If
        Else
            Before.Add part
            Set previous = part
        End If
    Next
End Sub

Public Sub ExpectSpan(ByVal first As Long, ByVal count As Long)
    Dim part As New clsColorSpan
    part.Start = first
    part.Length = count
    part.Capture Cell.Characters(first, 1).Font
    After.Add part
End Sub

Public Function SafeToRestore() As Boolean
    Dim part As clsColorSpan, nowColor As clsColorSpan, i As Long
    Dim expected As clsColorSpan
    On Error GoTo Unsafe
    If Cell.Parent.Parent.ReadOnly Or Cell.Parent.ProtectContents Then Exit Function
    If Cell.Address <> OriginalAddress Then Exit Function
    If Cell.MergeArea.Address <> MergeAddress Then Exit Function
    If Cell.HasFormula Or IsError(Cell.Value2) Then Exit Function
    If VarType(Cell.Value2) <> vbString Then Exit Function
    If StrComp(CStr(Cell.Value2), ExpectedText, vbBinaryCompare) <> 0 Then Exit Function
    If WasPaste And CStr(Cell.NumberFormat) <> OriginalNumberFormat Then Exit Function
    If WasPaste Then
        For i = 1 To Cell.Characters.Count
            If FontSignature(Cell.Characters(i, 1).Font) <> OriginalFontSignature Then Exit Function
            Set expected = OriginalColor
            For Each part In After
                If i >= part.Start And i < part.Start + part.Length Then Set expected = part
            Next
            Set nowColor = New clsColorSpan
            nowColor.Capture Cell.Characters(i, 1).Font
            If Not expected.SameColor(nowColor) Then Exit Function
        Next
    End If
    For Each part In After
        For i = part.Start To part.Start + part.Length - 1
            Set nowColor = New clsColorSpan
            nowColor.Capture Cell.Characters(i, 1).Font
            If Not part.SameColor(nowColor) Then Exit Function
        Next
    Next
    SafeToRestore = True
Unsafe:
End Function

Public Sub Restore()
    Dim part As clsColorSpan
    For Each part In Before
        part.Restore Cell.Characters(part.Start, part.Length).Font
    Next
    If WasPaste Then
        Cell.ClearContents
        OriginalColor.Restore Cell.Font
        Cell.NumberFormat = OriginalNumberFormat
    End If
End Sub
