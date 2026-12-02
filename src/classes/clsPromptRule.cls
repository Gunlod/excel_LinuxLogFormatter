VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "clsPromptRule"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Name As String
Public Pattern As String
Public Enabled As Boolean
Public BuiltinId As String
Private mRegex As Object

Public Function Matches(ByVal text As String, ByVal allowEmpty As Boolean) As Boolean
    Dim matchesList As Object, matched As Object
    If Not Enabled Then Exit Function
    If mRegex Is Nothing Then
        On Error GoTo NoEngine
        Set mRegex = CreateObject("VBScript.RegExp")
        mRegex.Global = False
        mRegex.IgnoreCase = False
        mRegex.Pattern = Pattern
        On Error GoTo 0
    End If
    Set matchesList = mRegex.Execute(text)
    If matchesList.Count = 0 Then Exit Function
    Set matched = matchesList(0)
    ' カスタムルールも必ず行頭から、プロンプト部分までを一致させる。
    If matched.FirstIndex <> 0 Or matched.Length = 0 Then Exit Function
    Matches = allowEmpty Or HasNonWhitespace(Mid$(text, matched.Length + 1))
    Exit Function
NoEngine:
    Err.Clear
    On Error GoTo 0
    If Len(BuiltinId) = 0 Then
        Err.Raise vbObjectError + 100, , "正規表現エンジンがありません。カスタムルールを無効にしてください。"
    End If
    Matches = FallbackPrompt(text, BuiltinId, allowEmpty)
End Function

Public Sub Invalidate()
    Set mRegex = Nothing
End Sub

Public Function Clone() As clsPromptRule
    Dim result As New clsPromptRule
    result.Name = Name
    result.Pattern = Pattern
    result.Enabled = Enabled
    result.BuiltinId = BuiltinId
    Set Clone = result
End Function
