VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "clsColorSpan"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Start As Long
Public Length As Long
Public Kind As String
Public ColorValue As Long
Public Tint As Double

Public Sub Capture(ByVal font As Object)
    Dim theme As Variant
    ColorValue = CLng(font.Color)
    Tint = CDbl(font.TintAndShade)
    Kind = "RGB"
    If font.ColorIndex = xlColorIndexAutomatic Then
        Kind = "AUTO"
        Exit Sub
    End If
    ' 非テーマ色の ThemeColor 取得は Excel が例外を返す。
    On Error GoTo DirectColor
    theme = font.ThemeColor
    If Not IsNull(theme) Then
        If CLng(theme) > 0 Then
            Kind = "THEME"
            ColorValue = CLng(theme)
        End If
    End If
DirectColor:
    Err.Clear
End Sub

Public Sub Restore(ByVal font As Object)
    Select Case Kind
        Case "AUTO": font.ColorIndex = xlColorIndexAutomatic
        Case "THEME": font.ThemeColor = ColorValue
        Case Else: font.Color = ColorValue
    End Select
    font.TintAndShade = Tint
End Sub

Public Function SameColor(ByVal other As clsColorSpan) As Boolean
    SameColor = (Kind = other.Kind And ColorValue = other.ColorValue And Tint = other.Tint)
End Function
