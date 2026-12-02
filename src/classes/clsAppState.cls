VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "clsAppState"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mScreen As Boolean
Private mEvents As Boolean
Private mStatus As Variant
Private mCancel As XlEnableCancelKey
Private mCaptured As Boolean

Public Sub Begin()
    mScreen = Application.ScreenUpdating
    mEvents = Application.EnableEvents
    mStatus = Application.StatusBar
    mCancel = Application.EnableCancelKey
    mCaptured = True
    Application.EnableCancelKey = xlErrorHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    ' Calculation は変更せず、他のブックの計算状態にも影響を与えない。
End Sub

Public Sub Restore()
    If Not mCaptured Then Exit Sub
    ' 復元は一項目の失敗で残りを飛ばさない。
    On Error Resume Next
    Application.ScreenUpdating = mScreen
    Application.EnableEvents = mEvents
    Application.StatusBar = mStatus
    Application.EnableCancelKey = mCancel
    On Error GoTo 0
    mCaptured = False
End Sub

Private Sub Class_Terminate()
    Restore
End Sub
