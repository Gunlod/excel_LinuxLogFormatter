VERSION 5.00
Begin VB.UserForm frmSettings
   Caption = "Linux Log Formatter 設定"
   ClientHeight = 8700
   ClientWidth = 11400
End
Attribute VB_Name = "frmSettings"
Attribute VB_PredeclaredId = True
'--CODE--
Option Explicit

Private mRules As Collection
Private mLoading As Boolean

Private Sub UserForm_Initialize()
    EnsureSettings
    Set mRules = CloneRules(PromptRules)
    mLoading = True
    txtColor.Text = ColorHex(SettingColor)
    chkTimestamp.Value = SettingTimestamp
    chkContinuation.Value = SettingContinuation
    chkEmpty.Value = SettingEmptyPrompt
    chkCompletion.Value = SettingCompletion
    txtSample.Text = "root@server:~# ls" & vbCrLf & "result" & vbCrLf & "> sample output"
    mLoading = False
    RefreshRules
    txtColor_Change
    If Not RegexAvailable() Then lblEngine.Caption = "正規表現エンジンなし：標準ルールの代替判定を使用"
End Sub

Private Sub RefreshRules(Optional ByVal selected As Long = 0)
    Dim rule As clsPromptRule
    mLoading = True
    lstRules.Clear
    For Each rule In mRules
        If rule.Enabled Then lstRules.AddItem "[有効] " & rule.Name Else lstRules.AddItem "[無効] " & rule.Name
    Next
    If lstRules.ListCount > 0 Then
        If selected < 0 Then selected = 0
        If selected >= lstRules.ListCount Then selected = lstRules.ListCount - 1
        lstRules.ListIndex = selected
    End If
    mLoading = False
    lstRules_Click
End Sub

Private Sub lstRules_Click()
    Dim rule As clsPromptRule
    If mLoading Or lstRules.ListIndex < 0 Then Exit Sub
    Set rule = mRules(lstRules.ListIndex + 1)
    txtName.Text = rule.Name
    txtPattern.Text = rule.Pattern
    chkEnabled.Value = rule.Enabled
End Sub

Private Function EditorRule() As clsPromptRule
    Dim rule As New clsPromptRule, one As New Collection, message As String
    rule.Name = txtName.Text
    rule.Pattern = txtPattern.Text
    rule.Enabled = chkEnabled.Value
    If lstRules.ListIndex >= 0 Then
        If rule.Pattern = mRules(lstRules.ListIndex + 1).Pattern Then rule.BuiltinId = mRules(lstRules.ListIndex + 1).BuiltinId
    End If
    one.Add rule
    If Not ValidateRules(one, message) Then Err.Raise vbObjectError + 160, , message
    Set EditorRule = rule
End Function

Private Sub cmdAdd_Click()
    Dim rule As clsPromptRule
    On Error GoTo Failed
    If mRules.Count >= 128 Then Err.Raise vbObjectError + 161, , "ルールは128件までです。"
    Set rule = EditorRule()
    mRules.Add rule
    RefreshRules mRules.Count - 1
    Exit Sub
Failed:
    ShowError Err.Description
End Sub

Private Sub UpdateEditor()
    Dim rule As clsPromptRule, index As Long
    If lstRules.ListIndex < 0 Then Exit Sub
    index = lstRules.ListIndex + 1
    Set rule = EditorRule()
    If index < mRules.Count Then
        mRules.Add rule, Before:=index + 1
    Else
        mRules.Add rule
    End If
    mRules.Remove index
End Sub

Private Sub cmdUpdate_Click()
    On Error GoTo Failed
    UpdateEditor
    RefreshRules lstRules.ListIndex
    Exit Sub
Failed:
    ShowError Err.Description
End Sub

Private Sub cmdDelete_Click()
    Dim index As Long
    index = lstRules.ListIndex
    If index < 0 Then Exit Sub
    mRules.Remove index + 1
    RefreshRules index
    If mRules.Count = 0 Then txtName.Text = "": txtPattern.Text = ""
End Sub

Private Sub cmdToggle_Click()
    Dim rule As clsPromptRule
    If lstRules.ListIndex < 0 Then Exit Sub
    Set rule = mRules(lstRules.ListIndex + 1)
    rule.Enabled = Not rule.Enabled
    RefreshRules lstRules.ListIndex
End Sub

Private Sub MoveRule(ByVal delta As Long)
    Dim index As Long, rule As clsPromptRule, newIndex As Long
    index = lstRules.ListIndex + 1
    newIndex = index + delta
    If index < 1 Or newIndex < 1 Or newIndex > mRules.Count Then Exit Sub
    Set rule = mRules(index)
    mRules.Remove index
    If newIndex <= mRules.Count Then mRules.Add rule, Before:=newIndex Else mRules.Add rule
    RefreshRules newIndex - 1
End Sub

Private Sub cmdUp_Click()
    MoveRule -1
End Sub

Private Sub cmdDown_Click()
    MoveRule 1
End Sub

Private Sub cmdDefaults_Click()
    Set mRules = CreateDefaultRules()
    RefreshRules
End Sub

Private Sub cmdDefaultColor_Click()
    txtColor.Text = "#FF0000"
End Sub

Private Sub txtColor_Change()
    On Error GoTo Invalid
    lblPreview.ForeColor = ParseColor(txtColor.Text)
    lblPreview.Caption = "root@server:~# ls（色見本）"
    Exit Sub
Invalid:
    lblPreview.Caption = "色の形式を確認してください"
End Sub

Private Sub cmdTest_Click()
    Dim oldRules As Collection, oldTimestamp As Boolean, oldContinuation As Boolean, oldEmpty As Boolean
    Dim line As Variant, lines As Collection, continuation As Boolean, name As String
    Dim result As String, i As Long, description As String, swapped As Boolean
    On Error GoTo Failed
    UpdateEditor
    Set oldRules = PromptRules
    oldTimestamp = SettingTimestamp
    oldContinuation = SettingContinuation
    oldEmpty = SettingEmptyPrompt
    Set PromptRules = mRules
    SettingTimestamp = chkTimestamp.Value
    SettingContinuation = chkContinuation.Value
    SettingEmptyPrompt = chkEmpty.Value
    swapped = True
    Set lines = SplitLogLines(txtSample.Text)
    For Each line In lines
        i = i + 1
        If DetectLine(CStr(line(2)), continuation, name) Then
            result = result & i & ": コマンド（" & name & "）" & vbCrLf
        Else
            result = result & i & ": 出力 / 対象外" & vbCrLf
        End If
    Next
CleanUp:
    If swapped Then
        Set PromptRules = oldRules
        SettingTimestamp = oldTimestamp
        SettingContinuation = oldContinuation
        SettingEmptyPrompt = oldEmpty
    End If
    If Len(description) > 0 Then ShowError description Else txtResult.Text = result
    Exit Sub
Failed:
    description = Err.Description
    Resume CleanUp
End Sub

Private Sub cmdSave_Click()
    Dim oldRules As Collection, oldColor As Long, oldTimestamp As Boolean, oldContinuation As Boolean
    Dim oldEmpty As Boolean, oldCompletion As Boolean, color As Long, swapped As Boolean, description As String
    On Error GoTo Failed
    UpdateEditor
    color = ParseColor(txtColor.Text)
    Set oldRules = PromptRules
    oldColor = SettingColor: oldTimestamp = SettingTimestamp: oldContinuation = SettingContinuation
    oldEmpty = SettingEmptyPrompt: oldCompletion = SettingCompletion
    Set PromptRules = CloneRules(mRules)
    SettingColor = color
    SettingTimestamp = chkTimestamp.Value
    SettingContinuation = chkContinuation.Value
    SettingEmptyPrompt = chkEmpty.Value
    SettingCompletion = chkCompletion.Value
    swapped = True
    SaveSettings
    Unload Me
    Exit Sub
Failed:
    description = Err.Description
    If swapped Then
        Set PromptRules = oldRules
        SettingColor = oldColor: SettingTimestamp = oldTimestamp: SettingContinuation = oldContinuation
        SettingEmptyPrompt = oldEmpty: SettingCompletion = oldCompletion
    End If
    ShowError description
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub
