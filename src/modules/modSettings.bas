Attribute VB_Name = "modSettings"
Option Explicit

Public PromptRules As Collection
Public SettingColor As Long
Public SettingTimestamp As Boolean
Public SettingContinuation As Boolean
Public SettingEmptyPrompt As Boolean
Public SettingCompletion As Boolean
Private mLoaded As Boolean

Public Sub EnsureSettings()
    If Not mLoaded Then LoadSettings
End Sub

Public Sub ResetSettings()
    Set PromptRules = CreateDefaultRules()
    SettingColor = RGB(255, 0, 0)
    SettingTimestamp = True
    SettingContinuation = True
    SettingEmptyPrompt = False
    SettingCompletion = True
    mLoaded = True
End Sub

Public Function SettingsPath() As String
    Dim root As String
    root = Environ$("APPDATA")
    If Len(root) = 0 Then Err.Raise vbObjectError + 110, , "APPDATA が取得できません。"
    SettingsPath = root & "\LinuxLogFormatter\settings.ini"
End Function

Public Function CloneRules(ByVal rules As Collection) As Collection
    Dim result As New Collection, rule As clsPromptRule
    For Each rule In rules
        result.Add rule.Clone
    Next
    Set CloneRules = result
End Function

Public Function ValidateRules(ByVal rules As Collection, ByRef message As String) As Boolean
    Dim rule As clsPromptRule, canonical As clsPromptRule, builtin As Boolean, available As Boolean
    Dim defaults As Collection
    If rules.Count > 128 Then
        message = "ルールは128件以内にしてください。"
        Exit Function
    End If
    available = RegexAvailable()
    Set defaults = CreateDefaultRules()
    For Each rule In rules
        If Len(Trim$(rule.Name)) = 0 Or Len(rule.Name) > 200 Or Len(rule.Pattern) > 4096 _
            Or InStr(rule.Name & rule.Pattern, vbCr) > 0 Or InStr(rule.Name & rule.Pattern, vbLf) > 0 Then
            message = "ルール名と正規表現は空欄にせず、一行で指定してください。"
            Exit Function
        End If
        builtin = False
        For Each canonical In defaults
            If rule.BuiltinId = canonical.BuiltinId And rule.Pattern = canonical.Pattern Then builtin = True
        Next
        If Not builtin Then rule.BuiltinId = ""
        If available Then
            If Not ValidPattern(rule.Pattern, message) Then Exit Function
        ElseIf Not builtin Then
            message = "正規表現エンジンがないため、カスタムルールは保存できません。標準ルールを利用してください。"
            Exit Function
        End If
        rule.Invalidate
    Next
    ValidateRules = True
End Function

Public Sub LoadSettings(Optional ByVal sourcePath As String = "", Optional ByVal warnOnFailure As Boolean = True)
    Dim fs As Object, stream As Object, sections As Object, values As Object
    Dim current As String, line As String, key As String, p As Long, i As Long, count As Long
    Dim rules As New Collection, rule As clsPromptRule, message As String
    ResetSettings
    On Error GoTo Corrupt
    If Len(sourcePath) = 0 Then sourcePath = SettingsPath()
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Not fs.FileExists(sourcePath) Then Exit Sub
    If fs.GetFile(sourcePath).Size > 2097152 Then GoTo Corrupt
    Set stream = fs.OpenTextFile(sourcePath, 1, False, -1)
    Set sections = CreateObject("Scripting.Dictionary")
    Do Until stream.AtEndOfStream
        line = stream.ReadLine
        If Left$(line, 1) = "[" And Right$(line, 1) = "]" Then
            current = Mid$(line, 2, Len(line) - 2)
            If sections.Exists(current) Then GoTo Corrupt
            Set values = CreateObject("Scripting.Dictionary")
            sections.Add current, values
        ElseIf Len(line) > 0 And Left$(line, 1) <> ";" Then
            p = InStr(line, "=")
            If p < 2 Or Len(current) = 0 Then GoTo Corrupt
            key = Left$(line, p - 1)
            If values.Exists(key) Then GoTo Corrupt
            values.Add key, Mid$(line, p + 1)
        End If
    Loop
    stream.Close
    Set stream = Nothing
    If Not sections.Exists("settings") Then GoTo Corrupt
    Set values = sections("settings")
    If RequiredValue(values, "schema") <> "1" Or Len(RequiredValue(values, "version")) = 0 Then GoTo Corrupt
    count = CLng(RequiredValue(values, "ruleCount"))
    If count < 0 Or count > 128 Then GoTo Corrupt
    SettingColor = ParseColor(RequiredValue(values, "color"))
    SettingTimestamp = ReadFlag(values, "timestamp")
    SettingContinuation = ReadFlag(values, "continuation")
    SettingEmptyPrompt = ReadFlag(values, "emptyPrompt")
    SettingCompletion = ReadFlag(values, "completion")
    For i = 1 To count
        If Not sections.Exists("rule." & i) Then GoTo Corrupt
        Set values = sections("rule." & i)
        Set rule = New clsPromptRule
        rule.Name = RequiredValue(values, "name")
        rule.Pattern = RequiredValue(values, "pattern")
        rule.Enabled = ReadFlag(values, "enabled")
        rule.BuiltinId = RequiredValue(values, "builtin")
        rules.Add rule
    Next
    If Not ValidateRules(rules, message) Then GoTo Corrupt
    Set PromptRules = rules
    Exit Sub
Corrupt:
    If Not stream Is Nothing Then stream.Close
    ResetSettings
    ' ログは保存しない。破損設定は自動上書きせず、次回の明示保存まで残す。
    If warnOnFailure Then MsgBox "設定を読み込めないため、初期設定を使用します。設定画面で確認して保存してください。", _
        vbExclamation, "Linux Log Formatter"
End Sub

Private Function RequiredValue(ByVal values As Object, ByVal key As String) As String
    If Not values.Exists(key) Then Err.Raise vbObjectError + 111, , "設定項目が不足しています: " & key
    RequiredValue = CStr(values(key))
End Function

Private Function ReadFlag(ByVal values As Object, ByVal key As String) As Boolean
    Dim text As String
    text = RequiredValue(values, key)
    If text <> "0" And text <> "1" Then Err.Raise vbObjectError + 112, , "設定値が不正です。"
    ReadFlag = (text = "1")
End Function

Private Function Flag(ByVal value As Boolean) As String
    If value Then Flag = "1" Else Flag = "0"
End Function

Public Sub SaveSettings(Optional ByVal destinationPath As String = "")
    Dim fs As Object, stream As Object, path As String, temp As String, backup As String
    Dim rule As clsPromptRule, i As Long, message As String, moved As Boolean, savedError As String
    EnsureSettings
    If Not ValidateRules(PromptRules, message) Then Err.Raise vbObjectError + 113, , message
    path = destinationPath
    If Len(path) = 0 Then path = SettingsPath()
    temp = path & ".tmp"
    backup = path & ".bak"
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Not fs.FolderExists(fs.GetParentFolderName(path)) Then fs.CreateFolder fs.GetParentFolderName(path)
    On Error GoTo Failed
    Set stream = fs.CreateTextFile(temp, True, True)
    stream.WriteLine "[settings]"
    stream.WriteLine "schema=1"
    stream.WriteLine "version=" & AppVersion()
    stream.WriteLine "color=" & ColorHex(SettingColor)
    stream.WriteLine "timestamp=" & Flag(SettingTimestamp)
    stream.WriteLine "continuation=" & Flag(SettingContinuation)
    stream.WriteLine "emptyPrompt=" & Flag(SettingEmptyPrompt)
    stream.WriteLine "completion=" & Flag(SettingCompletion)
    stream.WriteLine "ruleCount=" & PromptRules.Count
    For Each rule In PromptRules
        i = i + 1
        stream.WriteLine "[rule." & i & "]"
        stream.WriteLine "name=" & rule.Name
        stream.WriteLine "pattern=" & rule.Pattern
        stream.WriteLine "enabled=" & Flag(rule.Enabled)
        stream.WriteLine "builtin=" & rule.BuiltinId
    Next
    stream.Close
    Set stream = Nothing
    If fs.FileExists(backup) Then fs.DeleteFile backup
    If fs.FileExists(path) Then
        fs.MoveFile path, backup
        moved = True
    End If
    fs.MoveFile temp, path
    If fs.FileExists(backup) Then fs.DeleteFile backup
    Exit Sub
Failed:
    savedError = Err.Description
    On Error Resume Next
    If Not stream Is Nothing Then stream.Close
    If moved And Not fs.FileExists(path) Then fs.MoveFile backup, path
    If fs.FileExists(temp) Then fs.DeleteFile temp
    On Error GoTo 0
    Err.Raise vbObjectError + 114, , "設定を保存できません: " & savedError
End Sub
