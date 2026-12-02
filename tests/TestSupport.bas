Attribute VB_Name = "TestSupport"
Option Explicit

Private mAssertions As Long

Public Sub TestAssert(ByVal condition As Boolean, ByVal description As String)
    mAssertions = mAssertions + 1
    If Not condition Then Err.Raise vbObjectError + 200, "LinuxLogFormatter.Tests", description
End Sub

Public Function RunAllTests(ByVal root As String) As String
    Dim oldRules As Collection, oldColor As Long, oldTimestamp As Boolean, oldContinuation As Boolean
    Dim oldEmpty As Boolean, oldCompletion As Boolean, description As String
    On Error GoTo Failed
    EnsureSettings
    Set oldRules = PromptRules
    oldColor = SettingColor: oldTimestamp = SettingTimestamp: oldContinuation = SettingContinuation
    oldEmpty = SettingEmptyPrompt: oldCompletion = SettingCompletion
    mAssertions = 0
    ResetSettings
    SettingCompletion = False
    TestPromptDetector.RunDetectorTests root
    TestLogFormatter.RunFormatterTests
    TestReadOnly.RunReadOnlyTest root
    TestSettings.RunSettingsTests root
    RunAllTests = "PASS: " & mAssertions & " assertions"
CleanUp:
    Set PromptRules = oldRules
    SettingColor = oldColor: SettingTimestamp = oldTimestamp: SettingContinuation = oldContinuation
    SettingEmptyPrompt = oldEmpty: SettingCompletion = oldCompletion
    If Len(description) > 0 Then Err.Raise vbObjectError + 201, , description
    Exit Function
Failed:
    description = Err.Description
    Resume CleanUp
End Function
