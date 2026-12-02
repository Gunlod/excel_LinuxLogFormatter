Attribute VB_Name = "TestSettings"
Option Explicit

Public Sub RunSettingsTests(ByVal root As String)
    Dim path As String, fs As Object, message As String, rule As New clsPromptRule, rules As New Collection
    path = root & "\tests\results\settings-test.ini"
    ResetSettings
    SettingColor = RGB(12, 34, 56)
    SettingTimestamp = False: SettingContinuation = False
    SettingEmptyPrompt = True: SettingCompletion = False
    PromptRules(1).Enabled = False
    SaveSettings path
    ResetSettings
    LoadSettings path
    TestAssert SettingColor = RGB(12, 34, 56), "Settings color roundtrip"
    TestAssert Not SettingTimestamp And Not SettingContinuation, "Settings flags roundtrip"
    TestAssert SettingEmptyPrompt And Not SettingCompletion, "Settings flags roundtrip 2"
    TestAssert Not PromptRules(1).Enabled And PromptRules.Count = 3, "Rule enabled state and order"
    rule.Name = "bad": rule.Pattern = "^[": rule.Enabled = False
    rules.Add rule
    TestAssert Not ValidateRules(rules, message), "Disabled invalid regex also rejected"
    TestAssert ParseColor("#0C2238") = RGB(12, 34, 56), "HEX parser"
    TestAssert ParseColor("12,34,56") = RGB(12, 34, 56), "RGB parser"
    Set fs = CreateObject("Scripting.FileSystemObject")
    Dim stream As Object
    Set stream = fs.CreateTextFile(path, True, True)
    stream.WriteLine "[settings]"
    stream.WriteLine "schema=wrong"
    stream.Close
    LoadSettings path, False
    TestAssert SettingColor = RGB(255, 0, 0) And PromptRules.Count = 3, "Corrupt settings fall back safely"
    fs.DeleteFile path
    ResetSettings
    SettingCompletion = False
End Sub
