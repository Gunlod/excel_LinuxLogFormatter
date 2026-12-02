Attribute VB_Name = "TestPromptDetector"
Option Explicit

Public Sub RunDetectorTests(ByVal root As String)
    Dim files As Variant, file As Variant, fs As Object, stream As Object, text As String
    Dim line As Variant, lines As Collection, continuation As Boolean, name As String
    Dim spans As Collection, message As String, rule As clsPromptRule
    Set fs = CreateObject("Scripting.FileSystemObject")
    files = Array("sles.log", "opensuse.log", "rhel.log", "ubuntu.log", "timestamp.log", "virtualenv.log")
    For Each file In files
        ' Fixtures are UTF-8; ADODB.Stream only decodes, it never sends any data.
        Set stream = CreateObject("ADODB.Stream")
        stream.Type = 2: stream.Charset = "utf-8": stream.Open
        stream.LoadFromFile root & "\tests\fixtures\" & CStr(file)
        text = stream.ReadText
        stream.Close
        Set lines = SplitLogLines(text)
        For Each line In lines
            If CLng(line(1)) > 0 Then
                continuation = False
                TestAssert DetectLine(CStr(line(2)), continuation, name), CStr(file) & ": " & CStr(line(2))
            End If
        Next
    Next
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2: stream.Charset = "utf-8": stream.Open
    stream.LoadFromFile root & "\tests\fixtures\false-positive.log"
    text = stream.ReadText: stream.Close
    For Each line In SplitLogLines(text)
        continuation = False
        TestAssert Not DetectLine(CStr(line(2)), continuation, name), "False positive: " & CStr(line(2))
    Next
    continuation = False
    TestAssert DetectLine("root@server:~# find /var/log \", continuation, name), "Initial continuation"
    TestAssert continuation, "Continuation state"
    TestAssert DetectLine("> -name ""*.log"" \", continuation, name), "Middle continuation"
    TestAssert DetectLine("> -type f", continuation, name), "Last continuation"
    TestAssert Not continuation, "Continuation ends"
    TestAssert Not DetectLine("> output", continuation, name), "Standalone > output"
    TestAssert Not ValidContinuation("root@server:~# echo \\"), "Escaped slash"
    TestAssert Not ValidContinuation("root@server:~# echo '\"), "Single quote"
    TestAssert Not ValidContinuation("root@server:~# cat <<EOF \\"), "Heredoc"
    TestAssert Not ValidContinuation("root@server:~# echo a # comment \\"), "Comment"
    TestAssert Not ValidContinuation("root@server:~# echo a \ "), "Trailing space"
    SettingContinuation = False
    continuation = True
    TestAssert Not DetectLine("> -type f", continuation, name), "Disabled continuation"
    SettingContinuation = True
    SettingTimestamp = False
    TestAssert Not DetectLine("[09:00:00] root@server:~# ls", continuation, name), "Disabled timestamp"
    SettingTimestamp = True
    SettingEmptyPrompt = True
    TestAssert DetectLine("root@server:~#", continuation, name), "Empty prompt enabled"
    SettingEmptyPrompt = False
    For Each file In Array(vbCrLf, vbLf, vbCr)
        continuation = False
        Set spans = DetectText("out" & file & "root@server:~# 日本語" & file & "error", continuation)
        TestAssert spans.Count = 1, "Line separator count"
        line = spans(1)
        TestAssert CLng(line(0)) = 4 + Len(file), "Original character offset"
    Next
    TestAssert Not ValidPattern("^[", message), "Invalid expression"
    TestAssert Not ValidPattern("root", message), "Unanchored expression"
    TestAssert FallbackPrompt("server:~ # ls", "suse", False), "SUSE fallback"
    TestAssert FallbackPrompt("[user@host ~]$ ls", "rhel", False), "RHEL fallback"
    TestAssert FallbackPrompt("(.venv) user@host:/tmp$ ls", "debian", False), "Debian fallback"
    TestAssert Not FallbackPrompt("https://example.com/", "suse", False), "Fallback URL"
    TestAssert Not FallbackPrompt("root@server:~#", "debian", False), "Fallback empty prompt"
    Set rule = New clsPromptRule
    rule.Name = "Custom": rule.Pattern = "^CUSTOM>[ \t]*": rule.Enabled = True
    PromptRules.Add rule
    TestAssert DetectLine("CUSTOM> run", continuation, name), "Custom rule"
    TestAssert name = "Custom", "Custom rule name"
    rule.Enabled = False
    TestAssert Not DetectLine("CUSTOM> run", continuation, name), "Disabled custom rule"
    ResetSettings
    SettingCompletion = False
End Sub
