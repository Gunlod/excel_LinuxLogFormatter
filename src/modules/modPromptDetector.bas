Attribute VB_Name = "modPromptDetector"
Option Explicit

Public Function RegexAvailable() As Boolean
    Dim engine As Object
    On Error GoTo Unavailable
    Set engine = CreateObject("VBScript.RegExp")
    RegexAvailable = True
Unavailable:
End Function

Public Function ValidPattern(ByVal pattern As String, ByRef message As String) As Boolean
    Dim engine As Object, ignored As Boolean
    On Error GoTo Invalid
    If Len(pattern) = 0 Or Left$(pattern, 1) <> "^" Then
        message = "正規表現は ^ で始め、プロンプト末尾までを一致させてください。"
        Exit Function
    End If
    Set engine = CreateObject("VBScript.RegExp")
    engine.Pattern = pattern
    ignored = engine.Test("")
    ValidPattern = True
    Exit Function
Invalid:
    message = "正規表現を検証できません: " & Err.Description
End Function

Public Function DetectLine(ByVal text As String, ByRef continuation As Boolean, _
                           ByRef ruleName As String) As Boolean
    Dim rule As clsPromptRule, candidate As String, matched As Boolean, hadTimestamp As Boolean
    EnsureSettings
    ruleName = ""
    If SettingContinuation And continuation And Left$(text, 1) = ">" Then
        If Len(text) > 1 Then
            If IsHorizontalSpace(Mid$(text, 2, 1)) Then
                matched = HasNonWhitespace(Mid$(text, 2))
                If matched Then ruleName = "継続行"
            End If
        End If
    End If
    If Not matched Then
        candidate = StripTimestamp(text, hadTimestamp)
        If hadTimestamp And Not SettingTimestamp Then
            continuation = False
            Exit Function
        End If
        For Each rule In PromptRules
            If rule.Matches(candidate, SettingEmptyPrompt) Then
                matched = True
                ruleName = rule.Name
                Exit For
            End If
        Next
    End If
    continuation = False
    If matched And SettingContinuation Then continuation = ValidContinuation(text)
    DetectLine = matched
End Function

Public Function DetectText(ByVal text As String, ByRef continuation As Boolean) As Collection
    Dim result As New Collection, lines As Collection, line As Variant, name As String, i As Long
    Set lines = SplitLogLines(text)
    For i = 1 To lines.Count
        line = lines(i)
        ' セル末尾の改行は次セルへの継続状態を消さない。
        If Not (i = lines.Count And CLng(line(1)) = 0 And i > 1) Then
            If DetectLine(CStr(line(2)), continuation, name) Then
                If CLng(line(1)) > 0 Then result.Add Array(CLng(line(0)), CLng(line(1)), name)
            End If
        End If
    Next
    Set DetectText = result
End Function

Public Function StripTimestamp(ByVal text As String, ByRef found As Boolean) As String
    Dim n As Long, token As String, bracketed As Boolean, consumed As Long
    found = False
    StripTimestamp = text
    bracketed = (Left$(text, 1) = "[")
    For n = 19 To 8 Step -11
        If bracketed Then
            token = Mid$(text, 2, n)
            If Mid$(text, n + 2, 1) <> "]" Then token = ""
        Else
            token = Left$(text, n)
        End If
        If IsTimestampToken(token) Then
            consumed = n
            If bracketed Then consumed = consumed + 2
            If IsHorizontalSpace(Mid$(text, consumed + 1, 1)) Then
                StripTimestamp = ReplaceLeadingTabs(Mid$(text, consumed + 1))
                found = True
                Exit Function
            End If
        End If
    Next
End Function

Private Function ReplaceLeadingTabs(ByVal text As String) As String
    Do While Len(text) > 0
        If Not IsHorizontalSpace(Left$(text, 1)) Then Exit Do
        text = Mid$(text, 2)
    Loop
    ReplaceLeadingTabs = text
End Function

Private Function IsTimestampToken(ByVal token As String) As Boolean
    Dim timePart As String
    If Len(token) = 19 Then
        If Not Left$(token, 10) Like "####-##-##" Then Exit Function
        If Mid$(token, 11, 1) <> " " Then Exit Function
        timePart = Right$(token, 8)
    ElseIf Len(token) = 8 Then
        timePart = token
    Else
        Exit Function
    End If
    IsTimestampToken = (timePart Like "##:##:##")
End Function

Public Function ValidContinuation(ByVal text As String) As Boolean
    Dim i As Long, ch As String, quote As String, escaped As Boolean
    ' 末尾空白、引用中、コメント、ヒアドキュメントは保守的に除外する。
    If Right$(text, 1) <> "\" Then Exit Function
    If InStr(text, "<<") > 0 Then Exit Function
    For i = 1 To Len(text)
        ch = Mid$(text, i, 1)
        If escaped Then
            escaped = False
        ElseIf ch = "\" And quote <> "'" Then
            escaped = True
        ElseIf ch = "'" Or ch = Chr$(34) Then
            If quote = "" Then
                quote = ch
            ElseIf quote = ch Then
                quote = ""
            End If
        ElseIf ch = "#" And quote = "" And i > 1 Then
            ' プロンプトの # は後続がコマンド。後方の # コメントのみ除外。
            If IsHorizontalSpace(Mid$(text, i - 1, 1)) Then
                If InStr(Left$(text, i - 1), "#") > 0 Or InStr(Left$(text, i - 1), "$") > 0 _
                    Or InStr(Left$(text, i - 1), ">") > 0 Then Exit Function
            End If
        End If
    Next
    ValidContinuation = (escaped And quote = "")
End Function

Public Function FallbackPrompt(ByVal text As String, ByVal family As String, ByVal allowEmpty As Boolean) As Boolean
    Dim candidate As String, endPos As Long, prompt As String, leftPart As String, path As String
    Dim p As Long, atPos As Long, closePos As Long, ch As String
    candidate = text
    If Left$(candidate, 1) = "(" Then
        closePos = InStr(candidate, ")")
        If closePos < 3 Then Exit Function
        If Not SafeToken(Mid$(candidate, 2, closePos - 2), "env") Then Exit Function
        If Not IsHorizontalSpace(Mid$(candidate, closePos + 1, 1)) Then Exit Function
        candidate = ReplaceLeadingTabs(Mid$(candidate, closePos + 1))
    End If
    For endPos = 1 To Len(candidate)
        ch = Mid$(candidate, endPos, 1)
        If ch = "#" Or ch = "$" Or ch = ">" Then Exit For
    Next
    If endPos > Len(candidate) Then Exit Function
    prompt = Left$(candidate, endPos - 1)
    If family = "rhel" Then
        If ch = ">" Or Left$(prompt, 1) <> "[" Or Right$(prompt, 1) <> "]" Then Exit Function
        prompt = Mid$(prompt, 2, Len(prompt) - 2)
        p = InStr(prompt, " ")
        If p = 0 Then p = InStr(prompt, vbTab)
    Else
        p = InStr(prompt, ":")
    End If
    If p < 2 Then Exit Function
    leftPart = Left$(prompt, p - 1)
    path = TrimHorizontal(Mid$(prompt, p + 1))
    If Not SafeToken(path, "path") Then Exit Function
    atPos = InStr(leftPart, "@")
    If family = "suse" Then
        If atPos > 0 Or ch = "$" Then Exit Function
        If Left$(path, 1) <> "/" And Left$(path, 1) <> "~" Then Exit Function
    Else
        If ch = ">" Or atPos < 2 Then Exit Function
        If Not SafeToken(Left$(leftPart, atPos - 1), "user") Then Exit Function
        leftPart = Mid$(leftPart, atPos + 1)
        If family = "debian" Then
            If Left$(path, 1) <> "/" And Left$(path, 1) <> "~" Then Exit Function
        End If
    End If
    If Not SafeToken(leftPart, "host") Then Exit Function
    FallbackPrompt = allowEmpty Or HasNonWhitespace(Mid$(candidate, endPos + 1))
End Function

Private Function SafeToken(ByVal text As String, ByVal kind As String) As Boolean
    Dim i As Long, ch As String, extra As String
    If Len(text) = 0 Then Exit Function
    extra = "._-"
    If kind = "path" Then extra = extra & "/~+"
    For i = 1 To Len(text)
        ch = Mid$(text, i, 1)
        If Not (ch Like "[A-Za-z0-9]" Or InStr(extra, ch) > 0) Then Exit Function
    Next
    SafeToken = True
End Function
