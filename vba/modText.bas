Option Explicit
' Text helpers: UTF-8, Base64, URL encoding, Jira dates, field values to cells. Plain VBA: no ADODB.Stream, no MSXML.

' ---------- The names of the worksheets ----------
' The suffix of a sheet says where its data comes from: typed by the person, read from the Jira API, or calculated by Excel.
' The code keeps the LOGICAL names ("Config", "Issues"...) and SheetName gives the real one where it meets Excel. The same three
' lists as the Python side (src/jira2dashboard/sheet_names.py): tests/unit/test_sheet_names.py compares them.
Private Const USER_SHEETS As String = "|Config|Projects|Iterations|PIs|Workflows|Transitions|"
Private Const JIRA_SHEETS As String = "|Issues|StatusIntervals|IssueLinks|JiraIssueTypes|JiraStatuses|JiraWorkflows|JiraTransitions|JiraFields|JiraProjectWorkflows|JiraProjectFields|JiraFieldUsage|JiraSprints|JiraLinkTypes|JiraStatusCatalog|Changelog|PIIntervals|"
Private Const EXCEL_SHEETS As String = "|Dashboard|Charts|Manual|ErrorCodes|Steps|StatusRules|ItemFlow|DailyLoad|Metrics|PIMetrics|PIStatusTime|VelocityCheck|FlowTimeCheck|FlowEfficiencyCheck|FlowLoadCheck|FlowDistCheck|MetricItems|Reconciliation|IterationFeatures|IterationCharts|DataChecks|FillRates|Controls|ChartData|FlowFormulas|ChartSpec|ChecksSpec|RawTypesSpec|RovoPromptSpec|VbaCode|RovoPrompt|Run|Errors|"
Private Const SUFFIX_USER As String = "_from_user"
Private Const SUFFIX_JIRA As String = "_from_Jira"
Private Const SUFFIX_EXCEL As String = "_from_excel"

Public Function SheetName(ByVal logical As String) As String
    ' "Config" -> "Config_from_user", "Issues" -> "Issues_from_Jira", "Metrics" -> "Metrics_from_excel". A real name, or a name
    ' the workbook does not know (the scratch sheet of a test), comes back as it is.
    If InStr(1, USER_SHEETS, "|" & logical & "|", vbBinaryCompare) > 0 Then
        Cov "TXT31": SheetName = logical & SUFFIX_USER
    ElseIf InStr(1, JIRA_SHEETS, "|" & logical & "|", vbBinaryCompare) > 0 Then
        Cov "TXT32": SheetName = logical & SUFFIX_JIRA
    ElseIf InStr(1, EXCEL_SHEETS, "|" & logical & "|", vbBinaryCompare) > 0 Then
        Cov "TXT33": SheetName = logical & SUFFIX_EXCEL
    Else
        Cov "TXT34": SheetName = logical
    End If
End Function

Public Function LogicalSheet(ByVal name As String) As String
    ' "Config_from_user" -> "Config". Any other text (a logical name, an unknown sheet) comes back as it is.
    Dim suffix As Variant, base As String
    LogicalSheet = name
    For Each suffix In Array(SUFFIX_USER, SUFFIX_JIRA, SUFFIX_EXCEL)
        If Len(name) > Len(suffix) Then
            If Right$(name, Len(suffix)) = suffix Then
                base = Left$(name, Len(name) - Len(suffix))
                If SheetName(base) <> base Then Cov "TXT35": LogicalSheet = base: Exit Function
            End If
        End If
    Next suffix
End Function

Public Function Utf8Encode(ByVal text As String) As Byte()
    ' Plain VBA, no ADODB.Stream (an endpoint protection reads a stream next to an HTTP client as a downloader). No BOM.
    ' A lone surrogate becomes U+FFFD. Empty text gives an empty (uninitialised) array.
    Cov "TXT01"
    Dim out() As Byte, u() As Byte, k As Long, last As Long, j As Long, c As Long, d As Long, pair As Boolean
    If Len(text) = 0 Then Utf8Encode = out: Exit Function
    u = text                                                   ' the UTF-16LE bytes of the text
    last = UBound(u) - 1                                       ' index of the low byte of the last unit
    ReDim out(0 To 3 * Len(text) - 1)                          ' at most 3 bytes per UTF-16 unit
    Do While k <= last
        c = u(k) Or (CLng(u(k + 1)) * 256&)
        k = k + 2
        If c < &H80& Then
            out(j) = c: j = j + 1
        ElseIf c < &H800& Then
            Cov "TXT18"
            out(j) = &HC0& Or (c \ 64&): out(j + 1) = &H80& Or (c And &H3F&): j = j + 2
        Else
            pair = False
            If c >= &HD800& And c <= &HDFFF& Then              ' a surrogate: valid only as a high one followed by a low one
                d = 0
                If c <= &HDBFF& And k <= last Then d = u(k) Or (CLng(u(k + 1)) * 256&)
                If d >= &HDC00& And d <= &HDFFF& Then pair = True Else Cov "TXT21": c = &HFFFD&
            End If
            If pair Then
                Cov "TXT20"
                c = &H10000 + (c - &HD800&) * &H400& + (d - &HDC00&)
                k = k + 2
                out(j) = &HF0& Or (c \ &H40000): out(j + 1) = &H80& Or ((c \ &H1000&) And &H3F&)
                out(j + 2) = &H80& Or ((c \ 64&) And &H3F&): out(j + 3) = &H80& Or (c And &H3F&): j = j + 4
            Else
                Cov "TXT19"
                out(j) = &HE0& Or (c \ &H1000&): out(j + 1) = &H80& Or ((c \ 64&) And &H3F&): out(j + 2) = &H80& Or (c And &H3F&): j = j + 3
            End If
        End If
    Loop
    ReDim Preserve out(0 To j - 1)
    Utf8Encode = out
End Function

Public Function Utf8Decode(ByVal bytes As Variant) As String
    ' Plain VBA, no ADODB.Stream. One pass over the bytes writing UTF-16LE into a byte buffer, then the buffer becomes the text
    ' (VBA copies a byte array into a string as it is). Every answer of Jira goes through here: no call inside the ASCII path.
    ' Bad UTF-8 never raises: a byte that starts no valid sequence (stray continuation, overlong form, encoded surrogate, value
    ' above U+10FFFF, truncated sequence) becomes U+FFFD, one per byte, and the text around it is kept. A leading BOM is dropped.
    Cov "TXT02"
    Dim src() As Byte, out() As Byte, lower As Long, upper As Long, i As Long, j As Long, k As Long, b As Long, t As Long
    Dim c As Long, need As Long, ok As Boolean
    On Error Resume Next
    lower = LBound(bytes): upper = UBound(bytes)               ' fails on an uninitialised (empty) array
    If Err.Number <> 0 Then Err.Clear: Exit Function           ' expected: leave no stale error
    On Error GoTo 0
    If upper < lower Then Exit Function
    src = bytes
    ReDim out(0 To 2 * (upper - lower + 1) - 1)                ' at most one UTF-16 unit per byte
    i = lower
    If upper - lower >= 2 Then
        If src(lower) = &HEF& And src(lower + 1) = &HBB& And src(lower + 2) = &HBF& Then Cov "TXT22": i = lower + 3
    End If
    Do While i <= upper
        b = src(i)
        If b < &H80& Then
            out(j) = b: j = j + 2: i = i + 1                   ' ASCII: the high byte of the unit stays 0
        Else
            need = 0
            If b >= &HC2& And b <= &HDF& Then
                need = 1: c = b And &H1F&
            ElseIf b >= &HE0& And b <= &HEF& Then
                need = 2: c = b And &HF&
            ElseIf b >= &HF0& And b <= &HF4& Then
                need = 3: c = b And &H7&
            End If
            ok = False
            If need > 0 And i + need <= upper Then
                ok = True
                For k = 1 To need
                    t = src(i + k)
                    If (t And &HC0&) <> &H80& Then ok = False: Exit For
                    c = c * 64& Or (t And &H3F&)
                Next k
                If ok Then
                    If need = 2 Then ok = (c >= &H800& And (c < &HD800& Or c > &HDFFF&))        ' no overlong form, no surrogate
                    If need = 3 Then ok = (c >= &H10000 And c <= &H10FFFF)                    ' no overlong form, nothing above U+10FFFF
                End If
            End If
            If ok Then
                If need = 3 Then
                    Cov "TXT24"                                ' a character above U+FFFF: a surrogate pair
                    c = c - &H10000
                    t = &HD800& + (c \ &H400&)
                    out(j) = t And &HFF&: out(j + 1) = t \ 256&
                    t = &HDC00& + (c And &H3FF&)
                    out(j + 2) = t And &HFF&: out(j + 3) = t \ 256&: j = j + 4
                Else
                    Cov "TXT23"
                    out(j) = c And &HFF&: out(j + 1) = c \ 256&: j = j + 2
                End If
                i = i + need + 1
            Else
                Cov "TXT25"
                out(j) = &HFD&: out(j + 1) = &HFF&: j = j + 2     ' U+FFFD for this byte
                i = i + 1
            End If
        End If
    Loop
    If j = 0 Then Cov "TXT26": Exit Function                   ' nothing but a BOM
    ReDim Preserve out(0 To j - 1)
    Utf8Decode = out
End Function

Public Function Base64Encode(ByVal bytes As Variant) As String
    ' Plain VBA, no MSXML. RFC 4648 with padding, no line breaks. Empty input gives "".
    Cov "TXT03"
    Const ALPHABET As String = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/"
    Dim src() As Byte, lower As Long, upper As Long, i As Long, j As Long, out As String, b0 As Long, b1 As Long, b2 As Long
    On Error Resume Next
    lower = LBound(bytes): upper = UBound(bytes)
    If Err.Number <> 0 Then Err.Clear: Cov "TXT27": Exit Function    ' an uninitialised (empty) array
    On Error GoTo 0
    If upper < lower Then Cov "TXT27": Exit Function
    src = bytes
    out = String$(((upper - lower + 3) \ 3) * 4, "=")          ' the padding is already in place
    i = lower: j = 1
    Do While i <= upper
        b0 = src(i): b1 = 0: b2 = 0
        If i + 1 <= upper Then b1 = src(i + 1)
        If i + 2 <= upper Then b2 = src(i + 2)
        Mid$(out, j, 1) = Mid$(ALPHABET, (b0 \ 4&) + 1, 1)
        Mid$(out, j + 1, 1) = Mid$(ALPHABET, (((b0 And 3&) * 16&) Or (b1 \ 16&)) + 1, 1)
        If i + 1 <= upper Then Mid$(out, j + 2, 1) = Mid$(ALPHABET, (((b1 And 15&) * 4&) Or (b2 \ 64&)) + 1, 1)
        If i + 2 <= upper Then Mid$(out, j + 3, 1) = Mid$(ALPHABET, (b2 And 63&) + 1, 1) Else Cov "TXT28"
        i = i + 3: j = j + 4
    Loop
    Base64Encode = out
End Function

Public Function BasicAuthHeader(ByVal email As String, ByVal apiToken As String) As String
    Cov "TXT04"
    BasicAuthHeader = "Basic " & Base64Encode(Utf8Encode(email & ":" & apiToken))
End Function

Public Function TrimWhite(ByVal text As String) As String
    ' Like PowerShell .Trim(): removes spaces, tabs, line breaks and non-breaking spaces at both ends.
    ' VBA Trim$ removes spaces only, and a pasted API token often ends with a line break.
    Cov "TXT16"
    Dim first As Long, last As Long
    first = 1: last = Len(text)
    Do While first <= last
        If Not IsWhiteChar(Mid$(text, first, 1)) Then Exit Do
        first = first + 1
    Loop
    Do While last >= first
        If Not IsWhiteChar(Mid$(text, last, 1)) Then Exit Do
        last = last - 1
    Loop
    TrimWhite = Mid$(text, first, last - first + 1)
End Function

Private Function IsWhiteChar(ByVal ch As String) As Boolean
    IsWhiteChar = (ch = " " Or ch = vbTab Or ch = vbCr Or ch = vbLf Or ch = ChrW(160))
End Function

Public Function UrlEncode(ByVal text As String) As String
    Cov "TXT05"
    Dim b() As Byte, i As Long, out As String
    If Len(text) = 0 Then Exit Function
    b = Utf8Encode(text)
    For i = LBound(b) To UBound(b)
        Select Case b(i)
            Case 48 To 57, 65 To 90, 97 To 122, 45, 46, 95, 126   ' 0-9 A-Z a-z - . _ ~
                out = out & Chr$(b(i))
            Case Else
                out = out & "%" & Right$("0" & Hex$(b(i)), 2)
        End Select
    Next i
    UrlEncode = out
End Function

Private Function EpochDate(ByVal n As Double) As Variant
    ' Jira sends the date of a changelog item (changelog/bulkfetch) as a NUMBER of milliseconds since 1970-01-01 UTC (found on a real Jira:
    ' 1761134538011); a number of seconds is read too. Whole seconds, like the text form (the milliseconds are dropped). Below 2001
    ' or past the year 5138 it is no date.
    EpochDate = Empty
    If n >= 100000000000# And n < 100000000000000# Then
        Cov "TXT36": EpochDate = CDate(25569 + Int(n / 1000#) / 86400#)
    ElseIf n >= 1000000000# And n < 100000000000# Then
        Cov "TXT37": EpochDate = CDate(25569 + Int(n) / 86400#)
    End If
End Function

Private Function IsDigits(ByVal s As String) As Boolean
    Dim i As Long
    If Len(s) = 0 Or Len(s) > 14 Then Exit Function
    For i = 1 To Len(s)
        If Mid$(s, i, 1) < "0" Or Mid$(s, i, 1) > "9" Then Exit Function
    Next i
    IsDigits = True
End Function

Public Function ParseHttpDate(ByVal text As String) As Variant
    ' The Date header of an answer (RFC 1123: "Sun, 29 Nov 2026 10:12:03 GMT") as a UTC date: the clock of Jira, the AsOf of an extraction whose
    ' Config leaves it empty (AL, 2026-11-29; standalone/jira_api.parse_http_date, the same cases in T_ParseHttpDate). Empty when it cannot be read
    ' or is outside 2000 to 2099 (the range of AsOf). Never raises.
    Dim p As Variant, hms As Variant, m As Long, d As Long, y As Long, h As Long, mi As Long, s As Long, i As Long, ok As Boolean, v As Date
    ParseHttpDate = Empty
    p = Split(LCase$(TrimWhite(text)), " ")
    If UBound(p) = 5 Then
        hms = Split(p(4), ":")
        ok = Len(p(0)) = 4 And Right$(p(0), 1) = "," And p(5) = "gmt" And UBound(hms) = 2 And Len(p(2)) = 3
        For i = 1 To 3
            If ok Then ok = Mid$(p(0), i, 1) >= "a" And Mid$(p(0), i, 1) <= "z" And Mid$(p(2), i, 1) >= "a" And Mid$(p(2), i, 1) <= "z"
        Next i
        If ok Then ok = IsDigits(p(1)) And Len(p(1)) <= 2 And IsDigits(p(3)) And Len(p(3)) = 4
        For i = 0 To 2
            If ok Then ok = IsDigits(hms(i)) And Len(hms(i)) = 2
        Next i
    End If
    If Not ok Then Cov "TXT44": Exit Function
    m = (InStr(1, "|jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec|", "|" & p(2) & "|") + 3) \ 4
    d = CLng(p(1)): y = CLng(p(3)): h = CLng(hms(0)): mi = CLng(hms(1)): s = CLng(hms(2))
    If m < 1 Or d < 1 Or d > 31 Or y < 2000 Or y > 2099 Or h > 23 Or mi > 59 Or s > 59 Then Cov "TXT45": Exit Function
    v = DateSerial(y, m, d)
    If Day(v) <> d Then Cov "TXT47": Exit Function                         ' 31 Feb: DateSerial would roll over to March
    Cov "TXT46"
    ParseHttpDate = v + TimeSerial(h, mi, s)
End Function

Public Function ParseJiraDate(ByVal value As Variant) As Variant
    ' "2026-10-01T09:12:33.123+0200", "...+02:00", "...Z" -> Date in UTC.
    ' "2026-10-01" -> that date. Empty or invalid -> Empty (never raises).
    Dim s As String, d As Date, offsetMin As Long, tail As String, sign As Long, rest As String, n As Long, parts As Variant, secs As Integer
    ParseJiraDate = Empty
    On Error GoTo Invalid
    If IsNull(value) Or IsEmpty(value) Then Cov "TXT06": Exit Function
    Select Case VarType(value)                       ' a JSON number: milliseconds since 1970 (the changelog), or seconds
        Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency
            ParseJiraDate = EpochDate(CDbl(value)): Exit Function
    End Select
    s = CStr(value)
    If IsDigits(s) Then ParseJiraDate = EpochDate(CDbl(s)): Exit Function   ' the same number as text
    If Len(s) < 10 Then Cov "TXT07": Exit Function
    If Mid$(s, 5, 1) <> "-" Or Mid$(s, 8, 1) <> "-" Then Cov "TXT08": Exit Function
    d = DateSerial(CInt(Left$(s, 4)), CInt(Mid$(s, 6, 2)), CInt(Mid$(s, 9, 2)))
    If Len(s) = 10 Then Cov "TXT09": ParseJiraDate = d: Exit Function
    Cov "TXT10"
    rest = Mid$(s, 12)                                      ' after the T: H:MM or H:MM:SS read by its separators (by position, the 02 of +0200 was
    Do While n < Len(rest)                                  ' read as seconds when Jira sent no seconds: 2 hours wrong)
        If InStr("0123456789:", Mid$(rest, n + 1, 1)) = 0 Then Exit Do
        n = n + 1
    Loop
    parts = Split(Left$(rest, n), ":")
    If UBound(parts) < 1 Or UBound(parts) > 2 Then GoTo Invalid
    If UBound(parts) = 2 Then secs = CInt(parts(2))
    d = d + TimeSerial(CInt(parts(0)), CInt(parts(1)), secs)
    tail = Mid$(rest, n + 1)
    Do While Len(tail) > 0 And InStr("+-Zz", Left$(tail, 1)) = 0
        tail = Mid$(tail, 2)                              ' skip ".123"
    Loop
    If Len(tail) > 0 And UCase$(Left$(tail, 1)) <> "Z" Then
        sign = IIf(Left$(tail, 1) = "-", -1, 1)
        tail = Replace(Mid$(tail, 2), ":", "")
        offsetMin = sign * (CLng(Left$(tail, 2)) * 60 + CLng(Mid$(tail, 3, 2)))
    End If
    ParseJiraDate = d - offsetMin / 1440#
    Exit Function
Invalid:
    Cov "TXT17"
    Err.Clear
    ParseJiraDate = Empty
End Function

Public Function DateKind(ByVal value As Variant) As String
    ' "epoch ms", "epoch s", "ISO" or "none", from the VALUE only: what FindDateKey (modJira) finds the date of a changelog by.
    DateKind = "none"
    If IsObject(value) Then Cov "TXT38": Exit Function
    If IsEmpty(ParseJiraDate(value)) Then Cov "TXT39": Exit Function
    Select Case VarType(value)
        Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency
            Cov "TXT40": DateKind = IIf(CDbl(value) >= 100000000000#, "epoch ms", "epoch s")
        Case vbString
            If IsDigits(CStr(value)) Then
                Cov "TXT41": DateKind = IIf(CDbl(value) >= 100000000000#, "epoch ms", "epoch s")
            Else
                Cov "TXT42": DateKind = "ISO"
            End If
    End Select
End Function

Public Function IsPlausibleDate(ByVal value As Variant, ByVal nowTime As Date) As Boolean
    ' A date between 2000-01-01 and tomorrow: a change is never in the future. It rejects an id of ten digits that reads as an epoch
    ' in 2033, a version number, an epoch in 2100.
    Dim d As Variant
    If IsObject(value) Then Exit Function
    d = ParseJiraDate(value)
    If IsEmpty(d) Then Exit Function
    If d >= DateSerial(2000, 1, 1) And d <= nowTime + 1 Then Cov "TXT43": IsPlausibleDate = True
End Function

Public Function FieldToCell(ByVal value As Variant) As Variant
    ' Turn any Jira field value into something a cell can hold.
    If IsObject(value) Then
        If TypeName(value) = "Collection" Then
            Cov "TXT11": FieldToCell = JoinCollection(value)
        Else
            Cov "TXT12": FieldToCell = ObjectToText(value)
        End If
    ElseIf IsNull(value) Or IsEmpty(value) Then
        Cov "TXT13": FieldToCell = Empty
    ElseIf VarType(value) = vbString Then
        FieldToCell = Left$(value, 32767)
    Else
        FieldToCell = value
    End If
End Function

Private Function JoinCollection(ByVal c As Collection) As String
    Dim parts() As String, i As Long
    If c.Count = 0 Then Exit Function
    ReDim parts(1 To c.Count)
    For i = 1 To c.Count
        parts(i) = CStr(FieldToCell(c(i)))
    Next i
    JoinCollection = Left$(Join(parts, "; "), 32767)
End Function

Private Function ObjectToText(ByVal d As Object) As String
    Dim k As Variant
    If d.Exists("type") Then
        If Not IsObject(d("type")) Then
            If d("type") = "doc" Then Cov "TXT14": ObjectToText = Left$(AdfToText(d), 32767): Exit Function
        End If
    End If
    For Each k In Array("displayName", "value", "name", "key", "id")
        If d.Exists(k) Then
            If Not IsObject(d(k)) And Not IsNull(d(k)) Then ObjectToText = CStr(d(k)): Exit Function
        End If
    Next k
    Cov "TXT15"
    ObjectToText = Left$(JsonStringify(d), 32767)
End Function

Private Function AdfToText(ByVal node As Variant) As String
    ' Atlassian Document Format (rich text, e.g. description) -> plain text.
    Dim out As String, child As Variant, nodeType As String
    If Not IsObject(node) Then Exit Function
    If TypeName(node) <> "Dictionary" Then Exit Function
    nodeType = CStr(JGet(node, "type") & "")
    If node.Exists("text") Then out = CStr(node("text") & "")
    If node.Exists("content") Then
        For Each child In node("content")
            out = out & AdfToText(child)
        Next child
        If nodeType = "paragraph" Or nodeType = "heading" Or nodeType = "listItem" Then out = out & vbLf
    End If
    AdfToText = out
End Function

Public Function StatusParts(ByVal text As String) As Collection
    ' "Title | Name: value | Name: value" -> Array("", "Title"), Array("Name", "value"), ...: the status of the Dashboard as
    ' its headline (the cell dashStatus) and one row per field under it. A field is cut at its first ": " (a value may hold more); a part
    ' without ": " is a row with no name. A text without " | " is the headline alone (the progress of a run).
    Dim out As New Collection, parts() As String, i As Long, p As Long
    Cov "TXT29"
    Set StatusParts = out
    If Len(text) = 0 Then out.Add Array("", ""): Exit Function
    parts = Split(text, " | ")
    out.Add Array("", parts(0))
    For i = 1 To UBound(parts)
        p = InStr(parts(i), ": ")
        If p > 0 Then
            out.Add Array(Left$(parts(i), p - 1), Mid$(parts(i), p + 2))
        Else
            Cov "TXT30"
            out.Add Array("", parts(i))
        End If
    Next i
End Function
