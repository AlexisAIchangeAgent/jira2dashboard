Option Explicit
' Jira Cloud REST API v3: search all issues with all fields, bulk changelogs, write tables.

Public Const JIRA_PAGE_SIZE As Long = 100
Public Const DATE_SAMPLE As Long = 20                        ' histories read to find the key that holds the date of a changelog
Public Const CHANGELOG_CHUNK As Long = 50             ' issues per bulkfetch call and per step (the API accepts 1000): a step must stay short

Private Const WIRE_SAMPLE As Long = 200                       ' issues (or changelog rows) read to tell what Jira sent (mapping.WIRE_SAMPLE)
Private mDateKey As String                                 ' the key found for the date of a changelog history, for the run
Private mLoginDate As String                               ' the Date header of the answer to myself: the clock of Jira (JiraClock)
Public Const MAX_SEARCH_PAGES As Long = 2000                  ' a search that has not ended after this many pages is given up

Public Function JiraConfig(ByVal baseUrl As String, ByVal email As String, ByVal apiToken As String, _
                           ByVal proxyServer As String, ByVal proxyBypass As String, _
                           ByVal proxyWindowsAuth As Boolean) As Object
    Cov "JIR01"
    Dim c As Object
    Set c = NewHttpConfig()
    baseUrl = TrimWhite(baseUrl)
    Do While Right$(baseUrl, 1) = "/"
        baseUrl = Left$(baseUrl, Len(baseUrl) - 1)
    Loop
    If Len(baseUrl) > 0 And LCase$(Left$(baseUrl, 8)) <> "https://" And Not IsLocalUrl(baseUrl) Then
        Cov "JIR22"
        Err.Raise vbObjectError + 602, "JiraConfig", "BaseUrl must start with https:// (the API token would travel in clear text). Fix it in the sheet " & _
                  SheetName("Config") & "."
    End If
    c("BaseUrl") = baseUrl
    c("Authorization") = BasicAuthHeader(TrimWhite(email), TrimWhite(apiToken))   ' as the PowerShell script: $Token.Trim()
    c("ProxyServer") = NormalizeProxy(proxyServer)
    c("ProxyBypass") = TrimWhite(proxyBypass)
    c("ProxyWindowsAuth") = proxyWindowsAuth
    Set JiraConfig = c
End Function

Private Function IsLocalUrl(ByVal url As String) As Boolean
    ' The fake Jira of the tests listens on this computer (or behind the fake proxy under a .invalid name, which never
    ' resolves to a real server): http is fine there.
    Dim h As String, p As Long
    h = LCase$(url)
    If Left$(h, 7) <> "http://" Then Exit Function
    h = Mid$(h, 8)
    p = InStr(h, "/"): If p > 0 Then h = Left$(h, p - 1)         ' the host alone: "localhost.evil.example" is not local
    p = InStr(h, "?"): If p > 0 Then h = Left$(h, p - 1)
    p = InStr(h, ":"): If p > 0 Then h = Left$(h, p - 1)
    IsLocalUrl = (h = "127.0.0.1" Or h = "localhost" Or Right$(h, 8) = ".invalid")
End Function

Public Function NormalizeProxy(ByVal proxy As String) As String
    ' host:port whatever was typed: "http://proxy.name.com:8080/" -> "proxy.name.com:8080" (WinHTTP SetProxy wants no scheme).
    Cov "JIR14"
    Dim p As String
    p = TrimWhite(proxy)
    If LCase$(Left$(p, 7)) = "http://" Then p = Mid$(p, 8)
    If LCase$(Left$(p, 8)) = "https://" Then p = Mid$(p, 9)
    Do While Right$(p, 1) = "/"
        p = Left$(p, Len(p) - 1)
    Loop
    NormalizeProxy = p
End Function

Public Function JiraConfigFromSheet(ByVal wsConfig As Object) As Object
    ' The connection and the proxy come from the Config sheet of the workbook (written from params\config.md);
    ' nothing about the client is in the code.
    ' ProxyServer: typed = that proxy; DIRECT = no proxy; empty = the proxy of the Windows settings, found as the browser
    ' finds it (modProxy.DetectProxy: WPAD, PAC script or fixed proxy), once per run. A typed ProxyBypass stays.
    Cov "JIR15"
    Dim c As Object, secs As Long, proxy As String, bypass As String, found As Object
    proxy = ConfigValue(wsConfig, "ProxyServer"): bypass = ConfigValue(wsConfig, "ProxyBypass")
    Set c = JiraConfig(ConfigValue(wsConfig, "BaseUrl"), ConfigValue(wsConfig, "Email"), ConfigValue(wsConfig, "ApiToken"), _
                       IIf(UCase$(proxy) = "DIRECT", "", proxy), bypass, IsYes(ConfigValue(wsConfig, "ProxyWindowsAuth", "Yes")))
    If UCase$(proxy) = "DIRECT" Then
        Cov "JIR26"
        c("ProxyMode") = "direct (ProxyServer = DIRECT in the sheet " & SheetName("Config") & ")"
    ElseIf Len(proxy) = 0 Then
        Cov "JIR27"
        LogBegin "proxy detection"
        Set found = DetectProxy(c("BaseUrl"))
        c("ProxyServer") = NormalizeProxy(found("Server"))
        If Len(bypass) = 0 Then c("ProxyBypass") = found("Bypass")
        c("ProxyMode") = found("Mode")
        LogEnd "proxy detection: " & found("Mode")
    Else
        c("ProxyMode") = "the proxy of the sheet " & SheetName("Config")
    End If
    secs = CLng(Val(ConfigValue(wsConfig, "TimeoutSeconds", "60")))
    If secs < 1 Then secs = 60
    c("ConnectMs") = secs * 1000: c("SendMs") = secs * 1000: c("ReceiveMs") = secs * 1000
    c("MaxRetries") = CLng(Val(ConfigValue(wsConfig, "MaxRetries", "4")))
    If c("MaxRetries") < 0 Then c("MaxRetries") = 0                 ' a negative count would skip the request altogether
    Set JiraConfigFromSheet = c
End Function

Public Function JiraConfigFromWorkbook() As Object
    Set JiraConfigFromWorkbook = JiraConfigFromSheet(ThisWorkbook.Worksheets(SheetName("Config")))
End Function

Public Function ProjectsJql(ByVal projectKeys As Collection) As String
    ' ("ABC","DEF") -> project in ("ABC","DEF") ORDER BY key ASC: the searches of Read the Jira configuration (one project at a time). The keys are
    ' those of the tickets the Filter returns (modJiraConfig.FilterProjectKeys), never empty there.
    Cov "JIR02"
    Dim parts() As String, i As Long
    ReDim parts(1 To projectKeys.Count)
    For i = 1 To projectKeys.Count
        parts(i) = """" & Replace(Trim$(projectKeys(i)), """", "") & """"
    Next i
    ProjectsJql = "project in (" & Join(parts, ",") & ") ORDER BY key ASC"
End Function

Public Function ExtractionJql(ByVal wsConfig As Object) As String
    ' What the extraction searches (AL, 2026-12-06): the Filter of the sheet Config alone, sorted by key; every ticket it returns counts. The mandatory
    ' check (608) names an empty Filter before this is called, and an empty Filter is refused here too (608: Mandatory may say False). Python: standalone/jira_api.extraction_jql.
    Cov "JIR21"
    Dim filter As String
    filter = TrimWhite(ConfigValue(wsConfig, "Filter"))
    If Len(filter) = 0 Then
        Cov "JIR03": Err.Raise vbObjectError + 608, "ExtractionJql", "The Filter of the sheet " & SheetName("Config") & " is empty: type the JQL " & _
            "of the tickets to read (a mandatory parameter: without it Jira would read every ticket)"
    End If
    If InStr(1, filter, "order by", vbTextCompare) > 0 Then
        Cov "JIR20": Err.Raise vbObjectError + 603, "ExtractionJql", "The Filter of the sheet " & SheetName("Config") & " must not contain ORDER BY"
    End If
    Cov "JIR19"
    ExtractionJql = "(" & filter & ") ORDER BY key ASC"
End Function

Public Function JiraSearchUrl(ByVal baseUrl As String, ByVal jql As String, ByVal nextPageToken As String, _
                              Optional ByVal maxResults As Long = JIRA_PAGE_SIZE, _
                              Optional ByVal fields As String = "*all", _
                              Optional ByVal expand As String = "names") As String
    Cov "JIR04"
    Dim u As String
    u = baseUrl & "/rest/api/3/search/jql?jql=" & UrlEncode(jql) & "&maxResults=" & maxResults & _
        "&fields=" & UrlEncode(fields)
    If Len(expand) > 0 Then u = u & "&expand=" & UrlEncode(expand)
    If Len(nextPageToken) > 0 Then Cov "JIR05": u = u & "&nextPageToken=" & UrlEncode(nextPageToken)
    JiraSearchUrl = u
End Function

Public Function JiraSearchPage(ByVal cfg As Object, ByVal jql As String, ByVal token As String, ByVal issues As Collection, _
                               ByVal names As Object, ByVal fields As String, ByVal expand As String, ByRef isLast As Boolean) As String
    ' One page of the search: adds its issues and names, returns the token of the next page. isLast is True on the last page.
    Cov "JIR23"
    Dim resp As Object, data As Variant, issue As Variant
    Set resp = HttpRequest(cfg, "GET", JiraSearchUrl(cfg("BaseUrl"), jql, token, JIRA_PAGE_SIZE, fields, expand))
    CheckStatus resp, "search/jql"
    RequireJson resp, "search/jql"
    Set data = JsonParse(resp("Text"))
    For Each issue In AsList(JGet(data, "issues"))
        issues.Add issue
    Next issue
    MergeNames names, JGet(data, "names")
    JiraSearchPage = CStr(JGet(data, "nextPageToken") & "")
    isLast = IsTrue(JGet(data, "isLast")) Or Len(JiraSearchPage) = 0
    If Not isLast And JiraSearchPage = token Then
        Cov "JIR25"
        Err.Raise vbObjectError + 606, "JiraSearchPage", "Jira keeps sending the same page token: stop here and try again later."
    End If
End Function

Private Sub MergeNames(ByVal names As Object, ByVal pageNames As Variant)
    Dim k As Variant
    If Not IsObject(pageNames) Then Exit Sub
    For Each k In pageNames.Keys
        If Not names.Exists(k) Then names(k) = pageNames(k)
    Next k
End Sub

Public Sub RequireJson(ByVal resp As Object, ByVal what As String)
    ' A proxy or a login page can answer 200 with HTML: say so, with the start of the text, instead of a parser error.
    Dim first As String
    first = Left$(LTrim$(resp("Text")), 1)
    If first = "{" Or first = "[" Then Exit Sub
    Cov "JIR24"
    Err.Raise vbObjectError + 607, "Jira " & what, "Jira answered 200 with something that is not JSON (a proxy or a login page?). " & _
              "Check ProxyServer and BaseUrl in the sheet " & SheetName("Config") & ". Start of the answer: " & Left$(resp("Text"), 200)
End Sub

Public Sub CheckStatus(ByVal resp As Object, ByVal what As String)
    If resp("Status") = 200 Then Exit Sub
    Cov "JIR08"
    Err.Raise vbObjectError + 602, "Jira " & what, "HTTP " & resp("Status") & " after " & _
              resp("Attempts") & " attempt(s). " & resp("Error") & " " & Left$(resp("Text"), 300) & StatusHint(resp("Status"))
End Sub

Public Sub RequireLogin(ByVal cfg As Object)
    ' The account first, before any other call (AL, 2026-11-26). Jira Cloud answers a wrong Email or ApiToken (or a token with scopes on the
    ' address of the site) as an unknown visitor: HTTP 200 with empty lists (JRACLOUD-82932). Read the Jira configuration found no project,
    ' and an extraction would find no ticket and clear the previous results without a word. Only GET myself refuses it (401). The account
    ' read is never logged nor shown (a person).
    Cov "JIR49"
    Dim resp As Object, parsed As Object, account As String
    LogBegin "login"
    mLoginDate = ""
    Set resp = HttpRequest(cfg, "GET", cfg("BaseUrl") & "/rest/api/3/myself")
    mLoginDate = resp("Date") & ""
    CheckStatus resp, "login"
    RequireJson resp, "login"
    Set parsed = JsonParse(resp("Text"))
    If Not IsObject(JGet(parsed, "accountId")) Then                   ' an object, a number or true is no account (jira_api.require_account)
        If VarType(JGet(parsed, "accountId")) = vbString Then account = JGet(parsed, "accountId")
    End If
    If Len(account) = 0 Then
        Cov "JIR50"                                             ' "HTTP 401": the code J2D-JIRA-401 (modLog.ErrorCode reads the status there)
        Err.Raise vbObjectError + 602, "Jira login", "HTTP 401: Jira gave no account (it answered as to an unknown visitor)." & StatusHint(401)
    End If
    LogEnd "login"
End Sub

Public Function JiraClock() As Variant
    ' The time of Jira when it answered the last RequireLogin (its Date header, UTC): the AsOf of an extraction whose Config leaves it empty
    ' (AL, 2026-11-29). Empty when the answer had no Date header that can be read.
    Cov "JIR51"
    JiraClock = ParseHttpDate(mLoginDate)
End Function

Private Function StatusHint(ByVal status As Long) As String
    ' Points to the Config cells to check, for the three failures that come from the connection itself (standalone/jira_api.HINTS: the same text).
    Select Case status
        Case 407: Cov "JIR16": StatusHint = " Hint: the proxy asks for authentication. In the sheet " & SheetName("Config") & _
                                            " check ProxyServer and ProxyWindowsAuth (Yes = the Windows session is sent to the proxy)."
        Case 401: Cov "JIR17": StatusHint = " Hint: Jira refused the account (Jira Cloud answers a wrong account as an unknown visitor). " & _
                                            "In the sheet " & SheetName("Config") & " check Email and ApiToken: an API token without " & _
                                            "scopes, made at id.atlassian.com, not expired."
        Case 0: Cov "JIR18": StatusHint = " Hint: no answer. In the sheet " & SheetName("Config") & " check BaseUrl, ProxyServer and " & _
                                          "ProxyBypass (ProxyServer empty = the proxy of the Windows settings, DIRECT = no proxy)."
    End Select
End Function

Public Sub ResetDateKey()
    mDateKey = ""
End Sub

Public Function FindDateKey(ByVal histories As Collection, ByVal nowTime As Date, ByRef kind As String, ByRef others As String) As String
    ' The key of a changelog history that holds its date, found by the VALUE of each key, never by its label (Atlassian sent a number of
    ' milliseconds where its schema says a date-time): a key qualifies when it holds a plausible date in each of the first DATE_SAMPLE
    ' histories. Several: "created", else a name that hints at a date, else the first. None: "created" and kind "none".
    Dim first As Variant, names As New Collection, k As Variant, i As Long, ok As Boolean, found As String, low As String
    FindDateKey = "created": kind = "none": others = ""
    If histories.Count = 0 Then Cov "JIR28": Exit Function
    JSet first, histories(1)
    If Not IsObject(first) Then Exit Function
    If TypeOf first Is Collection Then Exit Function
    For Each k In first.Keys
        ok = True
        For i = 1 To histories.Count
            If i > DATE_SAMPLE Then Exit For
            If Not IsPlausibleDate(JGet(histories(i), CStr(k)), nowTime) Then ok = False: Exit For
        Next i
        If ok Then names.Add CStr(k)
    Next k
    If names.Count = 0 Then Cov "JIR29": Exit Function
    For Each k In names
        If k = "created" Then Cov "JIR30": found = "created": Exit For
    Next k
    If Len(found) = 0 Then
        For Each k In names
            low = LCase$(CStr(k))
            If InStr(low, "creat") > 0 Or InStr(low, "date") > 0 Or InStr(low, "time") > 0 Then Cov "JIR31": found = CStr(k): Exit For
        Next k
    End If
    If Len(found) = 0 Then Cov "JIR32": found = names(1)
    For Each k In names
        If k <> found Then others = others & IIf(Len(others) > 0, ", ", "") & k
    Next k
    FindDateKey = found
    kind = DateKind(JGet(first, found))
End Function

Private Function DetectDateKey(ByVal data As Variant) As String
    ' The key of the date of the histories of this answer: found by the values of its first histories (FindDateKey) and kept for the run
    ' while the first history still holds a date under it. Said once in the log: key names are Jira's schema, never its data.
    Dim histories As New Collection, icl As Variant, h As Variant, kind As String, others As String, key As String
    For Each icl In AsList(JGet(data, "issueChangeLogs"))
        For Each h In AsList(JGet(icl, "changeHistories"))
            histories.Add h
            If histories.Count >= DATE_SAMPLE Then Exit For
        Next h
        If histories.Count >= DATE_SAMPLE Then Exit For
    Next icl
    DetectDateKey = IIf(Len(mDateKey) > 0, mDateKey, "created")
    If histories.Count = 0 Then Exit Function
    If Len(mDateKey) > 0 Then
        If IsPlausibleDate(JGet(histories(1), mDateKey), Now) Then Cov "JIR33": Exit Function
    End If
    key = FindDateKey(histories, Now, kind, others)
    If kind = "none" Then
        Cov "JIR35": mDateKey = "": DetectDateKey = "created"
    Else
        Cov "JIR34": mDateKey = key: DetectDateKey = key
        LogLine "INFO", "changelog date key: " & key & " (" & kind & ")" & IIf(Len(others) > 0, ", other keys that hold a date: " & others, "")
    End If
End Function

Private Function ChangelogBody(ByVal keys As Collection, ByVal nextPageToken As String) As String
    Cov "JIR09"
    Dim body As Object
    Set body = CreateObject("Scripting.Dictionary")
    Set body("issueIdsOrKeys") = keys
    body("maxResults") = 1000
    If Len(nextPageToken) > 0 Then body("nextPageToken") = nextPageToken
    ChangelogBody = JsonStringify(body)
End Function

Public Function JiraChangelogChunk(ByVal cfg As Object, ByVal issueKeys As Collection, ByVal first As Long, _
                                   ByVal rows As Collection, Optional ByVal chunkSize As Long = CHANGELOG_CHUNK) As Long
    ' The changelogs of `chunkSize` issues from the position `first`, added to rows. Returns the position of the next chunk.
    Dim chunk As New Collection, i As Long
    For i = first To IIf(first + chunkSize - 1 > issueKeys.Count, issueKeys.Count, first + chunkSize - 1)
        chunk.Add issueKeys(i)
    Next i
    FetchChangelogChunk cfg, chunk, rows
    JiraChangelogChunk = i
End Function

Private Sub FetchChangelogChunk(ByVal cfg As Object, ByVal chunk As Collection, ByVal rows As Collection)
    Dim token As String, resp As Object, data As Variant, icl As Variant, h As Variant, it As Variant, pages As Long, previous As String, dateKey As String
    Do
        Set resp = HttpRequest(cfg, "POST", cfg("BaseUrl") & "/rest/api/3/changelog/bulkfetch", _
                               ChangelogBody(chunk, token))
        CheckStatus resp, "changelog/bulkfetch"
        RequireJson resp, "changelog/bulkfetch"
        Set data = JsonParse(resp("Text"))
        dateKey = DetectDateKey(data)
        For Each icl In AsList(JGet(data, "issueChangeLogs"))
            For Each h In AsList(JGet(icl, "changeHistories"))
                For Each it In AsList(JGet(h, "items"))
                    rows.Add Array(JGet(icl, "issueId"), JGet(h, "id"), JGet(h, dateKey), _
                                   JPath(h, "author.displayName"), JPath(h, "author.accountId"), _
                                   JGet(it, "fieldId"), JGet(it, "field"), JGet(it, "fieldtype"), _
                                   JGet(it, "from"), JGet(it, "fromString"), JGet(it, "to"), JGet(it, "toString"))
                Next it
            Next h
        Next icl
        previous = token
        token = CStr(JGet(data, "nextPageToken") & "")
        pages = pages + 1
        If Len(token) > 0 And (token = previous Or pages > 5000) Then
            Err.Raise vbObjectError + 505, "FetchChangelogChunk", "Jira keeps sending the same changelog page: stop here and try again later."
        End If
    Loop While Len(token) > 0
End Sub

' ---------- What Jira really sent (python: mapping.wire_lines) ----------

Public Function WireWord(ByVal v As Variant) As String
    ' The JSON type of a parsed value, as Jira sent it: string, number, boolean, null, absent (not there), object, array.
    If IsObject(v) Then
        If TypeOf v Is Collection Then Cov "JIR36": WireWord = "array" Else Cov "JIR37": WireWord = "object"
    ElseIf IsEmpty(v) Then
        Cov "JIR38": WireWord = "absent"
    ElseIf IsNull(v) Then
        Cov "JIR39": WireWord = "null"
    ElseIf VarType(v) = vbString Then
        Cov "JIR40": WireWord = "string"
    ElseIf VarType(v) = vbBoolean Then
        Cov "JIR41": WireWord = "boolean"
    Else
        Cov "JIR42": WireWord = "number"
    End If
End Function

Private Function FirstWire(ByVal items As Collection, ByVal path As String) As String
    ' The type of the first value at `path` that is neither absent nor null among the first WIRE_SAMPLE items; "null" when some are
    ' null and none is anything else; else "absent".
    Dim i As Long, word As String
    FirstWire = "absent"
    For i = 1 To items.Count
        If i > WIRE_SAMPLE Then Exit For
        word = WireWord(JPath(items(i), path))
        If word = "null" Then Cov "JIR47": FirstWire = "null"
        If word <> "absent" And word <> "null" Then Cov "JIR43": FirstWire = word: Exit Function
    Next i
End Function

Private Function FieldWire(ByVal issues As Collection, ByVal fieldId As String) As String
    If Len(fieldId) = 0 Then Cov "JIR44": FieldWire = "not set": Exit Function
    FieldWire = FirstWire(issues, "fields." & fieldId)
End Function

Private Function RawWire(ByVal raw As Collection, ByVal index As Long) As String
    ' The same for the column `index` of the changelog rows kept by FetchChangelogChunk (they hold the JSON values as parsed).
    Dim i As Long, word As String, one As Variant
    RawWire = "absent"
    For i = 1 To raw.Count
        If i > WIRE_SAMPLE Then Exit For
        one = raw(i)
        word = WireWord(one(index))
        If word = "null" Then Cov "JIR48": RawWire = "null"
        If word <> "absent" And word <> "null" Then Cov "JIR45": RawWire = word: Exit Function
    Next i
End Function

Public Function WireTypesLines(ByVal issues As Collection, ByVal raw As Collection, ByVal ids As Variant, ByVal workTypeField As String) As String
    ' Three lines joined by vbLf (short: the log cuts a line at 300 characters): the JSON type of the first value present of each field
    ' the tool reads. Names and types, never a value. It tells at once when Jira sends a number where its schema says a date-time.
    Dim paths As Variant, names As Variant, i As Long, a As String, b As String, c As String, label As String
    paths = Array("id", "key", "fields.created", "fields.resolutiondate", "fields.status.name", "fields.parent.key")
    For i = 0 To UBound(paths)
        a = a & IIf(i > 0, ", ", "") & paths(i) & " " & FirstWire(issues, CStr(paths(i)))
    Next i
    names = Array("SprintField", "StoryPointsField", "PIField", "BusinessValueField", "TeamField", "TargetStartField", "TargetEndField")
    b = "WorkTypeField " & FieldWire(issues, workTypeField)
    For i = 0 To UBound(names)
        b = b & ", " & names(i) & " " & FieldWire(issues, CStr(ids(i)))
    Next i
    If raw.Count = 0 Then
        Cov "JIR46": c = "no history"
    Else
        label = IIf(Len(mDateKey) > 0, mDateKey, "created")
        c = "id " & RawWire(raw, 1) & ", " & label & " " & RawWire(raw, 2) & ", fieldId " & RawWire(raw, 5) & ", from " & RawWire(raw, 8) & _
            ", to " & RawWire(raw, 10)
    End If
    WireTypesLines = "wire types issue | " & a & vbLf & "wire types configured fields | " & b & vbLf & "wire types changelog | " & c
End Function

' ---------- Tables ----------

Public Function SafeCell(ByVal value As Variant) As Variant
    ' Every non-empty text gets a leading apostrophe, so Excel keeps it as text (tested).
    ' Without it Excel converts: "true" -> TRUE, "1.10" -> 1.1, "2026-10-01" and "1/2" -> dates,
    ' "007" -> 7, "50%" -> 0.5, "#N/A" -> an error value, "=1+1" -> a formula.
    ' The apostrophe is not part of the value: .Value reads the text back unchanged.
    If VarType(value) = vbString Then
        If Len(value) > 0 Then Cov "JIR12": SafeCell = "'" & Left$(value, 32766): Exit Function
    End If
    SafeCell = value
End Function

Public Sub WriteTable(ByVal ws As Object, ByVal headers As Variant, ByVal rows As Collection, _
                      Optional ByVal topRow As Long = 1)
    ' Clears the sheet, writes headers then all rows in one block (fast).
    Cov "JIR13"
    Dim data() As Variant, r As Long, c As Long, nCols As Long, row As Variant
    nCols = UBound(headers) - LBound(headers) + 1
    ws.Cells.ClearContents
    ReDim data(1 To rows.Count + 1, 1 To nCols)
    For c = 1 To nCols
        data(1, c) = SafeCell(headers(LBound(headers) + c - 1))
    Next c
    r = 1
    For Each row In rows
        r = r + 1
        For c = 1 To nCols
            If c - 1 + LBound(row) <= UBound(row) Then data(r, c) = SafeCell(FieldToCell(row(LBound(row) + c - 1)))
        Next c
    Next row
    ws.Range(ws.Cells(topRow, 1), ws.Cells(topRow + rows.Count, nCols)).Value = data
End Sub
