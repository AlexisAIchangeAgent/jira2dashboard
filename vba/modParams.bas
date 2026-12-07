Attribute VB_Name = "modParams"
Option Explicit
' Parameters live in the workbook, never in code. The sheets Workflows and Transitions are written by
' the Python generator from params\*.md; this module only reads them. Each reader takes the sheet as an argument
' (testable on a scratch sheet). Every call re-reads the sheet: keep the result (for example the Dictionary of
' StatusCategories) when you need it in a loop.

Public Const SHEET_WORKFLOWS As String = "Workflows"
Public Const SHEET_TRANSITIONS As String = "Transitions"
Public Const AS_OF_USED As String = "J2D_AsOfUsed"     ' hidden name: the AsOf the last extraction used (formulas.AS_OF_USED, read by AsOfUtc)
Public Const ROLE_ROWS As Long = 500                   ' the rows 2 to 500 of the sheet IssueTypes: those the formulas read (formulas.ROLE_ROWS)
Public Const SPIN_MIDDLE As Long = 15000                ' params/controls.SPIN_MIDDLE: where an arrow of AsOf goes back after each click
' The warnings of RuleWarnings: the same texts as flow/status_rules.py (tests/unit/test_status_rules.py reads them here).
Private Const NO_START_TEXT As String = " workflow: Flow Time, Flow Efficiency and Flow Load cannot be computed | the statuses in progress start the flow: check the Category of its statuses in the sheet Workflows_from_user and its start statuses in the sheet Config_from_user"
Private Const NO_WAIT_TEXT As String = "no status is declared Wait: Flow Efficiency cannot be computed | declare Category = Wait in the sheet Workflows_from_user for the statuses where the work waits"

Public Function ReadTable(ByVal ws As Object) As Collection
    ' Row 1 holds the headers, trimmed as the Python path reads them ("Start " is Start: params_book.text). Returns one
    ' Dictionary (header -> cell value) per row whose first cell is not empty.
    Cov "PRM01"
    Dim data As Variant, out As New Collection, r As Long, c As Long, d As Object, nRows As Long, nCols As Long, heads() As String
    Set ReadTable = out
    nRows = ws.Cells(ws.Rows.Count, 1).End(-4162).Row            ' -4162 = xlUp
    nCols = ws.Cells(1, ws.Columns.Count).End(-4159).Column      ' -4159 = xlToLeft
    If nRows < 2 Then Cov "PRM02": Exit Function
    data = ws.Range(ws.Cells(1, 1), ws.Cells(nRows, nCols)).Value
    ReDim heads(1 To nCols)
    For c = 1 To nCols
        heads(c) = TrimWhite(CStr(data(1, c)))
    Next c
    For r = 2 To nRows
        If Len(CStr(data(r, 1) & "")) > 0 Then
            Set d = CreateObject("Scripting.Dictionary")
            For c = 1 To nCols
                d(heads(c)) = data(r, c)
            Next c
            out.Add d
        End If
    Next r
End Function

Public Function StatusCategories(ByVal wsWorkflows As Object, ByVal workflow As String) As Object
    ' status -> category ("Active", "Wait", ...) for one workflow, as typed in the sheet (BuildStatusIntervals reads RuleCategories, by StatusKey).
    Cov "PRM03"
    Dim out As Object, row As Variant
    Set out = CreateObject("Scripting.Dictionary")
    For Each row In ReadTable(wsWorkflows)
        If CStr(row("Workflow")) = workflow Then out(CStr(row("Status"))) = CStr(row("Category"))
    Next row
    Set StatusCategories = out
End Function

Public Function StatusHasFlag(ByVal wsWorkflows As Object, ByVal workflow As String, ByVal status As String, _
                              ByVal flagColumn As String) As Boolean
    Cov "PRM06"
    Dim row As Variant
    For Each row In ReadTable(wsWorkflows)
        If CStr(row("Workflow")) = workflow Then
            If CStr(row("Status")) = status Then StatusHasFlag = (Val(CStr(row(flagColumn) & "")) = 1): Exit Function
        End If
    Next row
End Function

Public Function FeatureTypeSet(ByVal wb As Object) As Object
    ' The issue types of the Role Feature (TypesOfRole; case-sensitive, as FIND in IsFeature): a ticket of one of them is a Feature of the ART, any
    ' other ticket belongs to the team of its project (AL, 2026-12-06: no sheet Projects). Empty when wb has no sheet IssueTypes.
    ' Python: flow/checks.CheckSettings.feature_types, flow/model.kind_of and team_of.
    Cov "PRM18"
    Dim out As Object, row As Variant
    Set out = CreateObject("Scripting.Dictionary")                      ' binary compare: case-sensitive
    Set FeatureTypeSet = out
    For Each row In IssueTypeRows(wb)
        If RoleKey(row(1)) = "feature" Then out(row(0)) = True
    Next row
End Function

Public Function TypesOfRole(ByVal wb As Object, ByVal role As String) As String
    ' The issue types of the sheet IssueTypes whose Role is role (case ignored, as Excel compares), "A,B" in the order of the sheet, each name trimmed
    ' and once; the name keeps its case (AL, 2026-12-07: the table replaces FeatureTypes and SubTaskTypes of Config). "" when wb has no sheet
    ' IssueTypes. Python: params/model.types_of_role; the formulas: the control cells cfg_FeatureTypes and cfg_SubTaskTypes.
    Dim row As Variant, seen As Object, out As String
    Set seen = CreateObject("Scripting.Dictionary")
    For Each row In IssueTypeRows(wb)
        If RoleKey(row(1)) = RoleKey(role) And Not seen.Exists(row(0)) Then
            seen(row(0)) = True
            out = out & IIf(Len(out) > 0, ",", "") & row(0)
        End If
    Next row
    TypesOfRole = out
End Function

Public Function IssueTypeRows(ByVal wb As Object) As Collection
    ' Array(IssueType, Role) of the rows 2 to ROLE_ROWS of the sheet IssueTypes whose type is not empty (trimmed, a non-breaking space a space), read
    ' as the formulas read them: by the columns IssueType and Role, an error cell (#N/A) as no text. Empty without the sheet or its two columns.
    Dim out As New Collection, ws As Object, cType As Long, cRole As Long, names As Variant, roles As Variant, r As Long, name As String
    Set IssueTypeRows = out
    If Not SheetExists(wb, "IssueTypes") Then Exit Function
    Cov "PRM62"
    Set ws = wb.Worksheets(SheetName("IssueTypes"))
    cType = HeaderColumn(ws, "IssueType"): cRole = HeaderColumn(ws, "Role")
    If cType = 0 Or cRole = 0 Then Exit Function
    names = ws.Range(ws.Cells(2, cType), ws.Cells(ROLE_ROWS, cType)).Value
    roles = ws.Range(ws.Cells(2, cRole), ws.Cells(ROLE_ROWS, cRole)).Value
    For r = 1 To UBound(names, 1)
        name = TrimWhite(Replace(ValueText(names(r, 1)), ChrW(160), " "))
        If Len(name) > 0 Then out.Add Array(name, ValueText(roles(r, 1)))
    Next r
End Function

Public Function RoleKey(ByVal value As Variant) As String
    ' A Role or an issue type as Excel compares it in the sheet IssueTypes: a non-breaking space is a space, trimmed, case ignored (params/model.role_key).
    RoleKey = LCase$(TrimWhite(Replace(ValueText(value), ChrW(160), " ")))
End Function

Private Function ValueText(ByVal value As Variant) As String
    ' A value read from a cell as text; an error cell (#N/A) is no text.
    If IsError(value) Then Cov "PRM63": Exit Function
    ValueText = CStr(value & "")
End Function

Public Function KindOfType(ByVal issueType As String, ByVal features As Object) As String
    ' The workflow kind of a ticket: Feature when its type has the Role Feature (FeatureTypeSet), else Team (flow/model.kind_of).
    If features.Exists(issueType) Then Cov "PRM19": KindOfType = "Feature" Else KindOfType = "Team"
End Function

Public Function ParseMoment(ByVal text As String) As Variant
    ' "2026-11-03", "2026-11-03 18:00" or "2026-11-03T18:00:00" (UTC) -> Date. Empty text if blank or invalid.
    ' Parsed by hand: CDate depends on the Excel language.
    Cov "PRM21"
    Dim s As String, d As Date, parts() As String, h As Long, m As Long, sec As Long
    ParseMoment = Empty
    s = TrimWhite(text)
    If UCase$(Right$(s, 1)) = "Z" Then s = Left$(s, Len(s) - 1)         ' UTC said in so many words
    If Len(s) < 10 Or Len(s) > 19 Then Exit Function                  ' longer: an offset (+01:00) or milliseconds, refused as the Python path refuses them
    If Mid$(s, 5, 1) <> "-" Or Mid$(s, 8, 1) <> "-" Then Exit Function
    On Error GoTo Invalid
    d = DateSerial(CInt(Left$(s, 4)), CInt(Mid$(s, 6, 2)), CInt(Mid$(s, 9, 2)))
    If Month(d) <> CInt(Mid$(s, 6, 2)) Or Day(d) <> CInt(Mid$(s, 9, 2)) Then GoTo Invalid     ' 2026-13-45 does not exist
    If Len(s) > 10 Then                                              ' a time: H:MM or H:MM:SS, as TIMEVALUE(MID(t,12,8)) of the sheet reads it
        parts = Split(Mid$(s, 12, 8), ":")
        If UBound(parts) < 1 Or UBound(parts) > 2 Then GoTo Invalid  ' "2026-11-03 18" is no time; it was dropped without a word
        h = CInt(parts(0)): m = CInt(parts(1))
        If UBound(parts) = 2 Then sec = CInt(parts(2))
        If h > 23 Or m > 59 Or sec > 59 Or h < 0 Or m < 0 Or sec < 0 Then GoTo Invalid
        d = d + TimeSerial(h, m, sec)
    End If
    ParseMoment = d
    Exit Function
Invalid:
    Err.Clear
    ParseMoment = Empty
End Function

Public Function AsOfFromConfig(ByVal wsConfig As Object) As Date
    ' The AsOf the metrics use (UTC): the one typed in the Config sheet, else the moment the last extraction used (the hidden name J2D_AsOfUsed:
    ' the clock of Jira when AsOf was empty, AL 2026-11-29). Open statuses run up to it. Error 604 when there is neither.
    Cov "PRM22"
    Dim v As Variant
    v = AsOfTyped(wsConfig)
    If IsEmpty(v) Then v = KeptAsOf(wsConfig.Parent)
    If IsEmpty(v) Then
        Cov "PRM23"
        Err.Raise vbObjectError + 604, "AsOfFromConfig", "AsOf is empty in the sheet " & SheetName("Config") & " and no extraction kept one: run " & _
                                                         "1. Extract from Jira (it takes the clock of Jira), or type a UTC date and time such as 2026-11-03 18:00"
    End If
    AsOfFromConfig = v
End Function

Public Function KeptAsOf(ByVal wb As Object) As Variant
    ' The moment the last extraction used, kept as ISO text in the hidden name J2D_AsOfUsed (KeepAsOf); Empty when there is none. Never raises.
    Dim refersTo As String
    On Error Resume Next
    refersTo = wb.Names(AS_OF_USED).RefersTo
    Err.Clear
    On Error GoTo 0
    If Len(refersTo) < 4 Or Left$(refersTo, 2) <> "=""" Or Right$(refersTo, 1) <> """" Then Cov "PRM52": Exit Function
    Cov "PRM53"
    KeptAsOf = ParseMoment(Mid$(refersTo, 3, Len(refersTo) - 3))
End Function

Public Sub KeepAsOf(ByVal wb As Object, ByVal asOf As Date)
    ' Keeps the moment an extraction used, for AsOfUtc and the buttons 2 and 3 while AsOf stays empty: ISO text (params_book.moment_text),
    ' whatever the language of Windows (a number would be written with a comma on a French PC).
    wb.Names.Add AS_OF_USED, "=""" & Format$(asOf, "yyyy-mm-dd hh\:nn\:ss") & """", False     ' \: whatever the time separator of Windows
End Sub

Public Function ShiftMoment(ByVal moment As Date, ByVal unit As String, ByVal delta As Long) As Date
    ' AsOf moved by its arrows (AL, 2026-11-29): delta years (29 February -> 28), days or hours, to the second. A result outside 2000 to 2099
    ' keeps the moment as it was.
    Dim y As Long, m As Long, d As Long, t As Double, out As Double
    t = CDbl(moment) - Int(CDbl(moment))
    Select Case unit
        Case "year"
            Cov "PRM56"
            y = Year(moment) + delta: m = Month(moment): d = Day(moment)
            If y < 2000 Or y > 2099 Then
                out = 0                                           ' DateSerial would raise or read a 2-digit year: outside, see below
            Else
                If d > Day(DateSerial(y, m + 1, 0)) Then Cov "PRM20": d = Day(DateSerial(y, m + 1, 0))     ' 29 February -> 28
                out = CDbl(DateSerial(y, m, d)) + t
            End If
        Case "day"
            Cov "PRM57"
            out = CDbl(moment) + delta
        Case Else
            Cov "PRM58"
            out = CDbl(moment) + delta / 24#
    End Select
    out = Round(out * 86400#, 0) / 86400#
    If out < 36526 Or out >= 73051 Then Cov "PRM59": out = CDbl(moment)
    ShiftMoment = CDate(out)
End Function

Public Sub SpinAsOf(ByVal wsConfig As Object, ByVal spinner As Object, ByVal unit As String)
    ' One click on an arrow of AsOf (params/controls.SPINNERS): the arrow has no linked cell (a date is more than the 30 000 it holds), so how far
    ' it moved from SPIN_MIDDLE is the number of units, and it goes back to the middle. AsOf empty or not a date starts from the moment the last
    ' extraction kept, else from the time of this PC rounded down to the hour (Excel has no UTC clock: the hour arrow sets it right).
    Dim delta As Long, start As Variant, cell As Object
    delta = CLng(spinner.ControlFormat.Value) - SPIN_MIDDLE
    spinner.ControlFormat.Value = SPIN_MIDDLE
    Set cell = wsConfig.Cells(FindRow(wsConfig, HeaderColumn(wsConfig, "Parameter"), "AsOf"), HeaderColumn(wsConfig, "Value"))
    On Error Resume Next
    start = AsOfTyped(wsConfig)
    If Err.Number <> 0 Then Cov "PRM60": start = Empty           ' a text that is no date: start again
    Err.Clear
    On Error GoTo 0
    If IsEmpty(start) Then start = KeptAsOf(wsConfig.Parent)
    If IsEmpty(start) Then Cov "PRM61": start = CDate(Int(CDbl(Now) * 24#) / 24#)
    cell.NumberFormat = "yyyy-mm-dd hh:mm"
    cell.Value = ShiftMoment(start, unit, delta)
End Sub

Public Function AsOfTyped(ByVal wsConfig As Object) As Variant
    ' The AsOf typed in the Config sheet (UTC), Empty when the cell is empty. Error 604 when it is not a date from 2000 to 2099.
    Dim v As Variant, row As Variant
    For Each row In ReadTable(wsConfig)
        If CStr(row("Parameter")) = "AsOf" Then v = row("Value"): Exit For
    Next row
    If VarType(v) = vbDate Or VarType(v) = vbDouble Then
        Cov "PRM24"                                  ' typed as a date: Excel keeps the date, not the text
        If CDbl(v) < 36526 Or CDbl(v) >= 73051 Then  ' 2000 to 2099: a plain number such as 5 or 20261120 was typed, not a date
            Cov "PRM25"
            Err.Raise vbObjectError + 604, "AsOfFromConfig", "AsOf in the sheet " & SheetName("Config") & " is not a date (" & CStr(v) & "): type a UTC date and time such as 2026-11-03 18:00"
        End If
        AsOfTyped = CDate(v): Exit Function
    End If
    If Len(TrimWhite(CStr(v & ""))) = 0 Then Cov "PRM54": AsOfTyped = Empty: Exit Function
    v = ParseMoment(CStr(v & ""))
    If IsEmpty(v) Then
        Cov "PRM55"
        Err.Raise vbObjectError + 604, "AsOfFromConfig", "AsOf in the sheet " & SheetName("Config") & " is not a date: type a UTC date and time such as 2026-11-03 18:00"
    End If
    If CDbl(v) < 36526 Or CDbl(v) >= 73051 Then
        Cov "PRM49"
        Err.Raise vbObjectError + 604, "AsOfFromConfig", "AsOf in the sheet " & SheetName("Config") & " must be from 2000 to 2099: type a UTC date and time such as 2026-11-03 18:00"
    End If
    AsOfTyped = v
End Function

Public Function ConfigValue(ByVal wsConfig As Object, ByVal name As String, Optional ByVal defaultValue As String = "") As String
    ' One value of the Config sheet (columns read by header name: Parameter, Value), trimmed like a pasted value.
    ' An empty cell or an unknown parameter gives defaultValue.
    Cov "PRM14"
    Dim row As Variant, v As String
    For Each row In ReadTable(wsConfig)
        If CStr(row("Parameter")) = name Then
            v = TrimWhite(CStr(row("Value") & ""))
            If Len(v) = 0 Then Cov "PRM15": v = defaultValue
            ConfigValue = v
            Exit Function
        End If
    Next row
    Cov "PRM16"
    ConfigValue = defaultValue
End Function

Public Function MissingMandatory(ByVal wsConfig As Object, Optional ByVal onlyNames As String = "") As String
    ' The parameters of the Config sheet whose Mandatory is True and whose Value is empty, as "BaseUrl, AsOf" ("" = none),
    ' in the order of the sheet. onlyNames ("BaseUrl,Email") limits the check to those parameters; "" = all of them.
    ' A sheet without the column Mandatory (a workbook built before it) has nothing to check.
    Cov "PRM26"
    Dim row As Variant, name As String, out As String
    For Each row In ReadTable(wsConfig)
        If Not row.Exists("Mandatory") Then Cov "PRM27": Exit Function
        name = CStr(row("Parameter") & "")
        If IsYes(CStr(row("Mandatory") & "")) And Len(TrimWhite(CStr(row("Value") & ""))) = 0 Then
            If Len(onlyNames) = 0 Or InStr(1, "," & Replace(onlyNames, " ", "") & ",", "," & name & ",", vbTextCompare) > 0 Then
                Cov "PRM28"
                If Len(out) > 0 Then out = out & ", "
                out = out & name
            End If
        End If
    Next row
    MissingMandatory = out
End Function

Public Sub RequireMandatory(ByVal wsConfig As Object, Optional ByVal onlyNames As String = "")
    ' Stops a button before any call to Jira while a mandatory value of the Config sheet is empty (error 608).
    Dim missing As String
    missing = MissingMandatory(wsConfig, onlyNames)
    If Len(missing) > 0 Then
        Cov "PRM29"
        Err.Raise vbObjectError + 608, "RequireMandatory", "Fill these values of the sheet " & SheetName("Config") & " first (Mandatory = True): " & missing
    End If
End Sub

Public Function LockReason(ByVal isReadOnly As Boolean, ByVal inProtectedView As Boolean) As String
    ' Why the workbook cannot be used, "" when it can: a workbook opened in Protected View (file from the Internet or a mail) or
    ' read-only. Pure: the state is read by RequireEditable.
    If inProtectedView Then
        Cov "PRM30": LockReason = "it is open in Protected View"
    ElseIf isReadOnly Then
        Cov "PRM31": LockReason = "it is open read-only"
    End If
End Function

Public Sub RequireEditableIf(ByVal isReadOnly As Boolean, ByVal inProtectedView As Boolean)
    ' Error 612 (J2D-SYS-003) when the workbook is locked: the message says what to do, before any call to Jira.
    Dim why As String
    why = LockReason(isReadOnly, inProtectedView)
    If Len(why) > 0 Then
        Cov "PRM10"
        Err.Raise vbObjectError + 612, "RequireEditable", "The workbook is locked: " & why & ". If a yellow bar is shown at the top of Excel, " & _
                  "click Enable Editing. Otherwise close what holds the file (another Excel or user), or save a copy (File > Save As) and open " & _
                  "that one; for a file that came from the Internet also right-click it > Properties > Unblock. Then click the button again."
    End If
End Sub

Public Function SameFile(ByVal pathA As String, ByVal pathB As String) As Boolean
    ' Windows paths are not case-sensitive.
    SameFile = (StrComp(pathA, pathB, vbTextCompare) = 0)
End Function

Public Sub RequireEditable()
    ' Stops a button that writes the workbook while it is locked. The probe never raises by itself (a failed probe = not locked).
    Dim views As Object, i As Long, inView As Boolean, ro As Boolean
    On Error Resume Next
    Set views = Application.ProtectedViewWindows
    If Not views Is Nothing Then
        For i = 1 To views.Count
            If SameFile(CStr(views(i).SourcePath) & "\" & CStr(views(i).SourceName), ThisWorkbook.FullName) Then inView = True
        Next i
    End If
    ro = ThisWorkbook.ReadOnly
    Err.Clear
    On Error GoTo 0
    RequireEditableIf ro, inView
End Sub

Public Function HeaderColumn(ByVal ws As Object, ByVal name As String) As Long
    ' The column of a header of row 1 (0 when missing), trimmed as ReadTable reads it, case ignored; the cells after the first empty header are not read.
    Dim c As Long
    For c = 1 To ws.Columns.Count
        If Len(CStr(ws.Cells(1, c).Value & "")) = 0 Then Exit Function
        If StrComp(TrimWhite(CStr(ws.Cells(1, c).Value)), name, vbTextCompare) = 0 Then HeaderColumn = c: Exit Function
    Next c
End Function

Public Function FindRow(ByVal ws As Object, ByVal col As Long, ByVal name As String) As Long
    Dim r As Long, last As Long
    If col = 0 Then Exit Function
    last = ws.Cells(ws.Rows.Count, col).End(-4162).Row
    For r = 2 To last
        If StrComp(TrimWhite(CStr(ws.Cells(r, col).Value & "")), name, vbTextCompare) = 0 Then FindRow = r: Exit Function
    Next r
End Function

Public Function IsYes(ByVal text As String) As Boolean
    ' The sheet is read in a French Excel: Yes / Oui / True / Vrai / 1 mean yes.
    Cov "PRM17"
    Select Case LCase$(TrimWhite(text))
        Case "yes", "oui", "true", "vrai", "1": IsYes = True
    End Select
End Function

' ================= The status rules that come from Jira (flow/status_rules.py: the same rules, the same cases in T_StatusRules) =================

Public Function JiraCategoryName(ByVal key As String) As String
    ' Backlog, Active or Done for a status category of Jira (new, indeterminate, done; or the enum TODO, IN_PROGRESS, DONE), "" when unknown.
    Select Case LCase$(TrimWhite(key))
        Case "new", "todo", "to do": Cov "PRM32": JiraCategoryName = "Backlog"
        Case "indeterminate", "in_progress", "in progress": Cov "PRM33": JiraCategoryName = "Active"
        Case "done": Cov "PRM34": JiraCategoryName = "Done"
    End Select
End Function

Public Function FirstInProgress(ByVal initial As String, ByVal moves As Collection, ByVal categories As Object) As String
    ' The start of a workflow: the first status in progress (Jira category indeterminate) that a breadth-first search reaches from the status of creation
    ' along moves (Array(from, to)): the nearest wins, the first listed breaks a tie; "" when nothing is reached. categories: status -> Jira category.
    Cov "PRM35"
    Dim graph As Object, seen As Object, queue As New Collection, mv As Variant, status As String, target As Variant, head As Long
    If Len(initial) = 0 Then Exit Function
    Set graph = CreateObject("Scripting.Dictionary"): Set seen = CreateObject("Scripting.Dictionary")
    For Each mv In moves
        If Not graph.Exists(CStr(mv(0))) Then Set graph(CStr(mv(0))) = New Collection
        graph(CStr(mv(0))).Add CStr(mv(1))
    Next mv
    seen(initial) = True: queue.Add initial: head = 1
    Do While head <= queue.Count
        status = CStr(queue(head)): head = head + 1
        If categories.Exists(status) Then
            If JiraCategoryName(CStr(categories(status))) = "Active" Then Cov "PRM36": FirstInProgress = status: Exit Function
        End If
        If graph.Exists(status) Then
            For Each target In graph(status)
                If Not seen.Exists(CStr(target)) Then seen(CStr(target)) = True: queue.Add CStr(target)
            Next target
        End If
    Loop
End Function

Public Function FlowDepths(ByVal initial As String, ByVal moves As Collection) As Object
    ' status -> the number of moves from the creation status (breadth-first search over moves, Array(from, to)): 0 for the creation status. Empty when there is
    ' no creation status. Twin of flow/status_rules.flow_depths.
    Cov "PRM44"
    Dim out As Object, graph As Object, queue As New Collection, mv As Variant, status As String, target As Variant, head As Long
    Set out = CreateObject("Scripting.Dictionary")
    Set FlowDepths = out
    If Len(initial) = 0 Then Exit Function
    Set graph = CreateObject("Scripting.Dictionary")
    For Each mv In moves
        If Not graph.Exists(CStr(mv(0))) Then Set graph(CStr(mv(0))) = New Collection
        graph(CStr(mv(0))).Add CStr(mv(1))
    Next mv
    out(initial) = 0: queue.Add initial: head = 1
    Do While head <= queue.Count
        status = CStr(queue(head)): head = head + 1
        If graph.Exists(status) Then
            For Each target In graph(status)
                If Not out.Exists(CStr(target)) Then out(CStr(target)) = out(status) + 1: queue.Add CStr(target)
            Next target
        End If
    Loop
End Function

Private Function CellNumber(ByVal cell As Variant, ByRef value As Long) As Boolean
    ' True (and the whole number in value) when a cell of the sheet Workflows is filled.
    If Len(TrimWhite(CStr(cell & ""))) = 0 Then Exit Function
    value = CLng(Val(CStr(cell)))
    CellNumber = True
End Function

Public Function StatusKey(ByVal name As String) As String
    ' The key of a status name, the way Excel compares two texts (SUMIFS, COUNTIFS, MATCH): trimmed, case ignored. Two spellings of one name ("En Analyse",
    ' "En analyse": two projects of the site) are one status for the formulas, so one rule (AL, 2026-11-27: IsStart 2 in Excel). Twin of flow/model.status_key.
    StatusKey = LCase$(TrimWhite(name))
End Function

Private Function SortedNames(ByVal names As Object) As Collection
    ' The keys of a dictionary in binary order (insertion sort): the order of Python's sorted on the names.
    Dim out As New Collection, nm As Variant, sorted() As String, n As Long, i As Long, j As Long, tmp As String
    Set SortedNames = out
    n = names.Count
    If n = 0 Then Exit Function
    ReDim sorted(1 To n)
    For Each nm In names.Keys
        i = i + 1: sorted(i) = CStr(nm)
    Next nm
    For i = 2 To n
        tmp = sorted(i): j = i - 1
        Do While j >= 1
            If StrComp(sorted(j), tmp, vbBinaryCompare) <= 0 Then Exit Do
            sorted(j + 1) = sorted(j): j = j - 1
        Loop
        sorted(j + 1) = tmp
    Next i
    For i = 1 To n: out.Add sorted(i): Next i
End Function

Private Sub AddSpelling(ByVal spellings As Object, ByVal keys As Collection, ByVal name As String)
    ' One more spelling of a status under its key (the first one met names the rule); keys keeps the order in which the keys came.
    Dim key As String, nm As Variant
    key = StatusKey(name)
    If Len(key) = 0 Then Exit Sub
    If Not spellings.Exists(key) Then
        Set spellings(key) = New Collection: keys.Add key
    Else
        For Each nm In spellings(key)
            If CStr(nm) = name Then Exit Sub
        Next nm
        Cov "PRM50"                                                  ' a second spelling of a status: one rule
    End If
    spellings(key).Add name
End Sub

Public Function StartStatuses(ByVal wsConfig As Object) As Object
    ' kind -> Collection of the names typed in Config FeatureStartStatuses / TeamStartStatuses (comma-separated, trimmed): the statuses that alone start the
    ' flow of their kind. An empty list: the statuses in progress start it (EffectiveRules).
    Dim out As Object, kind As Variant, part As Variant, names As Collection
    Set out = CreateObject("Scripting.Dictionary")
    For Each kind In Array("Feature", "Team")
        Set names = New Collection
        For Each part In Split(ConfigValue(wsConfig, CStr(kind) & "StartStatuses"), ",")
            If Len(TrimWhite(CStr(part))) > 0 Then names.Add TrimWhite(CStr(part))
        Next part
        Set out(CStr(kind)) = names
    Next kind
    Set StartStatuses = out
End Function

Public Function EffectiveRules(ByVal kinds As Variant, ByVal catalog As Object, ByVal currentOf As Object, ByVal frees As Object, _
                               ByVal exceptions As Collection, ByVal startLists As Object) As Collection
    ' One rule per workflow kind and status KEY (StatusKey): Array(kind, status, category, isStart, isEnd, isFree, source), the kinds in the order given then the
    ' names in binary order. catalog: status -> Jira category, currentOf: the category Jira gives the tickets' current statuses, frees: dictionary of the
    ' statuses the Jira workflows reach freely. exceptions: Array(workflow, status, category, isEnd, isFree) of the sheet Workflows, an empty cell is Empty or
    ' "": it takes Jira's value; a row without workflow touches both, a row of the workflow comes after it. startLists: kind -> Collection of the names
    ' of Config FeatureStartStatuses / TeamStartStatuses (Nothing, or an empty list: every status in progress, Active or Wait, starts the flow; AL,
    ' 2026-11-27: "the calculations must still work when the workflow changes"). The name of a rule: its first spelling of the catalog (binary order),
    ' else of the current statuses, else of the exceptions; its Jira category: the first spelling the catalog knows, else the current statuses.
    ' Twin of flow/status_rules.effective_rules.
    Cov "PRM37"
    Dim spellings As Object, keys As New Collection, byName As Object, nm As Variant, ex As Variant, kind As Variant, key As Variant
    Dim out As New Collection, cat As String, isStart As Long, isFree As Long, isEnd As Long, hasEnd As Boolean, applied As Boolean, pass As Long, v As Long
    Dim freeKeys As Object, named As Object, names As Collection, v2 As Variant, order As Collection, exKeys() As String, i As Long
    Set spellings = CreateObject("Scripting.Dictionary")
    For Each nm In SortedNames(catalog): AddSpelling spellings, keys, CStr(nm): Next nm
    For Each nm In SortedNames(currentOf): AddSpelling spellings, keys, CStr(nm): Next nm
    For Each ex In exceptions: AddSpelling spellings, keys, TrimWhite(CStr(ex(1))): Next ex
    Set EffectiveRules = out
    If spellings.Count = 0 Then Exit Function
    Set byName = CreateObject("Scripting.Dictionary")                ' the first spelling -> its key: the rules come out in the order of their names
    For Each key In keys: byName(CStr(spellings(key)(1))) = CStr(key): Next key
    Set order = SortedNames(byName)                                   ' once: the order of the rules of every kind
    If exceptions.Count > 0 Then
        ReDim exKeys(1 To exceptions.Count)
        For Each ex In exceptions: i = i + 1: exKeys(i) = StatusKey(CStr(ex(1))): Next ex
    End If
    Set freeKeys = CreateObject("Scripting.Dictionary")
    For Each nm In frees.Keys: freeKeys(StatusKey(CStr(nm))) = True: Next nm
    For Each kind In kinds
        Set named = CreateObject("Scripting.Dictionary")
        If Not startLists Is Nothing Then
            If startLists.Exists(CStr(kind)) Then
                For Each nm In startLists(CStr(kind))
                    If Len(StatusKey(CStr(nm))) > 0 Then named(StatusKey(CStr(nm))) = True
                Next nm
            End If
        End If
        For Each nm In order
            key = byName(CStr(nm)): Set names = spellings(key): cat = ""
            For Each v2 In names
                If catalog.Exists(CStr(v2)) Then cat = JiraCategoryName(CStr(catalog(CStr(v2))))
                If Len(cat) > 0 Then Exit For
            Next v2
            If Len(cat) = 0 Then
                For Each v2 In names
                    If currentOf.Exists(CStr(v2)) Then Cov "PRM38": cat = JiraCategoryName(CStr(currentOf(CStr(v2))))
                    If Len(cat) > 0 Then Exit For
                Next v2
            End If
            If Len(cat) = 0 Then Cov "PRM39": cat = "Unclassified"
            isFree = IIf(freeKeys.Exists(CStr(key)), 1, 0): hasEnd = False: applied = False
            For pass = 0 To 1                                        ' the rows of both workflows, then those of this workflow (the more precise wins)
                i = 0
                For Each ex In exceptions
                    i = i + 1
                    If exKeys(i) = CStr(key) And IIf(pass = 0, Len(CStr(ex(0) & "")) = 0, CStr(ex(0) & "") = CStr(kind)) Then
                        Cov "PRM40"
                        applied = True
                        If Len(CStr(ex(2) & "")) > 0 Then cat = CStr(ex(2))
                        If CellNumber(ex(3), v) Then isEnd = v: hasEnd = True
                        If CellNumber(ex(4), v) Then isFree = v
                    End If
                Next ex
            Next pass
            If Not hasEnd Then isEnd = IIf(cat = "Done", 1, 0)
            If named.Count > 0 Then
                Cov "PRM51"                                          ' Config names the start statuses of the kind: they alone start its flow
                isStart = IIf(named.Exists(CStr(key)), 1, 0)
            Else
                isStart = IIf(cat = "Active" Or cat = "Wait", 1, 0)
            End If
            out.Add Array(CStr(kind), CStr(names(1)), cat, isStart, isEnd, isFree, IIf(applied, "user", "Jira"))
        Next nm
    Next kind
End Function

Public Function RuleCategories(ByVal rules As Collection, ByVal kind As String) As Object
    ' StatusKey(status) -> category of the rules of one workflow kind: what BuildStatusIntervals and RefreshIntervals read (by the key of the status).
    Dim out As Object, r As Variant
    Set out = CreateObject("Scripting.Dictionary")
    For Each r In rules
        If CStr(r(0)) = kind Then out(StatusKey(CStr(r(1)))) = CStr(r(2))
    Next r
    Set RuleCategories = out
End Function

Public Function HasWait(ByVal rules As Collection) As Boolean
    ' True once a status is declared Wait: without one Flow Efficiency would be 100 % by construction, so it is not computable.
    Dim r As Variant
    For Each r In rules
        If CStr(r(2)) = "Wait" Then Cov "PRM41": HasWait = True: Exit Function
    Next r
End Function

' What the rules hold, and the warnings when a metric cannot be computed (flow/status_rules.py: rule_counts, counts_line, rule_warnings).

Private Function KindCount(ByVal rules As Collection, ByVal kind As String, ByVal what As String) As Long
    ' The rules of one kind that start the flow (what = "start"), end it ("end"), or have the category what.
    Dim r As Variant, n As Long
    For Each r In rules
        If CStr(r(0)) = kind Then
            Select Case what
                Case "start": If Val(CStr(r(3) & "")) = 1 Then n = n + 1
                Case "end": If Val(CStr(r(4) & "")) = 1 Then n = n + 1
                Case Else: If CStr(r(2)) = what Then n = n + 1
            End Select
        End If
    Next r
    KindCount = n
End Function

Public Function RuleCountsLine(ByVal rules As Collection, ByVal kinds As Variant) As String
    ' The INFO line of the log: "status rules | Feature: start 1, active 2, wait 0, end 2 | Team: ...".
    Cov "PRM45"
    Dim kind As Variant, out As String
    For Each kind In kinds
        out = out & " | " & CStr(kind) & ": start " & KindCount(rules, CStr(kind), "start") & ", active " & KindCount(rules, CStr(kind), "Active") & _
              ", wait " & KindCount(rules, CStr(kind), "Wait") & ", end " & KindCount(rules, CStr(kind), "end")
    Next kind
    RuleCountsLine = "status rules" & out
End Function

Public Function RuleWarnings(ByVal rules As Collection, ByVal kinds As Variant, ByVal withTickets As Object) As Collection
    ' The WARN lines: a kind that has tickets (withTickets: kind -> True) and no start status (no StartUtc, so no Flow Time, Flow Efficiency or Flow
    ' Load), then no Wait status in any kind (Flow Efficiency reads the whole sheet StatusRules). None when no kind has a ticket.
    Cov "PRM46"
    Dim out As New Collection, kind As Variant
    For Each kind In kinds
        If withTickets.Exists(CStr(kind)) Then
            If KindCount(rules, CStr(kind), "start") = 0 Then Cov "PRM47": out.Add "J2D-FLOW-010 | no start status in the " & CStr(kind) & NO_START_TEXT
        End If
    Next kind
    If withTickets.Count > 0 Then
        If Not HasWait(rules) Then Cov "PRM48": out.Add "J2D-FLOW-011 | " & NO_WAIT_TEXT
    End If
    Set RuleWarnings = out
End Function

Public Function WorkflowExceptions(ByVal wsWorkflows As Object) As Collection
    ' The rows of the sheet Workflows as the exceptions of EffectiveRules: Array(workflow, status, category, isEnd, isFree). Unlike ReadTable it also
    ' reads a row whose Workflow is empty (it touches both workflows); a row without a status is left out. The sheet has no IsStart since 2026-11-27 (AL):
    ' the statuses in progress start the flow, or the start statuses of Config.
    Cov "PRM42"
    Dim out As New Collection, cW As Long, cS As Long, cC As Long, cE As Long, cF As Long, last As Long, r As Long, st As String
    Set WorkflowExceptions = out
    cS = HeaderColumn(wsWorkflows, "Status")
    If cS = 0 Then Exit Function
    cW = HeaderColumn(wsWorkflows, "Workflow"): cC = HeaderColumn(wsWorkflows, "Category")
    cE = HeaderColumn(wsWorkflows, "IsEnd"): cF = HeaderColumn(wsWorkflows, "IsFree")
    last = wsWorkflows.Cells(wsWorkflows.Rows.Count, cS).End(-4162).Row
    For r = 2 To last
        st = TrimWhite(CStr(wsWorkflows.Cells(r, cS).Value & ""))
        If Len(st) > 0 Then out.Add Array(CellText(wsWorkflows, r, cW), st, CellText(wsWorkflows, r, cC), CellText(wsWorkflows, r, cE), _
                                         CellText(wsWorkflows, r, cF))
    Next r
End Function

Private Function CellText(ByVal ws As Object, ByVal r As Long, ByVal c As Long) As String
    If c = 0 Then Exit Function
    CellText = TrimWhite(CStr(ws.Cells(r, c).Value & ""))
End Function

Public Function FlaggedStatuses(ByVal ws As Object, ByVal flagHeader As String) As Object
    ' status -> True for the rows of a sheet (Status column) whose flag column holds 1: the starts and the free statuses of the sheet JiraWorkflows.
    Dim out As Object, row As Variant
    Set out = CreateObject("Scripting.Dictionary")
    For Each row In ReadTable(ws)
        If Val(CStr(row(flagHeader) & "")) = 1 Then Cov "PRM43": out(CStr(row("Status") & "")) = True
    Next row
    Set FlaggedStatuses = out
End Function
