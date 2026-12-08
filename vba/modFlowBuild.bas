Attribute VB_Name = "modFlowBuild"
Option Explicit
' Builds the flow sheets (ItemFlow, DailyLoad, Metrics, Controls) and the dashboard (ChartData, the charts) after the
' extraction. Nothing is computed here: Excel formulas do it. The formulas and the description of the charts are NOT in
' this code: they are rows of the sheets FlowFormulas (Table | Column | Formula) and ChartSpec, written by the Python
' generator from the tested formula text. An empty Formula marks a column of values (raw data or keys written here).
' The sizes follow the data: Issues, StatusIntervals, ItemFlow = one row per extracted row, DailyLoad = one row per day
' and team, Metrics = one row per PI and team (AL, 2026-12-06: every metric is per PI). Every call rebuilds everything, so no row of an
' older run stays.

Private Const XL_SRC_RANGE As Long = 1
Private Const XL_YES As Long = 1
Private Const XL_CALC_MANUAL As Long = -4135
Private Const XL_CALC_AUTOMATIC As Long = -4105
Private Const CHARTS_SHEET As String = "Charts"      ' the sheet of the charts, made at build (flow/dashboard_spec.CHARTS_SHEET)
Private Const STATUSES_TOKEN As String = "{statuses}"   ' SeriesNames of the chart Cycle time by status: its series are StatusNames (dashboard_spec.STATUSES_TOKEN)
Private Const BANDS_TOKEN As String = "{bands}"         ' SeriesNames of the Cumulative Flow: one series per status in process there (dashboard_spec.BANDS_TOKEN)
Private Const NO_DEPTH As Long = 1000000                  ' flow/pi_status_time.NO_DEPTH: a status that no transition reaches comes last
Private Const NO_STATUS As String = "(no status)"        ' the one status of the table PIStatusTime when the Feature workflow has no Active or Wait status (dashboard_spec.NO_STATUS)
Private Const BAND_MARKER As Long = -4115            ' xlMarkerStyleDash, a long bar (flow/dashboard_spec.BAND_MARKER)
Private Const FIRST_SERIAL As Double = 36526         ' 2000-01-01: a PI date before it is a typo (params/model.pi_problem)
Private Const LAST_SERIAL As Double = 73051          ' 2100-01-01: 20261005 typed as a number is the year 57 000
' Why a row of the sheet PIs is left out of the metrics (params/model.PI_*: the same words, tests/unit/test_params_model.py reads them here)
Private Const PI_NO_DATES As String = "no dates"
Private Const PI_NOT_A_DATE As String = "not a date such as 2026-10-05"
Private Const PI_ONE_DATE As String = "one date only"
Private Const PI_OUT_OF_RANGE As String = "outside 2000 to 2099"
Private Const PI_TIME As String = "a time of day"
Private Const PI_REVERSED As String = "End not after Start"
Private Const PI_TWICE As String = "listed twice"

Public Function SheetExists(ByVal wb As Object, ByVal name As String) As Boolean
    Cov "FLB01"
    Dim ws As Object
    For Each ws In wb.Worksheets
        If ws.Name = SheetName(name) Then SheetExists = True: Exit Function
    Next ws
End Function

Private Function AddSheet(ByVal wb As Object, ByVal name As String) As Object
    Cov "FLB02"
    Set AddSheet = wb.Worksheets.Add(, wb.Worksheets(wb.Worksheets.Count))
    AddSheet.Name = SheetName(name)
End Function

Private Function AsText(ByVal s As String) As String
    ' A leading apostrophe keeps Excel from reading "I1" or "2026-01" as something else than text.
    AsText = "'" & s
End Function

Private Sub UnlistAll(ByVal ws As Object)
    Do While ws.ListObjects.Count > 0
        ws.ListObjects(1).Unlist
    Loop
End Sub

Public Sub ClearFlowSheets(ByVal wb As Object)
    ' Back to "nothing extracted": derived sheets and charts deleted, raw sheets emptied (the Dashboard stays).
    Cov "FLB03"
    Dim nm As Variant
    DeleteDerived wb
    For Each nm In Array("Issues", "StatusIntervals", "IssueLinks", "Changelog", "PIIntervals")
        If SheetExists(wb, CStr(nm)) Then
            UnlistAll wb.Worksheets(SheetName(CStr(nm)))
            wb.Worksheets(SheetName(CStr(nm))).Cells.Clear
        End If
    Next nm
End Sub

Private Sub DeleteDerived(ByVal wb As Object)
    ' Every result of a build: the charts, then the tables (the charts read the tables).
    Cov "FLB04"
    DeleteCharts wb
    DeleteTables wb
End Sub

Private Sub DeleteCharts(ByVal wb As Object)
    ' The charts, the notes under them and the sheet ChartData; the chart sheet and its selector stay.
    Dim ws As Object, i As Long
    If SheetExists(wb, CHARTS_SHEET) Then
        Set ws = wb.Worksheets(SheetName(CHARTS_SHEET))
        For i = ws.ChartObjects.Count To 1 Step -1
            ws.ChartObjects(i).Delete
        Next i
        ws.Range("A4:R400").ClearContents
    End If
    DeleteSheets wb, Array("ChartData")
End Sub

Private Sub DeleteTables(ByVal wb As Object)
    ' The calculated sheets (tables and formulas); the raw sheets stay.
    DeleteSheets wb, Array("ItemFlow", "DailyLoad", "Metrics", "PIMetrics", "PIStatusTime", "VelocityCheck", "FlowTimeCheck", "FlowEfficiencyCheck", "FlowLoadCheck", "FlowDistCheck", "MetricItems", "Reconciliation", _
                           "DataChecks", "FillRates", "Controls")
End Sub

Private Sub DeleteSheets(ByVal wb As Object, ByVal names As Variant)
    Dim nm As Variant, alerts As Boolean
    alerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    On Error GoTo Restore
    For Each nm In names
        If SheetExists(wb, CStr(nm)) Then wb.Worksheets(SheetName(CStr(nm))).Delete
    Next nm
Restore:
    Application.DisplayAlerts = alerts
    If Err.Number <> 0 Then Err.Raise Err.Number, "DeleteDerived", Err.Description
End Sub

Private Function ReadFormulas(ByVal wb As Object) As Object
    ' table name -> Collection of Array(column, formula), in the order of the sheet FlowFormulas.
    Cov "FLB05"
    Dim out As Object, row As Variant, name As String
    Set out = CreateObject("Scripting.Dictionary")
    For Each row In ReadTable(wb.Worksheets(SheetName("FlowFormulas")))
        name = CStr(row("Table"))
        If Not out.Exists(name) Then Set out(name) = New Collection
        out(name).Add Array(CStr(row("Column")), CStr(row("Formula") & ""))
    Next row
    Set ReadFormulas = out
End Function

Private Function SettingOf(ByVal spec As Object, ByVal table As String, ByVal column As String) As String
    Cov "FLB06"
    Dim pair As Variant
    For Each pair In spec(table)
        If pair(0) = column Then SettingOf = pair(1): Exit Function
    Next pair
End Function

Public Function TeamNames(ByVal wb As Object, ByVal programTeam As String) As Collection
    ' The teams of the tables (AL, 2026-12-06: no sheet Projects): the ART (the Features: type in FeatureTypes), then the project keys of the other
    ' tickets of the sheet Issues, each once, in binary order (as Python sorted). blueprint.team_names is the Python twin.
    Cov "FLB07"
    Dim out As New Collection, names As New Collection, seen As Object, features As Object, wsI As Object, last As Long
    Dim types As Variant, projects As Variant, r As Long, i As Long, team As String
    Set seen = CreateObject("Scripting.Dictionary")
    out.Add programTeam
    seen(programTeam) = True
    Set TeamNames = out
    Set wsI = wb.Worksheets(SheetName("Issues"))
    last = UsedRows(wsI)
    If last < 1 Then Exit Function
    Set features = FeatureTypeSet(wb)
    types = IssueColumn(wsI, "Type", last): projects = IssueColumn(wsI, "Project", last)
    For r = 1 To last
        team = TrimWhite(CStr(projects(r, 1) & ""))
        If Len(team) > 0 And Not seen.Exists(team) And Not features.Exists(CStr(types(r, 1) & "")) Then
            Cov "FLB08"
            seen(team) = True
            For i = 1 To names.Count
                If StrComp(team, CStr(names(i)), vbBinaryCompare) < 0 Then Exit For
            Next i
            If i > names.Count Then names.Add team Else names.Add team, , i
        End If
    Next r
    For i = 1 To names.Count
        out.Add names(i)
    Next i
End Function

Public Function StatusNames(ByVal wb As Object) As Collection
    ' The stack of the chart Cycle time by status and the status keys of the table PIStatusTime: the statuses that the Features (the ART: type in FeatureTypes,
    ' in any project) visited and whose category is Active or Wait, in the order of the normal flow: by depth in the transitions of the Jira workflow of
    ' the Feature types (JiraIssueTypes, JiraWorkflows, JiraTransitions; a status without depth comes last), then by the earliest Seq at which a Feature visited it,
    ' then by name (binary). One placeholder when there is none, so that the chart and the table still have a row (a gap). Reference: flow/pi_status_time.feature_statuses.
    ' It reads the raw sheets Issues and StatusIntervals (the formulas of the build are not calculated yet).
    Cov "FLB43"
    Dim out As New Collection, depth As Object, first As Object, features As Object, wsI As Object, wsS As Object, lastI As Long, lastS As Long
    Dim keys As Variant, kinds As Variant, sKey As Variant, sStatus As Variant, sCat As Variant, sSeq As Variant, isFeature As Object
    Dim names() As String, n As Long, i As Long, j As Long, r As Long, t As Variant, status As String, cat As String, seq As Long, tmp As String
    Set first = CreateObject("Scripting.Dictionary")
    Set isFeature = CreateObject("Scripting.Dictionary")
    Set features = FeatureTypeSet(wb)                                        ' binary compare: case-sensitive, as FIND in IsFeature
    Set wsI = wb.Worksheets(SheetName("Issues")): Set wsS = wb.Worksheets(SheetName("StatusIntervals"))
    lastI = UsedRows(wsI): lastS = UsedRows(wsS)
    If lastI >= 1 And lastS >= 1 Then
        keys = IssueColumn(wsI, "Key", lastI): kinds = IssueColumn(wsI, "Type", lastI)
        For r = 1 To lastI
            If features.Exists(CStr(kinds(r, 1) & "")) Then isFeature(CStr(keys(r, 1))) = True
        Next r
        sKey = IssueColumn(wsS, "Key", lastS): sStatus = IssueColumn(wsS, "Status", lastS): sCat = IssueColumn(wsS, "Category", lastS): sSeq = IssueColumn(wsS, "Seq", lastS)
        For r = 1 To lastS
            cat = CStr(sCat(r, 1) & "")
            If (cat = "Active" Or cat = "Wait") And isFeature.Exists(CStr(sKey(r, 1))) Then
                status = CStr(sStatus(r, 1) & ""): seq = CLng(Val(CStr(sSeq(r, 1))))
                If Not first.Exists(status) Then
                    Cov "FLB50": first(status) = seq
                ElseIf seq < first(status) Then
                    Cov "FLB53": first(status) = seq                          ' the earliest position at which a Feature visited it
                End If
            End If
        Next r
    End If
    Set depth = FeatureDepths(wb, features)
    n = first.Count
    If n > 0 Then
        ReDim names(1 To n)
        For Each t In first.Keys
            i = i + 1: names(i) = CStr(t)
        Next t
        For i = 2 To n                                                       ' insertion sort on (depth, earliest Seq, name): the order of Python's sorted
            tmp = names(i): j = i - 1
            Do While j >= 1
                If StatusBefore(names(j), tmp, depth, first) Then Exit Do
                names(j + 1) = names(j): j = j - 1
            Loop
            names(j + 1) = tmp
        Next i
        For i = 1 To n
            out.Add names(i)
        Next i
    End If
    If out.Count = 0 Then Cov "FLB44": out.Add NO_STATUS
    Set StatusNames = out
End Function

Private Function StatusBefore(ByVal a As String, ByVal b As String, ByVal depth As Object, ByVal first As Object) As Boolean
    ' True when status a comes before or with b: depth first (none = last), then the earliest Seq, then the name in binary order.
    Dim da As Long, db As Long
    da = NO_DEPTH: db = NO_DEPTH
    If depth.Exists(a) Then da = depth(a)
    If depth.Exists(b) Then db = depth(b)
    If da <> db Then StatusBefore = (da < db): Exit Function
    If first(a) <> first(b) Then StatusBefore = (first(a) < first(b)): Exit Function
    StatusBefore = (StrComp(a, b, vbBinaryCompare) <= 0)
End Function

Public Function CfdStatuses(ByVal wb As Object, ByVal teams As Collection, ByVal allTeams As String) As Collection
    ' The bands of the Cumulative Flow (AL, 2026-12-08): Array(team, status) for All teams, then for each team of TeamNames (the first is the ART,
    ' the Features). A team's statuses are those its tickets visited in a category in process (Active, Wait, Unclassified), in the order of the flow:
    ' the earliest Seq at which one of its tickets visited it, then the name (binary). Two spellings that differ only by case are one status
    ' (COUNTIFS ignores case), written as the first in that order. Reference: flow/cumulative_flow.band_statuses. It reads the raw sheets Issues
    ' and StatusIntervals (the formulas of the build may not be calculated yet).
    Cov "FLB67"
    Dim out As New Collection, teamOf As Object, firstOf As Object, features As Object, wsI As Object, wsS As Object, lastI As Long, lastS As Long
    Dim keys As Variant, kinds As Variant, projects As Variant, sKey As Variant, sStatus As Variant, sCat As Variant, sSeq As Variant
    Dim t As Variant, k As Variant, r As Long, cat As String, key As String, status As String, seq As Long, order As Collection, i As Long
    Set teamOf = CreateObject("Scripting.Dictionary")
    Set firstOf = CreateObject("Scripting.Dictionary")               ' team -> (lower-case name -> Array(earliest Seq, name))
    firstOf.Add allTeams, CreateObject("Scripting.Dictionary")
    For Each t In teams
        If Not firstOf.Exists(CStr(t)) Then firstOf.Add CStr(t), CreateObject("Scripting.Dictionary")
    Next t
    Set features = FeatureTypeSet(wb)                                 ' binary compare: case-sensitive, as FIND in IsFeature
    Set wsI = wb.Worksheets(SheetName("Issues")): Set wsS = wb.Worksheets(SheetName("StatusIntervals"))
    lastI = UsedRows(wsI): lastS = UsedRows(wsS)
    If lastI >= 1 And lastS >= 1 Then
        keys = IssueColumn(wsI, "Key", lastI): kinds = IssueColumn(wsI, "Type", lastI): projects = IssueColumn(wsI, "Project", lastI)
        For r = 1 To lastI                                            ' the team of a ticket: the ART for a Feature, else its project (ItemFlow.Team)
            If features.Exists(CStr(kinds(r, 1) & "")) Then teamOf(CStr(keys(r, 1))) = CStr(teams(1)) Else teamOf(CStr(keys(r, 1))) = TrimWhite(CStr(projects(r, 1) & ""))
        Next r
        sKey = IssueColumn(wsS, "Key", lastS): sStatus = IssueColumn(wsS, "Status", lastS): sCat = IssueColumn(wsS, "Category", lastS): sSeq = IssueColumn(wsS, "Seq", lastS)
        For r = 1 To lastS
            cat = CStr(sCat(r, 1) & ""): key = CStr(sKey(r, 1) & "")
            If (cat = "Active" Or cat = "Wait" Or cat = "Unclassified") And teamOf.Exists(key) Then
                status = CStr(sStatus(r, 1) & ""): seq = CLng(Val(CStr(sSeq(r, 1))))
                KeepFirst firstOf(allTeams), status, seq
                If firstOf.Exists(teamOf(key)) Then KeepFirst firstOf(teamOf(key)), status, seq
            End If
        Next r
    End If
    For Each t In firstOf.Keys                                        ' All teams, then the teams, in the order of TeamNames
        Set order = New Collection
        For Each k In firstOf(t).Keys                                 ' insertion sort on (earliest Seq, name): the order of Python's sorted
            For i = 1 To order.Count
                If SeenBefore(firstOf(t)(k), order(i)) Then Exit For
            Next i
            If i > order.Count Then order.Add firstOf(t)(k) Else order.Add firstOf(t)(k), , i
        Next k
        For i = 1 To order.Count
            out.Add Array(CStr(t), CStr(order(i)(1)))
        Next i
    Next t
    Set CfdStatuses = out
End Function

Private Sub KeepFirst(ByVal seen As Object, ByVal status As String, ByVal seq As Long)
    ' A status of a team: the earliest (Seq, name) of its spellings, whatever their case.
    Dim key As String
    key = LCase$(status)
    If Not seen.Exists(key) Then
        seen(key) = Array(seq, status)
    ElseIf SeenBefore(Array(seq, status), seen(key)) Then
        Cov "FLB68": seen(key) = Array(seq, status)
    End If
End Sub

Private Function SeenBefore(ByVal a As Variant, ByVal b As Variant) As Boolean
    ' (Seq, name) a comes before b: the smaller Seq, then the name in binary order.
    If a(0) <> b(0) Then SeenBefore = (a(0) < b(0)) Else SeenBefore = (StrComp(CStr(a(1)), CStr(b(1)), vbBinaryCompare) < 0)
End Function

Private Function FeatureDepths(ByVal wb As Object, ByVal features As Object) As Object
    ' status -> its smallest depth (moves from the creation status) in the Jira workflows that the Feature types follow, in any project
    ' (flow/jira_workflows.feature_depths). Empty when the sheets of the Jira configuration are empty (the workflows were not read).
    Dim out As Object, names As Object, row As Variant, wf As Variant, initial As String, moves As Collection, d As Object, s As Variant
    Dim flowRows As Collection, moveRows As Collection
    Set out = CreateObject("Scripting.Dictionary")
    Set FeatureDepths = out
    If Not (SheetExists(wb, "JiraIssueTypes") And SheetExists(wb, "JiraWorkflows") And SheetExists(wb, "JiraTransitions")) Then Exit Function
    Set names = CreateObject("Scripting.Dictionary")
    For Each row In ReadTable(wb.Worksheets(SheetName("JiraIssueTypes")))
        If features.Exists(CStr(row("IssueType") & "")) And Len(CStr(row("Workflow") & "")) > 0 Then
            Cov "FLB51": names(CStr(row("Workflow"))) = True
        End If
    Next row
    Set flowRows = ReadTable(wb.Worksheets(SheetName("JiraWorkflows")))
    Set moveRows = ReadTable(wb.Worksheets(SheetName("JiraTransitions")))
    For Each wf In names.Keys
        initial = "": Set moves = New Collection
        For Each row In flowRows
            If CStr(row("Workflow") & "") = CStr(wf) And Val(CStr(row("Initial") & "")) = 1 Then initial = CStr(row("Status") & "")
        Next row
        For Each row In moveRows
            If CStr(row("Workflow") & "") = CStr(wf) Then moves.Add Array(CStr(row("From") & ""), CStr(row("To") & ""))
        Next row
        Set d = FlowDepths(initial, moves)
        For Each s In d.Keys
            If Not out.Exists(CStr(s)) Then
                Cov "FLB52": out(CStr(s)) = d(s)
            ElseIf d(s) < out(CStr(s)) Then
                Cov "FLB54": out(CStr(s)) = d(s)                              ' the smallest depth of the workflows of the Feature types
            End If
        Next s
    Next wf
End Function

Public Function SelectorColumn(ByVal teamCount As Long, ByVal statusCount As Long) As Long
    ' The column of ChartData that holds the list of teams of the selector: right of the widest chart block (the axis, then one column
    ' per team, per work type (5) or per status).
    Dim wide As Long
    wide = teamCount
    If statusCount > wide Then Cov "FLB46": wide = statusCount
    SelectorColumn = wide + 4
    If SelectorColumn < 10 Then SelectorColumn = 10
End Function

Private Sub WritePiStatusKeys(ByVal ws As Object, ByVal pis As Collection, ByVal statuses As Collection)
    ' PI | Start | End | Status, one row per PI of PiKeys (its dates as values: empty for a PI without good dates) and status of StatusNames;
    ' the figures are the formulas of the table PIStatusTime (flow/formulas.PISTATUSTIME_COLUMNS).
    Cov "FLB47"
    Dim p As Long, s As Long, r As Long, data() As Variant
    ReDim data(1 To pis.Count * statuses.Count, 1 To 4)
    For p = 1 To pis.Count
        For s = 1 To statuses.Count
            r = r + 1
            data(r, 1) = AsText(CStr(pis(p)(0))): data(r, 2) = pis(p)(1): data(r, 3) = pis(p)(2): data(r, 4) = AsText(CStr(statuses(s)))
        Next s
    Next p
    ws.Range(ws.Cells(2, 1), ws.Cells(r + 1, 4)).Value = data
End Sub

Public Function PiProblem(ByVal startValue As Variant, ByVal endValue As Variant) As String
    ' "" when the Start and End of a row of the sheet PIs are whole days from 2000 to 2099 (a date, or ISO text 2026-10-05) with Start before End;
    ' else why the PI is left out of the metrics, the first that applies (AL, 2026-12-06: nothing about the PIs stops a button, the status says
    ' why: modHealth.PisLeftOut). A date or a number outside 2000 to 2099 (20261005 typed for a date) is no date, as the Python path reads it
    ' (params_book.serial_to_iso). Python: params/model.pi_problem.
    Dim s As Variant, e As Variant, hasS As Boolean, hasE As Boolean
    hasS = Not IsBlankCell(startValue): hasE = Not IsBlankCell(endValue)
    If Not hasS And Not hasE Then Cov "FLB09": PiProblem = PI_NO_DATES: Exit Function
    s = PiSerial(startValue): e = PiSerial(endValue)
    If (hasS And IsEmpty(s)) Or (hasE And IsEmpty(e)) Then Cov "FLB15": PiProblem = PI_NOT_A_DATE: Exit Function     ' a French 05/10/2026 pasted as text
    If IsEmpty(s) Or IsEmpty(e) Then Cov "FLB27": PiProblem = PI_ONE_DATE: Exit Function
    If s < FIRST_SERIAL Or s >= LAST_SERIAL Or e < FIRST_SERIAL Or e >= LAST_SERIAL Then Cov "FLB28": PiProblem = PI_OUT_OF_RANGE: Exit Function
    If s <> Int(s) Or e <> Int(e) Then Cov "FLB55": PiProblem = PI_TIME: Exit Function       ' the daily load counts whole days
    If e <= s Then Cov "FLB56": PiProblem = PI_REVERSED
End Function

Private Function PiSerial(ByVal v As Variant) As Variant
    ' The date serial of a PI date: a date or a number from 2000 to 2099, or ISO text (2026-10-05, a time allowed: PiProblem refuses it);
    ' Empty for anything else (an error value, a boolean, another text).
    Dim m As Variant
    If IsError(v) Then Exit Function
    Select Case VarType(v)
        Case vbString
            m = ParseMoment(CStr(v))
            If Not IsEmpty(m) Then PiSerial = CDbl(m)
        Case vbDate, vbDouble, vbSingle, vbInteger, vbLong, vbCurrency, vbDecimal, vbByte
            If CDbl(v) >= FIRST_SERIAL And CDbl(v) < LAST_SERIAL Then PiSerial = CDbl(v)
    End Select
End Function

Public Function PisHeaderRight(ByVal wsPIs As Object, ByRef found As String) As Boolean
    ' True when the first row of the sheet PIs holds PI, Start and End (trimmed, case kept, in any column; other columns allowed), as the Python
    ' path finds them (params_book.sheet_from_grid); found = the filled headers of that row joined by ", " (modHealth.NoPiRead names them).
    Dim have As Object, c As Long, v As Variant
    Set have = HeaderColumns(wsPIs)
    PisHeaderRight = have.Exists("PI") And have.Exists("Start") And have.Exists("End")
    found = ""
    For c = 1 To wsPIs.Cells(1, wsPIs.Columns.Count).End(-4159).Column      ' -4159 = xlToLeft
        v = wsPIs.Cells(1, c).Value
        If Not IsError(v) Then
            If Len(TrimWhite(CStr(v & ""))) > 0 Then found = found & IIf(Len(found) > 0, ", ", "") & TrimWhite(CStr(v & ""))
        End If
    Next c
End Function

Public Function ReadPis(ByVal wsPIs As Object, ByVal leftOut As Collection) As Collection
    ' The rows of the sheet PIs as the Python path reads them (params/model.read_pis): Array(name, start serial, end serial) of each PI whose dates
    ' are good (PiProblem), in the order of the sheet; leftOut gets Array(name, why) of the others. A row without a name is not read; a name already
    ' read (case ignored, as MATCH and COUNTIFS compare) is left out. Nothing at all when the first row lacks PI, Start or End. Never raises.
    Dim out As New Collection, cols As Object, col As Variant, last As Long, r As Long, nv As Variant, name As String, why As String
    Dim sv As Variant, ev As Variant, seen As Object, found As String
    Set ReadPis = out
    If Not PisHeaderRight(wsPIs, found) Then Cov "FLB57": Exit Function
    Set seen = CreateObject("Scripting.Dictionary")
    Set cols = HeaderColumns(wsPIs)
    last = PisLastRow(wsPIs, cols)
    For r = 2 To last
        nv = wsPIs.Cells(r, cols("PI")).Value2
        If IsError(nv) Then name = "" Else name = TrimWhite(CStr(nv & ""))
        If Len(name) > 0 Then
            sv = wsPIs.Cells(r, cols("Start")).Value2: ev = wsPIs.Cells(r, cols("End")).Value2    ' Value2: 20261005 typed in a date cell is
                                                                                                  ' a number, never an error (Value fails there)
            If seen.Exists(UCase$(name)) Then
                Cov "FLB60": why = PI_TWICE
            Else
                why = PiProblem(sv, ev)
            End If
            seen(UCase$(name)) = True
            If Len(why) > 0 Then leftOut.Add Array(name, why) Else out.Add Array(name, PiSerial(sv), PiSerial(ev))
        End If
    Next r
End Function

Private Function IsBlankCell(ByVal v As Variant) As Boolean
    ' Empty, or blanks only; an error value is not blank.
    If Not IsError(v) Then IsBlankCell = (Len(TrimWhite(CStr(v & ""))) = 0)
End Function

Public Function PisLastRow(ByVal wsPIs As Object, ByVal cols As Object) As Long
    ' The last row of the sheet PIs that holds a PI, a Start or an End (cols: HeaderColumns of a right header): ReadPis reads up to it,
    ' modPropose.WritePiNames writes under it (a row of dates without a name is no place for a new PI).
    Dim col As Variant, r As Long
    For Each col In Array(cols("PI"), cols("Start"), cols("End"))
        r = wsPIs.Cells(wsPIs.Rows.Count, CLng(col)).End(-4162).Row     ' -4162 = xlUp
        If r > PisLastRow Then PisLastRow = r
    Next col
End Function

Public Function HeaderColumns(ByVal ws As Object) As Object
    ' The headers of row 1, trimmed and case kept as the Python path reads them (params_book.sheet_from_grid) -> their column; the first one wins.
    Dim c As Long, v As Variant, heading As String, out As Object
    Set out = CreateObject("Scripting.Dictionary")
    For c = 1 To ws.Cells(1, ws.Columns.Count).End(-4159).Column        ' -4159 = xlToLeft
        v = ws.Cells(1, c).Value
        If Not IsError(v) Then
            heading = TrimWhite(CStr(v & ""))
            If Len(heading) > 0 And Not out.Exists(heading) Then out(heading) = c
        End If
    Next c
    Set HeaderColumns = out
End Function

Private Function CreateTable(ByVal ws As Object, ByVal name As String, ByVal cols As Collection, ByVal dataRows As Long) As Object
    ' Headers are written, then the table is made over header + data rows (at least one data row).
    Cov "FLB10"
    Dim i As Long, last As Long, headers() As Variant
    ReDim headers(1 To 1, 1 To cols.Count)
    For i = 1 To cols.Count
        headers(1, i) = cols(i)(0)
    Next i
    ws.Range(ws.Cells(1, 1), ws.Cells(1, cols.Count)).Value = headers          ' one write, not one call per cell
    last = dataRows
    If last < 1 Then last = 1
    Set CreateTable = ws.ListObjects.Add(XL_SRC_RANGE, ws.Range(ws.Cells(1, 1), ws.Cells(last + 1, cols.Count)), , XL_YES)
    CreateTable.Name = name
End Function

Private Sub FillFormulas(ByVal lo As Object, ByVal cols As Collection)
    ' One formula per column of the table: Excel turns it into the formula of every row (calculated column).
    Cov "FLB11"
    Dim i As Long, num As Long, desc As String
    For i = 1 To cols.Count
        If Len(cols(i)(1)) > 0 Then
            On Error Resume Next
            lo.ListColumns(CStr(cols(i)(0))).DataBodyRange.Formula2 = cols(i)(1)
            num = Err.Number: desc = Err.Description: Err.Clear
            On Error GoTo 0
            If num <> 0 Then
                Err.Raise vbObjectError + 707, "BuildFlowSheets", "Excel refused the formula of " & lo.Name & "." & cols(i)(0) & ": " & desc
            End If
        End If
    Next i
End Sub

Private Sub BuildMetricItems(ByVal wb As Object, ByVal spec As Object)
    ' The sheet MetricItems: the lists of the tickets behind the figures (flow/trace.metric_items), four blocks side by side with a blank column
    ' between. Row 1 the title of a block, row 2 the names of its columns, row 3 one spilled formula per column: Excel fills the rows below by itself.
    ' A column with no formula is filled by the spill of the first one (the 4th list: formulas.METRICITEMS_AT_END).
    Cov "FLB48"
    Dim ws As Object, blocks As Variant, b As Long, cols As Collection, titles As Collection, i As Long, c As Long, num As Long, desc As String, nm As String
    Set ws = wb.Worksheets(SheetName("MetricItems"))
    Set titles = spec("MetricItemsTitle")
    blocks = Array("MetricItemsDone", "MetricItemsLeftOut", "MetricItemsCutoff", "MetricItemsAtEnd")
    c = 1
    For b = 0 To UBound(blocks)
        Set cols = spec(CStr(blocks(b)))
        ws.Cells(1, c).Value = titles(b + 1)(0)
        ws.Cells(1, c).Font.Bold = True
        For i = 1 To cols.Count
            nm = CStr(cols(i)(0))
            ws.Cells(2, c + i - 1).Value = nm
            ws.Cells(2, c + i - 1).Font.Bold = True
            num = 0
            If Len(CStr(cols(i)(1))) > 0 Then
                On Error Resume Next
                ws.Cells(3, c + i - 1).Formula2 = cols(i)(1)
                num = Err.Number: desc = Err.Description: Err.Clear
                On Error GoTo 0
            End If
            If num <> 0 Then Err.Raise vbObjectError + 707, "BuildFlowSheets", "Excel refused the formula of MetricItems." & blocks(b) & "." & nm & ": " & desc
            If nm = "Start" Or nm = "End" Or nm = "DoneUtc" Then ws.Columns(c + i - 1).NumberFormat = "yyyy-mm-dd hh:mm"
        Next i
        c = c + cols.Count + 1
    Next b
    ws.Range(ws.Cells(2, 1), ws.Cells(60, c)).Columns.AutoFit                  ' the headers and the first rows: not the titles of row 1, not every spilled row
End Sub

Private Sub WriteOneFormula(ByVal cell As Object, ByVal formula As String, ByVal what As String)
    ' One formula of a cell, with the error of the build when Excel refuses it.
    Dim num As Long, desc As String
    On Error Resume Next
    cell.Formula2 = formula
    num = Err.Number: desc = Err.Description: Err.Clear
    On Error GoTo 0
    If num <> 0 Then Err.Raise vbObjectError + 707, "BuildFlowSheets", "Excel refused the formula of " & what & ": " & desc
End Sub

Private Sub BuildReconciliation(ByVal wb As Object, ByVal spec As Object)
    ' The sheet Reconciliation (flow/reconciliation.py): the table of controls A1:F13 (Expected and Found are a formula of their own in each row),
    ' the census of the types (spilled formulas from H1) and, below the table, the parameters in force that the figures read.
    Cov "FLB49"
    Dim ws As Object, lo As Object, keys As Collection, expected As Collection, found As Collection, cols As Collection, census As Collection
    Dim params As Collection, unknown As Collection, ended As Collection, i As Long, top As Long
    Set ws = wb.Worksheets(SheetName("Reconciliation"))
    Set keys = spec("ReconciliationControl"): Set expected = spec("ReconciliationExpected"): Set found = spec("ReconciliationFound")
    Set cols = spec("Reconciliation"): Set census = spec("Census"): Set params = spec("ParametersInForce"): Set unknown = spec("Unclassified"): Set ended = spec("DoneStatuses")
    ' the cells are written BEFORE the table exists: a formula typed in one cell of a table column fills the whole column
    For i = 1 To keys.Count
        ws.Cells(i + 1, 1).Value = keys(i)(0)
        ws.Cells(i + 1, 2).Value = keys(i)(1)
        WriteOneFormula ws.Cells(i + 1, 3), CStr(expected(i)(1)), "Reconciliation.Expected of " & keys(i)(0)
        WriteOneFormula ws.Cells(i + 1, 4), CStr(found(i)(1)), "Reconciliation.Found of " & keys(i)(0)
    Next i
    Set lo = CreateTable(ws, "Reconciliation", cols, keys.Count)
    FillFormulas lo, cols                                                       ' Difference and Result: the same formula in every row
    For i = 1 To census.Count
        ws.Cells(1, 7 + i).Value = census(i)(0)
        ws.Cells(1, 7 + i).Font.Bold = True
        WriteOneFormula ws.Cells(2, 7 + i), CStr(census(i)(1)), "Census." & census(i)(0)
    Next i
    For i = 1 To unknown.Count                                                  ' the statuses that no rule classifies, from column O (15)
        ws.Cells(1, 14 + i).Value = unknown(i)(0)
        ws.Cells(1, 14 + i).Font.Bold = True
        WriteOneFormula ws.Cells(2, 14 + i), CStr(unknown(i)(1)), "Unclassified." & unknown(i)(0)
    Next i
    For i = 1 To ended.Count                                                    ' the statuses that end the flow and the tickets in them, from column S (19)
        ws.Cells(1, 18 + i).Value = ended(i)(0)
        ws.Cells(1, 18 + i).Font.Bold = True
        WriteOneFormula ws.Cells(2, 18 + i), CStr(ended(i)(1)), "DoneStatuses." & ended(i)(0)
    Next i
    top = keys.Count + 4
    ws.Cells(top - 1, 1).Value = "Parameters in force (what the figures read: compare them with Jira)"
    ws.Cells(top - 1, 1).Font.Bold = True
    For i = 1 To params.Count
        ws.Cells(top + i - 1, 1).Value = params(i)(0)
        WriteOneFormula ws.Cells(top + i - 1, 2), CStr(params(i)(1)), "ParametersInForce." & params(i)(0)
        If InStr(CStr(params(i)(0)), "PI start") > 0 Or InStr(CStr(params(i)(0)), "PI end") > 0 Or InStr(CStr(params(i)(0)), "AsOf") > 0 Then
            ws.Cells(top + i - 1, 2).NumberFormat = "yyyy-mm-dd hh:mm"           ' the labels of the dates (formulas.PARAMETERS_IN_FORCE, pinned by test_blueprint)
        End If
    Next i
    ws.Columns(1).ColumnWidth = 70: ws.Columns(2).ColumnWidth = 26
End Sub

Private Function UsedRows(ByVal ws As Object) As Long
    UsedRows = ws.Cells(ws.Rows.Count, 1).End(-4162).Row - 1            ' -4162 = xlUp
End Function

Private Sub PrepareRaw(ByVal ws As Object, ByVal cols As Collection)
    ' The extraction wrote plain values in the first columns; drop an older table and its helper columns.
    Cov "FLB12"
    Dim rawColumns As Long, i As Long
    rawColumns = RawCount(cols)
    UnlistAll ws
    ws.Range(ws.Columns(rawColumns + 1), ws.Columns(rawColumns + 40)).Clear
    If Len(CStr(ws.Cells(1, 1).Value)) = 0 Then
        Err.Raise vbObjectError + 702, "BuildFlowSheets", "Sheet " & ws.Name & " is empty: extract the data from Jira first."
    End If
    For i = 1 To rawColumns                                  ' the extraction and FlowFormulas must agree on the columns
        If CStr(ws.Cells(1, i).Value) <> cols(i)(0) Then
            Err.Raise vbObjectError + 706, "BuildFlowSheets", "Sheet " & ws.Name & ": column " & i & " is '" & ws.Cells(1, i).Value & _
                      "' but FlowFormulas expects '" & cols(i)(0) & "'. Rebuild the workbook with scripts\run.ps1 build."
        End If
    Next i
End Sub

Private Function RawCount(ByVal cols As Collection) As Long
    Cov "FLB13"
    Dim i As Long
    For i = 1 To cols.Count
        If Len(cols(i)(1)) = 0 Then RawCount = RawCount + 1
    Next i
End Function

Private Sub RequireDynamicArrays()
    ' The formulas of the plan use LET, XLOOKUP, FILTER and TEXTSPLIT (Excel for Microsoft 365 or Excel 2024; Excel 2021 has no TEXTSPLIT, which the
    ' lists of FeatureTypes use): say so before anything is read or cleared.
    Cov "FLB34"
    If IsError(Application.Evaluate("LET(x,1,x)")) Or IsError(Application.Evaluate("COLUMNS(TEXTSPLIT(""a,b"","",""))")) Then
        Err.Raise vbObjectError + 708, "BuildFlowSheets", "This workbook needs Excel for Microsoft 365 or Excel 2024 (dynamic array formulas: LET, XLOOKUP, FILTER, TEXTSPLIT)."
    End If
End Sub

Private Sub LoadPlan(ByVal wb As Object, ByRef spec As Object, ByRef teams As Collection, ByRef periods As Collection)
    ' Everything the build needs from the sheets, checked: the errors come before anything is changed. Nothing about the PIs stops it (AL,
    ' 2026-12-06): a PI whose dates cannot be read is left out of the metrics and the status says why (modHealth).
    Dim nm As Variant
    RequireDynamicArrays
    For Each nm In Array("FlowFormulas", "ChartSpec", "ChecksSpec", "Config", "PIs", "Workflows", _
                         "Transitions", "Dashboard", CHARTS_SHEET, "Issues", "StatusIntervals", "IssueLinks", "PIIntervals")
        If Not SheetExists(wb, CStr(nm)) Then
            Err.Raise vbObjectError + 705, "BuildFlowSheets", "Sheet " & SheetName(CStr(nm)) & " is missing: rebuild the workbook with scripts\run.ps1 build."
        End If
    Next nm
    Set spec = ReadFormulas(wb)
    Set teams = TeamNames(wb, SettingOf(spec, "Dashboard", "ProgramTeam"))
    Set periods = MetricPeriods(wb, SettingOf(spec, "Dashboard", "NoPI"))
    CheckModes wb.Worksheets(SheetName("Config"))
End Sub

Private Sub CheckModes(ByVal wsConfig As Object)
    ' FlowLoadMode and PredictabilityMode are A or B, empty reads A (the Python path refuses anything else): "Mode A" made every Flow Load not
    ' computable without a word.
    Dim nm As Variant, v As String
    For Each nm In Array("FlowLoadMode", "PredictabilityMode")
        v = UCase$(ConfigValue(wsConfig, CStr(nm), "A"))
        If v <> "A" And v <> "B" Then
            Cov "FLB58"
            Err.Raise vbObjectError + 711, "BuildFlowSheets", SheetName("Config") & ": " & CStr(nm) & " must be A or B, got """ & ConfigValue(wsConfig, CStr(nm)) & """."
        End If
    Next nm
End Sub

Public Sub ValidateBuildInputs(ByVal wb As Object)
    ' The inputs of the metrics (the plan sheets, the modes, an Excel with dynamic arrays): checked by 2. Compute the metrics before it changes
    ' anything. Nothing about the PIs stops it.
    Dim spec As Object, teams As Collection, periods As Collection
    LoadPlan wb, spec, teams, periods
End Sub

Public Sub BuildFlowSheetsIn(ByVal wb As Object)
    ' The tables and formulas, then the charts (the extraction in one go, the tests).
    Cov "FLB14"
    RunBuild wb, True, True
End Sub

Public Sub ComputeTablesIn(ByVal wb As Object)
    ' Button "2. Compute the metrics": the status rules made again (modExtract.RefreshRules) inside the build, once the old tables and the helper
    ' columns of the raw sheets are gone and the calculation is manual (written before, they recalculated the old tables several times), then the tables.
    RunBuild wb, True, False, True
End Sub

Public Sub BuildTablesIn(ByVal wb As Object)
    ' The tables and formulas from the raw sheets and the parameter sheets (button "2. Compute the metrics"); the charts are deleted: they read the
    ' tables that are made again.
    RunBuild wb, True, False
End Sub

Public Sub BuildChartsIn(ByVal wb As Object)
    ' The charts and their sheet ChartData from the tables (button "3. Draw the charts"); error 712 when the tables were not built.
    RunBuild wb, False, True
End Sub

Private Sub RunBuild(ByVal wb As Object, ByVal tables As Boolean, ByVal charts As Boolean, Optional ByVal refresh As Boolean = False)
    Dim spec As Object, teams As Collection, periods As Collection, calcMode As Long, screen As Boolean
    Dim num As Long, desc As String
    LoadPlan wb, spec, teams, periods
    If Not tables Then
        If Not TablesBuilt(wb) Then
            Cov "FLB59"
            Err.Raise vbObjectError + 712, "BuildFlowSheets", "The metrics are not computed: click 2. Compute the metrics first."
        End If
    End If
    calcMode = Application.Calculation
    screen = Application.ScreenUpdating
    On Error GoTo Failed                                              ' from here Failed gives both back
    Application.ScreenUpdating = False
    Application.Calculation = XL_CALC_MANUAL
    If tables Then BuildAll wb, spec, teams, periods, refresh Else DeleteCharts wb
    If charts Then
        BuildCharts wb, spec, teams, periods, PiKeys(wb, SettingOf(spec, "Dashboard", "NoPI")), StatusNames(wb)   ' its steps: "flow sheets: charts: ..." (one per chart)
    End If
    LogBegin "flow sheets: calculation"
    Application.Calculation = calcMode                   ' back to automatic: Excel calculates everything now
    If calcMode <> XL_CALC_AUTOMATIC Then Cov "FLB35": Application.CalculateFull      ' Excel left in manual mode by the user
    Application.ScreenUpdating = screen
    LogEnd "flow sheets: calculation"
    On Error Resume Next
    wb.Worksheets(SheetName("Dashboard")).Activate                  ' the sheets added by the build must not leave another one in front
    Exit Sub
Failed:
    num = Err.Number: desc = Err.Description
    Application.Calculation = calcMode
    Application.ScreenUpdating = screen
    Err.Raise num, "BuildFlowSheets", desc
End Sub

Private Function TablesBuilt(ByVal wb As Object) As Boolean
    ' The tables of 2. Compute the metrics were all made: the table Reconciliation is the last one (a build that stopped halfway left Metrics).
    Dim lo As Object
    If Not SheetExists(wb, "Reconciliation") Then Exit Function
    On Error Resume Next
    Set lo = wb.Worksheets(SheetName("Reconciliation")).ListObjects("Reconciliation")
    On Error GoTo 0
    TablesBuilt = Not lo Is Nothing
End Function

Private Sub BuildAll(ByVal wb As Object, ByVal spec As Object, ByVal teams As Collection, ByVal periods As Collection, Optional ByVal refresh As Boolean = False)
    Cov "FLB16"
    Dim wsI As Object, wsS As Object, wsF As Object, wsD As Object, wsM As Object, wsC As Object, wsL As Object, wsR As Object
    Dim loI As Object, loS As Object, loF As Object, loD As Object, loM As Object, loC As Object, loL As Object, loR As Object
    Dim wsP As Object, loP As Object, pis As Collection, wsQ As Object, loQ As Object
    Dim statuses As Collection, wsU As Object, loU As Object, wsV As Object, loV As Object
    Dim wsFT As Object, loFT As Object, wsFE As Object, loFE As Object, wsFL As Object, loFL As Object, wsFD As Object, loFD As Object
    LogBegin "flow sheets: prepare"
    DeleteDerived wb
    Set wsI = wb.Worksheets(SheetName("Issues")): Set wsS = wb.Worksheets(SheetName("StatusIntervals"))
    PrepareRaw wsI, spec("Issues")
    PrepareRaw wsS, spec("StatusIntervals")
    Set wsL = wb.Worksheets(SheetName("IssueLinks"))
    PrepareRaw wsL, spec("IssueLinks")
    Set wsQ = wb.Worksheets(SheetName("PIIntervals"))
    PrepareRaw wsQ, spec("PIIntervals")
    Dim issues As Long, checks As Long, fills As Long
    issues = UsedRows(wsI)
    BuildControls wb, spec
    LogEnd "flow sheets: prepare"
    If refresh Then RefreshRules wb                                    ' its own log steps; the raw sheets are plain ranges here
    LogBegin "flow sheets: keys"
    Set wsF = AddSheet(wb, "ItemFlow"): Set wsD = AddSheet(wb, "DailyLoad"): Set wsM = AddSheet(wb, "Metrics")
    Set wsC = AddSheet(wb, "DataChecks"): Set wsR = AddSheet(wb, "FillRates")
    Set wsP = AddSheet(wb, "PIMetrics"): Set wsU = AddSheet(wb, "PIStatusTime"): Set wsV = AddSheet(wb, "VelocityCheck")
    Set wsFT = AddSheet(wb, "FlowTimeCheck"): Set wsFE = AddSheet(wb, "FlowEfficiencyCheck"): Set wsFL = AddSheet(wb, "FlowLoadCheck")
    Set wsFD = AddSheet(wb, "FlowDistCheck")
    AddSheet wb, "MetricItems"
    AddSheet wb, "Reconciliation"
    Set pis = PiKeys(wb, SettingOf(spec, "Dashboard", "NoPI"))
    Set statuses = StatusNames(wb)
    WriteDailyKeys wsD, periods, teams
    WriteMetricKeys wsM, periods, teams
    WriteMetricKeys wsV, periods, teams                                         ' VelocityCheck has the keys of Metrics
    WriteMetricKeys wsFT, periods, teams                                        ' FlowTimeCheck too
    WriteMetricKeys wsFE, periods, teams                                        ' FlowEfficiencyCheck too
    WriteMetricKeys wsFL, periods, teams                                        ' FlowLoadCheck too
    WriteMetricKeys wsFD, periods, teams                                        ' FlowDistCheck too
    WritePiKeys wsP, pis
    WritePiStatusKeys wsU, pis, statuses
    checks = WriteCheckKeys(wsC, wb.Worksheets(SheetName("ChecksSpec")))
    fills = WriteFillKeys(wsR, spec("FillFields"), wb, teams)
    LogEnd "flow sheets: keys"
    ' every table exists before any formula is written: the formulas refer to each other's columns
    LogBegin "flow sheets: tables"
    Set loI = CreateTable(wsI, "Issues", spec("Issues"), issues)
    Set loS = CreateTable(wsS, "StatusIntervals", spec("StatusIntervals"), UsedRows(wsS))
    Set loF = CreateTable(wsF, "ItemFlow", spec("ItemFlow"), issues)
    Set loD = CreateTable(wsD, "DailyLoad", spec("DailyLoad"), DaysOf(periods) * teams.Count)
    Set loM = CreateTable(wsM, "Metrics", spec("Metrics"), periods.Count * teams.Count)
    Set loC = CreateTable(wsC, "DataChecks", spec("DataChecks"), checks)
    Set loL = CreateTable(wsL, "IssueLinks", spec("IssueLinks"), UsedRows(wsL))
    Set loR = CreateTable(wsR, "FillRates", spec("FillRates"), fills)
    Set loQ = CreateTable(wsQ, "PIIntervals", spec("PIIntervals"), UsedRows(wsQ))
    Set loP = CreateTable(wsP, "PIMetrics", spec("PIMetrics"), pis.Count)
    Set loU = CreateTable(wsU, "PIStatusTime", spec("PIStatusTime"), pis.Count * statuses.Count)
    Set loV = CreateTable(wsV, "VelocityCheck", spec("VelocityCheck"), periods.Count * teams.Count)
    Set loFT = CreateTable(wsFT, "FlowTimeCheck", spec("FlowTimeCheck"), periods.Count * teams.Count)
    Set loFE = CreateTable(wsFE, "FlowEfficiencyCheck", spec("FlowEfficiencyCheck"), periods.Count * teams.Count)
    Set loFL = CreateTable(wsFL, "FlowLoadCheck", spec("FlowLoadCheck"), periods.Count * teams.Count)
    Set loFD = CreateTable(wsFD, "FlowDistCheck", spec("FlowDistCheck"), periods.Count * teams.Count)
    LogEnd "flow sheets: tables"
    LogBegin "flow sheets: formulas StatusIntervals"
    FillFormulas loS, spec("StatusIntervals")
    LogEnd "flow sheets: formulas StatusIntervals"
    LogBegin "flow sheets: formulas ItemFlow"
    FillFormulas loF, spec("ItemFlow")
    LogEnd "flow sheets: formulas ItemFlow"
    LogBegin "flow sheets: formulas IssueLinks"
    FillFormulas loL, spec("IssueLinks")
    LogEnd "flow sheets: formulas IssueLinks"
    LogBegin "flow sheets: formulas FillRates"
    FillFormulas loR, spec("FillRates")
    LogEnd "flow sheets: formulas FillRates"
    LogBegin "flow sheets: formulas DataChecks"
    FillFormulas loC, spec("DataChecks")
    LogEnd "flow sheets: formulas DataChecks"
    LogBegin "flow sheets: formulas DailyLoad"
    FillFormulas loD, spec("DailyLoad")
    LogEnd "flow sheets: formulas DailyLoad"
    LogBegin "flow sheets: formulas Metrics"
    FillFormulas loM, spec("Metrics")
    LogEnd "flow sheets: formulas Metrics"
    LogBegin "flow sheets: formulas PIIntervals"
    FillFormulas loQ, spec("PIIntervals")
    LogEnd "flow sheets: formulas PIIntervals"
    LogBegin "flow sheets: formulas PIMetrics"
    FillFormulas loP, spec("PIMetrics")
    LogEnd "flow sheets: formulas PIMetrics"
    LogBegin "flow sheets: formulas PIStatusTime"
    FillFormulas loU, spec("PIStatusTime")
    LogEnd "flow sheets: formulas PIStatusTime"
    LogBegin "flow sheets: formulas VelocityCheck"
    FillFormulas loV, spec("VelocityCheck")
    LogEnd "flow sheets: formulas VelocityCheck"
    LogBegin "flow sheets: formulas FlowTimeCheck"
    FillFormulas loFT, spec("FlowTimeCheck")
    LogEnd "flow sheets: formulas FlowTimeCheck"
    LogBegin "flow sheets: formulas FlowEfficiencyCheck"
    FillFormulas loFE, spec("FlowEfficiencyCheck")
    LogEnd "flow sheets: formulas FlowEfficiencyCheck"
    LogBegin "flow sheets: formulas FlowLoadCheck"
    FillFormulas loFL, spec("FlowLoadCheck")
    LogEnd "flow sheets: formulas FlowLoadCheck"
    LogBegin "flow sheets: formulas FlowDistCheck"
    FillFormulas loFD, spec("FlowDistCheck")
    LogEnd "flow sheets: formulas FlowDistCheck"
    wsV.Range(wsV.Columns(2), wsV.Columns(3)).NumberFormat = "yyyy-mm-dd"
    wsFT.Range(wsFT.Columns(2), wsFT.Columns(3)).NumberFormat = "yyyy-mm-dd"
    wsFE.Range(wsFE.Columns(2), wsFE.Columns(3)).NumberFormat = "yyyy-mm-dd"
    wsFE.Range(wsFE.Columns(7), wsFE.Columns(8)).NumberFormat = "0.0"                            ' ActiveDays, WaitDays
    wsFE.Columns(10).NumberFormat = "0%"                                                       ' Efficiency
    wsFL.Range(wsFL.Columns(2), wsFL.Columns(3)).NumberFormat = "yyyy-mm-dd"
    wsFL.Columns(8).NumberFormat = "0.0"                                                       ' Average
    wsFD.Range(wsFD.Columns(2), wsFD.Columns(3)).NumberFormat = "yyyy-mm-dd"
    LogBegin "flow sheets: MetricItems"
    BuildMetricItems wb, spec
    LogEnd "flow sheets: MetricItems"
    LogBegin "flow sheets: Reconciliation"
    BuildReconciliation wb, spec
    LogEnd "flow sheets: Reconciliation"
    wsU.Range(wsU.Columns(2), wsU.Columns(3)).NumberFormat = "yyyy-mm-dd"
    wsU.Columns(7).NumberFormat = "0.0"                                          ' AverageDays
    wsU.Columns(8).NumberFormat = "0%"                                           ' Share
    wsD.Columns(1).NumberFormat = "yyyy-mm-dd"
    wsM.Range(wsM.Columns(2), wsM.Columns(3)).NumberFormat = "yyyy-mm-dd"
    wsP.Range(wsP.Columns(2), wsP.Columns(3)).NumberFormat = "yyyy-mm-dd"
    wsQ.Range(wsQ.Columns(3), wsQ.Columns(4)).NumberFormat = "yyyy-mm-dd hh:mm:ss"
    wsP.Columns(6).NumberFormat = "0%"
End Sub

Private Sub BuildControls(ByVal wb As Object, ByVal spec As Object)
    ' The as-of date and the Flow Load mode, read from Config: cells with names that the formulas use.
    Cov "FLB17"
    Dim ws As Object, i As Long
    Set ws = AddSheet(wb, "Controls")
    If IsEmpty(KeptAsOf(wb)) Then Cov "FLB64": wb.Names.Add AS_OF_USED, "=""""", False   ' AsOfUtc reads it when AsOf is empty: "" = no extraction yet (#N/A)
    For i = 1 To spec("Controls").Count
        ws.Cells(i, 1).Value = spec("Controls")(i)(0)
        ws.Cells(i, 2).Formula2 = spec("Controls")(i)(1)
        wb.Names.Add spec("Controls")(i)(0), "=" & SheetName("Controls") & "!$B$" & i
    Next i
    ws.Cells(1, 2).NumberFormat = "yyyy-mm-dd hh:mm:ss"
    ws.Columns("A:B").AutoFit
End Sub

Private Function FirstDayOf(ByVal periods As Collection) As Double
    ' The first day of the periods that have dates; 0 when none has.
    Dim p As Variant, started As Boolean
    For Each p In periods
        If Not IsEmpty(p(1)) Then
            If Not started Then
                FirstDayOf = Int(p(1)): started = True
            ElseIf Int(p(1)) < FirstDayOf Then
                FirstDayOf = Int(p(1))
            End If
        End If
    Next p
End Function

Private Function BinRows(ByVal bins As String) As Long
    ' The ranges of a histogram from the text "width;last" of ChartSpec (dashboard_spec.bins_text): 0, width, ..., last.
    Dim parts() As String
    parts = Split(bins, ";")
    BinRows = CLng(parts(1)) \ CLng(parts(0)) + 1
End Function

Private Function DaysOf(ByVal periods As Collection) As Long
    ' Whole days from the first PI start to the last PI end (end excluded); 0 without a PI with dates: DailyLoad then has no day.
    ' Python: standalone/results.period_span.
    Cov "FLB18"
    Dim p As Variant, first As Double, last As Double
    first = FirstDayOf(periods)
    For Each p In periods
        If Not IsEmpty(p(2)) Then
            If Int(p(2)) > last Then last = Int(p(2))
        End If
    Next p
    If last > first Then DaysOf = CLng(last - first)
End Function

Private Function DaysBeforeAsOf(ByVal wb As Object, ByVal periods As Collection) As Long
    ' The days of DaysOf whose end (midnight of the next day) is not after AsOf: the rows of the Cumulative Flow. A stacked area does not leave a
    ' gap for a #N/A, it falls to 0: so the block stops at the last day that has a snapshot (load.snapshot_days). All the days of DaysOf when no
    ' AsOf can be read (the points then say #N/A).
    Dim days As Long, asOf As Variant, ended As Double
    days = DaysOf(periods)
    asOf = AsOfOrEmpty(wb)
    If days > 0 And Not IsEmpty(asOf) Then
        ended = Int(CDbl(asOf) - FirstDayOf(periods) + 0.5 / 86400)
        If ended < days Then Cov "FLB69": days = IIf(ended < 0, 0, CLng(ended))
    End If
    DaysBeforeAsOf = days
End Function

Private Function AsOfOrEmpty(ByVal wb As Object) As Variant
    ' The AsOf of the metrics (modParams.AsOfFromConfig), or Empty when there is none (error 604): never raises.
    AsOfOrEmpty = Empty
    On Error Resume Next
    AsOfOrEmpty = AsOfFromConfig(wb.Worksheets(SheetName("Config")))
    Err.Clear
End Function

Private Sub WriteDailyKeys(ByVal ws As Object, ByVal periods As Collection, ByVal teams As Collection)
    ' Date | Team, one row per day and team. Values, not formulas: a formula typed in a table column fills the whole column.
    Cov "FLB19"
    Dim first As Double, n As Long, d As Long, t As Long, r As Long, data() As Variant
    first = FirstDayOf(periods)
    n = DaysOf(periods) * teams.Count
    If n = 0 Then Exit Sub
    ReDim data(1 To n, 1 To 2)
    For d = 0 To DaysOf(periods) - 1
        For t = 1 To teams.Count
            r = r + 1
            data(r, 1) = first + d
            data(r, 2) = AsText(CStr(teams(t)))
        Next t
    Next d
    ws.Range(ws.Cells(2, 1), ws.Cells(n + 1, 2)).Value = data
End Sub

Private Sub WritePiKeys(ByVal ws As Object, ByVal pis As Collection)
    ' PI | Start | End, one row per PI of PiKeys (the PIs of good dates, then the PIs of Features the sheet lacks or leaves out, or the one row
    ' noPi), the dates as values (empty without good dates): the figures are the formulas of the table PIMetrics (flow/formulas.PIMETRICS_COLUMNS).
    Cov "FLB39"
    Dim r As Long, data() As Variant
    ReDim data(1 To pis.Count, 1 To 3)
    For r = 1 To pis.Count
        data(r, 1) = AsText(CStr(pis(r)(0))): data(r, 2) = pis(r)(1): data(r, 3) = pis(r)(2)
    Next r
    ws.Range(ws.Cells(2, 1), ws.Cells(pis.Count + 1, 3)).Value = data
End Sub

Private Sub WriteMetricKeys(ByVal ws As Object, ByVal periods As Collection, ByVal teams As Collection)
    ' PI | PIStart | PIEnd | Team, one row per period (MetricPeriods) and team; the dates as values, so that a formula and the VBA never read a
    ' date of the sheet PIs differently (empty for the one row without a PI: every figure is then a gap, formulas.dated).
    Cov "FLB20"
    Dim p As Variant, t As Long, r As Long, data() As Variant
    ReDim data(1 To periods.Count * teams.Count, 1 To 4)
    For Each p In periods
        For t = 1 To teams.Count
            r = r + 1
            data(r, 1) = AsText(CStr(p(0))): data(r, 2) = p(1): data(r, 3) = p(2): data(r, 4) = AsText(CStr(teams(t)))
        Next t
    Next p
    ws.Range(ws.Cells(2, 1), ws.Cells(r + 1, 4)).Value = data
End Sub

Private Function WriteCheckKeys(ByVal ws As Object, ByVal wsSpec As Object) As Long
    ' Id | Title | Severity, one row per data check of the sheet ChecksSpec. Returns the number of checks.
    Cov "FLB29"
    Dim rows As Collection, row As Variant, r As Long, data() As Variant, names As Variant, c As Long
    names = Array("Id", "Title", "Severity", "Need1", "Need2", "Need3", "Source")
    Set rows = ReadTable(wsSpec)
    WriteCheckKeys = rows.Count
    If rows.Count = 0 Then Exit Function
    ReDim data(1 To rows.Count, 1 To 7)
    For Each row In rows
        r = r + 1
        For c = 1 To 7
            data(r, c) = AsText(CStr(row(names(c - 1)) & ""))
        Next c
    Next row
    ws.Range(ws.Cells(2, 1), ws.Cells(rows.Count + 1, 7)).Value = data
End Function

Private Function IssueTypes(ByVal wsIssues As Object) As Collection
    ' The distinct values of the column Type of the sheet Issues, in order of appearance.
    Cov "FLB31"
    Dim out As New Collection, seen As Object, last As Long, data As Variant, r As Long
    Set seen = CreateObject("Scripting.Dictionary")
    Set IssueTypes = out
    last = UsedRows(wsIssues)
    If last < 1 Then Exit Function
    data = IssueColumn(wsIssues, "Type", last)
    For r = 1 To last
        AddType out, seen, CStr(data(r, 1) & "")
    Next r
End Function

Private Function IssueColumn(ByVal wsIssues As Object, ByVal header As String, ByVal last As Long) As Variant
    ' Rows 2 to last + 1 of the column of the sheet Issues whose header (row 1) is header, always as an array
    ' (1 To last, 1 To 1): a one-cell range does not come back as an array.
    Dim col As Long, lastCol As Long, one(1 To 1, 1 To 1) As Variant
    lastCol = wsIssues.Cells(1, wsIssues.Columns.Count).End(-4159).Column      ' -4159 = xlToLeft
    For col = 1 To lastCol
        If CStr(wsIssues.Cells(1, col).Value) = header Then Exit For
    Next col
    If col > lastCol Then Err.Raise vbObjectError + 709, "IssueColumn", "The sheet " & wsIssues.Name & " has no column " & header & ": run the extraction again."
    If last = 1 Then
        one(1, 1) = wsIssues.Cells(2, col).Value
        IssueColumn = one
    Else
        IssueColumn = wsIssues.Range(wsIssues.Cells(2, col), wsIssues.Cells(last + 1, col)).Value
    End If
End Function

Private Sub AddType(ByVal out As Collection, ByVal seen As Object, ByVal v As String)
    If Len(v) = 0 Then Exit Sub
    If Not seen.Exists(v) Then seen(v) = True: out.Add v
End Sub

Private Function WriteFillKeys(ByVal ws As Object, ByVal fields As Collection, ByVal wb As Object, _
                               ByVal teams As Collection) As Long
    ' Field | Team | Type, one row per field x team x issue type. A field that needs a Jira field id is left out while that
    ' id is empty in Config (a system field always counts). Returns the number of rows.
    Cov "FLB30"
    Dim types As Collection, names As New Collection, pair As Variant, t As Long, k As Long, f As Long, r As Long, data() As Variant
    Set types = IssueTypes(wb.Worksheets(SheetName("Issues")))
    For Each pair In fields
        If Len(CStr(pair(1))) = 0 Then
            names.Add CStr(pair(0))
        ElseIf Len(ConfigValue(wb.Worksheets(SheetName("Config")), CStr(pair(1)))) > 0 Then
            names.Add CStr(pair(0))
        End If
    Next pair
    WriteFillKeys = names.Count * teams.Count * types.Count
    If WriteFillKeys = 0 Then Exit Function
    ReDim data(1 To WriteFillKeys, 1 To 3)
    For f = 1 To names.Count
        For t = 1 To teams.Count
            For k = 1 To types.Count
                r = r + 1
                data(r, 1) = AsText(names(f)): data(r, 2) = AsText(CStr(teams(t))): data(r, 3) = AsText(types(k))
            Next k
        Next t
    Next f
    ws.Range(ws.Cells(2, 1), ws.Cells(WriteFillKeys + 1, 3)).Value = data
End Function

' --- the dashboard: ChartData (one block of formulas per chart) and the charts -----------------------------------

Private Sub BuildCharts(ByVal wb As Object, ByVal spec As Object, ByVal teams As Collection, ByVal periods As Collection, _
                        ByVal pis As Collection, ByVal statuses As Collection)
    Cov "FLB21"
    Dim data As Object, dash As Object, row As Variant, index As Long, stride As Long, cfd As Collection, bands As Long, wide As Long
    Dim cfdTeams As String, cfdStatusList As String, listColumn As Long
    Set dash = wb.Worksheets(SheetName(CHARTS_SHEET))               ' a sheet of their own: on the Dashboard they hid its cells
    Set data = AddSheet(wb, "ChartData")
    stride = IIf(pis.Count > periods.Count, pis.Count, periods.Count)     ' a block: one row per period of Metrics or PI of PIMetrics
    For Each row In ReadTable(wb.Worksheets(SheetName("ChartSpec")))
        If Len(CStr(row("Bins"))) > 0 Then                          ' or per range of days of the histogram (dashboard_spec.histogram_rows)
            Cov "FLB65"
            If BinRows(CStr(row("Bins"))) > stride Then stride = BinRows(CStr(row("Bins")))
        End If
    Next row
    LogBegin "flow sheets: charts: selector | " & teams.Count & " teams, " & periods.Count & " periods, " & pis.Count & " PIs"
    Set cfd = CfdStatuses(wb, teams, SettingOf(spec, "Dashboard", "AllTeams"))
    bands = CfdBands(cfd)
    wide = statuses.Count
    If bands + 2 > wide Then Cov "FLB70": wide = bands + 2           ' the Cumulative Flow: Done, the statuses in process, Backlog
    listColumn = SelectorColumn(teams.Count, wide)
    WriteSelectorList wb, dash, data, spec, teams, listColumn
    WriteCfdLists data, listColumn + 2, cfd, cfdTeams, cfdStatusList
    LogEnd "flow sheets: charts: selector"
    For Each row In ReadTable(wb.Worksheets(SheetName("ChartSpec")))
        BuildChart dash, data, row, 1 + index * (stride + 4), teams, periods, pis, statuses, bands, cfdTeams, cfdStatusList
        index = index + 1
    Next row
End Sub

Private Function PiKeys(ByVal wb As Object, ByVal noPi As String) As Collection
    ' Array(PI, start, end): the PIs of good dates, by Start (DatedPis), then those that Features carry and the sheet lacks or leaves out
    ' (FeaturePis: no dates), in the natural order of their names; noPi alone when there is none, so that the chart still has a row (a gap).
    ' The keys of the tables PIMetrics and PIStatusTime (the dates as values) and the axis of the PI charts. Reference: flow/metrics.feature_predictability.
    Dim out As New Collection, seen As Object, q As Variant
    Cov "FLB36"
    Set seen = CreateObject("Scripting.Dictionary")
    For Each q In DatedPis(wb)
        out.Add q
        seen(UCase$(CStr(q(0)))) = True                  ' MATCH and COUNTIFS of the table ignore the case
    Next q
    FeaturePis out, seen, wb
    If out.Count = 0 Then Cov "FLB37": out.Add Array(noPi, Empty, Empty)
    Set PiKeys = out
End Function

Private Function MetricPeriods(ByVal wb As Object, ByVal noPi As String) As Collection
    ' The periods of every metric (AL, 2026-12-06: every metric is per PI): the PIs of good dates, by Start (DatedPis); with none, one row noPi
    ' without dates, so that Metrics and the check tables keep a row per team, every figure a gap (formulas.dated). Python: flow/model.periods.
    Set MetricPeriods = DatedPis(wb)
    If MetricPeriods.Count = 0 Then Cov "FLB62": MetricPeriods.Add Array(noPi, Empty, Empty)
End Function

Private Sub FeaturePis(ByVal out As Collection, ByVal seen As Object, ByVal wb As Object)
    ' Adds to out the PIs of the Features (type in FeatureTypes, case-sensitive like IsFeature) of the sheet Issues that the
    ' sheet PIs lacks or holds without dates (AL, 2026-11-12), the first spelling of each, in the natural order of the names (PiComesBefore):
    ' without dates they are not computable, but the RTE sees them. Any name is a PI (AL, 2026-11-25).
    Dim wsI As Object, last As Long, types As Variant, pis As Variant, features As Object, extra As New Collection
    Dim r As Long, j As Long, v As String
    Set wsI = wb.Worksheets(SheetName("Issues"))
    last = UsedRows(wsI)
    If last < 1 Then Exit Sub
    Set features = FeatureTypeSet(wb)                                ' binary compare: case-sensitive, as FIND in IsFeature
    types = IssueColumn(wsI, "Type", last)
    pis = IssueColumn(wsI, "PI", last)
    For r = 1 To last
        v = CStr(pis(r, 1) & "")
        If Len(v) > 0 Then
            If features.Exists(CStr(types(r, 1) & "")) And Not seen.Exists(UCase$(v)) Then
                Cov "FLB40"
                seen(UCase$(v)) = True
                For j = 1 To extra.Count
                    If PiComesBefore(v, 0, CStr(extra(j)), 0) Then Exit For
                Next j
                If j > extra.Count Then
                    extra.Add v
                Else
                    Cov "FLB41"                                      ' before a later PI already found
                    extra.Add v, , j
                End If
            End If
        End If
    Next r
    For j = 1 To extra.Count
        out.Add Array(extra(j), Empty, Empty)                    ' no dates: not computable, but the RTE sees it
    Next j
End Sub

Private Function DatedPis(ByVal wb As Object) As Collection
    ' The PIs of good dates (ReadPis), Array(name, start, end), by Start, then in the natural order of the names (AL, 2026-11-25: the order of
    ' the rows does not count): the periods of every metric (MetricPeriods) and the first keys of PIMetrics (PiKeys). Python: flow/model.periods.
    Dim out As New Collection, q As Variant, i As Long
    For Each q In ReadPis(wb.Worksheets(SheetName("PIs")), New Collection)
        For i = 1 To out.Count
            If PiComesBefore(CStr(q(0)), CDbl(q(1)), CStr(out(i)(0)), CDbl(out(i)(1))) Then Exit For
        Next i
        If i > out.Count Then
            out.Add q
        Else
            Cov "FLB61"                                          ' before a later PI already read
            out.Add q, , i
        End If
    Next q
    Set DatedPis = out
End Function

Public Function PiComesBefore(ByVal nameA As String, ByVal startA As Double, ByVal nameB As String, ByVal startB As Double) As Boolean
    ' The order of the PIs (AL, 2026-11-25): by Start (0 for a PI without dates), then by PiSortKey, then by the name itself.
    Dim c As Long
    If startA <> startB Then PiComesBefore = (startA < startB): Exit Function
    c = StrComp(PiSortKey(nameA), PiSortKey(nameB), vbBinaryCompare)
    If c = 0 Then c = StrComp(nameA, nameB, vbBinaryCompare)
    PiComesBefore = (c < 0)
End Function

Public Function PiSortKey(ByVal name As String) As String
    ' The natural order of PI names: a run of digits compares as a number (PI#3-2024 before PI#10-2026), a to z as A to Z, compared as binary
    ' text. The same text as flow/model.pi_sort_key: a run of digits = character 1, its length on 4 digits, the digits without leading zeros.
    Dim i As Long, ch As String, digits As String, out As String, code As Long
    For i = 1 To Len(name)
        ch = Mid$(name, i, 1)
        code = AscW(ch)
        If code >= 48 And code <= 57 Then
            digits = digits & ch
        Else
            If Len(digits) > 0 Then out = out & DigitRun(digits): digits = ""
            If code >= 97 And code <= 122 Then ch = ChrW(code - 32)
            out = out & ch
        End If
    Next i
    If Len(digits) > 0 Then out = out & DigitRun(digits)
    PiSortKey = out
End Function

Private Function DigitRun(ByVal digits As String) As String
    Do While Left$(digits, 1) = "0"
        digits = Mid$(digits, 2)
    Loop
    DigitRun = Chr$(1) & Format$(Len(digits), "0000") & digits
End Function

Private Function CfdBands(ByVal cfd As Collection) As Long
    ' The most statuses of one team in the lists of CfdStatuses: the series of the Cumulative Flow between Done and Backlog.
    Dim i As Long, n As Long
    For i = 1 To cfd.Count
        If i = 1 Then
            n = 1
        ElseIf cfd(i)(0) = cfd(i - 1)(0) Then
            n = n + 1
        Else
            n = 1
        End If
        If n > CfdBands Then CfdBands = n
    Next i
End Function

Private Sub WriteCfdLists(ByVal data As Object, ByVal column As Long, ByVal cfd As Collection, ByRef teamsRange As String, ByRef statusesRange As String)
    ' Team | Status, the lists of CfdStatuses, from row 2 of ChartData; the name of each band of the Cumulative Flow reads them for the team of
    ' the selector (dashboard_spec.cfd_header). Their absolute addresses go back in teamsRange and statusesRange (one empty row without a list).
    Cov "FLB71"
    Dim i As Long, last As Long, rows() As Variant
    data.Cells(1, column).Value = "Teams of the Cumulative Flow"
    data.Cells(1, column + 1).Value = "Statuses in process"
    last = 1 + cfd.Count
    If cfd.Count > 0 Then
        ReDim rows(1 To cfd.Count, 1 To 2)
        For i = 1 To cfd.Count
            rows(i, 1) = AsText(CStr(cfd(i)(0))): rows(i, 2) = AsText(CStr(cfd(i)(1)))
        Next i
        data.Range(data.Cells(2, column), data.Cells(last, column + 1)).Value = rows
    Else
        Cov "FLB72": last = 2
    End If
    teamsRange = SheetName("ChartData") & "!" & data.Range(data.Cells(2, column), data.Cells(last, column)).Address
    statusesRange = SheetName("ChartData") & "!" & data.Range(data.Cells(2, column + 1), data.Cells(last, column + 1)).Address
End Sub

Private Sub WriteSelectorList(ByVal wb As Object, ByVal dash As Object, ByVal data As Object, ByVal spec As Object, _
                              ByVal teams As Collection, ByVal listColumn As Long)
    ' The team of the Distribution and Cumulative Flow charts is picked from a list: All teams, then the teams. The list is in the column
    ' listColumn of ChartData, right of the widest chart block (one column per team, work type or status; SelectorColumn).
    Cov "FLB22"
    Dim i As Long, cell As Object, allTeams As String, found As Boolean
    allTeams = SettingOf(spec, "Dashboard", "AllTeams")
    Set cell = dash.Range(SettingOf(spec, "Dashboard", "SelectorCell"))
    data.Cells(1, listColumn).Value = "Teams for the selector"
    data.Cells(2, listColumn).Value = AsText(allTeams)
    found = (CStr(cell.Value) = allTeams)
    For i = 1 To teams.Count
        data.Cells(2 + i, listColumn).Value = AsText(CStr(teams(i)))
        If CStr(cell.Value) = CStr(teams(i)) Then found = True
    Next i
    cell.Validation.Delete
    cell.Validation.Add 3, 1, 1, "=" & SheetName("ChartData") & "!" & data.Range(data.Cells(2, listColumn), data.Cells(teams.Count + 2, listColumn)).Address   ' list, stop on error, between
    If Not found Then Cov "FLB23": cell.Value = allTeams
End Sub

Private Sub BuildChart(ByVal dash As Object, ByVal data As Object, ByVal row As Variant, ByVal top As Long, _
                       ByVal teams As Collection, ByVal periods As Collection, ByVal pis As Collection, ByVal statuses As Collection, _
                       ByVal bands As Long, ByVal cfdTeams As String, ByVal cfdStatusList As String)
    Cov "FLB24"
    Dim names() As String, count As Long, i As Long, j As Long, first As Long, last As Long, point As String
    Dim area As Object, shape As Object, ch As Object, s As Object, rng As Object
    Dim rowsCount As Long, firstDay As Double, days As Long, band() As String, isDay As Boolean, axis() As Variant
    Dim isPi As Boolean, stage As String, num As Long, desc As String, isBin As Boolean, bins() As String, isCfd As Boolean, parts() As String
    On Error GoTo Failed                                     ' only to say where: the error goes on, and the step stays open in the log
    stage = "plan"
    If CStr(row("SeriesNames")) = STATUSES_TOKEN Then
        Cov "FLB45"                                          ' one series per Active / Wait status of the Feature workflow (StatusNames)
        ReDim names(0 To statuses.Count - 1)
        For i = 1 To statuses.Count: names(i - 1) = statuses(i): Next i
    ElseIf InStr(CStr(row("SeriesNames")), BANDS_TOKEN) > 0 Then
        Cov "FLB73"                                          ' the Cumulative Flow: Done, one band per status in process of the widest team, Backlog
        isCfd = True
        parts = Split(CStr(row("SeriesNames")), ",")
        ReDim names(0 To bands + 1)
        names(0) = parts(0): names(bands + 1) = parts(2)
        For i = 1 To bands: names(i) = BANDS_TOKEN: Next i
    ElseIf Len(CStr(row("SeriesNames"))) > 0 Then
        names = Split(CStr(row("SeriesNames")), ",")
    Else
        ReDim names(0 To teams.Count - 1)
        For i = 1 To teams.Count: names(i - 1) = teams(i): Next i
    End If
    count = UBound(names) + 1
    isDay = (CStr(row("Axis")) = "day")                      ' one row per day (daily curve), per PI of PIMetrics or per period of Metrics
    isPi = (CStr(row("Axis")) = "pi")
    rowsCount = periods.Count
    If isDay Then
        days = DaysBeforeAsOf(dash.Parent, periods)          ' the Cumulative Flow stops at the last day before AsOf
        rowsCount = days
        If days = 0 Then Cov "FLB63": rowsCount = 1               ' no PI with dates: one row without a day, a gap
    End If
    If isPi Then rowsCount = pis.Count
    isBin = (CStr(row("Axis")) = "bin")                      ' one row per range of days (the Flow Time histogram)
    If isBin Then rowsCount = BinRows(CStr(row("Bins")))
    first = top + 2: last = first + rowsCount - 1
    LogBegin "flow sheets: charts: " & CStr(row("Name")) & " | " & rowsCount & " rows, " & count & " series"
    stage = "axis"
    ReDim axis(1 To rowsCount, 1 To 1)
    data.Cells(top, 1).Value = CStr(row("Title"))
    data.Cells(top, 1).Font.Bold = True
    If isDay Then
        Cov "FLB32"
        data.Cells(top + 1, 1).Value = "Day"
        firstDay = FirstDayOf(periods)
        For i = 1 To days
            axis(i, 1) = firstDay + i - 1
        Next i
        data.Range(data.Cells(first, 1), data.Cells(last, 1)).Value = axis
        data.Range(data.Cells(first, 1), data.Cells(last, 1)).NumberFormat = "yyyy-mm-dd"
    ElseIf isBin Then
        Cov "FLB66"
        data.Cells(top + 1, 1).Value = "Days"
        bins = Split(CStr(row("Bins")), ";")
        For i = 1 To rowsCount
            axis(i, 1) = (i - 1) * CLng(bins(0))             ' the first day of the range
        Next i
        data.Range(data.Cells(first, 1), data.Cells(last, 1)).Value = axis
        ' the last range has no end: its label reads "120+" (an en-US number format, VBA writes it as is)
        data.Range(data.Cells(first, 1), data.Cells(last, 1)).NumberFormat = "[>=" & bins(1) & "]""" & bins(1) & "+"";0"
    ElseIf isPi Then
        Cov "FLB38"
        data.Cells(top + 1, 1).Value = "PI"
        For i = 1 To rowsCount
            axis(i, 1) = AsText(CStr(pis(i)(0)))
        Next i
        data.Range(data.Cells(first, 1), data.Cells(last, 1)).Value = axis
    Else
        data.Cells(top + 1, 1).Value = "PI"
        For i = 1 To rowsCount
            axis(i, 1) = AsText(CStr(periods(i)(0)))
        Next i
        data.Range(data.Cells(first, 1), data.Cells(last, 1)).Value = axis
    End If
    For j = 1 To count
        If names(j - 1) = BANDS_TOKEN Then                   ' the name of a band follows the team of the selector (dashboard_spec.cfd_header)
            data.Cells(top + 1, 1 + j).Formula2 = Replace(Replace(Replace(CStr(row("Header")), "{k}", CStr(j - 1)), "{teams}", cfdTeams), "{statuses}", cfdStatusList)
        Else
            data.Cells(top + 1, 1 + j).Value = AsText(names(j - 1))
        End If
    Next j
    stage = "point formulas"
    point = Replace(CStr(row("PointFormula")), "{axis}", "$A" & first)
    If isCfd Then
        For j = 1 To count                                   ' the band and its header cell: Done, Backlog, or the status named there
            data.Range(data.Cells(first, 1 + j), data.Cells(last, 1 + j)).Formula2 = _
                Replace(Replace(point, "{series}", names(j - 1)), "{name}", data.Cells(top + 1, 1 + j).Address)
        Next j
    ElseIf InStr(point, "{series}") > 0 Then
        Cov "FLB25"                                          ' one formula per series: the name is part of the text
        For j = 1 To count
            data.Range(data.Cells(first, 1 + j), data.Cells(last, 1 + j)).Formula2 = Replace(point, "{series}", names(j - 1))
        Next j
    Else
        data.Range(data.Cells(first, 2), data.Cells(last, 1 + count)).Formula2 = Replace(point, "{name}", "B$" & (top + 1))
    End If
    stage = "chart object"
    Set area = dash.Range(dash.Cells(CLng(row("AnchorRow")), CLng(row("AnchorColumn"))), _
                          dash.Cells(CLng(row("AnchorRow")) + CLng(row("Rows")) - 1, CLng(row("AnchorColumn")) + CLng(row("Columns")) - 1))
    Set shape = dash.Shapes.AddChart2(-1, CLng(row("ChartType")), area.Left, area.Top, area.Width, area.Height, True)
    shape.Name = CStr(row("Name"))
    Set ch = shape.Chart
    Do While ch.SeriesCollection.Count > 0
        ch.SeriesCollection(1).Delete
    Loop
    stage = "series"
    For j = 1 To count
        Set s = ch.SeriesCollection.NewSeries
        s.Name = "=" & SheetName("ChartData") & "!" & data.Cells(top + 1, 1 + j).Address
        s.Values = data.Range(data.Cells(first, 1 + j), data.Cells(last, 1 + j))
        s.XValues = data.Range(data.Cells(first, 1), data.Cells(last, 1))
    Next j
    If CStr(row("Labels") & "") = "yes" Then
        Cov "FLB42"                                          ' the value above each bar of the first series (the ART): a 0 has no bar to see
        stage = "labels"
        ch.SeriesCollection(1).HasDataLabels = True
        ch.SeriesCollection(1).DataLabels.Position = 2       ' xlLabelPositionOutsideEnd
    End If
    If Len(CStr(row("Band"))) > 0 Then
        Cov "FLB33"                                          ' a target band: two constant series, dashed, after the data
        stage = "band"
        band = Split(CStr(row("Band")), ";")
        For j = 0 To 1
            data.Cells(top + 1, 2 + count + j).Value = IIf(j = 0, "Target band low", "Target band high")
            data.Range(data.Cells(first, 2 + count + j), data.Cells(last, 2 + count + j)).Value = Val(band(j))
            Set s = ch.SeriesCollection.NewSeries
            s.Name = "=" & SheetName("ChartData") & "!" & data.Cells(top + 1, 2 + count + j).Address
            s.Values = data.Range(data.Cells(first, 2 + count + j), data.Cells(last, 2 + count + j))
            s.XValues = data.Range(data.Cells(first, 1), data.Cells(last, 1))
            s.ChartType = 65                                 ' xlLineMarkers: a line needs two points, one PI shows only its markers
            s.Format.Line.DashStyle = 4                      ' msoLineDash
            s.Format.Line.ForeColor.RGB = RGB(128, 128, 128)
            s.MarkerStyle = BAND_MARKER                      ' after the line format, which would recolour the markers
            s.MarkerSize = 12
            s.MarkerForegroundColor = RGB(128, 128, 128)
            s.MarkerBackgroundColor = RGB(128, 128, 128)
        Next j
    End If
    stage = "title and legend"
    ch.HasTitle = True
    ch.ChartTitle.Text = CStr(row("Title"))
    ch.HasLegend = True
    ch.Legend.Position = -4107                               ' xlLegendPositionBottom
    ch.DisplayBlanksAs = 1                                   ' xlNotPlotted: a figure that is not computable is a gap, never 0
    If Len(CStr(row("AxisFormat"))) > 0 Then Cov "FLB26": ch.Axes(2).TickLabels.NumberFormat = CStr(row("AxisFormat"))
    stage = "note"
    Set rng = data.Range(data.Cells(first, 2), data.Cells(last, 1 + count))
    dash.Cells(CLng(row("AnchorRow")) + CLng(row("Rows")), CLng(row("AnchorColumn"))).Formula2 = _
        Replace(CStr(row("NoteFormula")), "{range}", SheetName("ChartData") & "!" & rng.Address)
    LogEnd "flow sheets: charts: " & CStr(row("Name"))
    Exit Sub
Failed:
    ' The error goes on as it came; the log gets where it stopped, and numbers only (no name, no value of Jira).
    num = Err.Number: desc = Err.Description
    LogLine "WARN", "chart " & CStr(row("Name")) & " stopped at: " & stage & " | " & rowsCount & " rows, " & count & " series, " & _
            teams.Count & " teams, " & periods.Count & " periods, " & pis.Count & " PIs"
    Err.Raise num, "BuildChart", desc
End Sub
