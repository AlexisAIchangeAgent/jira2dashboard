Option Explicit
' Extraction of the flow data: Jira -> the raw sheets Issues, StatusIntervals and IssueLinks (docs section 2.1).
' VBA writes raw tables only; every figure (ItemFlow, DailyLoad, Metrics, DataChecks) is an Excel formula that reads them.

' The extraction is a job of small steps (one page of the search, one chunk of changelogs, a batch of issue rows, one
' workflow of intervals, then the writing of the raw sheets):
' ExtractFlowDataTo runs them one after the other; the button of the Dashboard (modActions) runs one per Application.OnTime
' slice, so that the progress bar moves, Excel stays usable and the user can cancel between two steps.
Private Const XL_CALC_MANUAL As Long = -4135                  ' xlCalculationManual
Private mCfg As Object, mJql As String, mWorkType As String, mAsOf As Date, mClear As Boolean, mSettings As Object
Private mWsWorkflows As Object, mWsIssues As Object, mWsIntervals As Object, mWsLinks As Object
Private mFeatures As Object                                       ' the types of the Role Feature (modParams.FeatureTypeSet, and the roles from Jira)
Private mWsChangelog As Object, mChangelog As Collection         ' the sheet Changelog and its rows (every changelog item)
Private mUserFields As Object                                     ' the ids of the fields that hold a person (their changes keep no value)
Private mIssues As Collection, mNames As Object, mToken As String, mPage As Long
Private mKeys As Collection, mIdToKey As Object, mRaw As Collection, mNextChunk As Long
Private mPhase As Long                  ' 0 no job, 1 search, 2 changelogs, 3 issue rows, 4 intervals, 5 write
Private mRows As Collection, mLinks As Collection, mChanges As Collection, mMoved As Object, mIntervals As Collection
Private mRules As Collection                                     ' the status rules of the run (modParams.EffectiveRules), written to the sheet StatusRules
Private mCatalogRows As Collection                               ' the status catalog of Jira, written to JiraStatusCatalog with the raw sheets
Private mPiChanges As Collection                                  ' the changes of the PI field (Config.PIField), from the changelogs
Private mIds As Variant, mBlocksType As String, mRowNext As Long, mWfNext As Long
Private mJiraFields As Collection                                ' every field of Jira (modJiraConfig.ReadJiraFields), read before the first page
Private mProposals As Collection                                 ' the Config values that Jira gives (modPropose.ConfigProposals), written at phase 5
Private mTypeRows As Collection, mFlowRows As Collection, mMoveRows As Collection   ' JiraIssueTypes, JiraWorkflows, JiraTransitions: written at phase 5
Private mLastProposed As Long                                    ' the cells of Config the last extraction wrote (the status of the button says it)
Private mTypeProposals As Collection                             ' the issue types the sheet IssueTypes lacks, with their role (TypeRoleProposals): phase 5
Private mLastTypes As Long                                       ' the rows of IssueTypes the last extraction added (the status of the button says it)
Private mLastPis As Long                                         ' the rows of PIs the last extraction added (the PIs of the Features, no dates)
Public gRowBatch As Long                ' issues per step of phase 3 (0: ROW_BATCH); a test sets a small one
Private Const ROW_BATCH As Long = 100   ' about 20 ms per batch on the development machine: a step stays short
' The mandatory parameters the extraction needs (AL, 2026-11-22: the other ones are checked by 2. Compute the metrics, so that a client can extract first
' and fill the PIs afterwards). The Filter is the whole JQL (AL, 2026-12-06). BlocksLinkType is no longer one (AL, 2026-12-07): Jira gives it.
Private Const EXTRACT_PARAMETERS As String = "BaseUrl,Email,ApiToken,Filter"

Private Sub ExtractParameters(ByRef cfg As Object, ByRef jql As String, ByRef settings As Object, ByRef asOf As Date)
    Dim wsConfig As Object, typed As Variant
    Set wsConfig = ThisWorkbook.Worksheets(SheetName("Config"))
    RequireMandatory wsConfig, EXTRACT_PARAMETERS    ' first: an empty value the extraction needs would fail a request; the inputs of
                                                     ' the metrics (the modes) are checked by 2. Compute the metrics
    Set cfg = JiraConfigFromSheet(wsConfig)
    jql = ExtractionJql(wsConfig)
    Set settings = FieldSettings(wsConfig)
    typed = AsOfTyped(wsConfig)                      ' its check (604) before the call
    RequireLogin cfg                                 ' last, after the checks that need no call: a wrong account would read 0 tickets and
                                                     ' clear the previous results (Jira Cloud answers it as an unknown visitor)
    asOf = ExtractionAsOf(typed, JiraClock())
End Sub

Public Function ExtractionAsOf(ByVal typed As Variant, ByVal clock As Variant) As Date
    ' The AsOf of an extraction (AL, 2026-11-29): the one typed in Config, else the clock of Jira (the Date header of its answer to myself), named
    ' in the log. Error 609 when AsOf is empty and Jira sent no date that can be read. The raw sheets keep it (KeepAsOf) for the buttons 2 and 3.
    If Not IsEmpty(typed) Then Cov "MEX25": ExtractionAsOf = typed: Exit Function
    If IsEmpty(clock) Then
        Cov "MEX26"
        Err.Raise vbObjectError + 609, "ExtractionAsOf", "AsOf is empty in the sheet " & SheetName("Config") & " and the answer of Jira has no Date " & _
                  "header that can be read (a proxy that drops it?): type AsOf in the sheet " & SheetName("Config") & ", a UTC date and time such as 2026-11-03 18:00"
    End If
    Cov "MEX27"
    LogLine "INFO", "AsOf " & Format$(clock, "yyyy-mm-dd hh\:nn\:ss") & " UTC from the clock of Jira (Config empty)"
    ExtractionAsOf = clock
End Function

Public Sub ExtractFlowData()
    ' Everything comes from the workbook: Config (connection, proxy, Filter, field ids, FeatureTypes, AsOf), Workflows.
    Dim cfg As Object, jql As String, settings As Object, asOf As Date
    ExtractParameters cfg, jql, settings, asOf
    ExtractFlowDataTo cfg, jql, ConfigValue(ThisWorkbook.Worksheets(SheetName("Config")), "WorkTypeField"), _
                      asOf, ThisWorkbook.Worksheets(SheetName("Workflows")), SheetNamed("Issues"), SheetNamed("StatusIntervals"), True, settings, _
                      SheetNamed("IssueLinks"), SheetNamed("Changelog")
End Sub

Public Sub ExtractFlowDataStart()
    ' Starts the same extraction as a job: call ExtractJobStep until it returns True.
    Dim cfg As Object, jql As String, settings As Object, asOf As Date
    ExtractParameters cfg, jql, settings, asOf
    ExtractJobStart cfg, jql, ConfigValue(ThisWorkbook.Worksheets(SheetName("Config")), "WorkTypeField"), _
                    asOf, ThisWorkbook.Worksheets(SheetName("Workflows")), SheetNamed("Issues"), SheetNamed("StatusIntervals"), True, settings, _
                    SheetNamed("IssueLinks"), SheetNamed("Changelog")
End Sub

Private Function SheetNamed(ByVal name As String) As Object
    ' The sheet, created at the end of the workbook if it is not there yet.
    Dim ws As Object
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name = SheetName(name) Then Set SheetNamed = ws: Exit Function
    Next ws
    Set SheetNamed = ThisWorkbook.Worksheets.Add(, ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    SheetNamed.Name = SheetName(name)
End Function

Private Function FieldParameters() As Variant
    FieldParameters = Array("StoryPointsField", "BusinessValueField", "PIField", "TeamField", "SprintField", _
                            "TargetStartField", "TargetEndField")
End Function

Public Function FieldSettings(ByVal wsConfig As Object) As Object
    ' The Jira fields of the data checks and the link type that means "blocks", read from Config (empty = not asked).
    Dim out As Object, nm As Variant
    Set out = CreateObject("Scripting.Dictionary")
    For Each nm In FieldParameters()
        out(CStr(nm)) = ConfigValue(wsConfig, CStr(nm))
    Next nm
    out("BlocksLinkType") = ConfigValue(wsConfig, "BlocksLinkType")
    Set FieldSettings = out
End Function

Private Function Setting(ByVal settings As Object, ByVal name As String) As String
    If settings Is Nothing Then Exit Function
    If settings.Exists(name) Then Setting = CStr(settings(name))
End Function

Private Function WorkTypeOf(ByVal fields As Variant, ByVal fieldId As String) As Variant
    ' The work type (TypeCategorie). A select field comes as an object {"value": "..."}; empty if not set.
    Cov "MEX02"
    Dim v As Variant
    If Len(fieldId) = 0 Then Exit Function
    JSet v, JPath(fields, fieldId)
    If IsObject(v) Then Cov "MEX03": JSet v, JGet(v, "value")
    If Not IsNull(v) Then WorkTypeOf = v
End Function

Private Function FieldValue(ByVal fields As Variant, ByVal fieldId As String) As Variant
    ' The raw value of a field by its id; Empty when no id is configured or the field is missing or null.
    Dim v As Variant
    If Len(fieldId) = 0 Then Exit Function
    JSet v, JPath(fields, fieldId)
    If IsObject(v) Then Set FieldValue = v: Exit Function          ' a team or a sprint list is an object: needs Set
    If Not IsNull(v) Then FieldValue = v
End Function

Private Function TextOf(ByVal v As Variant) As Variant
    ' A text field, or an object (Team: {"name": ...} or a select {"value": ...}): the text, else Empty.
    Cov "MEX04"
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If IsObject(v) Then
        TextOf = JGet(v, "name")
        If IsEmpty(TextOf) Or IsNull(TextOf) Then TextOf = JGet(v, "value")
        If IsNull(TextOf) Then TextOf = Empty
        Exit Function
    End If
    Select Case VarType(v)
        Case vbDouble, vbSingle, vbCurrency, vbLong, vbInteger: TextOf = Trim$(Str$(v))     ' a dot, whatever the language of the PC
        Case vbBoolean: TextOf = IIf(v, "true", "false")
        Case Else: TextOf = CStr(v)
    End Select
End Function

Private Function NumberOf(ByVal v As Variant) As Variant
    ' A number field: Jira sends a JSON number. A text is accepted only as plain digits with a dot (never read with the
    ' decimal separator of the PC); a Boolean is not a number.
    If IsEmpty(v) Or IsObject(v) Or IsNull(v) Then Exit Function
    Select Case VarType(v)
        Case vbBoolean
        Case vbString
            If Len(Trim$(v)) > 0 Then
                If Not Trim$(v) Like "*[!0-9.+-]*" Then NumberOf = Val(v)
            End If
        Case Else
            If IsNumeric(v) Then NumberOf = CDbl(v)
    End Select
End Function

Private Function DateOf(ByVal v As Variant) As Variant
    If IsEmpty(v) Or IsObject(v) Then Exit Function
    DateOf = ParseJiraDate(CStr(v))
End Function

Private Function VersionsOf(ByVal fields As Variant) As Variant
    ' Names of the fix versions, joined; Empty when there is none.
    Dim v As Variant, out As String
    For Each v In AsList(JGet(fields, "fixVersions"))
        If Len(out) > 0 Then out = out & ", "
        out = out & CStr(JGet(v, "name") & "")
    Next v
    If Len(out) > 0 Then VersionsOf = out
End Function

Private Function SprintRank(ByVal state As String) As Long
    Select Case state
        Case "active": SprintRank = 3
        Case "future": SprintRank = 2
        Case "closed": SprintRank = 1
    End Select
End Function

Private Function SprintInfo(ByVal sprints As Variant) As Variant
    ' Array(state, start, end, count). The sprint that counts is the active one, else a future one, else the last closed
    ' one; `count` is the number of sprints in the field. With no sprint: Array(Empty, Empty, Empty, 0).
    Cov "MEX05"
    Dim sp As Variant, best As Variant, rank As Long, bestRank As Long, n As Long, state As String
    best = Array(Empty, Empty, Empty, 0)
    If IsEmpty(sprints) Then SprintInfo = best: Exit Function
    For Each sp In AsList(sprints)
        n = n + 1
        state = CStr(JGet(sp, "state") & "")
        rank = SprintRank(state)
        If rank > 0 And rank >= bestRank Then
            bestRank = rank
            best = Array(state, ParseJiraDate(JGet(sp, "startDate")), ParseJiraDate(JGet(sp, "endDate")), 0)
        End If
    Next sp
    best(3) = n
    SprintInfo = best
End Function

Public Function ExtractFields(ByVal workTypeField As String, Optional ByVal settings As Object = Nothing) As String
    ' The Jira fields the extraction reads: the rest (comments, descriptions, attachments) is not downloaded.
    Dim out As String, nm As Variant
    out = "key,project,issuetype,created,status,parent,resolutiondate,fixVersions,issuelinks"
    If Len(workTypeField) > 0 Then out = out & "," & workTypeField
    For Each nm In FieldParameters()
        If Len(Setting(settings, CStr(nm))) > 0 Then out = out & "," & Setting(settings, CStr(nm))
    Next nm
    ExtractFields = out
End Function

Private Function KeyChangesOf(ByVal moved As Object, ByVal key As String) As Long
    If moved.Exists(key) Then KeyChangesOf = moved(key)
End Function

Private Function IssueRowOf(ByVal issue As Variant, ByVal workTypeField As String, ByVal ids As Variant, _
                          ByVal moved As Object) As Variant
    ' One row of the sheet Issues (the columns are those of FlowFormulas, table Issues). `ids`: the field ids of
    ' RowFieldIds. `fields` is read once and every lookup starts from it: an issue has some thirty lookups.
    Dim sprint As Variant, key As Variant, fields As Variant
    JSet fields, JGet(issue, "fields")
    key = JGet(issue, "key")
    sprint = SprintInfo(FieldValue(fields, CStr(ids(0))))
    IssueRowOf = Array(key, JGet(issue, "id"), JPath(fields, "project.key"), _
                     JPath(fields, "issuetype.name"), WorkTypeOf(fields, workTypeField), _
                     ParseJiraDate(JPath(fields, "created")), JPath(fields, "status.name"), _
                     TextOf(JPath(fields, "parent.key")), TextOf(JPath(fields, "status.statusCategory.key")), _
                     ParseJiraDate(JPath(fields, "resolutiondate")), VersionsOf(fields), _
                     NumberOf(FieldValue(fields, CStr(ids(1)))), _
                     TextOf(FieldValue(fields, CStr(ids(2)))), _
                     NumberOf(FieldValue(fields, CStr(ids(3)))), _
                     TextOf(FieldValue(fields, CStr(ids(4)))), _
                     sprint(0), sprint(1), sprint(2), sprint(3), _
                     DateOf(FieldValue(fields, CStr(ids(5)))), _
                     DateOf(FieldValue(fields, CStr(ids(6)))), _
                     KeyChangesOf(moved, CStr(key)))
End Function

Private Function RowFieldIds(ByVal settings As Object) As Variant
    ' The field ids IssueRowOf reads, in its order, fetched once per job (not once per issue).
    RowFieldIds = Array(Setting(settings, "SprintField"), Setting(settings, "StoryPointsField"), Setting(settings, "PIField"), _
                        Setting(settings, "BusinessValueField"), Setting(settings, "TeamField"), _
                        Setting(settings, "TargetStartField"), Setting(settings, "TargetEndField"))
End Function

Private Sub AddBlockLinks(ByVal links As Collection, ByVal issue As Variant, ByVal linkType As String)
    ' One row (blocker, blocked) for every link of the type "blocks" that starts at this issue (outward side only: the
    ' other end of the same link shows it as inward, so each link is counted once).
    Cov "MEX06"
    Dim link As Variant, other As Variant
    If Len(linkType) = 0 Then Exit Sub
    For Each link In AsList(JPath(issue, "fields.issuelinks"))
        If CStr(JPath(link, "type.name") & "") = linkType Then
            other = JPath(link, "outwardIssue.key")
            If Not IsEmpty(other) And Not IsNull(other) Then links.Add Array(JGet(issue, "key"), other)
        End If
    Next link
End Sub

Public Sub ExtractFlowDataTo(ByVal cfg As Object, ByVal jql As String, ByVal workTypeField As String, _
                             ByVal asOf As Date, ByVal wsWorkflows As Object, _
                             ByVal wsIssues As Object, ByVal wsIntervals As Object, _
                             Optional ByVal clearDerived As Boolean = False, _
                             Optional ByVal settings As Object = Nothing, Optional ByVal wsLinks As Object = Nothing, _
                             Optional ByVal wsChangelog As Object = Nothing)
    ' clearDerived: after everything was read from Jira, and only then, empty the sheets of an earlier run (a failed
    ' extraction therefore leaves the previous results as they were).
    ' settings: the field ids of the data checks (see FieldSettings); wsLinks: where the "blocks" links go.
    ' Issues: Key | Id | Project | Type | WorkType | CreatedUtc | Status | Parent | StatusCategory | ResolvedUtc | FixVersions |
    '   StoryPoints | PI | BV | TeamValue | SprintState | SprintStart | SprintEnd | SprintCount | TargetStart | TargetEnd | KeyChanges.
    ' StatusIntervals: Key | Workflow | Seq | Status | Category | EnteredUtc | LeftUtc | DurationDays | IsOpen | ChangeId | Check.
    ' IssueLinks: Blocker | Blocked.
    ' A ticket of a type of Config.FeatureTypes follows the Feature workflow, any other ticket the Team workflow (AL, 2026-12-06: no sheet Projects).
    Cov "MEX01"
    ExtractJobStart cfg, jql, workTypeField, asOf, wsWorkflows, wsIssues, wsIntervals, clearDerived, settings, wsLinks, wsChangelog
    Do While Not ExtractJobStep()
    Loop
End Sub

Public Sub ExtractJobStart(ByVal cfg As Object, ByVal jql As String, ByVal workTypeField As String, _
                           ByVal asOf As Date, ByVal wsWorkflows As Object, _
                           ByVal wsIssues As Object, ByVal wsIntervals As Object, _
                           Optional ByVal clearDerived As Boolean = False, _
                           Optional ByVal settings As Object = Nothing, Optional ByVal wsLinks As Object = Nothing, _
                           Optional ByVal wsChangelog As Object = Nothing)
    Cov "MEX07"
    Set mCfg = cfg: mJql = jql: mWorkType = workTypeField: mAsOf = asOf: mClear = clearDerived: Set mSettings = settings
    Set mWsWorkflows = wsWorkflows: Set mWsIssues = wsIssues: Set mFeatures = FeatureTypeSet(ThisWorkbook)
    Set mWsIntervals = wsIntervals: Set mWsLinks = wsLinks: Set mWsChangelog = wsChangelog: Set mChangelog = Nothing: Set mUserFields = Nothing
    Set mIssues = New Collection: Set mNames = CreateObject("Scripting.Dictionary"): mToken = "": mPage = 0
    Set mKeys = Nothing: Set mIdToKey = Nothing: Set mRaw = New Collection: mNextChunk = 1: ResetDateKey
    Set mRows = Nothing: Set mLinks = Nothing: Set mChanges = Nothing: Set mMoved = Nothing: Set mIntervals = Nothing: Set mPiChanges = Nothing
    Set mRules = Nothing: Set mJiraFields = Nothing: Set mProposals = Nothing: Set mTypeRows = Nothing: Set mFlowRows = Nothing: Set mMoveRows = Nothing
    mRowNext = 1: mWfNext = 0: mLastProposed = 0: mLastTypes = 0: mLastPis = 0: Set mTypeProposals = Nothing
    mPhase = 1
End Sub

Public Function ExtractJobStep() As Boolean
    ' One step of the job; True when the raw sheets are written. A step that fails leaves the job unusable: start a new one.
    ' Nothing is written to the sheets before the last step (phase 5), so a job dropped before it leaves the old results.
    Dim isLast As Boolean, issue As Variant
    Select Case mPhase
        Case 1                                                       ' the fields of Jira, then one page of the search a step
            If mJiraFields Is Nothing Then ConfigFromJira: Exit Function    ' a step of its own (a site may have hundreds of fields), before the first page:
                                                                            ' the search asks for the fields by their ids
            LogBegin "search page " & (mPage + 1)
            mToken = JiraSearchPage(mCfg, mJql, mToken, mIssues, mNames, ExtractFields(mWorkType, mSettings), "", isLast)
            mPage = mPage + 1
            LogEnd "search page " & mPage & ": " & mIssues.Count & " issues"
            If Not isLast And mPage >= MAX_SEARCH_PAGES Then Err.Raise vbObjectError + 601, "ExtractJobStep", "Jira search did not end after " & MAX_SEARCH_PAGES & " pages: narrow the extraction with the Filter of the sheet " & _
                                                                       SheetName("Config") & "."
            If isLast Then
                Set mKeys = New Collection: Set mIdToKey = CreateObject("Scripting.Dictionary")
                For Each issue In mIssues
                    mKeys.Add JGet(issue, "key")
                    mIdToKey(CStr(JGet(issue, "id"))) = JGet(issue, "key")
                Next issue
                mPhase = 2
            End If
        Case 2                                                       ' one chunk of changelogs
            Cov "MEX08"
            If mUserFields Is Nothing Then Cov "MEX15": Set mUserFields = UserFieldIds(mJiraFields)    ' which fields hold a person (no call)
            LogBegin "changelogs from issue " & mNextChunk & " of " & mKeys.Count
            If mNextChunk <= mKeys.Count Then mNextChunk = JiraChangelogChunk(mCfg, mKeys, mNextChunk, mRaw)
            LogEnd "changelogs: " & mRaw.Count & " items"
            If mNextChunk > mKeys.Count Then mPhase = 3
        Case 3                                                       ' the rows of the sheet Issues, one batch of issues
            Cov "MEX10"
            If mRows Is Nothing Then RowsInit
            RowsBatch
            If mRowNext > mIssues.Count Then mPhase = 4: ReleasePages    ' the rows are built: the parsed pages are not read again
        Case 4                                                       ' the intervals of one workflow (Feature, then Team)
            Cov "MEX11"
            IntervalsStep
            If mWfNext > 1 Then mPhase = 5: Set mChanges = Nothing: Set mMoved = Nothing
        Case 5                                                       ' the only step that writes: clear, then the three sheets
            Cov "MEX12"
            WriteRawSheets
            ExtractJobAbort                                          ' the pages and the changelogs are no longer needed
            ExtractJobStep = True
        Case Else
            ExtractJobStep = True
    End Select
End Function

Public Function ExtractJobFraction() As Double
    ' How far the job is, 0 to 1. The search has no known size: its share (30 %) fills as pages arrive.
    Cov "MEX09"
    Select Case mPhase
        Case 1: ExtractJobFraction = 0.3 * mPage / (mPage + 4)
        Case 2: ExtractJobFraction = 0.3 + 0.6 * (mNextChunk - 1) / IIf(mKeys.Count = 0, 1, mKeys.Count)
        Case 3: ExtractJobFraction = 0.9 + 0.006 * (mRowNext - 1) / IIf(mIssues.Count = 0, 1, mIssues.Count)
        Case 4: ExtractJobFraction = 0.906 + 0.006 * mWfNext
        Case 5: ExtractJobFraction = 0.918
        Case Else: ExtractJobFraction = 1
    End Select
End Function

Public Function ExtractJobLabel() As String
    Select Case mPhase
        Case 1: If mPage = 0 Then ExtractJobLabel = "Reading Jira: the fields" Else ExtractJobLabel = "Reading Jira: " & mIssues.Count & " issues (page " & mPage & ")"
        Case 2: ExtractJobLabel = "Reading the changelogs: " & (mNextChunk - 1) & " / " & mKeys.Count & " issues"
        Case 3: ExtractJobLabel = "Preparing the issues: " & (mRowNext - 1) & " / " & mIssues.Count
        Case 4: ExtractJobLabel = "Computing the status intervals..."
        Case 5: ExtractJobLabel = "Writing the raw sheets..."
        Case Else: ExtractJobLabel = "Extraction finished."
    End Select
End Function

Public Sub ExtractJobAbort()
    ' Forgets the job (finished, cancelled or failed): nothing was written to the sheets before the last step. Releases the
    ' parsed pages and changelogs, and the connection (it holds the Authorization header).
    mPhase = 0
    Set mIssues = Nothing: Set mKeys = Nothing: Set mRaw = Nothing: Set mIdToKey = Nothing: Set mNames = Nothing
    Set mRows = Nothing: Set mLinks = Nothing: Set mChanges = Nothing: Set mMoved = Nothing: Set mIntervals = Nothing: Set mPiChanges = Nothing
    Set mRules = Nothing: Set mCatalogRows = Nothing: Set mJiraFields = Nothing: Set mProposals = Nothing
    Set mTypeRows = Nothing: Set mFlowRows = Nothing: Set mMoveRows = Nothing
    Set mCfg = Nothing: Set mSettings = Nothing: Set mChangelog = Nothing: Set mWsChangelog = Nothing: Set mUserFields = Nothing
    Set mWsWorkflows = Nothing: Set mWsIssues = Nothing: Set mWsIntervals = Nothing: Set mWsLinks = Nothing: Set mFeatures = Nothing
End Sub

Private Sub ConfigFromJira()
    ' Once, before the first page of the search (AL, 2026-12-07: 1. Extract from Jira does what the button Propose values from Jira did): every field of
    ' Jira (the people of the Changelog, the field ids) and, for the extraction of the workbook (mClear), the values of Config that Jira gives where the
    ' person typed nothing (modPropose.ConfigProposals): this run uses them at once, and they are written with the raw sheets (phase 5), so a cancel or an
    ' error leaves Config as it was. A test that gives its own settings (mClear False) keeps them.
    Cov "MEX29"
    Dim p As Variant
    LogBegin "Jira fields and link types"
    Set mJiraFields = ReadJiraFields(mCfg)
    Set mProposals = New Collection
    If mClear And SheetExists(ThisWorkbook, "Config") Then
        Set mProposals = ConfigProposals(ThisWorkbook.Worksheets(SheetName("Config")), mJiraFields, ReadLinkTypes(mCfg))
        If mSettings Is Nothing Then Set mSettings = CreateObject("Scripting.Dictionary")
        For Each p In mProposals
            If Len(CStr(p(1))) > 0 Then
                If CStr(p(0)) = "WorkTypeField" Then mWorkType = CStr(p(1)) Else mSettings(CStr(p(0))) = CStr(p(1))
            End If
        Next p
    End If
    LogEnd "Jira fields and link types: " & mJiraFields.Count & " fields, " & mProposals.Count & " cells of " & SheetName("Config") & " from Jira"
End Sub

Public Function LastConfigProposals() As Long
    ' The cells of Config that the last extraction wrote from Jira (yellow, to confirm): the status of the button names them.
    LastConfigProposals = mLastProposed
End Function

Public Function LastTypeProposals() As Long
    ' The rows of IssueTypes that the last extraction added from Jira (a role in yellow, to confirm): the status of the button names them.
    LastTypeProposals = mLastTypes
End Function

Public Function LastPiNames() As Long
    ' The rows of PIs that the last extraction added (the PIs of the Features, without dates): the status of the button names them.
    LastPiNames = mLastPis
End Function

Private Sub RowsInit()
    ' Start of phase 3: the status changes and the key changes of all the issues (pure computing on the changelogs).
    Dim skipped As Long, shapes As String, wire As Variant, w As Long
    Set mRows = New Collection: Set mLinks = New Collection: mRowNext = 1
    LogBegin "raw sheets: status changes"
    Set mChanges = StatusChangesFromChangelog(mRaw, mIdToKey, skipped, shapes)
    Set mMoved = KeyChangeCounts(mRaw, mIdToKey)
    Set mPiChanges = PiChangesFromChangelog(mRaw, mIdToKey, Setting(mSettings, "PIField"))     ' the history of the PI field
    LogEnd "raw sheets: status changes: " & mChanges.Count
    LogSkippedDates skipped, shapes                                    ' J2D-DATA-003, only when some were left out
    Set mChangelog = ChangelogRows(mRaw, mIdToKey, mUserFields)                      ' the sheet Changelog: every item, texts cut
    wire = Split(WireTypesLines(mIssues, mRaw, RowFieldIds(mSettings), mWorkType), vbLf)   ' what Jira really sent, by JSON type
    For w = 0 To UBound(wire)
        LogLine "INFO", CStr(wire(w))
    Next w
    Set mRaw = New Collection                                          ' the parsed items are not read again: free them before the write
    mIds = RowFieldIds(mSettings)
    mBlocksType = Setting(mSettings, "BlocksLinkType")
End Sub

Private Sub ReleasePages()
    ' The memory of a long run is what a 32-bit Excel runs out of ("Out of memory", error 7, at the write of the sheets): free what
    ' the next steps do not read. The count of issues is the only thing the label of phase 3 asked of them.
    Set mIssues = New Collection: Set mKeys = Nothing: Set mIdToKey = Nothing: Set mNames = Nothing
End Sub

Private Sub RowsBatch()
    ' The rows of the sheet Issues (and the "blocks" links) for the next batch of issues.
    Dim last As Long, i As Long, batch As Long, issue As Variant
    batch = gRowBatch
    If batch < 1 Then Cov "MEX13": batch = ROW_BATCH
    last = mRowNext + batch - 1
    If last > mIssues.Count Then last = mIssues.Count
    LogBegin "raw sheets: issues " & mRowNext & " to " & last
    For i = mRowNext To last
        JSet issue, mIssues(i)
        mRows.Add IssueRowOf(issue, mWorkType, mIds, mMoved)
        AddBlockLinks mLinks, issue, mBlocksType
    Next i
    LogEnd "raw sheets: issues " & mRowNext & " to " & last
    mRowNext = last + 1
End Sub

Private Sub IntervalsStep()
    ' The intervals of one workflow: a ticket of a type of FeatureTypes follows the Feature workflow, any other the Team workflow. It
    ' reads the rows of phase 3 (key, type, creation date, status), not the JSON again.
    Dim wf As String, info As Object, row As Variant, mine As Collection, ch As Variant, iv As Variant
    If mIntervals Is Nothing Then Set mIntervals = New Collection
    If mRules Is Nothing Then RulesInit                              ' once, before the first step of the log below: the steps never overlap
    wf = IIf(mWfNext = 0, "Feature", "Team")
    LogBegin "raw sheets: intervals " & wf
    Set info = CreateObject("Scripting.Dictionary")
    For Each row In mRows
        If KindOfType(CStr(row(3) & ""), mFeatures) = wf Then info(row(0)) = Array(row(5), row(6))
    Next row
    Set mine = New Collection
    For Each ch In mChanges
        If info.Exists(ch(0)) Then mine.Add ch
    Next ch
    For Each iv In BuildStatusIntervals(info, mine, mAsOf, RuleCategories(mRules, wf))
        mIntervals.Add Array(iv(0), wf, iv(1), iv(2), iv(3), iv(4), iv(5), iv(6), iv(7), iv(8), iv(9))
    Next iv
    LogEnd "raw sheets: intervals " & wf & ": " & mIntervals.Count
    mWfNext = mWfNext + 1
End Sub

Private Sub RulesInit()
    ' The status rules of the run (flow/status_rules.py): what Jira says (the catalog of every status of the instance, the category Jira gives the current
    ' status of each ticket, the free statuses of the workflows of the projects of the tickets) under the exceptions of the sheet Workflows and the start
    ' statuses of Config. A status that no source knows stays Unclassified. The workflows are read at every extraction by a project administrator (AL,
    ' 2026-12-07: no other button reads Jira; the Jira workflow of each ticket, the check DC28, the order of the chart Cycle time by status), and written
    ' with the raw sheets (phase 5); without them, the free statuses of the sheet JiraWorkflows an earlier extraction kept.
    Cov "MEX16"
    Dim catalog As Object, current As Object, starts As Object, frees As Object, row As Variant, jw As Object, refused As Long, admin As Boolean
    Dim kinds As Object, failCode As String, catalogRows As Collection, names As Object, startLists As Object
    LogBegin "status rules"
    Set catalog = CreateObject("Scripting.Dictionary"): Set names = CreateObject("Scripting.Dictionary")
    Set catalogRows = ReadStatusCatalog(mCfg)
    For Each row In catalogRows
        catalog(CStr(row(1))) = CStr(row(2))
        If Len(CStr(row(0))) > 0 Then names(CStr(row(0))) = CStr(row(1))
    Next row
    Set mChanges = StatusNamesNow(mChanges, names)                      ' a renamed status of the changelog by its name now: before the intervals
    Set mCatalogRows = catalogRows                                      ' written with the raw sheets (phase 5): 2. Compute reads THIS catalog
    Set current = CreateObject("Scripting.Dictionary")
    For Each row In mRows
        If Len(CStr(row(6) & "")) > 0 And Len(CStr(row(8) & "")) > 0 Then current(CStr(row(6))) = CStr(row(8))
    Next row
    Set starts = CreateObject("Scripting.Dictionary"): Set frees = CreateObject("Scripting.Dictionary")
    Set mTypeRows = New Collection: Set mFlowRows = New Collection: Set mMoveRows = New Collection
    admin = True
    If SheetExists(ThisWorkbook, "Config") Then admin = IsYes(ConfigValue(ThisWorkbook.Worksheets(SheetName("Config")), "IsUserProjectAdmin", "True"))
    If admin Then
        Cov "MEX17"
    Else
        Cov "MEX19"
        LogLine "INFO", "workflows of Jira not read: IsUserProjectAdmin is False (they need the project administrator right)"
    End If
    refused = ReadWorkflowRules(mCfg, RowProjects(mRows), admin, starts, frees, mTypeRows, mFlowRows, mMoveRows, failCode)   ' the projects in any case
    If refused <> 0 And admin Then                                   ' a non-administrator asks for no workflow: nothing to warn
        Cov "MEX18"
        LogLine "WARN", "J2D-JIRA-030 | the workflows of Jira could not be read (" & IIf(refused > 0, refused & " project(s) refused", failCode) & _
                        "): the check DC28 reads the sheet " & SheetName("Transitions") & " only (the start of the flow does not need them)"
    End If
    TypesFromJira
    If mFlowRows.Count = 0 And SheetExists(ThisWorkbook, "JiraWorkflows") Then     ' none read now: the free statuses an earlier extraction kept
        Set jw = ThisWorkbook.Worksheets(SheetName("JiraWorkflows"))
        Set frees = FlaggedStatuses(jw, "IsFree")
    End If
    Set startLists = Nothing
    If SheetExists(ThisWorkbook, "Config") Then Set startLists = StartStatuses(ThisWorkbook.Worksheets(SheetName("Config")))
    Set mRules = EffectiveRules(Array("Feature", "Team"), catalog, current, frees, WorkflowExceptions(mWsWorkflows), startLists)
    Set kinds = CreateObject("Scripting.Dictionary")                    ' the kinds that have tickets: only they need a start status
    For Each row In mRows
        kinds(KindOfType(CStr(row(3) & ""), mFeatures)) = True
    Next row
    LogRules mRules, kinds
    LogEnd "status rules: " & mRules.Count & " rules, " & catalog.Count & " statuses in the catalog"
End Sub

Private Sub TypesFromJira()
    ' The issue types of the projects of the tickets that the sheet IssueTypes lacks, with their proposed role (AL, 2026-12-07), for the workbook
    ' extraction only (mClear): the run uses their roles at once (mFeatures: the intervals, the kinds), phase 5 writes them. Python:
    ' standalone/__main__.types_from_jira (the same log line).
    Dim p As Variant
    Set mTypeProposals = New Collection
    If mClear And SheetExists(ThisWorkbook, "IssueTypes") Then Set mTypeProposals = TypeRoleProposals(ThisWorkbook, mTypeRows)   ' only what phase 5 writes
    LogLine "INFO", "issue types from Jira: " & mTypeRows.Count & " types, " & mTypeProposals.Count & " rows of " & SheetName("IssueTypes") & " from Jira"
    Set mFeatures = FeatureTypeSet(ThisWorkbook)
    For Each p In mTypeProposals
        If CStr(p(1)) = "Feature" Then Cov "MEX32": mFeatures(TrimWhite(Replace(CStr(p(0)), ChrW(160), " "))) = True   ' as IssueTypeRows reads it
    Next p
End Sub

Public Function RowProjects(ByVal rows As Collection) As Collection
    ' The distinct projects of the tickets read (the rows of the sheet Issues: column 3), in the order of the search: the projects whose workflows are
    ' read (AL, 2026-12-06: no sheet Projects). Python: standalone/__main__.project_keys.
    Dim out As New Collection, seen As Object, row As Variant, key As String
    Set seen = CreateObject("Scripting.Dictionary")
    For Each row In rows
        key = CStr(row(2) & "")
        If Len(key) > 0 And Not seen.Exists(key) Then Cov "MEX28": seen(key) = True: out.Add key
    Next row
    Set RowProjects = out
End Function

Private Sub LogRules(ByVal rules As Collection, ByVal kinds As Object)
    ' What the rules hold (INFO) and the warnings when a metric cannot be computed from them (WARN J2D-FLOW-010 / 011).
    Dim w As Variant
    LogLine "INFO", RuleCountsLine(rules, Array("Feature", "Team"))
    For Each w In RuleWarnings(rules, Array("Feature", "Team"), kinds)
        LogLine "WARN", CStr(w)
    Next w
End Sub

Public Sub RefreshRules(ByVal wb As Object)
    ' Button 2. Compute the metrics (AL, 2026-11-22): the status rules made again from what the extraction kept of Jira (the sheets JiraStatusCatalog and
    ' JiraWorkflows, the current status of each ticket in Issues) under the exceptions of the sheet Workflows and the start statuses of Config, then the columns of StatusIntervals that
    ' follow from them and from the parameters (RefreshIntervals). A change of Workflows, of FeatureTypes or of AsOf takes effect without reading
    ' Jira again. The same rules as RulesInit gives at the extraction: the scenarios compute right after extracting and compare with the reference.
    Cov "MEX20"
    Dim catalog As Object, current As Object, frees As Object, rules As Collection, kinds As Object, kindOf As Object, features As Object
    Dim data As Variant, n As Long, r As Long, cS As Long, cC As Long, cK As Long, cT As Long, key As String
    Dim asOf As Double
    asOf = CDbl(AsOfFromConfig(wb.Worksheets(SheetName("Config"))))      ' every input read before the first write (error 604 changes nothing)
    LogBegin "status rules"
    Set catalog = CreateObject("Scripting.Dictionary"): Set current = CreateObject("Scripting.Dictionary")
    Set kinds = CreateObject("Scripting.Dictionary"): Set kindOf = CreateObject("Scripting.Dictionary")
    data = SheetData(wb, "JiraStatusCatalog", n)
    If n > 0 Then
        cS = DataColumn(data, "Status"): cC = DataColumn(data, "JiraCategory")
        If cS > 0 And cC > 0 Then
            For r = 2 To n + 1
                If Len(CStr(data(r, cS) & "")) > 0 Then catalog(CStr(data(r, cS))) = CStr(data(r, cC) & "")
            Next r
        End If
    End If
    Set features = FeatureTypeSet(wb)
    data = SheetData(wb, "Issues", n)
    If n > 0 Then
        cK = DataColumn(data, "Key"): cT = DataColumn(data, "Type"): cS = DataColumn(data, "Status"): cC = DataColumn(data, "StatusCategory")
        If cK > 0 And cT > 0 And cS > 0 And cC > 0 Then
            For r = 2 To n + 1
                key = CStr(data(r, cK) & "")
                If Len(key) > 0 Then                                        ' the one blank row of an empty table is no ticket
                    If Len(CStr(data(r, cS) & "")) > 0 And Len(CStr(data(r, cC) & "")) > 0 Then current(CStr(data(r, cS))) = CStr(data(r, cC))
                    kindOf(key) = KindOfType(CStr(data(r, cT) & ""), features)
                    kinds(kindOf(key)) = True
                End If
            Next r
        End If
    End If
    If SheetExists(wb, "JiraWorkflows") Then
        Set frees = FlaggedStatuses(wb.Worksheets(SheetName("JiraWorkflows")), "IsFree")
    Else
        Set frees = CreateObject("Scripting.Dictionary")
    End If
    Set rules = EffectiveRules(Array("Feature", "Team"), catalog, current, frees, WorkflowExceptions(wb.Worksheets(SheetName("Workflows"))), _
                               StartStatuses(wb.Worksheets(SheetName("Config"))))
    LogRules rules, kinds
    WriteTable wb.Worksheets(SheetName("StatusRules")), Array("Workflow", "Status", "Category", "IsStart", "IsEnd", "IsFree", "Source", "JiraWorkflows"), _
               RulesWithJiraWorkflows(wb, rules)
    LogEnd "status rules: " & rules.Count & " rules, " & catalog.Count & " statuses in the catalog"
    RefreshIntervals wb, rules, kindOf, asOf
End Sub

Private Sub RefreshIntervals(ByVal wb As Object, ByVal rules As Collection, ByVal kindOf As Object, ByVal asOf As Double)
    ' The columns of StatusIntervals that follow from the rules and the parameters, rewritten in place (one read, one write per column): Workflow (the
    ' kind of the type of the ticket: FeatureTypes), Category (the rules of that workflow; Unclassified when no rule knows the status) and DurationDays
    ' of the open intervals (up to AsOf). The category only labels a row: no row is added, merged or cut.
    Dim ws As Object, data As Variant, n As Long, r As Long, cK As Long, cW As Long, cS As Long, cC As Long, cE As Long, cD As Long, cO As Long
    Dim catF As Object, catT As Object, cats As Object, wf As String, key As String, status As String, isOpen As Boolean
    Dim wfCol() As Variant, catCol() As Variant, durCol() As Variant
    LogBegin "status intervals: workflow, category, open durations"
    data = SheetData(wb, "StatusIntervals", n)
    If n > 0 Then
        cK = DataColumn(data, "Key"): cW = DataColumn(data, "Workflow"): cS = DataColumn(data, "Status"): cC = DataColumn(data, "Category")
        cE = DataColumn(data, "EnteredUtc"): cD = DataColumn(data, "DurationDays"): cO = DataColumn(data, "IsOpen")
    End If
    If n > 0 And cK > 0 And cW > 0 And cS > 0 And cC > 0 And cE > 0 And cD > 0 And cO > 0 Then
        Set catF = RuleCategories(rules, "Feature"): Set catT = RuleCategories(rules, "Team")
        ReDim wfCol(1 To n, 1 To 1): ReDim catCol(1 To n, 1 To 1): ReDim durCol(1 To n, 1 To 1)
        For r = 1 To n
            key = CStr(data(r + 1, cK) & "")
            wfCol(r, 1) = data(r + 1, cW): catCol(r, 1) = data(r + 1, cC): durCol(r, 1) = data(r + 1, cD)
            If Len(key) > 0 Then                                            ' the one blank row of an empty table stays blank
                If kindOf.Exists(key) Then
                    wf = CStr(kindOf(key))
                Else
                    Cov "MEX23"
                    wf = CStr(data(r + 1, cW) & "")                         ' a ticket that Issues lacks keeps its workflow
                End If
                If wf = "Feature" Then Set cats = catF Else Set cats = catT
                status = CStr(data(r + 1, cS) & "")
                wfCol(r, 1) = SafeCell(wf)                                   ' text kept as text, as the extraction writes it (WriteTable)
                status = StatusKey(status)                                  ' the rules are keyed by the key of the status
                If cats.Exists(status) Then catCol(r, 1) = SafeCell(CStr(cats(status))) Else Cov "MEX22": catCol(r, 1) = "Unclassified"
                If VarType(data(r + 1, cO)) = vbBoolean Then isOpen = data(r + 1, cO) Else isOpen = (UCase$(CStr(data(r + 1, cO) & "")) = "TRUE")
                If isOpen Then Cov "MEX21": durCol(r, 1) = asOf - CDbl(data(r + 1, cE))      ' an unreadable date is Empty, 0: as modFlow.DaysBetween
            End If
        Next r
        Set ws = wb.Worksheets(SheetName("StatusIntervals"))
        ws.Range(ws.Cells(2, cW), ws.Cells(n + 1, cW)).Value = wfCol
        ws.Range(ws.Cells(2, cC), ws.Cells(n + 1, cC)).Value = catCol
        ws.Range(ws.Cells(2, cD), ws.Cells(n + 1, cD)).Value = durCol
    End If
    LogEnd "status intervals: " & n & " rows"
End Sub

Private Function SheetData(ByVal wb As Object, ByVal name As String, ByRef n As Long) As Variant
    ' The cells of a sheet from A1 (row 1 = its headers) in one read, a table or a plain range; n = the rows under the headers (0: none, no data).
    Dim ws As Object, last As Long, lastCol As Long
    n = 0
    If Not SheetExists(wb, name) Then Exit Function
    Set ws = wb.Worksheets(SheetName(name))
    last = ws.Cells(ws.Rows.Count, 1).End(-4162).Row                    ' xlUp: the first column is the key, filled on every row
    lastCol = ws.Cells(1, ws.Columns.Count).End(-4159).Column            ' xlToLeft
    If last < 2 Or lastCol < 2 Then Exit Function
    n = last - 1
    SheetData = ws.Range(ws.Cells(1, 1), ws.Cells(last, lastCol)).Value
End Function

Private Function RulesWithJiraWorkflows(ByVal wb As Object, ByVal rules As Collection) As Collection
    ' The rules with a last item, JiraWorkflows: the Jira workflows of the kind of the rule that hold its status (JiraWorkflowNames). Empty when the
    ' workflows of Jira were not read. The sheet Workflows keeps the kinds Feature and Team (AL, 2026-11-24): this column shows the real names.
    Dim names As Object, out As New Collection, rule As Variant, types As Variant, flows As Variant, nT As Long, nW As Long, key As String, shown As String
    types = SheetData(wb, "JiraIssueTypes", nT)
    flows = SheetData(wb, "JiraWorkflows", nW)
    Set names = JiraWorkflowNames(types, nT, flows, nW, FeatureTypeSet(wb))
    For Each rule In rules
        key = CStr(rule(0)) & "|" & CStr(rule(1))
        shown = ""
        If names.Exists(key) Then shown = CStr(names(key))
        out.Add Array(rule(0), rule(1), rule(2), rule(3), rule(4), rule(5), rule(6), shown)
    Next rule
    Set RulesWithJiraWorkflows = out
End Function

Public Function JiraWorkflowNames(ByVal types As Variant, ByVal nT As Long, ByVal flows As Variant, ByVal nW As Long, ByVal features As Object) As Object
    ' kind|status -> the Jira workflows of that kind that hold the status, joined by ", " in the order of the rows of JiraWorkflows (flows: its cells
    ' with the headers in row 1, nW rows): a workflow is of kind Feature when a type of FeatureTypes (features: FeatureTypeSet) follows it in
    ' JiraIssueTypes (types, nT rows), Team when another type does. flow/jira_workflows.jira_workflow_names is the Python twin.
    Dim kinds As Object, out As Object, r As Long, cP As Long, cW As Long, cS As Long, wf As String, kind As Variant, key As String
    Set kinds = CreateObject("Scripting.Dictionary"): Set out = CreateObject("Scripting.Dictionary")
    Set JiraWorkflowNames = out
    If nT = 0 Or nW = 0 Then Exit Function
    cP = DataColumn(types, "IssueType"): cW = DataColumn(types, "Workflow")
    If cP = 0 Or cW = 0 Then Exit Function
    For r = 2 To nT + 1
        wf = CStr(types(r, cW) & "")
        If Len(wf) > 0 Then kinds(wf & "|" & KindOfType(CStr(types(r, cP) & ""), features)) = True
    Next r
    cW = DataColumn(flows, "Workflow"): cS = DataColumn(flows, "Status")
    If cW = 0 Or cS = 0 Then Exit Function
    For r = 2 To nW + 1
        wf = CStr(flows(r, cW) & "")
        For Each kind In Array("Feature", "Team")
            If kinds.Exists(wf & "|" & kind) Then
                key = kind & "|" & CStr(flows(r, cS) & "")
                If Not out.Exists(key) Then
                    out(key) = wf
                ElseIf InStr(", " & out(key) & ", ", ", " & wf & ", ") = 0 Then
                    Cov "MEX24": out(key) = out(key) & ", " & wf
                End If
            End If
        Next kind
    Next r
End Function

Private Function DataColumn(ByVal data As Variant, ByVal header As String) As Long
    ' The column of a header in row 1 of a block of SheetData; 0 when missing.
    Dim c As Long
    For c = 1 To UBound(data, 2)
        If StrComp(CStr(data(1, c) & ""), header, vbTextCompare) = 0 Then DataColumn = c: Exit Function
    Next c
End Function

Private Function PiRows() As Collection
    ' The stretches of the PI field of every issue (flow/pi_history.py): its creation date and current PI from the rows of Issues, its
    ' changes from the changelog. Computed once, at the write.
    Dim info As Object, row As Variant
    Set info = CreateObject("Scripting.Dictionary")
    For Each row In mRows
        info(row(0)) = Array(row(5), row(12))
    Next row
    Set PiRows = PiIntervalRows(info, mPiChanges)
    Set mPiChanges = Nothing
End Function

Private Function FeaturePiNames(ByVal stretches As Collection) As Collection
    ' The PIs that the Features (type in mFeatures, with the roles proposed by this run) carry now (Issues), then those of their PI history (the
    ' stretches of PIIntervals: Key, PI, ...), in the order of the tickets. Python: standalone/config_from_jira.feature_pis.
    Dim out As New Collection, typeByKey As Object, row As Variant
    Set typeByKey = CreateObject("Scripting.Dictionary")
    For Each row In mRows
        typeByKey(CStr(row(0))) = CStr(row(3) & "")
        If mFeatures.Exists(CStr(row(3) & "")) And Len(CStr(row(12) & "")) > 0 Then out.Add CStr(row(12))
    Next row
    For Each row In stretches
        If typeByKey.Exists(CStr(row(0))) Then
            If mFeatures.Exists(typeByKey(CStr(row(0)))) And Len(CStr(row(1) & "")) > 0 Then Cov "MEX35": out.Add CStr(row(1))
        End If
    Next row
    Set FeaturePiNames = out
End Function

Private Sub WriteRawSheets()
    ' The clearing of the old sheets and the writing of the new ones, without flicker and without a recalculation per change.
    Dim calcMode As Long, screen As Boolean, num As Long, desc As String
    calcMode = Application.Calculation
    screen = Application.ScreenUpdating
    On Error GoTo Failed                                              ' from here Failed gives both back
    Application.ScreenUpdating = False
    Application.Calculation = XL_CALC_MANUAL
    WriteRawSheetsCore
    Application.Calculation = calcMode
    Application.ScreenUpdating = screen
    Exit Sub
Failed:
    num = Err.Number: desc = Err.Description
    Application.Calculation = calcMode
    Application.ScreenUpdating = screen
    Err.Raise num, "WriteRawSheets", desc
End Sub

Private Sub WriteRawSheetsCore()
    ' One step of the log per thing done (they never overlap): the clearing, then each table with its number of rows.
    If mClear Then
        LogBegin "raw sheets: clear the old results"
        ClearFlowSheets ThisWorkbook
        LogEnd "raw sheets: clear the old results"
        If Not mProposals Is Nothing Then                                   ' the values of Config that Jira gave (ConfigFromJira), once the old results are gone
            If mProposals.Count > 0 And SheetExists(ThisWorkbook, "Config") Then
                Cov "MEX30"
                LogBegin "values from Jira in " & SheetName("Config") & ": " & mProposals.Count
                WriteConfigProposals ThisWorkbook.Worksheets(SheetName("Config")), mProposals
                mLastProposed = mProposals.Count
                LogEnd "values from Jira in " & SheetName("Config")
            End If
        End If
        If Not mTypeProposals Is Nothing Then                               ' the issue types Jira gave (TypesFromJira): before the Jira workflows,
            If mTypeProposals.Count > 0 And SheetExists(ThisWorkbook, "IssueTypes") Then          ' whose StatusRules read the roles
                Cov "MEX33"
                LogBegin "issue types from Jira in " & SheetName("IssueTypes") & ": " & mTypeProposals.Count
                mLastTypes = WriteTypeRoles(ThisWorkbook.Worksheets(SheetName("IssueTypes")), mTypeProposals)
                LogEnd "issue types from Jira in " & SheetName("IssueTypes")
            End If
        End If
    End If
    If Not mFlowRows Is Nothing Then                                        ' before StatusRules: RulesWithJiraWorkflows reads these sheets
        If mFlowRows.Count > 0 Then
            Cov "MEX31"
            LogBegin "raw sheets: write the Jira workflows " & mFlowRows.Count
            WriteWorkflowSheets ThisWorkbook, mTypeRows, mFlowRows, mMoveRows
            LogEnd "raw sheets: write the Jira workflows"
        End If
    End If
    Dim piStretches As Collection
    LogBegin "raw sheets: PI intervals"
    Set piStretches = PiRows()                                              ' before mRows is freed: it holds the creation date and the PI
    LogEnd "raw sheets: PI intervals: " & piStretches.Count
    If mClear And SheetExists(ThisWorkbook, "PIs") Then                    ' the PIs of the Features the sheet lacks, without dates (AL, 2026-12-07)
        Dim piNames As Collection
        Set piNames = PiNameProposals(ThisWorkbook.Worksheets(SheetName("PIs")), FeaturePiNames(piStretches))
        LogLine "INFO", "PIs of the Features without a row of " & SheetName("PIs") & ": " & piNames.Count
        If piNames.Count > 0 Then
            Cov "MEX34"
            LogBegin "PIs of the Features in " & SheetName("PIs") & ": " & piNames.Count
            mLastPis = WritePiNames(ThisWorkbook.Worksheets(SheetName("PIs")), piNames)
            LogEnd "PIs of the Features in " & SheetName("PIs")
        End If
    End If
    LogBegin "raw sheets: write Issues " & mRows.Count
    WriteTable mWsIssues, Array("Key", "Id", "Project", "Type", "WorkType", "CreatedUtc", "Status", "Parent", "StatusCategory", _
                                "ResolvedUtc", "FixVersions", "StoryPoints", "PI", "BV", "TeamValue", "SprintState", _
                                "SprintStart", "SprintEnd", "SprintCount", "TargetStart", "TargetEnd", "KeyChanges"), mRows
    Set mRows = Nothing                                               ' each table is freed once written: the next copy needs the room
    LogEnd "raw sheets: write Issues"
    LogBegin "raw sheets: write StatusIntervals " & mIntervals.Count
    WriteTable mWsIntervals, Array("Key", "Workflow", "Seq", "Status", "Category", "EnteredUtc", "LeftUtc", _
                                   "DurationDays", "IsOpen", "ChangeId", "Check"), mIntervals
    Set mIntervals = Nothing
    LogEnd "raw sheets: write StatusIntervals"
    LogBegin "raw sheets: write StatusRules " & mRules.Count
    WriteTable SheetNamed("StatusRules"), Array("Workflow", "Status", "Category", "IsStart", "IsEnd", "IsFree", "Source", "JiraWorkflows"), _
               RulesWithJiraWorkflows(ThisWorkbook, mRules)
    Set mRules = Nothing
    If Not mCatalogRows Is Nothing Then WriteStatusCatalog ThisWorkbook, mCatalogRows, True: Set mCatalogRows = Nothing     ' always, even empty
    LogEnd "raw sheets: write StatusRules"
    LogBegin "raw sheets: write PIIntervals " & piStretches.Count
    WriteTable SheetNamed("PIIntervals"), PiIntervalsHeader(), piStretches
    LogEnd "raw sheets: write PIIntervals"
    If Not mWsLinks Is Nothing Then
        LogBegin "raw sheets: write IssueLinks " & mLinks.Count
        WriteTable mWsLinks, Array("Blocker", "Blocked"), mLinks
        LogEnd "raw sheets: write IssueLinks"
    End If
    If Not mWsChangelog Is Nothing And Not mChangelog Is Nothing Then
        Cov "MEX14"
        LogBegin "raw sheets: write Changelog " & mChangelog.Count
        WriteTable mWsChangelog, ChangelogHeader(), mChangelog
        Set mChangelog = Nothing
        LogEnd "raw sheets: write Changelog"
    End If
    KeepAsOf ThisWorkbook, mAsOf                                            ' with the raw sheets it dates: AsOfUtc and 2. Compute read it while AsOf stays empty
End Sub
