Option Explicit
' What 1. Extract from Jira reads of the configuration of Jira, read-only (AL, 2026-12-07: the buttons Read the Jira configuration and Propose values
' from Jira are gone; the extraction reads what the metrics need):
'   ReadJiraFields     every field of the site (GET field): the field ids that Config lacks (modPropose) and the fields that hold a person (the sheet
'                      Changelog keeps no value for them);
'   ReadLinkTypes      the issue link types (GET issueLinkType): the one that means blocks (modPropose);
'   ReadWorkflowRules  the projects of the tickets with their issue types (GET project/search) and, for a project administrator, the previews of their
'                      workflows (POST workflows/preview): the rows of JiraIssueTypes, JiraWorkflows and JiraTransitions, written with the raw sheets;
'   ReadStatusCatalog  every status of the instance with its Jira category (GET statuses/search): JiraStatusCatalog.
' A reading here only improves what the run knows: a refused or unreadable answer gives nothing, never a stop. The answers stay in this workbook;
' the log gets counts only.

Private Const KEYS_PER_CALL As Long = 50             ' API limit of project/search
Private Const PROJECTS_PER_PAGE As Long = 50
Private Const TYPES_PER_PREVIEW As Long = 25         ' API limit of workflows/preview
Private Const MAX_PAGES As Long = 100
Private Const STATUSES_PER_PAGE As Long = 200        ' API limit of statuses/search

Public Function ProjectSearchUrl(ByVal baseUrl As String, ByVal keys As Collection, ByVal first As Long, _
                                 ByVal startAt As Long) As String
    ' keys(first) to keys(first + 49), with their issue types, one page of 50 projects from startAt. In capitals: JQL ignores the case of
    ' a key, project/search is not said to.
    Cov "JCF01"
    Dim url As String, i As Long, last As Long
    last = first + KEYS_PER_CALL - 1
    If last > keys.Count Then last = keys.Count
    url = baseUrl & "/rest/api/3/project/search?"
    For i = first To last
        url = url & "keys=" & UrlEncode(UCase$(CStr(keys(i)))) & "&"
    Next i
    ProjectSearchUrl = url & "expand=issueTypes&startAt=" & startAt & "&maxResults=" & PROJECTS_PER_PAGE
End Function

Public Function ReadProjects(ByVal cfg As Object, ByVal keys As Collection) As Collection
    ' Every project of keys that Jira knows, with its issue types (offset paging; 50 keys per call at most).
    Cov "JCF02"
    Dim out As New Collection, first As Long, startAt As Long, page As Object, value As Variant, pages As Long
    Dim values As Collection
    For first = 1 To keys.Count Step KEYS_PER_CALL
        startAt = 0
        Do
            pages = pages + 1
            If pages > MAX_PAGES Then
                Cov "JCF03"
                Err.Raise vbObjectError + 621, "ReadProjects", "Jira project/search did not end after " & MAX_PAGES & " pages."
            End If
            Set page = JiraJson(cfg, "GET", ProjectSearchUrl(cfg("BaseUrl"), keys, first, startAt), "", "projects")
            Set values = AsList(JGet(page, "values"))
            For Each value In values
                out.Add value
            Next value
            If IsTrue(JGet(page, "isLast")) Or values.Count = 0 Then Exit Do
            Cov "JCF04"
            startAt = startAt + values.Count
        Loop
    Next first
    Set ReadProjects = out
End Function

Public Function PreviewBody(ByVal projectId As String, ByVal typeIds As Collection, ByVal first As Long) As String
    ' {"projectId": "...", "issueTypeIds": [typeIds(first) .. typeIds(first + 24)]}
    Cov "JCF05"
    Dim body As Object, ids As New Collection, i As Long, last As Long
    last = first + TYPES_PER_PREVIEW - 1
    If last > typeIds.Count Then last = typeIds.Count
    For i = first To last
        ids.Add CStr(typeIds(i))
    Next i
    Set body = CreateObject("Scripting.Dictionary")
    body("projectId") = projectId
    Set body("issueTypeIds") = ids
    PreviewBody = JsonStringify(body)
End Function

Private Function ReadWorkflows(ByVal cfg As Object, ByVal project As Variant, ByVal workflowOf As Object, ByVal seen As Object, _
                               ByVal flowRows As Collection, ByVal moveRows As Collection) As Boolean
    ' The workflows of the issue types of one project (25 issue types per call). False when the account may not read them.
    Dim typeIds As New Collection, t As Variant, first As Long, resp As Object
    For Each t In AsList(JGet(project, "issueTypes"))
        typeIds.Add CStr(JGet(t, "id") & "")
    Next t
    ReadWorkflows = True
    For first = 1 To typeIds.Count Step TYPES_PER_PREVIEW
        Set resp = HttpRequest(cfg, "POST", cfg("BaseUrl") & "/rest/api/3/workflows/preview", _
                               PreviewBody(CStr(JGet(project, "id") & ""), typeIds, first))
        If IsNotAllowed(resp("Status")) Then Cov "JCF06": ReadWorkflows = False: Exit Function
        CheckStatus resp, "workflows"
        RequireJson resp, "workflows"
        AddWorkflowRows JsonParse(resp("Text")), workflowOf, seen, flowRows, moveRows
    Next first
End Function

Public Function IsNotAllowed(ByVal status As Long) As Boolean
    ' The preview answers 401 (not 403) when the account lacks the right; 404 when it sees no workflow of the project.
    ' The projects call worked with the same account just before, so this is a missing right, not a wrong token.
    IsNotAllowed = (status = 401 Or status = 403 Or status = 404)
End Function

Public Sub AddWorkflowRows(ByVal answer As Object, ByVal workflowOf As Object, ByVal seen As Object, _
                           ByVal flowRows As Collection, ByVal moveRows As Collection)
    ' One preview answer: issue type id -> workflow name (queryContext) and, for a workflow not met yet (by its id, else
    ' its name), its rows. Two project-scoped workflows with the same name are both written: the clash stays visible.
    ' A statusReference is valid only inside its answer: it is turned into a status name here.
    Cov "JCF07"
    Dim names As Object, cats As Object, s As Variant, wf As Variant, ctx As Variant, t As Variant, name As String, id As String
    Set names = CreateObject("Scripting.Dictionary")
    Set cats = CreateObject("Scripting.Dictionary")
    For Each s In AsList(JGet(answer, "statuses"))
        names(CStr(JGet(s, "statusReference") & "")) = CStr(JGet(s, "name") & "")
        cats(CStr(JGet(s, "statusReference") & "")) = CStr(JGet(s, "statusCategory") & "")
    Next s
    For Each wf In AsList(JGet(answer, "workflows"))
        name = CStr(JGet(wf, "name") & "")
        id = CStr(JGet(wf, "id") & "")
        If Len(id) = 0 Then id = name
        For Each ctx In AsList(JGet(wf, "queryContext"))
            For Each t In AsList(JGet(ctx, "issueTypes"))
                workflowOf(CStr(t)) = name
            Next t
        Next ctx
        If seen.Exists(id) Then
            Cov "JCF08"                                     ' a workflow shared by several projects is written once
        Else
            seen(id) = True
            AddOneWorkflow wf, name, names, cats, flowRows, moveRows
        End If
    Next wf
End Sub

Private Sub AddOneWorkflow(ByVal wf As Variant, ByVal name As String, ByVal names As Object, ByVal cats As Object, _
                           ByVal flowRows As Collection, ByVal moveRows As Collection)
    ' JiraWorkflows: Workflow | Status | Category (proposed) | IsStart (1 on the first status in progress from the creation status: the start by
    ' default) | IsEnd (1 on every Done status: the end by default) | IsFree (1 when a GLOBAL transition leads to it: reachable from any status) |
    ' JiraCategory | Initial (1 for the status of creation) | Project (added at the write).
    ' JiraTransitions: one row per link of a DIRECTED transition: Workflow | From | To | JiraTransition | TransitionId | Scope |
    ' Project (added at the write). GLOBAL transitions make a status IsFree, the INITIAL one marks the status of creation.
    Dim free As Object, initial As String, t As Variant, link As Variant, s As Variant, ref As String, edges As New Collection, byName As Object, start As String
    Set free = CreateObject("Scripting.Dictionary")
    Set byName = CreateObject("Scripting.Dictionary")
    For Each t In AsList(JGet(wf, "transitions"))
        ref = CStr(JGet(t, "toStatusReference") & "")
        Select Case UCase$(CStr(JGet(t, "type") & ""))
            Case "GLOBAL"
                Cov "JCF09": free(ref) = True
            Case "INITIAL"
                Cov "JCF10": initial = ref
            Case "DIRECTED"
                For Each link In AsList(JGet(t, "links"))
                    Cov "JCF11"
                    moveRows.Add Array(name, NameOf(names, CStr(JGet(link, "fromStatusReference") & "")), NameOf(names, ref), _
                                       CStr(JGet(t, "name") & ""), CStr(JGet(t, "id") & ""), "DIRECTED")
                    edges.Add Array(NameOf(names, CStr(JGet(link, "fromStatusReference") & "")), NameOf(names, ref))
                Next link
        End Select
    Next t
    For Each s In AsList(JGet(wf, "statuses"))
        ref = CStr(JGet(s, "statusReference") & "")
        byName(NameOf(names, ref)) = ValueOf(cats, ref)
    Next s
    If Len(initial) > 0 Then start = FirstInProgress(NameOf(names, initial), edges, byName)      ' the start: the first status in progress from the creation
    For Each s In AsList(JGet(wf, "statuses"))
        ref = CStr(JGet(s, "statusReference") & "")
        flowRows.Add Array(name, NameOf(names, ref), ProposedCategory(ValueOf(cats, ref)), IIf(Len(start) > 0 And NameOf(names, ref) = start, 1, ""), _
                           IIf(JiraCategoryName(ValueOf(cats, ref)) = "Done", 1, ""), _
                           IIf(free.Exists(ref), 1, 0), ValueOf(cats, ref), IIf(Len(initial) > 0 And ref = initial, 1, ""))
    Next s
End Sub

Private Function NameOf(ByVal names As Object, ByVal ref As String) As String
    ' The status name of a reference; the reference itself when the answer does not list it (shown, not hidden).
    If names.Exists(ref) Then NameOf = names(ref) Else Cov "JCF12": NameOf = ref
End Function

Private Function ValueOf(ByVal dict As Object, ByVal key As String) As String
    If dict.Exists(key) Then ValueOf = dict(key)
End Function

Public Function ProposedCategory(ByVal jiraCategory As String) As String
    ' Jira has three status categories, the workbook five: to do -> Backlog; done -> Done (Removed is a human choice);
    ' in progress -> empty (Active or Wait is a human choice). Both enums: new / indeterminate / done (statuses call) and
    ' TODO / IN_PROGRESS / DONE (preview).
    Select Case UCase$(TrimWhite(jiraCategory))
        Case "TODO", "NEW": Cov "JCF13": ProposedCategory = "Backlog"
        Case "DONE": Cov "JCF14": ProposedCategory = "Done"
        Case Else: Cov "JCF15": ProposedCategory = ""
    End Select
End Function

Public Sub AddIssueTypeRows(ByVal project As Variant, ByVal workflowOf As Object, ByVal rows As Collection)
    ' JiraIssueTypes: Project | IssueType | Workflow (empty when it could not be read) | Subtask | HierarchyLevel | ProjectStyle
    Cov "JCF16"
    Dim t As Variant, id As String, workflow As String
    For Each t In AsList(JGet(project, "issueTypes"))
        id = CStr(JGet(t, "id") & "")
        workflow = ""
        If workflowOf.Exists(id) Then workflow = workflowOf(id)
        rows.Add Array(CStr(JGet(project, "key") & ""), CStr(JGet(t, "name") & ""), workflow, YesNo(JGet(t, "subtask")), _
                       JGet(t, "hierarchyLevel"), CStr(JGet(project, "style") & ""))
    Next t
End Sub

Public Sub AddProjectOf(ByVal projectKey As String, ByVal workflowOf As Object, ByVal projectsOf As Object)
    ' projectsOf: workflow name -> "KEY1, KEY2", the projects whose issue types follow that workflow (a workflow shared by
    ' several projects is written once in JiraWorkflows and JiraTransitions: this column tells who uses it).
    Cov "JCF18"
    Dim id As Variant, name As String
    For Each id In workflowOf.Keys
        name = CStr(workflowOf(id))
        If Not projectsOf.Exists(name) Then
            projectsOf(name) = projectKey
        ElseIf InStr(", " & projectsOf(name) & ",", ", " & projectKey & ",") = 0 Then
            Cov "JCF19": projectsOf(name) = projectsOf(name) & ", " & projectKey
        End If
    Next id
End Sub

Public Function WithProjects(ByVal rows As Collection, ByVal projectsOf As Object) As Collection
    ' Each row (the workflow name first) with the projects of that workflow added as its last cell.
    Cov "JCF20"
    Dim out As New Collection, row As Variant, extended() As Variant, i As Long, n As Long, name As String
    For Each row In rows
        n = UBound(row) - LBound(row) + 1
        ReDim extended(0 To n)
        For i = 0 To n - 1
            extended(i) = row(LBound(row) + i)
        Next i
        name = CStr(row(LBound(row)))
        If projectsOf.Exists(name) Then extended(n) = projectsOf(name)
        out.Add extended
    Next row
    Set WithProjects = out
End Function

Private Function YesNo(ByVal value As Variant) As String
    If IsTrue(value) Then YesNo = "Yes" Else YesNo = "No"
End Function

Public Function ReadWorkflowRules(ByVal cfg As Object, ByVal keys As Collection, ByVal withWorkflows As Boolean, ByVal starts As Object, _
                                  ByVal frees As Object, ByRef typeRows As Collection, ByRef flowRows As Collection, ByRef moveRows As Collection, _
                                  Optional ByRef failCode As String = "") As Long
    ' The projects of keys with their issue types and, withWorkflows (IsUserProjectAdmin: the previews need the project administrator right), the
    ' previews of their workflows, and from them the statuses that start a workflow (the first in progress from the creation
    ' status) and those that are free, added to starts / frees. typeRows, flowRows and moveRows get the rows of the sheets JiraIssueTypes, JiraWorkflows and
    ' JiraTransitions (the workflow of each issue type, the moves for the check DC28, the creation status for the order of the chart Cycle time by status):
    ' the extraction writes them with the raw sheets (WriteWorkflowSheets), never before.
    ' It only improves what the run knows, so it never raises: a project or a workflow that cannot be read (no administrator right, an answer that is not
    ' JSON) gives nothing. It returns the number of projects whose workflows Jira refused (no project administrator right), -1 when the reading failed
    ' (failCode: the support code of that error, never its text, which may hold the URL): the caller logs it (J2D-JIRA-030), because a workflow without a
    ' start status makes Flow Time, Flow Efficiency and Flow Load not computable.
    Cov "JCF29"
    Dim projects As Collection, project As Variant, workflowOf As Object, seen As Object, flows As New Collection, moves As New Collection, row As Variant
    Dim types As New Collection, projectsOf As Object, refused As Long
    Set typeRows = New Collection: Set flowRows = New Collection: Set moveRows = New Collection
    On Error GoTo Failed
    Set projects = ReadProjects(cfg, keys)
    Set seen = CreateObject("Scripting.Dictionary")
    Set projectsOf = CreateObject("Scripting.Dictionary")
    If Not withWorkflows Then Cov "JCF33"                               ' not a project administrator: the issue types of the projects only
    For Each project In projects
        Set workflowOf = CreateObject("Scripting.Dictionary")
        If withWorkflows Then
            If Not ReadWorkflows(cfg, project, workflowOf, seen, flows, moves) Then Cov "JCF32": refused = refused + 1
        End If
        AddProjectOf CStr(JGet(project, "key") & ""), workflowOf, projectsOf
        AddIssueTypeRows project, workflowOf, types
    Next project
    For Each row In flows
        If Val(CStr(row(3) & "")) = 1 Then starts(CStr(row(1))) = True
        If Val(CStr(row(5) & "")) = 1 Then frees(CStr(row(1))) = True
    Next row
    Set typeRows = types
    If flows.Count > 0 Then Cov "JCF31": Set flowRows = WithProjects(flows, projectsOf): Set moveRows = WithProjects(moves, projectsOf)
    ReadWorkflowRules = refused
    Exit Function
Failed:
    Cov "JCF30"
    failCode = ErrorCode(Err.Number, Err.Description)                    ' before Err.Clear: the cause for the support (an HTTP status, the network...)
    ReadWorkflowRules = -1
    Resume KeepTypes
KeepTypes:
    On Error Resume Next                                                 ' never raises
    If Not projects Is Nothing Then                                      ' a workflow failed, the projects were read: their issue types stay, without
        Cov "JCF34"                                                      ' workflows (the roles of the types do not need them; Python: read_project_types)
        Set types = New Collection
        For Each project In projects
            AddIssueTypeRows project, CreateObject("Scripting.Dictionary"), types
        Next project
        Set typeRows = types
    End If
End Function

Public Function ReadStatusCatalog(ByVal cfg As Object) As Collection
    ' Id | Status | JiraCategory: every status of the instance, not only those of the workflows read (GET statuses/search, paged), so that a status of a
    ' workflow that is no longer used still has a category. It only improves what the workbook knows, so it never stops the run: an answer that is not 200
    ' (no right, a server error) or not readable ends the reading with what was got.
    Cov "JCF25"
    Dim out As New Collection, resp As Object, page As Object, values As Collection, s As Variant, startAt As Long, pages As Long, cat As String
    Set ReadStatusCatalog = out
    Do
        pages = pages + 1
        If pages > MAX_PAGES Then Exit Do
        Set resp = HttpRequest(cfg, "GET", cfg("BaseUrl") & "/rest/api/3/statuses/search?startAt=" & startAt & "&maxResults=" & STATUSES_PER_PAGE)
        If resp("Status") <> 200 Then Cov "JCF26": Exit Do
        Set page = Nothing
        On Error Resume Next
        Set page = JsonParse(resp("Text"))
        On Error GoTo 0
        If page Is Nothing Then Cov "JCF27": Exit Do
        Set values = AsList(JGet(page, "values"))
        For Each s In values
            cat = ""
            On Error Resume Next
            cat = CStr(JGet(s, "statusCategory") & "")                    ' the enum TODO, IN_PROGRESS, DONE
            If Len(cat) = 0 Then cat = CStr(JPath(s, "statusCategory.key") & "")
            On Error GoTo 0
            If Len(CStr(JGet(s, "name") & "")) > 0 Then out.Add Array(CStr(JGet(s, "id") & ""), CStr(JGet(s, "name") & ""), cat)
        Next s
        If IsTrue(JGet(page, "isLast")) Or values.Count = 0 Then Exit Do
        startAt = startAt + values.Count
    Loop
End Function

Public Sub WriteStatusCatalog(ByVal wb As Object, ByVal rows As Collection, Optional ByVal evenEmpty As Boolean = False)
    ' The proposal sheet JiraStatusCatalog (the active sheet stays shown). Nothing is written when the call gave no status: the sheet of a
    ' previous reading stays; but the extraction writes it always (evenEmpty): 2. Compute the metrics must read the catalog the extraction used.
    Dim shown As Object
    If rows.Count = 0 And Not evenEmpty Then Cov "JCF28": Exit Sub
    On Error Resume Next
    Set shown = wb.ActiveSheet
    On Error GoTo 0
    WriteProposal wb, "JiraStatusCatalog", Array("Id", "Status", "JiraCategory"), rows
    On Error Resume Next
    If Not shown Is Nothing Then shown.Activate
    Err.Clear
End Sub

Public Function ReadJiraFields(ByVal cfg As Object) As Collection
    ' Id | Name | Detail (the custom field type, else the system field) | IsUser (the field holds a person: schema.type or schema.items = user, such as
    ' assignee, reporter, a custom people picker): every field of the site (GET field). It only improves what the run knows, so it never stops it: an
    ' answer that is not 200 or not readable gives none, and the fixed list of modFlow (assignee, reporter, creator) still applies to the Changelog.
    Cov "JCF21"
    Dim out As New Collection, resp As Object, f As Variant, detail As String, isUser As Boolean
    Set ReadJiraFields = out
    Set resp = HttpRequest(cfg, "GET", cfg("BaseUrl") & "/rest/api/3/field")
    If resp("Status") <> 200 Then Cov "JCF22": Exit Function
    On Error Resume Next
    For Each f In AsList(JsonParse(resp("Text")))
        detail = "": isUser = False                                     ' under Resume Next a failed read must not keep the previous field's value
        detail = CStr(JPath(f, "schema.custom") & "")
        If Len(detail) = 0 Then detail = CStr(JPath(f, "schema.system") & "")
        isUser = (CStr(JPath(f, "schema.type") & "") = "user" Or CStr(JPath(f, "schema.items") & "") = "user")
        If Len(CStr(JGet(f, "id") & "")) > 0 Then out.Add Array(CStr(JGet(f, "id") & ""), CStr(JGet(f, "name") & ""), detail, isUser)
    Next f
    On Error GoTo 0
End Function

Public Function UserFieldIds(ByVal fields As Collection) As Object
    ' The ids of the fields of ReadJiraFields that hold a person: the sheet Changelog keeps no value for them (a name is personal data).
    Dim out As Object, f As Variant
    Set out = CreateObject("Scripting.Dictionary")
    For Each f In fields
        If f(3) Then out(CStr(f(0))) = True
    Next f
    Set UserFieldIds = out
End Function

Public Function ReadLinkTypes(ByVal cfg As Object) As Collection
    ' Name | Inward | Outward: the issue link types of the site (GET issueLinkType). It only improves a default, so it never stops the
    ' extraction: an answer that is not 200 (no right, a server error) or not readable gives none.
    Cov "JCF23"
    Dim out As New Collection, resp As Object, t As Variant
    Set ReadLinkTypes = out
    Set resp = HttpRequest(cfg, "GET", cfg("BaseUrl") & "/rest/api/3/issueLinkType")
    If resp("Status") <> 200 Then Cov "JCF24": Exit Function
    On Error Resume Next
    For Each t In AsList(JGet(JsonParse(resp("Text")), "issueLinkTypes"))
        If Len(CStr(JGet(t, "name") & "")) > 0 Then out.Add Array(CStr(JGet(t, "name") & ""), CStr(JGet(t, "inward") & ""), CStr(JGet(t, "outward") & ""))
    Next t
    On Error GoTo 0
End Function

Private Function JiraJson(ByVal cfg As Object, ByVal method As String, ByVal url As String, ByVal body As String, _
                          ByVal what As String) As Object
    Dim resp As Object
    Set resp = HttpRequest(cfg, method, url, body)
    CheckStatus resp, what
    RequireJson resp, what
    Set JiraJson = JsonParse(resp("Text"))
End Function

Public Sub WriteWorkflowSheets(ByVal wb As Object, ByVal typeRows As Collection, ByVal flowRows As Collection, ByVal moveRows As Collection)
    ' The three sheets about workflows (ReadWorkflowRules); the sheet shown before stays shown.
    Dim shown As Object
    On Error Resume Next
    Set shown = wb.ActiveSheet
    On Error GoTo 0
    WriteProposal wb, "JiraIssueTypes", Array("Project", "IssueType", "Workflow", "Subtask", "HierarchyLevel", "ProjectStyle"), typeRows
    WriteProposal wb, "JiraWorkflows", Array("Workflow", "Status", "Category", "IsStart", "IsEnd", "IsFree", "JiraCategory", "Initial", "Project"), flowRows
    WriteProposal wb, "JiraTransitions", Array("Workflow", "From", "To", "JiraTransition", "TransitionId", "Scope", "Project"), moveRows
    On Error Resume Next
    If Not shown Is Nothing Then shown.Activate
    Err.Clear
End Sub

Private Sub WriteProposal(ByVal wb As Object, ByVal name As String, ByVal headers As Variant, ByVal rows As Collection)
    Dim ws As Object
    If SheetExists(wb, name) Then
        Set ws = wb.Worksheets(SheetName(name))
    Else
        Cov "JCF17"
        Set ws = wb.Worksheets.Add(, wb.Worksheets(wb.Worksheets.Count))
        ws.Name = SheetName(name)
    End If
    WriteTable ws, headers, rows
End Sub
