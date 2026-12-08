Option Explicit
' The values of Config that 1. Extract from Jira takes from Jira itself (AL, 2026-12-07: the buttons Propose values from Jira and Read the Jira
' configuration are gone, one button reads Jira). The extraction decides them in memory, before its first search page (the search asks for the
' fields by their ids), and writes them with the raw sheets (modExtract, phase 5: WriteConfigProposals), only where the person typed nothing:
'   the field ids     (Sprint, Team, Story Points, Target start and end, PI, Business Value, Work type category) where the Value is empty: the one
'                     Jira field that fits, by the type of the custom field, else by its name. Two fields that fit: no value, the note of the cell
'                     names them and the person chooses;
'   BlocksLinkType    where the Value is empty or still the delivered default (the column Example): the one link type whose outward text is
'                     "blocks". Two of them, or none: nothing.
' And the roles of the issue types (TypeRoleProposals, AL 2026-12-07: the sheet IssueTypes replaces FeatureTypes and SubTaskTypes): every type
' of the projects of the tickets that the sheet lacks gets a row with a role (WriteTypeRoles, modExtract phase 5).
' And the PIs of the Features (PiNameProposals, AL 2026-12-07: Jira has no PI object with dates): every PI a Feature carries or carried that the
' sheet PIs lacks gets a row without dates (WritePiNames, modExtract phase 5); the person types Start and End.
' Every cell written is yellow with a note: the person sees what to check. This module makes no call to Jira: it decides from the lists that
' modJiraConfig read (ReadJiraFields, ReadLinkTypes, the rows of JiraIssueTypes).

Public Const TO_CONFIRM_NOTE As String = "To confirm: proposed from Jira"
Public Const PI_NOTE As String = "A PI of the Features of Jira: type its Start and End (UTC dates, End excluded)"

Private Function FieldRules() As Variant
    ' parameter | how to find the field | text (the type first, the name when the type says nothing): "detail" = the custom type contains the text,
    ' "name" = the name is the text. The first rule of a parameter that some field fits decides it.
    FieldRules = Array(Array("SprintField", "detail", "com.pyxis.greenhopper.jira:gh-sprint"), _
                       Array("TeamField", "detail", "rm-teams-custom-field-team"), _
                       Array("StoryPointsField", "detail", "jsw-story-points"), _
                       Array("TargetStartField", "detail", "jpo-custom-field-baseline-start"), _
                       Array("TargetEndField", "detail", "jpo-custom-field-baseline-end"), _
                       Array("SprintField", "name", "Sprint"), _
                       Array("TeamField", "name", "Team"), _
                       Array("StoryPointsField", "name", "Story point estimate"), _
                       Array("StoryPointsField", "name", "Story Points"), _
                       Array("TargetStartField", "name", "Target start"), _
                       Array("TargetEndField", "name", "Target end"), _
                       Array("PIField", "name", "PI"), _
                       Array("BusinessValueField", "name", "Business Value"), _
                       Array("WorkTypeField", "name", "Work type category"), _
                       Array("WorkTypeField", "name", "TypeCategorie"))
End Function

Public Function ConfigProposals(ByVal wsConfig As Object, ByVal fields As Collection, ByVal linkTypes As Collection) As Collection
    ' Array(parameter, value, note) for each cell of Config that the extraction writes. fields: the rows of ReadJiraFields (Id | Name | Detail | IsUser);
    ' linkTypes: the rows of ReadLinkTypes (Name | Inward | Outward). A value is never proposed where the person typed one.
    Cov "PRP01"
    Dim out As New Collection, cParam As Long, cValue As Long, cExample As Long, rule As Variant, done As Object, n As Long, r As Long
    Dim id As String, candidates As String, proposed As String
    Set ConfigProposals = out
    cParam = HeaderColumn(wsConfig, "Parameter"): cValue = HeaderColumn(wsConfig, "Value"): cExample = HeaderColumn(wsConfig, "Example")
    If cParam = 0 Or cValue = 0 Then Exit Function
    Set done = CreateObject("Scripting.Dictionary")
    For Each rule In FieldRules()
        If Not done.Exists(rule(0)) Then
            n = FieldsThatFit(fields, CStr(rule(1)), CStr(rule(2)), id, candidates)
            If n > 0 Then
                done(rule(0)) = True
                r = FindRow(wsConfig, cParam, CStr(rule(0)))
                If r > 0 Then
                    If Len(TrimWhite(CStr(wsConfig.Cells(r, cValue).Value & ""))) = 0 Then
                        If n = 1 Then
                            Cov "PRP02": out.Add Array(CStr(rule(0)), id, TO_CONFIRM_NOTE)
                        Else
                            Cov "PRP03": out.Add Array(CStr(rule(0)), "", n & " Jira fields fit: " & candidates & ". Type the id of one")
                        End If
                    End If
                End If
            End If
        End If
    Next rule
    proposed = BlocksLinkName(linkTypes)
    If Len(proposed) > 0 And cExample > 0 Then
        r = FindRow(wsConfig, cParam, "BlocksLinkType")
        If r > 0 Then
            If IsNotChosen(CStr(wsConfig.Cells(r, cValue).Value & ""), CStr(wsConfig.Cells(r, cExample).Value & ""), proposed) Then
                Cov "PRP04": out.Add Array("BlocksLinkType", proposed, TO_CONFIRM_NOTE)
            End If
        End If
    End If
End Function

Private Function IsNotChosen(ByVal current As String, ByVal example As String, ByVal proposed As String) As Boolean
    ' True when the Value may take what Jira says: empty, or still the delivered default (the same text as its Example: the person never chose it), and
    ' not already what Jira says.
    current = TrimWhite(current)
    If Len(current) > 0 Then
        If ListKey(current) <> ListKey(example) Then Cov "PRP05": Exit Function
        If ListKey(current) = ListKey(proposed) Then Cov "PRP06": Exit Function
    End If
    IsNotChosen = True
End Function

Private Function ListKey(ByVal text As String) As String
    ' A list of names as a comparison key: no spaces, lower case ("Story, Task" = "story,task").
    ListKey = LCase$(Replace(TrimWhite(text), " ", ""))
End Function

Public Function BlocksLinkName(ByVal linkTypes As Collection) As String
    ' The name of the one link type whose outward text is "blocks"; "" when there is none or more than one (the person chooses).
    Dim row As Variant, found As Long, name As String
    For Each row In linkTypes
        If StrComp(TrimWhite(CStr(row(2) & "")), "blocks", vbTextCompare) = 0 Then name = TrimWhite(CStr(row(0) & "")): found = found + 1
    Next row
    If found > 1 Then Cov "PRP07": Exit Function
    BlocksLinkName = name
End Function

Private Function FieldsThatFit(ByVal fields As Collection, ByVal how As String, ByVal text As String, ByRef id As String, _
                               ByRef candidates As String) As Long
    ' How many fields (Id | Name | Detail | IsUser) fit; id is the last one that did, candidates "id (name), id (name)" all of them.
    Dim f As Variant, fits As Boolean
    candidates = ""
    For Each f In fields
        If how = "detail" Then
            fits = (InStr(1, CStr(f(2) & ""), text, vbTextCompare) > 0)
        Else
            fits = (StrComp(TrimWhite(CStr(f(1) & "")), text, vbTextCompare) = 0)
        End If
        If fits Then
            id = CStr(f(0) & "")
            candidates = candidates & IIf(Len(candidates) > 0, ", ", "") & id & " (" & CStr(f(1) & "") & ")"
            FieldsThatFit = FieldsThatFit + 1
        End If
    Next f
End Function

Public Function WriteConfigProposals(ByVal wsConfig As Object, ByVal proposals As Collection) As Long
    ' The proposals written into Config: the value (when there is one), the cell yellow, the note replaced. Returns how many values were written.
    Cov "PRP08"
    Dim p As Variant, cParam As Long, cValue As Long, r As Long, cell As Object
    cParam = HeaderColumn(wsConfig, "Parameter"): cValue = HeaderColumn(wsConfig, "Value")
    If cParam = 0 Or cValue = 0 Then Exit Function
    For Each p In proposals
        r = FindRow(wsConfig, cParam, CStr(p(0)))
        If r > 0 Then
            Set cell = wsConfig.Cells(r, cValue)
            If Len(CStr(p(1))) > 0 Then cell.Value = SafeCell(CStr(p(1))): WriteConfigProposals = WriteConfigProposals + 1
            MarkToConfirm cell, CStr(p(2))
        End If
    Next p
End Function

Public Function TypeRoleProposals(ByVal wb As Object, ByVal typeRows As Collection) As Collection
    ' Array(IssueType, Role) of each type of typeRows (the rows of JiraIssueTypes: Project | IssueType | Workflow | Subtask Yes/No | HierarchyLevel |
    ' ProjectStyle, every project, in Jira's order) that the sheet IssueTypes lacks (case ignored), once each: Sub-task when Jira says subtask, Feature
    ' at the highest HierarchyLevel read when it is 1 or above (a site with the standard types only has no Feature level: its Stories are no
    ' Features), Team otherwise. Python: standalone/config_from_jira.type_roles.
    Cov "PRP09"
    Dim out As New Collection, known As Object, row As Variant, top As Long, level As Variant, name As String, role As String
    Set TypeRoleProposals = out
    Set known = CreateObject("Scripting.Dictionary")
    For Each row In IssueTypeRows(wb)
        known(RoleKey(row(0))) = True
    Next row
    For Each row In typeRows                                          ' a type without a name is no type, its level neither (type_roles)
        level = LevelOf(row(4))
        If CStr(row(3) & "") <> "Yes" And Not IsEmpty(level) And Len(TrimWhite(CStr(row(1) & ""))) > 0 Then
            If level > top Then top = level
        End If
    Next row
    For Each row In typeRows
        name = TrimWhite(CStr(row(1) & ""))
        If Len(name) > 0 And Not known.Exists(RoleKey(name)) Then
            known(RoleKey(name)) = True
            level = LevelOf(row(4))
            If CStr(row(3) & "") = "Yes" Then
                role = "Sub-task"
            ElseIf top >= 1 And Not IsEmpty(level) Then
                If level = top Then Cov "PRP10": role = "Feature" Else role = "Team"
            Else
                role = "Team"
            End If
            out.Add Array(name, role)
        End If
    Next row
End Function

Private Function LevelOf(ByVal value As Variant) As Variant
    ' The HierarchyLevel of a type as a whole number (Long), Empty when Jira gave none or no number (a Boolean is no level).
    Select Case VarType(value)
        Case vbInteger, vbLong, vbDouble, vbSingle, vbCurrency, vbDecimal
            If value = Int(value) Then LevelOf = CLng(value)
    End Select
End Function

Public Function WriteTypeRoles(ByVal wsTypes As Object, ByVal proposals As Collection) As Long
    ' The proposals added under the last row of the sheet IssueTypes, in one block, each Role cell yellow with the note. Returns how many rows.
    Dim cType As Long, cRole As Long, last As Long, data() As Variant, i As Long
    cType = HeaderColumn(wsTypes, "IssueType"): cRole = HeaderColumn(wsTypes, "Role")
    If cType = 0 Or cRole = 0 Or proposals.Count = 0 Then Exit Function
    Cov "PRP11"
    last = wsTypes.Cells(wsTypes.Rows.Count, cType).End(-4162).Row       ' -4162 = xlUp
    ReDim data(1 To proposals.Count, 1 To 1)
    For i = 1 To proposals.Count
        data(i, 1) = SafeCell(CStr(proposals(i)(0)))
    Next i
    wsTypes.Range(wsTypes.Cells(last + 1, cType), wsTypes.Cells(last + proposals.Count, cType)).Value = data
    For i = 1 To proposals.Count
        data(i, 1) = CStr(proposals(i)(1))
    Next i
    wsTypes.Range(wsTypes.Cells(last + 1, cRole), wsTypes.Cells(last + proposals.Count, cRole)).Value = data
    For i = 1 To proposals.Count
        MarkToConfirm wsTypes.Cells(last + i, cRole), TO_CONFIRM_NOTE
    Next i
    WriteTypeRoles = proposals.Count
End Function

Public Function PiNameProposals(ByVal wsPis As Object, ByVal carried As Collection) As Collection
    ' The names of carried (the PIs of the Features: FeaturePiNames) that the sheet PIs lacks (trimmed, case ignored), the first spelling of each,
    ' in the natural order of the names (PiComesBefore). Nothing when the first row lacks PI, Start or End (no PI is read from the sheet: the
    ' health field says so; PisHeaderRight). Python: standalone/config_from_jira.pi_names.
    Dim out As New Collection, known As Object, c As Long, last As Long, r As Long, v As Variant, name As Variant, key As String, j As Long
    Dim found As String, cols As Object
    Set PiNameProposals = out
    If Not PisHeaderRight(wsPis, found) Then Exit Function
    Cov "PRP12"
    Set cols = HeaderColumns(wsPis): c = cols("PI")
    Set known = CreateObject("Scripting.Dictionary")
    last = PisLastRow(wsPis, cols)
    For r = 2 To last
        v = wsPis.Cells(r, c).Value2                                      ' as ReadPis: a number in a date cell never raises
        If Not IsError(v) Then known(UCase$(TrimWhite(CStr(v & "")))) = True
    Next r
    For Each name In carried
        key = UCase$(TrimWhite(CStr(name & "")))
        If Len(key) > 0 And Not known.Exists(key) Then
            known(key) = True
            For j = 1 To out.Count
                If PiComesBefore(CStr(name), 0, CStr(out(j)), 0) Then Exit For
            Next j
            If j > out.Count Then out.Add CStr(name) Else Cov "PRP13": out.Add CStr(name), , j
        End If
    Next name
End Function

Public Function WritePiNames(ByVal wsPis As Object, ByVal names As Collection) As Long
    ' The names added under the last row of the sheet (PisLastRow: a PI, a Start or an End), in one block; their Start and End stay empty, yellow,
    ' the note on Start. Nothing when the first row lacks PI, Start or End. Returns how many.
    Dim cPi As Long, cStart As Long, cEnd As Long, last As Long, data() As Variant, i As Long, found As String, cols As Object
    If names.Count = 0 Then Exit Function
    If Not PisHeaderRight(wsPis, found) Then Exit Function
    Cov "PRP14"
    Set cols = HeaderColumns(wsPis): cPi = cols("PI"): cStart = cols("Start"): cEnd = cols("End")
    last = PisLastRow(wsPis, cols)
    ReDim data(1 To names.Count, 1 To 1)
    For i = 1 To names.Count
        data(i, 1) = SafeCell(CStr(names(i)))
    Next i
    wsPis.Range(wsPis.Cells(last + 1, cPi), wsPis.Cells(last + names.Count, cPi)).Value = data
    For i = 1 To names.Count
        MarkToConfirm wsPis.Cells(last + i, cStart), PI_NOTE
        wsPis.Cells(last + i, cEnd).Interior.Color = RGB(255, 242, 204)
    Next i
    WritePiNames = names.Count
End Function

Public Sub MarkToConfirm(ByVal cell As Object, ByVal note As String)
    ' Light yellow, and the note (an older note of the cell is replaced).
    cell.Interior.Color = RGB(255, 242, 204)
    On Error Resume Next
    cell.ClearComments
    cell.AddComment note
    Err.Clear
End Sub
