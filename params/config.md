# Config parameters

Rows of the sheet `Config`: the connection to Jira, including the proxy. The application writes this table into
the workbook and the VBA reads the sheet (`modJira.JiraConfigFromSheet`). **Fill the values in the workbook**:
nothing from the client may be kept in this repo, so `BaseUrl`, `Email`, `Filter`, `ProxyServer` and `ProxyBypass` stay
empty here, and **`ApiToken` must stay empty** (a test refuses a token in this file).

**Example** shows the expected form of the value. It is never read: only **Value** counts.

**1. Extract from Jira** fills the empty values of the field ids (`...Field`, `WorkTypeField`) and `BlocksLinkType` with what
Jira says, in yellow with a note "To confirm". Two Jira fields that fit: no value, the note names them. A `BlocksLinkType` that
still is the delivered default (the same text as **Example**) counts as not chosen: Jira's answer replaces it. A value you
typed is never changed.

**Mandatory** says whether the macros work while the value is empty:
- `True`: a button stops while a value it needs is empty and names it: **1. Extract from Jira** (BaseUrl, Email, ApiToken,
  Filter) before any call to Jira, **2. Compute the metrics** (FlowLoadMode, PredictabilityMode, FeatureTypes,
  FillRateThreshold) before computing. Without the value, a request would fail or a figure or a data check would be wrong.
- `False`: empty is allowed. A default is used, nothing is added (no filter, no proxy), or the data checks that need
  the value show "not computable".

| Parameter | Value | Example | Mandatory | Description |
|---|---|---|---|---|
| BaseUrl |  | https://your-site.atlassian.net | True | Jira site, for example https://your-site.atlassian.net (no trailing slash needed) |
| Email |  | first.last@company.com | True | Account e-mail (Basic authentication with the API token) |
| ApiToken |  | the token created at id.atlassian.com > Security > API tokens | True | Type the API token in the workbook only. Spaces and line breaks around it are removed |
| Filter |  | project in (ABC, DEF) AND updated >= -90d | True | The JQL of the extraction, alone: every ticket it returns is read and counted, for example project in (ABC, DEF) AND updated >= -90d. It needs at least one restriction (a project, a date...): Jira refuses a search without one. No ORDER BY: the workbook adds ORDER BY key ASC |
| WorkTypeField |  | customfield_10200 | False | Id of the custom field that holds the work type (TypeCategorie: Feature, Enabler, Defect, Autre), for example customfield_10200. Find it with GET /rest/api/3/field. Empty = every item counts as Unmapped in Flow Distribution |
| ProxyServer |  | proxy.company.com:8080, or DIRECT | False | Proxy as host:port or http://host:port. Empty = the proxy of the Windows settings, found as the browser finds it (automatic detection WPAD, proxy script PAC, then the fixed proxy). DIRECT = no proxy |
| ProxyBypass |  | *.company.local;<local> | False | Hosts that skip the proxy, for example *.client.local;<local>. Empty with an empty ProxyServer = the list of the Windows settings |
| ProxyWindowsAuth | Yes | Yes | False | Yes = answer the proxy's Windows authentication with the Windows session. No = never send it |
| IsUserProjectAdmin | True | True | False | True = you are an administrator of the Jira projects: the button 1. Extract from Jira reads the full workflows (statuses, transitions, initial status). False = it reads only the statuses and their categories (the right to browse the projects is enough) and does not ask for the workflows (the check "Status transition not allowed by the workflow" then reads the sheet Transitions_from_user only). Anything but True, Yes or 1 counts as False |
| FlowLoadMode | A | A | True | A = a ticket counts from its first start until it is done or removed, except while in a Backlog status. B = only from its last start (after the last return to backlog) |
| FeatureStartStatuses |  | En développement | False | Statuses where the flow time of a Feature starts, separated by commas, for example En développement. Empty = the first status in progress after the last To Do one (Jira category In Progress, or Active / Wait in the sheet Workflows_from_user), whatever the workflow and its changes. Filled = only these statuses start the flow of the Features (a name is compared without case; one that Jira does not know is named by the status field Statuses unknown to Jira) |
| TeamStartStatuses |  | En développement | False | Statuses where the flow time of a ticket of a Team project starts, separated by commas. Empty = the first status in progress after the last To Do one (Jira category In Progress, or Active / Wait in the sheet Workflows_from_user). Filled = only these statuses start the flow of the Team tickets |
| PredictabilityMode | A | A | True | Feature Predictability of a PI. A = the Features released in the PI among those engaged in it at its start (the commitment: a Feature added later is outside the ratio). B = also the Features added to the PI after its start and released (the ratio can pass 100 %) |
| AsOf |  | 2026-11-03 18:00 | False | UTC date and time up to which the open statuses run, for example 2026-11-03 18:00. Empty = the clock of Jira when the button 1. Extract from Jira runs: the workbook keeps that moment for 2. Compute the metrics and 3. Draw the charts |
| TimeoutSeconds | 60 | 60 | False | Connect, send and receive time limit of one request, in seconds |
| MaxRetries | 4 | 4 | False | Retries after a 429 or a server error (5xx), so 5 attempts at most |
| ParentRequiredTypes | Story,Task | Story,Task | False | Issue types of the team projects that must have a parent (data check "Story or task without parent"), separated by commas |
| FeatureTypes | Feature | Feature | True | Issue types that are features: a ticket of one of these types is a Feature of the team ART (Feature workflow), any other ticket belongs to the team named by its project key (Team workflow); 2. Compute the metrics reads it again, no new extraction needed; the name is the one of Jira, with its accents, for example Fonctionnalité (data checks "Parent is not a feature (wrong level)"; "No Team value"; "Feature without PI value"; "Feature PI inconsistent with its stories' sprints"; "Feature without fixed dates (Target start / Target end)"; "Target end before Target start, or child dates outside parent dates"; "Business value on a feature"; "Feature without children"; "Missing fix version on features"), separated by commas |
| SubTaskTypes | Sub-task | Sub-task | False | Issue types that are sub-tasks (data checks "Sub-tasks of a team have parents of different types"; "Story points on sub-tasks"), separated by commas |
| PointsRequiredTypes | Story | Story | False | Issue types that must have story points in an active or future sprint (data check "Story without story points in an active or future sprint"), separated by commas |
| StoryPointsField |  | customfield_10016 | False | Id of the story points field, for example customfield_10016 (data checks "Story without story points in an active or future sprint"; "Story points on sub-tasks"). Empty = those checks are not computable |
| BusinessValueField |  | customfield_10301 | False | Id of the Business Value field (data check "Business value on a feature"). Empty = not computable |
| PIField |  | customfield_10300 | False | Id of the PI field (any name: PI#01-2026, PI#4.1-2024...; data checks "Feature without PI value"; "Feature PI inconsistent with its stories' sprints"). Empty = not computable |
| TeamField |  | customfield_10400 | False | Id of the Team field (data check "No Team value"). Empty = not computable |
| SprintField |  | customfield_10020 | False | Id of the Sprint field (data checks "Story without story points in an active or future sprint"; "In progress without sprint"; "Carried over 2+ sprints"; "Feature PI inconsistent with its stories' sprints"; "Dependency risk: blocker ends after the blocked item starts"; "Cross-team dependency without both items planned"). Empty = not computable |
| TargetStartField |  | customfield_10401 | False | Id of the Target start date field (data checks "Feature without fixed dates (Target start / Target end)"; "Target end before Target start, or child dates outside parent dates"). Empty = not computable |
| TargetEndField |  | customfield_10402 | False | Id of the Target end date field (data checks "Feature without fixed dates (Target start / Target end)"; "Target end before Target start, or child dates outside parent dates"). Empty = not computable |
| BlocksLinkType | Blocks | Blocks | False | Name of the issue link type that means blocks (data checks "Dependency risk: blocker ends after the blocked item starts"; "Cross-team dependency without both items planned"). Empty or Blocks = 1. Extract from Jira takes the one link type whose outward text is "blocks". Empty = those checks are not computable |
| FillRateThreshold | 90 | 90 | True | Minimum percentage of filled values per field, team and issue type (data check "Field fill rate below threshold") |
| LogLevel | Steps | Steps | False | Detail of the local log of the runs (the folder logs next to the workbook): Steps = each step (BEGIN/END), Errors = only the start, the end and the errors |
| OpenLogOnError | Yes | Yes | False | After an error of a button, open the local log in Notepad (Yes or No). The status of the Dashboard names the log file in both cases |
