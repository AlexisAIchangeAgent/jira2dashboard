# Extraction, dates, Jira configuration, fake Jira

Part of CLAUDE.md (section Architecture), moved here on 2026-11-29 to keep CLAUDE.md short: read this note before changing one of its subjects. The text is the one CLAUDE.md held; keep it up to date as CLAUDE.md was.

- **AsOf empty = the clock of Jira (AL, 2026-11-29).** AsOf is no longer mandatory. The extraction takes the `Date` header of Jira's answer to
  `myself` (`modJira.JiraClock` / `ParseHttpDate`; Python `JiraClient.jira_clock` / `jira_api.parse_http_date`, the same cases) and logs
  `INFO AsOf ... UTC from the clock of Jira (Config empty)`; no readable header = error 609 `J2D-JIRA-021`. "Empty" means the moment of the
  EXTRACTION, never a new now at 2 or 3 (RefreshRules rewrites the open DurationDays from AsOf): the raw-sheet write keeps the AsOf used (typed or
  Jira's) as ISO text in the hidden name `J2D_AsOfUsed` (`modParams.KeepAsOf`/`KeptAsOf`, `formulas.AS_OF_USED`; `BuildControls` creates it `=""`);
  `AsOfFromConfig` = typed, else kept, else 604; `AsOfTyped` = the cell only (the checks before an extraction); `AS_OF_CELL` reads the name when the
  cell is empty. The Python path writes the name into its xlsx (`write_xlsx(..., names)`) and `compute` reads it (`xlsx_read.defined_name`). The fake
  Jira fixes its Date header with `MockJira(..., server_date=...)`; mock-workbook and the scenarios keep AsOf typed (the oracles are typed for it).
- **Extraction (VBA).** `modHttp` (WinHTTP, proxy with Windows auth, retries; `modProxy` finds the proxy of the Windows
  settings when `ProxyServer` is empty: WPAD, PAC or fixed, via WinHTTP API calls on byte buffers, not VBA Types, which
  crashed 64-bit Excel) -> `modJira` (search, bulk changelog) ->
  `modExtract` -> `modFlow` (status intervals) ; `modActions` holds the buttons. The previous
  results are cleared only after Jira has answered. **Three steps (AL, 2026-11-22: correct and compute again without reading Jira):**
  `BtnExtract` (the slices; ends with `Extracted | Issues | Status intervals | Changelog rows | Next`, the raw sheets only, the old tables and charts
  deleted), `BtnComputeMetrics` (`ComputeMetricsCore`: the compute parameters, `ValidateBuildInputs`, `modExtract.RefreshRules`, `BuildTablesIn`; no call to
  Jira) and `BtnDrawCharts` (`BuildChartsIn`, error 712 `J2D-FLOW-007` without the tables); `ExtractAndCompute` (tests, `--run`) is the three in one go.
  Each button checks its own mandatory parameters (`EXTRACT_PARAMETERS` in modExtract, `COMPUTE_PARAMETERS` in modActions): a client may extract before
  filling PIs. **Nothing about the PIs stops a button (AL, 2026-12-06):** `ExtractAndCompute` no longer checks the compute inputs before Jira;
  a PI whose dates cannot be read is left out and named by the health field. **The JQL is the Filter alone** (Config row 5, Mandatory: empty = 608
  before any call; `modJira.ExtractionJql` = `jira_api.extraction_jql`); Jira asks a BOUNDED query (any restriction, not necessarily a project), and the
  fake Jira refuses only an unbounded one (`mockjira/jql.py`). **`RefreshRules`** makes the status rules again from what the extraction kept (`JiraStatusCatalog`, now written at every
  extraction even empty; `JiraWorkflows`; Issues.Status/StatusCategory) under the exceptions of Workflows, then rewrites StatusIntervals `Workflow`,
  `Category` and the open `DurationDays` in place: a change of Workflows, of a Role of IssueTypes (kind and team of a ticket) or of AsOf needs no extraction; the field ids, Filter
  and BlocksLinkType do. It is NOT in `BuildFlowSheetsIn` (`T_FlowBuild` writes StatusRules by hand); `RulesInit` stays at the extraction and
  every flow scenario computes right after extracting, so a difference between the two shows against the reference. Measured before the buttons: 15 rounds
  of tables then charts in one Excel, no crash (the open defect hit a second build at `flow sheets: charts`). `modLog` writes the local log in the folder `logs` next to the workbook (it runs from a folder not known in advance; `%LOCALAPPDATA%\jira2dashboard\logs` is the fallback):
  see **Logs** below; never pass it a token, URL, JQL or Jira answer (`test_vba_log_guard.py` checks).
- **Changelog sheet (AL, 2026-11-13).** `Changelog_from_Jira`: one row per changelog item of the tickets read, every field (`modFlow.ChangelogRows`, python
  `mapping.changelog_rows`; columns `formulas.CHANGELOG_RAW` = `modFlow.ChangelogHeader`, a test compares them): Key, IssueId, ChangeId, CreatedUtc (the date read, empty
  when it cannot be) and CreatedText (as Jira sent it: the unreadable ones show), FieldId, Field, FieldType, From, FromString, To, ToString. **No author** (AL's choice),
  texts cut at 255 characters (AL's choice), no value for `assignee`, `reporter`, `creator` and every field whose schema type or items is `user` (one call to
  `field` at the start of the changelogs: `modJiraConfig.UserFieldIds`, `JiraClient.user_fields`; a failed call gives none), `[~accountid:...]` becomes `[user]`
  (a name is personal data; a name written in clear in a description stays: only leaving out the long texts removes it). Written last by `WriteRawSheetsCore`, cleared by
  `ClearFlowSheets`; the fake Jira only sends status changes and key moves, so its rows are `len(changes) + len(key_changes)`.
- **Dates and times (audit of 2026-11-13).** All dates are UTC. `modText.ParseJiraDate` and `standalone/mapping.parse_jira_date` must agree (offsets, `Z`, a space for `T`,
  a number or digit text of 1e11..1e14 is epoch milliseconds, 1e9..1e11 seconds: the real `changelog/bulkfetch` sends `created` as epoch ms (1761134538011) although the OpenAPI says
  `date-time`, found 2026-11-14 when every status change was left out; PostHog PR #123173 saw the same). **The date of a history is found by its VALUE, never by its label**:
  `modJira.FindDateKey` / `mapping.find_date_key` read the first 20 histories and take the key that holds a plausible date (2000 to tomorrow; `modText.DateKind`,
  `IsPlausibleDate`) in every one: `created`, else a name with `creat`/`date`/`time`, else the first; one `INFO changelog date key: <key> (<kind>)` line in the log; the fake
  Jira can rename the key and change the format (`MockJira(changelog_date=("createdAt", "iso"))`). A date nested in an object is not read (falls back to `created`
  with the `J2D-DATA-003` warning); `modParams.ParseMoment` reads an hour as the sheet formula does (`H:MM`, not dropped); a PI date before 2000 is left out
  (a typo such as 1026 would write 365 000 days per team); two changes in one second are ordered by their id as a NUMBER (`model.change_order`), as the
  VBA keeps Jira's order; the span of DailyLoad is the earliest PI start to the latest PI end (`results.period_span`). Known and left: the logs use local time (VBA and
  python.log, unlabelled) while `Run` and `Errors` use UTC; an unreadable `created` crashes the Python path and gives a huge first duration in VBA (Jira always sends it);
  the fake Jira always sends `+0200` (no DST mix). **Guards of the audit of 2026-11-23** (same rules in VBA and Python): the time of a Jira date is read by its
  separators (`...T09:12+0200` read `02` as seconds); dates of PIs and AsOf are from 2000 to 2099 (`20261005` typed as a number was the year 57 000; `ReadPis` reads `.Value2`, so
  that number in a date cell is left out, never an error), PIs in whole days (a PI that breaks a rule is left out with why, `params.model.pi_problem` =
  `modFlowBuild.PiProblem`; before 2026-12-06 it stopped the build: error 710, `J2D-CFG-013`, a French text `05/10/2026` read by `DATEVALUE` and not by the VBA),
  an offset in a parameter text refused (a final `Z` accepted), FlowLoadMode / PredictabilityMode checked (error 711, `J2D-CFG-007`). Known and left: a start
  entered in the same second as the last backlog entry gives no StartUtc (milliseconds dropped, the start must be strictly after): counted by a health field,
  the rule is AL's to decide.
  **The header of PIs (AL, 2026-11-26: v0.19.0 at the client, a header not exactly `Iteration-label` gave every label empty).** `ReadPis` finds the
  columns `PI | Start | End` by their header wherever it is (`PisHeaderRight`; trimmed, as `params_book.text`); a wrong header reads no PI and the health
  field names the headers found (`modHealth.NoPiRead` = `health.no_pi_read`); nothing stops (713 and 714 retired 2026-12-06).
  **The account first (AL, 2026-11-26: v0.19.1 at the client, Read the Jira configuration gave Projects 0, Workflows 0).** Jira Cloud answers a WRONG Email or ApiToken (or a token with scopes on the site
  address) as an unknown visitor: 200 with empty lists (JRACLOUD-82932), only `GET /rest/api/3/myself` says 401; an extraction would read 0 tickets and clear
  the previous results without a word. `modJira.RequireLogin` (Python `JiraClient.require_login`, `jira_api.require_account`) asks myself first, after
  `RequireEditable` and `RequireMandatory` (so `first_use.feature` still sees no request then): `modExtract.ExtractParameters`
  (BtnExtract, ExtractAndCompute; `BtnExtract` has the 610 branch for a Cancel during that wait); a 401 or an answer without `accountId` is error 602
  "HTTP 401 ..." = `J2D-JIRA-401`, whose hint (`StatusHint` = `jira_api.HINTS[401]`, the same text) names `Config_from_user` and the token without scopes.
  The fake Jira imitates it with `MockJira(..., anonymous=True)` / `mock-jira --anonymous` (`server.anonymous_answer`); its default stays 401 everywhere.
  **The projects (AL, 2026-12-06: no sheet Projects).** The projects to read (project/search, workflows/preview) are those of the tickets the
  extraction read (`RowProjects`). `J2D-CFG-016` (keys of the sheet Projects not found) is retired.
- **Config from Jira (AL, 2026-12-07: no button Propose values from Jira nor Read the Jira configuration; one Jira button).** 1. Extract from Jira,
  in a step of its own before the first search page (`modExtract.ConfigFromJira`; the search asks for the fields by their ids), reads `GET field`
  (`modJiraConfig.ReadJiraFields`, also the people of the Changelog: `UserFieldIds`) and `GET issueLinkType` (`ReadLinkTypes`); a refused or unreadable
  answer gives none, never a stop. `modPropose.ConfigProposals` decides in memory, only for the workbook extraction (`mClear`): an EMPTY `...Field` /
  `WorkTypeField` gets the one field that fits (`FieldRules`: the custom type first, else the name; the first rule a field fits decides the parameter);
  two that fit = no value, the note names them ("2 Jira fields fit: id (name), ... Type the id of one"); `BlocksLinkType` empty or still its Example
  (the delivered default) gets the ONE link type whose outward text is "blocks" (two = nothing). The run uses the values at once; they are written in
  phase 5 after `ClearFlowSheets` (`WriteConfigProposals`: value, yellow `RGB(255, 242, 204)`, note "To confirm: proposed from Jira"), so a Cancel
  leaves Config as it was. The status of the button adds `Config_from_user: n cells from Jira, in yellow: to confirm`; the log
  `END Jira fields and link types: n fields, m cells of Config_from_user from Jira`. Python twin: `standalone/config_from_jira.py` (the same rules, the
  values only: no colour), called by `__main__.config_from_jira` right after the login. `BlocksLinkType` is Mandatory False since (empty = the two
  dependency checks not computable). `ParentRequiredTypes` and `PointsRequiredTypes` are not proposed. PI dates have no API.
- **The PIs of the Features (AL, 2026-12-07: Jira has no PI object with dates, so the names only).** Phase 5, right after `PiRows` (it needs
  `mRows`), workbook extraction only (`mClear`): `modExtract.FeaturePiNames` takes the PIs the Features carry now (Issues.PI) then those of their PI
  history (the stretches of PIIntervals), a Feature being a type of `mFeatures` (the roles proposed by the same run included);
  `modPropose.PiNameProposals` keeps those the sheet PIs lacks (trimmed, case ignored, an error cell is no PI, the first spelling) in the natural
  order of the names (`PiComesBefore`); `WritePiNames` adds them under the last row of the column PI, Start and End empty and yellow, the note on
  Start. No column PI: nothing. The PI of a ticket that is no Feature is never added (the anomalies: `PI#1-2026` on a story). An empty PIField reads
  no PI, so it adds nothing. Log `INFO PIs of the Features without a row of PIs_from_user: n` (both paths); the status adds
  `PIs_from_user: n PIs of the Features, without dates: type Start and End`; the health field `PIs left out` then names them (`no dates`) until
  the person types the dates. Python twin: `config_from_jira.feature_pis` / `pi_names` / `with_pis`, called by `__main__.pis_from_jira` after
  `extracted`. The undated rows change no figure: PIMetrics already showed a PI a Feature carries without dates (`FeaturePis`).
- **The roles of the issue types (AL, 2026-12-07: the sheet `IssueTypes_from_user`, IssueType | Role, replaces FeatureTypes and SubTaskTypes).**
  In `RulesInit`, right after `ReadWorkflowRules` (project/search for every run, administrator or not), `modExtract.TypesFromJira` takes the types of
  `JiraIssueTypes` that the sheet lacks (case ignored; `modPropose.TypeRoleProposals`): Sub-task when Jira says subtask, Feature at the highest
  `hierarchyLevel` read when it is 1 or above (a site with the standard types only: no Feature), Team otherwise. A row there keeps its role; a type
  Jira no longer has stays. `mFeatures` is rebuilt from the sheet plus the proposed Features BEFORE the intervals, so the first extraction is right.
  Phase 5 writes the rows under the sheet (`WriteTypeRoles`, after the Config proposals, before `WriteWorkflowSheets` whose StatusRules read the
  roles), the Role yellow with the note; the status adds `IssueTypes_from_user: n types from Jira, in yellow: to confirm`; the log
  `INFO issue types from Jira: n types, m rows of IssueTypes_from_user from Jira` (both paths). Workbook extraction only (`mClear`). Python twin:
  `config_from_jira.type_roles`, called by `__main__.types_from_jira` after the changelogs and BEFORE `extracted` (the mapping needs the roles);
  `read_project_types` reads project/search once, `read_workflows` reuses it. The delivered sheet holds Feature | Feature and Sub-task | Sub-task
  (`params/issuetypes.md`), the old defaults. The Role has a list validation (`params/controls.COLUMN_LISTS`, delivery build only).
  The three readers read the sheet alike (parity check, 2026-12-07): rows 2 to 500 only (`ROLE_ROWS` in `formulas`, `modParams`, `params_book`), the
  columns by their header (the formula by INDEX/MATCH), an error cell as no text (IFERROR; `modParams.IssueTypeRows`; `params_book.ERROR_VALUES`).
  A type name holds no comma (the lists are joined by commas; `_check_issue_types` refuses it in `params/`). A preview of a workflow that fails
  (an answer that is not 401/403/404) no longer loses the types: `ReadWorkflowRules` keeps the projects read, without workflow (JCF34).
- **Jira configuration (VBA).** `modJiraConfig.ReadWorkflowRules` (phase 4 of the extraction, `RulesInit`, at every extraction): project/search with
  the issue types for the projects of the tickets and, for a project administrator (`IsUserProjectAdmin`, True by default), `workflows/preview`;
  it returns the rows of `JiraIssueTypes`, `JiraWorkflows` and `JiraTransitions`, written in phase 5 (`WriteWorkflowSheets`) when workflows were read.
  A refusal for an administrator is a WARN `J2D-JIRA-030`, never a stop; a non-administrator gets an INFO line and no preview call. The diagnostic
  sheets `JiraStatuses`, `JiraFields`, `JiraProjectWorkflows`, `JiraProjectFields`, `JiraFieldUsage`, `JiraLinkTypes` are gone (2026-12-07);
  `J2D-CFG-006` (no project to read) is retired. Known: all the previews are read in ONE step of the job (one per project, about 0.3 s each), and a
  Cancel during one of them is only seen at the next step (`ReadWorkflowRules` traps every error).
  Known differences of the two paths (parity check, 2026-12-07; accepted, small): a non-administrator VBA run reads project/search (for the
  table of the types, phase 2) and, with no workflow read, keeps the free statuses of the `JiraWorkflows` of an earlier extraction; the Python path
  reads neither. A Config without the column Example (an old workbook) gets no `BlocksLinkType` from Jira in VBA, Jira's in Python. A refused
  `GET field` / `GET issueLinkType` is a WARN line in python.log, nothing in the VBA log. The Python path reads AsOf from the clock of Jira
  BEFORE `config_from_jira` (the Date of the answer of myself, as `modJira.RequireLogin`).
- **Fake Jira.** `mockjira/` is a stdlib `http.server` Jira Cloud (search/jql, changelog bulkfetch, proxy/CONNECT, fault
  injection) fed by `dataset.py` (hand-written cases via `issue()`) and `generator.py` (seeded volume);
  `anomalies.py` adds known data-quality cases; `config.py` answers the configuration calls from the parameters (round
  trip). The real Jira is never called. Manual try: `scripts\manual-test.ps1` = `start-mock.ps1` (mock with
  `--anomalies`, pid + start time in `%TEMP%\jira2dashboard`) + `mock_workbook.py` (the copy
  `out\manual_test\jira2dashboard4manualtest.xlsm`, Config and PIs filled; the source stays empty) opened in
  its own Excel (`/x`); `-Python` runs `extract` on the copy instead.
  `stop-mock.ps1` kills only that pid with that start time (`taskkill /T`), never a port owner it did not start.
  Limit: with `proxy_challenge`, the fake proxy accepts the first NTLM leg, which WinHTTP sends with an empty body,
  so a POST through it arrives empty; the Windows session sent to a proxy is tested with GET only.
  Its request log stores header names in lower case (`proxy-authorization`).
