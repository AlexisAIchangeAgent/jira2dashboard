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
  filling Iterations and PIs. **`RefreshRules`** makes the status rules again from what the extraction kept (`JiraStatusCatalog`, now written at every
  extraction even empty; `JiraWorkflows`; Issues.Status/StatusCategory) under the exceptions of Workflows, then rewrites StatusIntervals `Workflow`,
  `Category` and the open `DurationDays` in place: a change of Workflows, of a Role of Projects or of AsOf needs no extraction; the field ids, Filter,
  the project list and BlocksLinkType do. It is NOT in `BuildFlowSheetsIn` (`T_FlowBuild` writes StatusRules by hand); `RulesInit` stays at the extraction and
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
  with the `J2D-DATA-003` warning); `modParams.ParseMoment` reads an hour as the sheet formula does (`H:MM`, not dropped); an Iterations date before 2000 is refused
  (error 701: a typo such as 1026 would write 365 000 days per team); two changes in one second are ordered by their id as a NUMBER (`model.change_order`), as the
  VBA keeps Jira's order; the iterations span is the earliest start to the latest end (`results.iteration_span`). Known and left: the logs use local time (VBA and
  python.log, unlabelled) while `Run` and `Errors` use UTC; an unreadable `created` crashes the Python path and gives a huge first duration in VBA (Jira always sends it);
  the fake Jira always sends `+0200` (no DST mix). **Guards of the audit of 2026-11-23** (same rules in VBA and Python): the time of a Jira date is read by its
  separators (`...T09:12+0200` read `02` as seconds); dates of Iterations, PIs and AsOf are from 2000 to 2099 (`20261005` typed as a number was the year 57 000),
  Iterations and PIs in whole days, the PIs checked at the build (error 710, `J2D-CFG-013`: a French text `05/10/2026` was read by `DATEVALUE` and not by the VBA),
  an offset in a parameter text refused (a final `Z` accepted), FlowLoadMode / PredictabilityMode checked (error 711, `J2D-CFG-007`). Known and left: a start
  entered in the same second as the last backlog entry gives no StartUtc (milliseconds dropped, the start must be strictly after): counted by a health field,
  the rule is AL's to decide; Propose rounds a sprint that starts at local midnight one day early (D7 of the audit).
  **The headers of Iterations and PIs (AL, 2026-11-26: v0.19.0 at the client, every iteration label empty, 9 of 20 controls to review).** `ReadTable` keys a row
  by its header text, binary compare: a header that was not exactly `Iteration-label` gave Empty for every label, and nothing stopped. The build now checks the
  headers (`modFlowBuild.RequireColumns`, error 713, `J2D-CFG-014`; the Python path: `params_book` "no column ... in its first row"). `IterationRows` reads its
  three columns by header (`HeaderColumns`), not by `ReadTable` (which skips a row whose first cell is empty: a row with dates and no label vanished), writes
  the label trimmed and refuses a label empty or listed twice, case ignored as Excel compares (error 714, `J2D-CFG-015`; Python `_check_iterations`).
  `ReadTable` and `HeaderColumn` trim the headers as `params_book.text` does; `HeaderColumn` (Propose, the CSV load) still ignores case: a header
  `iteration-label` is filled there and refused at the build. The 713 message joins with ", ": a " | " would cut it into fields of the Dashboard status.
  **The account first, and the keys Jira does not know (AL, 2026-11-26: v0.19.1 at the client, Read the Jira configuration gave Projects 0, Workflows 0: the
  example keys of the delivered `Projects_from_user` were left in place).** Jira Cloud answers a WRONG Email or ApiToken (or a token with scopes on the site
  address) as an unknown visitor: 200 with empty lists (JRACLOUD-82932), only `GET /rest/api/3/myself` says 401; an extraction would read 0 tickets and clear
  the previous results without a word. `modJira.RequireLogin` (Python `JiraClient.require_login`, `jira_api.require_account`) asks myself first, after
  `RequireEditable` and `RequireMandatory` (so `first_use.feature` still sees no request then): `RunJiraConfiguration` and `modExtract.ExtractParameters`
  (BtnExtract, ExtractAndCompute; `BtnExtract` has the 610 branch for a Cancel during that wait); a 401 or an answer without `accountId` is error 602
  "HTTP 401 ..." = `J2D-JIRA-401`, whose hint (`StatusHint` = `jira_api.HINTS[401]`, the same text) names `Config_from_user` and the token without scopes.
  The fake Jira imitates it with `MockJira(..., anonymous=True)` / `mock-jira --anonymous` (`server.anonymous_answer`); its default stays 401 everywhere.
  `project/search` drops an unknown key silently: `modJiraConfig.MissingKeys` (case ignored, the order of the sheet; Python `workflows.missing_keys`) feeds the
  field `Not found in Jira: n of m project keys of the sheet Projects_from_user: K1, K2. Type the key ...` (the status only: the log gets
  `WARN J2D-CFG-016` with the counts, the code in the Const `MISSING_KEYS_CODE` because the log guard reads "cfg" in "J2D-CFG-016"; python.log names
  the keys), also at the extraction (`ReadWorkflowRules`: a project NAME typed for its key passes JQL, not project/search). The keys go in capitals.
- **Propose values from Jira (button, VBA, AL 2026-11-13).** `modPropose` (`BtnProposeValues`, cell `A9`) runs `ReadJiraConfiguration` and then copies what fits
  of the proposal sheets (`_from_Jira`) into the parameter sheets (`_from_user`), **only into empty cells**: **since 2026-11-18 (AL) it no longer copies statuses or moves into
  `Workflows` / `Transitions`** (the metrics read them from Jira, `flow/status_rules.py`; those sheets hold exceptions), the `...Field` ids of `Config` that Jira names once (by the custom type, else by the name; two candidates = nothing;
  also `WorkTypeField` by the names "Work type category" / "TypeCategorie"). **Since 2026-11-18 (AL) the sheets `Workflows` and `Transitions` have no `Order` / `Type`
  column and the sheet `FieldMapping` is gone (nothing read them); a Team project with an empty `Team` is its own team (the project key: `ItemFlow.Team`,
  `modFlowBuild.TeamNames`, `flow_adapter`, `mapping.flow_issue`).** The Config lists of issue types and `BlocksLinkType` follow another rule (`SetListValue`): the Value is
  written when EMPTY or when it still equals its **Example** (the delivered default = never chosen), a typed value never changes, Jira agreeing = nothing: `SubTaskTypes`
  (JiraIssueTypes.Subtask), `FeatureTypes` (types of the Program project at its highest `HierarchyLevel`), `ParentRequiredTypes` / `PointsRequiredTypes` (a rule, not a fact:
  only the names that no Team project has are taken out), `BlocksLinkType` (the ONE link type of `JiraLinkTypes` whose outward text is "blocks", read by `modJiraConfig.ReadLinkTypes`,
  GET `issueLinkType`, a refused call gives none). A change of those defaults in `params/config.md` must keep Value = Example.
  Every cell written is yellow (`RGB(255, 242, 204)`), the first of a row has the note "To confirm: proposed from Jira". `Config.IsUserProjectAdmin` (True by
  default, False = no call to `workflows/preview`, which needs the project administrator right: `JiraStatuses` is still read, no moves).
  It also reads the sprints of the scrum boards (`modJiraConfig.ReadSprints`, agile/1.0, sheet `JiraSprints`; a 400/401/403/404 skips the board) and proposes the
  iterations they make (`ProposeIterations`: sprints that start and end within a day = one iteration, End = last day + 1, cut at the start of the next iteration so
  that no day is in two iterations, label = the shared name else `Iteration <Start>`, only the ones `Iterations` lacks). A new proposal rule goes in `modPropose`
  with its case in `T_ProposeFromSheets` / `T_ProposeTypes`. Not yet: the teams; PI dates have no API.
- **Jira configuration (VBA).** `modJiraConfig` (button Read the Jira configuration, `BtnReadJiraConfiguration`) reads
  projects, issue types, statuses, workflows (`workflows/preview`) and fields into proposal sheets `Jira*`; it never writes
  the parameter sheets (calls and mapping: the header of `modJiraConfig.bas`). Besides the five first sheets it writes
  `JiraProjectWorkflows`, `JiraProjectFields` (createmeta, needs Create issues) and `JiraFieldUsage` (one page of issues per project). Its Rovo counterpart, to compare Jira with the workbook:
  `rovo/rovo_settings_analyser.md` (agent config, not code).
- **Fake Jira.** `mockjira/` is a stdlib `http.server` Jira Cloud (search/jql, changelog bulkfetch, proxy/CONNECT, fault
  injection) fed by `dataset.py` (hand-written cases via `issue()`) and `generator.py` (seeded volume);
  `anomalies.py` adds known data-quality cases; `config.py` answers the configuration calls from the parameters (round
  trip). The real Jira is never called. Manual try: `scripts\manual-test.ps1` = `start-mock.ps1` (mock with
  `--anomalies`, pid + start time in `%TEMP%\jira2dashboard`) + `mock_workbook.py` (the copy
  `out\manual_test\jira2dashboard4manualtest.xlsm`, Config, Iterations, PIs filled; the source stays empty) opened in
  its own Excel (`/x`); `-Python` runs `extract` on the copy instead.
  `stop-mock.ps1` kills only that pid with that start time (`taskkill /T`), never a port owner it did not start.
  Limit: with `proxy_challenge`, the fake proxy accepts the first NTLM leg, which WinHTTP sends with an empty body,
  so a POST through it arrives empty; the Windows session sent to a proxy is tested with GET only.
  Its request log stores header names in lower case (`proxy-authorization`).
