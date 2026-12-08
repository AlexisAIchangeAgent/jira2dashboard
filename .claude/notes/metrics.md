# The metrics and their checks

Part of CLAUDE.md (section Architecture), moved here on 2026-11-29 to keep CLAUDE.md short: read this note before changing one of its subjects. The text is the one CLAUDE.md held; keep it up to date as CLAUDE.md was.

- **Every metric is per PI (AL, 2026-12-06).** The sheet `Iterations_from_user`, Propose from sprints, `IterationFeatures`, `IterationCharts` and the
  carry-over control are gone. The period of every table (`Metrics`, `VelocityCheck`, the four check tables, `MetricItems`, the trace of `ItemFlow`) is a
  PI of the sheet `PIs` whose dates are good (`model.periods` = `modFlowBuild.MetricPeriods`; keys `PI | PIStart | PIEnd | Team`, the dates written as
  VALUES by the VBA, so formula and VBA never read a date differently). The class of the Python reference is `model.Period`, its rows
  `metrics.TeamPeriodMetrics`. **PIs never stop a button:** a row whose dates cannot be read (one date, a text, out of 2000-2099, End <= Start, a wrong
  header) is left out of the metrics and named with why by the health field (`params.model.pi_problem` = `modFlowBuild.PiProblem`, `ReadPis`,
  `PisHeaderRight`; errors 701, 703, 704, 710, 713, 714 retired). Without a PI of good dates each table has one row per team, PI = `(no PI in the sheet
  PIs)` (`dashboard_spec.NO_PI`), empty dates, every figure a gap; DailyLoad has no day. PIs that overlap: each metric counts by its own window, `DonePI`
  takes the first PI (in the order of `ordered_pis`).
- **Feature Predictability (AL's decision, 2026-11-12; per PI since 2026-12-06).** A variant of Flow Predictability, whose SAFe definition (business
  value of the PI objectives, `docs/` section 2.2) stays as a chart, not computable. **A PI is judged on what was ENGAGED at its Start, read in the
  changelog of the PI field, not on the PI field as it is now** (AL, 2026-11-16: a Feature deferred later would leave the denominator; one added later
  would inflate it). Table `PIMetrics` (`formulas.PIMETRICS_COLUMNS`): FeaturesPlanned = the Features (`FeatureTypes`) that held the PI at its Start and
  were not done before it; FeaturesDone = among them, those released (DoneUtc) in [Start, End) (`PredictabilityMode` A, default) or (B) the Features
  released in the PI that held it at its Start or at its End; a cancelled Feature stays planned, not done; nothing planned = a gap. Both are COUNTIFS on
  `PIIntervals` (raw, written from the changelog by `modFlow.PiIntervalRows`: one row per stretch in which an issue carried a PI, touching stretches of the
  same PI merged). Reference `flow/pi_history.py`, `flow/metrics.feature_predictability`, hand-typed cases in `tests/unit/test_feature_predictability.py`.
  Then the PIs that Features carry but `PIs` lacks or leaves out, not computable, counted by the PI field as it is now (`modFlowBuild.PiKeys`).
  **Any name is a PI and the PIs come by Start (AL, 2026-11-25):** DC17 = a Feature with an empty PI; the PIs with dates by Start then name
  (`model.ordered_pis` = `modFlowBuild.DatedPis`), the others after them in the natural order of the names (`model.pi_sort_key` =
  `modFlowBuild.PiSortKey`, typed lists in `test_pi_order` and `T_PiSortKey`). The manual-test copy declares both PIs of the generator (consecutive
  windows; its Features are created before the PIs start, so that they are engaged). Chart point `dashboard_spec.pi_point`.
  Names are not escaped: a team or a PI name with `*`, `?`, `~` or a leading `=`, `<`, `>` is read as a wildcard or an operator by
  `COUNTIFS`, which also ignores case and trims only the ends by `TRIM` (Excel) / `TrimWhite` (VBA) / `.strip()` (Python) differently
  for inner double spaces and non-breaking spaces.
- **Cycle time by status (AL, 2026-11-17).** The chart `pi_status_time` (stacked 100 % columns, PI on the X axis, one colour per status) and the
  table `PIStatusTime` (sheet `PIStatusTime_from_excel`: PI | Status | Start | End | Items | TotalDays | AverageDays | Share) show where the cycle
  time of the Features goes, to find the statuses that take most of it. A PI = the Features RELEASED in it (DoneUtc in [Start, End) of the sheet
  PIs, not excluded from flow time); the statuses = the Active and Wait statuses of the Feature workflow in the ROW order of the sheet
  Workflows (the sheet has no `Order` column since 2026-11-18: its rows are the normal flow; Unclassified is left out); TotalDays = the time those Features spent in the status from their
  StartUtc (included) to their DoneUtc (excluded), the window of `ItemFlow.ActiveDays/WaitDays` (so the totals of a PI add up to the Active + Wait
  days of the same Features: a test asserts it); Average = Total / Items; Share = Total / the total of the statuses of the PI. The helper columns
  of `StatusIntervals` (`ItemRow`, `ItemStart`, `ItemDone`, `ItemExcluded`, `InCycle`) feed it. Reference `flow/pi_status_time.py`, hand-typed oracle
  `tests/art_oracle.PI_ITEMS/STATUS_AVERAGE_DAYS/STATUS_SHARE` (Items 6, 5, 3, 5: ft-25 is released in PI-4; 1 day per status, 2 for the long one = 25 %),
  hard cases (a Feature crossing a PI, a status visited twice, a backlog return, reopened, half-open window) in `tests/unit/test_pi_status_time.py`.
  VBA: `modFlowBuild.StatusNames` (the series of the chart: its plan `SeriesNames` is the token `{statuses}`, read from Workflows at the build),
  `SelectorColumn` (the selector list sits right of the widest ChartData block: teams, Feature teams or statuses), `WritePiStatusKeys`.
  Python path: sheet `PIStatusTime`, SVG chart. The report of the scenario art-metrics has a 6th section.
- **VelocityCheck (AL, 2026-11-18).** On the client PC the Velocity of the ART read 4 / 10 / 60 where Jira's `status CHANGED TO "Terminé" DURING` read +8 in
  the last sprint. The table `VelocityCheck` (sheet `VelocityCheck_from_excel`, the keys of `Metrics`: PI x team, reference `flow/velocity_check.py`) counts the Velocity again
  from the intervals of `StatusIntervals`: `Velocity`, `VelocityFeatures` (types of `FeatureTypes`; the team ART holds the Features only since 2026-12-06), `CreatedDone` (done because CREATED in an IsEnd status: no change in the changelog), `ChangedToEnd` / `ChangedToEndFeatures` (changes into
  IsEnd, one per change), `ReopenedLater`, `Gap` = Velocity - CreatedDone - (ChangedToEnd - ReopenedLater), always 0. Helper `StatusIntervals.ItemIsFeature`.
  `Reason` (AL, 2026-11-24; a property of the Python row, `velocity_reason`, TEXTJOIN in Excel): why the Velocity differs from Jira's count of the changes into an
  end status (created done, closed then reopened), or that nothing was done; "" when it is that count.
  Hand-typed cases in `tests/unit/test_velocity_check.py`; `flow_excel.feature` (cell by cell) and `art_metrics_excel.feature` (= the oracle's Velocity).
- **The team of a ticket (AL, 2026-12-06: no sheet Projects, the JQL is the Filter alone).** A ticket whose type has the Role Feature in the sheet
  `IssueTypes_from_user` (AL, 2026-12-07: the table replaces `Config.FeatureTypes` and `SubTaskTypes`; the code still calls the two lists FeatureTypes
  and SubTaskTypes) is a Feature: workflow kind `Feature`, team `ART`, whatever its project; any other ticket is kind `Team`, its team = its project key (`model.kind_of` /
  `team_of` = `modParams.KindOfType`; formulas `Workflow` and `Team` of `ItemFlow`; Python `flow_adapter.to_flow_issues`, `mapping.flow_issue`). The teams of
  the tables = `ART` + the project keys of the other tickets, sorted. Button 2 derives kind and team again from the roles (`RefreshRules`), so a wrong
  role (the client's type is "Fonctionnalité", the delivered row stays `Feature`) is fixed without a new extraction. The roles are read in one place
  per side: `params/model.types_of_role` (Python: `CheckSettings.feature_types` / `subtask_types`), `modParams.TypesOfRole` (VBA), the control cells
  `cfg_FeatureTypes` / `cfg_SubTaskTypes` (`formulas.types_of_role_cell`: TEXTJOIN of a FILTER on rows 2-500, read by `check_formulas._list`: no
  FILTER per row). The Role is compared as Excel does (trimmed, case ignored, CHAR(160) a space), the type name case-sensitively (FIND). `modHealth.NoFeature`
  says when the ART has no Feature (`FeatureTypes "X" matches no ticket`). DC14 (Team field vs the team project) is retired with the sheet Projects.
- **Jira-first status rules (AL, 2026-11-18).** The metrics read the statuses from Jira; the sheet `Workflows_from_user` holds EXCEPTIONS (an empty cell takes Jira's value, an
  empty `Workflow` touches both kinds, a row of the kind beats a row of both). Per status name (`flow/status_rules.py`, VBA twin `modParams.EffectiveRules`, same cases in
  `T_StatusRules`): Category from the Jira category (new -> Backlog, indeterminate -> Active, done -> Done), IsEnd = every Done status (exceptions: Removed / Wait / Backlog are no end),
  IsStart = **every status in progress** (effective category Active or Wait; AL 2026-11-27: "the calculations must still work when the workflow changes", the client's
  Features were all "Never entered the start status"), unless Config `FeatureStartStatuses` / `TeamStartStatuses` (`modParams.StartStatuses`, `status_rules.START_PARAMETERS`)
  name the start statuses of the kind; the sheet Workflows has NO IsStart column any more; `first_in_progress` still fills the column IsStart of the PROPOSAL sheet
  `JiraWorkflows`, which no rule reads. **A status is a KEY** (`model.status_key` = `modParams.StatusKey`: trimmed, case ignored, as Excel's SUMIFS compares): one rule per
  (kind, key), its name the first spelling of the catalog (binary order), so two spellings of a site ("En Analyse" / "en analyse") never make IsStart 2 again (the formulas
  are also `IF(SUMIFS(...)>0,1,0)`). **A renamed status** (same id, old name in the changelog) takes its name of now: `mapping.status_name` = `modFlow.StatusNamesNow`
  (in `RulesInit`), the catalog keeps the ids (`jira_workflows.catalog_rows/names_of`). The fake Jira holds "EN ANALYSE" of another project and the old name
  "En analyse (ancien)" (`StatusCatalog.others/renamed`). IsFree = GLOBAL transition. Sources, in order: the exception, the catalog of every status of the instance
  (`ReadStatusCatalog`, GET `statuses/search`, sheet `JiraStatusCatalog`, tolerant of a refusal), the category Jira gives each ticket's CURRENT status; a status that none knows stays
  `Unclassified` (a retired workflow's status in a history). `modExtract.RulesInit` merges them once per run and writes the sheet `StatusRules_from_excel` (Workflow | Status | Category |
  IsStart | IsEnd | IsFree | Source Jira/user | JiraWorkflows: AL 2026-11-24, the Jira workflows of the kind that hold the status, from JiraIssueTypes and
  JiraWorkflows in the order of its rows, `modExtract.JiraWorkflowNames` = `jira_workflows.jira_workflow_names`; the sheet Workflows keeps the KINDS Feature
  / Team, AL's choice; `JiraWorkflows.statuses` keeps the statuses of each workflow); `StatusIntervals.Category` still comes from it at extraction time, and the formulas `IsStart/IsEnd/BadMove` read it (letters A..F as the old
  Workflows layout). Flow Efficiency is `not computable` without a status declared Wait (`Rules.waits`, formula `COUNTIF(StatusRules...,"Wait")`, `dashboard_spec.EFFICIENCY_REASON`).
  The Python path asks the same catalog (`JiraClient.status_catalog`, ids in `status_names`) and the workflows (`read_workflows`: free statuses, moves). The delivered
  `params/workflows.md` stays as a complete example. **The workflow of each ticket (AL, 2026-11-18)**: the extraction without a sheet `JiraWorkflows` reads the projects and the
  workflow previews itself (`modJiraConfig.ReadWorkflowRules(..., wb)`; Python `standalone/workflows.read_workflows`) and WRITES `JiraIssueTypes`, `JiraWorkflows`, `JiraTransitions` (created
  empty at build: formulas read them); reference `flow/jira_workflows.JiraWorkflows` (workflow of (project, type), creation status, moves, starts, free). `ItemFlow.JiraWorkflow` (last column)
  = that workflow of the ticket, `StatusIntervals.JiraWorkflow` its copy. **`ItemFlow.Workflow` stays Team/Feature (the kind the rules are keyed by), it is NOT the Jira workflow.**
  **DC28** (`BadMove`): a move is allowed by the Jira workflow of the ticket OR by `Transitions_from_user` (kind), free statuses pass; a ticket whose moves nobody knows (no row of the sheet for its
  kind, no Jira workflow read) is NOT judged (`checks.Moves.permits`, scenario art-metrics: the 3 sub-tasks that skip steps are the only flags, hand-typed `art_oracle.DC28_*`).
  **The stack of the chart Cycle time by status** (`PIStatusTime`) no longer reads Workflows rows: the Active/Wait statuses the Features (Program project, FeatureTypes) visited, ordered by
  depth in the Jira workflow of the Feature types (`status_rules.flow_depths`, `JiraWorkflows.feature_depths`), then earliest `Seq`, then name (`pi_status_time.feature_statuses`,
  VBA `modFlowBuild.StatusNames(wb)` reading the RAW sheets). **The scenario art-metrics keeps Jira's full definition in `Dataset.jira_sheets` and only the 3 Wait exceptions in its
  `sheets`** (`flow_adapter.jira_rules/jira_workflows` give the references): a test that builds `Rules` from `ds.sheets` alone sees only the categories of the exceptions. Not done yet: the delivered `params/workflows.md` / `transitions.md` still hold the complete example. The Python path writes the Jira sheets it read (JiraStatusCatalog, JiraIssueTypes, JiraWorkflows, JiraTransitions in the VBA layout: `jira_workflows.sheet_rows` / `from_sheets`, headers pinned against `modJiraConfig.bas`; the Python reading keeps no status id, Category, IsEnd or Project: empty cells) and StatusRules (`Rules.entries` keep the source).
- **MetricItems and Reconciliation (AL, 2026-11-18, "c'est de la comptabilite").** Every figure can be traced back to its tickets. `ItemFlow` gets the trace columns
  `DonePIRow`, `DonePI` (+ `DonePIStart/End`, found in the key columns of `Metrics`: no circular reference), `Account` (the partition of the population: Done in a
  PI / Done outside the PIs / Removed / Open), `WhyNotInFlowTime` (Reopened, No valid start...), `BoundaryHours` (distance of DoneUtc to the nearest PI
  boundary); reference `flow/trace.py`. The sheet `MetricItems_from_excel` holds lists of SPILLED formulas side by side (Done in a PI: PI, Start, End, Team,
  Key, Type, DoneUtc, FlowTimeCounted, FlowTimeDays, WhyNotInFlowTime, ActiveDays, WaitDays, UnclassifiedDays, WorkTypeBucket; done but not counted with the
  reason; cut-off within 24 h; in process at the end of each PI, the tickets behind FlowLoadEnd and DistWip: ONE spilled formula in its first column (the
  other columns have no formula: BuildMetricItems skips an empty one), a PIs x candidates matrix (mode A the intervals of StatusIntervals, mode B the
  tickets of ItemFlow, the rule of `FlowLoadCheck.AtEnd`), the pairs of a team whose FlowLoadCheck.Reason is not "" left out, flattened with INDEX and
  CHOOSE (not TOCOL/HSTACK/CHOOSEROWS); reference `metric_checks.in_process_at_end`), `modFlowBuild.BuildMetricItems`, python `trace.metric_items`; the
  rows of a PI and team are its Velocity. **A reader of a list takes its column from `formulas.metricitems_column` / `metricitems_cell`** (the ledger of
  the Reconciliation, its cut-off control, `metric_blocks` of the Excel steps): a column added to a block moves the next blocks.
  The sheet `Reconciliation_from_excel` has the table `Reconciliation` (19 controls, in the order of `reconciliation.CONTROLS`: the tickets, the accounts,
  Velocity and Flow Time against the Done list, the Gap of the four flow check tables, Flow Load at the end of all PIs = the rows of the in-process list,
  the cut-off, the statuses, FeatureTypes, a start status per workflow kind with tickets, a Wait status, the histories, the existence of the done tickets);
  Control | Assertion | Expected | Found | Difference | Result OK/REVIEW; Expected and Found are a formula of their own per row, written BEFORE the table
  exists: **a formula typed in one cell of a table column fills the whole column**, which made all the rows equal), the census of the types (spilled from
  H1) and the parameters in force (first PI start, last PI end); reference `flow/reconciliation.py`; `modHealth.ReconciliationFindings` says
  `Reconciliation: n of m controls to review` and counts the `REVIEW` rows only (the cut-off control is `INFO`: `reconciliation.INFO_ASSERTIONS`); the
  unclassified statuses are listed by name from column O (`reconciliation.unclassified`). The art-metrics scenario types every list and control by hand.
- **One accounting table per flow metric (AL, 2026-11-22: "the same accountability checks as for predictability").** `FlowTimeCheck`, `FlowEfficiencyCheck`, `FlowLoadCheck`,
  `FlowDistCheck` (sheets `..._from_excel`; `FlowDistributionCheck_from_excel` would pass the 31 characters of an Excel sheet name), the keys of `Metrics`, reference
  `flow/metric_checks.py`, the same sheets in the Python path. Each holds a funnel of counts, a `Gap` between TWO INDEPENDENT paths (always 0: a recount of the same ItemFlow
  column would be 0 by construction and no mutation could fail it) and a `Reason` that is "" exactly where the metric is computable (the Excel scenarios assert it against
  `Metrics`). Flow Time: Done recounted from the intervals minus the left-out items (reopened / no start status in the rules / never entered the start status / back to the backlog after the start: AL 2026-11-24, the SAFe Program
  Backlog between Analyzing and Implementing; columns ExclNeverStarted, ExclBackToBacklog; a known anomaly holds one) vs `FlowTimeCount`.
  Flow Efficiency: Active and Wait days summed from `StatusIntervals` (`InCycle`) vs `ItemFlow`. Flow Load: the load at the end by SUMPRODUCT (mode A over `StatusIntervals`,
  B over `ItemFlow`) vs the COUNTIFS of `DailyLoad`; reasons no start status, every day after AsOf. Flow Distribution: COUNTIFS on the RAW `ItemFlow.WorkType` vs
  `DistDone* x Velocity` (in Python both sides go through `work_type_bucket`: there the Gap is 0 by construction, only Excel's is a real check), a `Note` when every done item is Unmapped (WorkTypeField empty, or no known work type). **The work-type bucket ignores case and keeps the canonical
  name on both sides** (`model.work_type_bucket`, nested IF of `WorkTypeBucket`: Excel's `=` counted "feature" as Feature, Python did not; a number is Unmapped, never a
  crash; the generated data holds "defect" and tickets with no work type, so the Excel scenarios see both). Hand-typed oracle in
  `tests/art_oracle.py` (`FLOW_*_CHECK`, with and without a start status); one Reconciliation control "Gap = 0" per table.
  **The note under the flow charts names the most frequent cause of its gaps (AL, 2026-11-24).** `FlowTimeCheck` and `FlowEfficiencyCheck` have a last column
  `Cause` (the Reason without its counts: `metric_checks.*.cause`, a property; for Flow Time the largest reason to leave the done items out, ties in the order of
  the Reason); `ChartSpec.causes` = (table, column) for flow_efficiency (FlowEfficiencyCheck[Cause]) (flow_load and its
  FlowLoadCheck[Reason] went with the Flow Load curve, 2026-12-08: the Cumulative Flow has no gap but the days after AsOf). `dashboard_spec.note_formula`: `n of m points are not computable (gaps) - most often (k of r rows of <sheet>): <cause>`,
  counted with MMULT of the equalities (no COUNTIF: a criterion over 255 characters or with a wildcard), the first met when two are as frequent
  (`most_often`, SORTBY keeps the order of UNIQUE); the list of every possible reason when no row has a cause; nothing after the count when there is no gap.
  The Python twin is `charts_svg.gaps_note(..., causes, table)`.
- **Python reference as oracle.** `flow/` (`intervals.py`, `itemflow.py`, `load.py`, `metrics.py`, `checks.py`) is a pure
  Python implementation of the same metrics and data checks. The scenarios in `tests/features/flow_excel.feature` run the
  real delivered workbook against the fake Jira and compare Excel with this reference **cell by cell** (Flow Load modes A
  and B). Keep the two sides in step: a formula change needs the reference change and vice versa.
