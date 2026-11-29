# The metrics and their checks

Part of CLAUDE.md (section Architecture), moved here on 2026-11-29 to keep CLAUDE.md short: read this note before changing one of its subjects. The text is the one CLAUDE.md held; keep it up to date as CLAUDE.md was.

- **Feature Predictability (AL's decision, 2026-11-12).** A variant of Flow Predictability, whose SAFe definition (business
  value of the PI objectives, `docs/` section 2.2) stays as a chart, not computable. **Since 2026-11-16 (AL) a PI is judged on
  what was ENGAGED at its start, read in the changelog of the PI field, not on the PI field as it is now** (a Feature deferred
  later, PI emptied or moved, would leave the denominator; one added later would inflate it). Per PI of the sheet `PIs`, for the
  ART: planned = the Features (`FeatureTypes`) that carry the PI at the start of its first iteration (the baseline), done =
  released in an iteration of the PI (`PredictabilityMode` A, default: among the planned; B: also the added); a cancelled Feature
  stays planned, not done; nothing planned = a gap. Both come from the table `IterationFeatures` (one row per iteration x PI that
  holds its start x team: the ART, then the teams of the Features = their Team field; Engaged, Added, Deferred, Released,
  ReleasedPlanned, ReleasedAdded, CarryOver, with Engaged(next) = CarryOver), itself counted by COUNTIFS on `PIIntervals` (raw,
  written from the changelog by `modFlow.PiIntervalRows`: one row per stretch in which an issue carried a PI, touching stretches of
  the same PI merged). Reference `flow/pi_history.py`, `flow/iteration_features.py`, `flow/metrics.pi_predictability`; a PI with no
  iteration has no baseline (a gap). Existing metrics keep Features under the team ART; `FeatureTeam` is for this table only. Then
  the PIs that Features carry but `PIs` lacks, not computable, counted by the PI field as it is now (AL, 2026-11-12; `modFlowBuild.FeaturePis`).
  **Any name is a PI and the PIs come by Start (AL, 2026-11-25):** DC29 (the format `PI#XX-YYYY`) is gone, DC17 = a Feature with an empty PI; the PIs with
  dates by Start then name (`model.ordered_pis` = `modFlowBuild.DatedPis`: the keys of PIMetrics, the PIs of an iteration, DonePI), the others after them in
  the natural order of the names (`model.pi_sort_key` = `modFlowBuild.PiSortKey`, the same text, typed lists in `test_pi_order` and `T_PiSortKey`). **A row of `PIs` with no Start and no End (AL, 2026-11-25: v0.18.2 stopped with
  J2D-CFG-013)** counts as a PI the sheet lacks (`modParams.PiWithoutDates` = `params.model.pi_without_dates`, `CheckSettings.undated_pis`; DC18 never
  judges its Features), the health field `PIs without dates` names it; one date alone still stops (710). Load settings CSV writes a PI cell that holds a
  list as one row per PI (`modParams.OnePiPerRow`). The manual-test copy declares both PIs of the generator (its Features are
  created before the PIs start, in the generator, so that they are engaged). Table `PIMetrics` (`formulas.PIMETRICS_COLUMNS`; keys
  `modFlowBuild.PiNames`), chart point `dashboard_spec.pi_point`, the 5 charts of the sheet `IterationCharts`
  (`dashboard_spec.ITERATION_CHARTS`, `ChartSpec` column `Sheet`) and their SVG in `charts_svg`. Known and left: a Feature done in
  an iteration where it left the PI and came back counts twice in the workbook (`iteration_features._flags`; pinned by no scenario).
  Names are not escaped: a team or a PI name with `*`, `?`, `~` or a leading `=`, `<`, `>` is read as a wildcard or an operator by
  `COUNTIFS`, which also ignores case and trims only the ends by `TRIM` (Excel) / `TrimWhite` (VBA) / `.strip()` (Python) differently
  for inner double spaces and non-breaking spaces; a team named `(none)` would match the Features without a team (`PIIntervals.FeatureTeam`).
  The PI figures are sums of iteration rows: PIs and iterations that do not tile each other (an iteration that starts outside every PI,
  a Feature done after the last iteration of its PI) leave figures out; the PIs of the manual-test copy share one window, so each
  iteration has a row per PI.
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
  the last sprint. The table `VelocityCheck` (sheet `VelocityCheck_from_excel`, the keys of `Metrics`, reference `flow/velocity_check.py`) counts the Velocity again
  from the intervals of `StatusIntervals`: `Velocity`, `VelocityFeatures` (types of `FeatureTypes`: **the team ART is every issue of the Program project, `Velocity`
  has no type filter**), `CreatedDone` (done because CREATED in an IsEnd status: no change in the changelog), `ChangedToEnd` / `ChangedToEndFeatures` (changes into
  IsEnd, one per change), `ReopenedLater`, `Gap` = Velocity - CreatedDone - (ChangedToEnd - ReopenedLater), always 0. Helper `StatusIntervals.ItemIsFeature`.
  `Reason` (AL, 2026-11-24; a property of the Python row, `velocity_reason`, TEXTJOIN in Excel): why the Velocity differs from Jira's count of the changes into an
  end status (created done, closed then reopened, other types of the Program), or that nothing was done; "" when it is that count.
  Hand-typed cases in `tests/unit/test_velocity_check.py`; `flow_excel.feature` (cell by cell) and `art_metrics_excel.feature` (= the oracle's Velocity).
- **The ART counts the Features only (AL, 2026-11-18).** `ItemFlow.Team` of a Program ticket is `ART` when its type is in `Config.FeatureTypes`, else `ART (other types)`
  (`flow/model.OTHER_TYPES`, `program_team`; formula `formulas.ITEMFLOW_COLUMNS` Team; Python `flow_adapter.to_flow_issues` reads FeatureTypes from the sheet Config,
  `mapping.flow_issue/extracted(feature_types)` from the settings). No metric counts the other team (the teams list is ART + the Team projects), they stay in ItemFlow
  (findable by key), the data checks and `VelocityCheck.OtherTypes`; `PIStatusTime` reads `Team = ART`, not the workflow; the Python `fill_teams` leaves the other team out.
  `modHealth.NotFeatures` says `Not Features: N of M` and, when the ART has no Feature, that `FeatureTypes "X" matches no ticket` (the client's type is "Fonctionnalité",
  the delivered default stays `Feature`). Scenario art-metrics holds 3 Program sub-tasks (TTT-26..28) that no ART figure counts. Sub-tasks of Team projects are still counted.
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
  `DoneIteration` (+ `DoneIterationStart/End`, found in the key columns of `Metrics`: no circular reference), `DonePI` (from `PIMetrics`), `Account` (the partition of the
  population: done in an iteration / done outside the iterations / left out: not a Feature / removed / open), `WhyNotInFlowTime` (Reopened, No valid start),
  `BoundaryHours` (distance of DoneUtc to the nearest iteration boundary); reference `flow/trace.py`. The sheet `MetricItems_from_excel` holds three lists of SPILLED
  formulas side by side (columns A.. Done in an iteration: Iteration, Start, End, Team, Key, Type, DoneUtc, FlowTimeCounted, FlowTimeDays, WhyNotInFlowTime,
  ActiveDays, WaitDays, UnclassifiedDays, WorkTypeBucket (2026-11-24); P.. done but not counted with the reason; W.. cut-off within 24 h; AC.. in process at the end of
  each iteration, the tickets behind FlowLoadEnd and DistWip: ONE spilled formula in its first column (the other columns have no formula: BuildMetricItems skips an empty
  one), an iterations x candidates matrix (mode A the intervals of StatusIntervals, mode B the tickets of ItemFlow, the rule of `FlowLoadCheck.AtEnd`), the pairs of a team
  whose FlowLoadCheck.Reason is not "" left out, flattened with INDEX and CHOOSE (not TOCOL/HSTACK/CHOOSEROWS); reference `metric_checks.in_process_at_end`; LET names
  `r`/`c` are refused by Excel (R1C1), use `rw`/`cl`; measured 0.043 s for the MetricItems step on 890 intervals, 0.040 s before), `modFlowBuild.BuildMetricItems`,
  python `trace.metric_items`; the rows of an iteration and team are its Velocity. **A reader of a list takes its column from `formulas.metricitems_column` /
  `metricitems_cell`** (the ledger of the Reconciliation, its cut-off control, `metric_blocks` of the Excel steps): a column added to a block moves the next blocks.
  The sheet `Reconciliation_from_excel` has the table `Reconciliation` (20 controls since 2026-11-24: + a start status per workflow kind with tickets, a Wait status, the Gap of the
  four flow check tables, and CarryOver of IterationFeatures = the Engaged of the next iteration of the same PI and team: `iteration_features.carry_over_gap`, an
  XLOOKUP of End|PI|Team in Start|PI|Team, a gap or another PI not judged; NOT Engaged + Added - Deferred - Released = CarryOver, which is the formula of the column
  itself and could never fail; an Excel step types one Engaged over by hand and sees the control find 1; Flow Load at the end of all iterations = the rows of the
  in-process list of MetricItems (`SUM(Metrics[FlowLoadEnd])` against the rows of its spill); Control | Assertion | Expected | Found | Difference | Result OK/REVIEW, in the order
  of `reconciliation.CONTROLS`; Expected and Found are a formula of their own per row, written BEFORE the table exists: **a formula typed in one cell of a table column fills
  the whole column**, which made all the rows equal), the census of the types (spilled from H1) and the parameters in force; reference `flow/reconciliation.py`;
  `modHealth.ReconciliationFindings` says `Reconciliation: n of m controls to review` and counts the `REVIEW` rows only (the cut-off control is `INFO`: `reconciliation.INFO_ASSERTIONS`);
  the statuses control counts the tickets that are not in "ART (other types)" and the unclassified statuses are listed by name from column O (`reconciliation.unclassified`). The art-metrics scenario types every list and control by hand.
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
  the Reason); `ChartSpec.causes` = (table, column) for flow_time, flow_time_p85 (FlowTimeCheck[Cause]), flow_efficiency (FlowEfficiencyCheck[Cause]) and
  flow_load (FlowLoadCheck[Reason]). `dashboard_spec.note_formula`: `n of m points are not computable (gaps) - most often (k of r rows of <sheet>): <cause>`,
  counted with MMULT of the equalities (no COUNTIF: a criterion over 255 characters or with a wildcard), the first met when two are as frequent
  (`most_often`, SORTBY keeps the order of UNIQUE); the list of every possible reason when no row has a cause; nothing after the count when there is no gap.
  The Python twin is `charts_svg.gaps_note(..., causes, table)`.
- **Python reference as oracle.** `flow/` (`intervals.py`, `itemflow.py`, `load.py`, `metrics.py`, `checks.py`) is a pure
  Python implementation of the same metrics and data checks. The scenarios in `tests/features/flow_excel.feature` run the
  real delivered workbook against the fake Jira and compare Excel with this reference **cell by cell** (Flow Load modes A
  and B). Keep the two sides in step: a formula change needs the reference change and vice versa.
