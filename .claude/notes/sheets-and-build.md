# Sheets, build, parameters, Dashboard

Part of CLAUDE.md (section Architecture), moved here on 2026-11-29 to keep CLAUDE.md short: read this note before changing one of its subjects. The text is the one CLAUDE.md held; keep it up to date as CLAUDE.md was.

- **Sheet names say where the data comes from (AL, 2026-11-13).** `_from_user` = typed by the person (Config, PIs, Workflows, Transitions, IssueTypes since 2026-12-07; Projects and
  Iterations removed 2026-12-06), `_from_Jira` = read from the Jira API (Issues, StatusIntervals, IssueLinks, the `Jira...` proposals), `_from_excel` = calculated,
  drawn or written by the workbook (Charts, Metrics, ItemFlow, Dashboard, Manual, Steps, the plan sheets...). The code keeps the LOGICAL names (`Config`,
  `Issues`; the Excel tables too: `Issues[Key]`) and converts at the edge: `sheet_names.of(name)` in Python, `modText.SheetName(name)` in VBA (both idempotent,
  an unknown name such as a test's scratch sheet comes back unchanged; `LogicalSheet` goes back). The three lists must be the same on both sides
  (`tests/unit/test_sheet_names.py`); a new sheet is added to both, then to the scenario "chaque feuille ... suffixe". **A text the person sees that sends
  them to a sheet names the REAL sheet** (AL, 2026-11-26: "of the sheet Projects" sent him to a sheet called `Projects_from_user`): `SheetName(...)` / `ws.Name`
  in VBA, `S.of(...)` in Python, the literal real name in a VBA `Const` and in a text both sides compare. `tests/unit/test_sheet_names_in_messages.py` reads every
  string literal (VBA without modTests and comments, Python without docstrings, the fake Jira and the dev tools) and refuses "sheet Config", "the Config
  sheet", "in Config", "Config: ..."; its `ALLOWED` names the exceptions (field and check names, keys of formulas, log lines). Never name a VBA variable or parameter like a procedure (VBA ignores case: `sheetName` hid `SheetName`,
  `readWorkflows` hid `ReadWorkflows`; only `vba-tests` shows it, as COMPILE_FAILED).
- **Python generates, Excel computes.** `src/jira2dashboard/build_workbook.py` writes the parameter sheets, the empty raw
  sheets and a *plan*, injects the `vba/*.bas` modules and compiles them. VBA writes only raw data (`Issues`,
  `StatusIntervals`); **every figure is an Excel formula** in a table (`ItemFlow`, `DailyLoad`, `Metrics`, `DataChecks`).
- **Formulas and charts are data.** `flow/formulas.py` and `flow/dashboard_spec.py` hold the formula text and chart
  descriptions (pure, tested without Excel). `flow/blueprint.py` writes them into the sheets `FlowFormulas`
  (Table|Column|Formula; empty Formula = a values column), `ChartSpec` and `ChecksSpec`. After each extraction VBA
  `modFlowBuild.BuildFlowSheetsIn` rebuilds all tables, formulas and charts from those sheets, sized to the new data.
  Add a metric or check by editing the plan, not VBA.
- **Parameters live in the workbook, never in code.** `params/*.md` (config, pis, workflows, transitions, issuetypes) are read and validated by `src/jira2dashboard/params/`, written into sheets, and read by VBA
  (`modParams`). Status names, team names and extract columns must not appear as literals in VBA (a guard test enforces it).
  `Config` columns: Parameter | Value | Example | Mandatory | Description (formulas read A and B; the rest by header). An empty Mandatory=True value
  stops the buttons before any call to Jira (`modParams.RequireMandatory`, error 608).
  A new Config parameter: its row in `params/config.md` and `params/model.CONFIG_PARAMETERS` (`test_params_match_docs`), `modLog.SHOWN_PARAMETERS`,
  the row count of `params.feature`, `mockjira/config.py` when the fake Jira answers it.
- **Controls of the parameter sheets (AL, 2026-11-29).** `src/jira2dashboard/params/controls.py` (pure spec), written by `params.write.write_controls` at the DELIVERY
  build only (the vba-tests workbook has none): a check box IN the cell (`Range.CellControl.SetCheckbox`, Microsoft 365) for ProxyWindowsAuth,
  IsUserProjectAdmin, OpenLogOnError, whose cell holds TRUE/FALSE (`IsYes` reads "Vrai"; `ParameterText` logs True/False); **a writer of such a cell
  writes a boolean** (`mock_workbook.write_config`, `set_config` of the Excel steps): a text hides the box.
  Lists (data validation) for FlowLoadMode, PredictabilityMode, LogLevel, and the Role of `IssueTypes` rows 2-500 (Feature, Team, Sub-task); a date validation 2000-2099 on AsOf and Start/End of PIs (rows
  2-500; AL, 2026-12-08: there also the format `yyyy-mm-dd`, `controls.DATE_FORMAT` through `put_en_us`, else a date written by a macro or pasted
  shows its serial 46174, and an input message `DATE_HINTS`, since Excel for Windows has no date picker in a cell); three Form spinners right of AsOf (`spinAsOfYear/Day/Hour` -> `modActions.SpinAsOf*` -> `modParams.SpinAsOf`, `ShiftMoment`): a spinner
  holds at most 30 000, so it has NO linked cell, its macro reads how far it moved from `SPIN_MIDDLE` and puts it back. **A validation formula is read
  in the language of Excel** (COM too): "73050.99999" is refused on the French PC, a list is joined with `Application.International[xlListSeparator]`
  (";" here): keep the bounds whole serials. Scenarios: `config_controls.feature`.
- **Dashboard and Charts.** Top left, one under the other (AL's order): the progress bar `A2`, then the three steps `1. Extract from Jira` `A3`,
  `2. Compute the metrics` `A5`, `3. Draw the charts` `A7`, Cancel `A9` (the Rovo buttons: removed 2026-12-06; Read the Jira configuration and
  Propose values from Jira: removed 2026-12-07, AL) (cells and captions in
  `dashboard_spec`, the captions also in `modActions`: a test). A
  final status is `Title | Name: value | ...`: `A22` (name `dashStatus`) shows the title and `A23:B42` one row per field (`modText.StatusParts`, `modActions.ShowProgress`; `ProgressSnapshot` rebuilds the line from the
  cells for the tests). The 8 charts, their notes and the team selector `B2` (name `dashTeam`) are on the sheet `Charts`, made
  at build after the Dashboard (`CHARTS_SHEET` of `modFlowBuild`/`modActions` = `dashboard_spec.CHARTS_SHEET`, a test pins it). Every chart but the Cumulative Flow and the Flow Time histogram has the PI on its
  X axis (AL, 2026-12-06; the sheet `IterationCharts` and its 5 charts are gone); the Cumulative Flow stays last: its block of `ChartData` is the
  longest (the helper `chart_blocks` of the Excel steps follows that order). **The Cumulative Flow** (AL, 2026-12-08, SAFe figure 9; it replaced
  the curves Flow Load per PI and per day): stacked areas (type 76) of the team of the selector `dashTeam`, one row per day of the PIs up to the
  last day before AsOf (`DaysBeforeAsOf`: a stacked area draws #N/A as 0, so no row after AsOf), the count at the end of the day (t = day + 1 +
  half a second) of the `StatusIntervals` that hold t. Bands from the bottom: `Done` (category Done), one per status in process (Active, Wait,
  Unclassified) from the last of the flow to the first, `Backlog` (category Backlog, and the statuses in process of an item not started yet:
  the rule of Flow Load mode A, so the bands between Done and Backlog sum to its load); Removed has no band. The statuses of each team (and of
  "All teams") are written by `CfdStatuses` at the build in two lists of `ChartData` (right of the selector list, "Teams of the Cumulative Flow"
  and "Statuses in process"), ordered by the earliest Seq then the name, two spellings of a case one status; the header of each band is a
  formula on `dashTeam` (plan column `Header`), so the legend and the points follow the selector, a band the team does not use is "" and 0.
  The chart has `max(statuses of a team) + 2` series. Its rows are counted at 3. Draw but its points read AsOf live (parity check,
  2026-12-08): an AsOf moved back leaves #N/A rows at the end (drawn as 0), one moved forward adds no day, until the next Draw (the manual
  says Compute then Draw after AsOf); so the note reads the last row whose Done is a number, not the last row. Its note gives the last day (in process, done, backlog); reference
  `flow/cumulative_flow.py`, the Python path draws it for `--team`. The label of `Charts!A2` names both charts the selector drives. **The Flow Time histogram** (AL, 2026-12-08, SAFe Measure and Grow
  figure 8; it replaced the curves Flow Time median and p85): the Features done in a PI and counted in Flow Time, every PI together, per range of 5
  days (axis `bin`, plan column `Bins` "5;120": width; first day of the last range, which counts 120 days and more and reads "120+"; a half second
  of margin on both bounds), its note the average and median (`dashboard_spec.histogram_note`, reference `flow/flow_time_histogram.py`). Its 25 rows
  make every block of `ChartData` 25 rows high at least (`BuildCharts` takes the largest of the PIs and the ranges; `chart_blocks` the same). **A PI where nothing was done** (AL, 2026-11-17: every Feature deferred,
  say) has Velocity 0 (no bar) and Flow Time / Flow Efficiency "not computable" (a gap, never 0): `ChartSpec.labels` (plan column `Labels`,
  text "yes", `modFlowBuild` FLB49) writes the value above the bars of the first series (the ART) on the Velocity chart only, and the note
  under the chart says why (`ChartSpec.zeros`: "N of M points are 0 - no item was done (no bar)"; `reason=NO_ITEM_DONE` under Flow Efficiency; `charts_svg.gaps_note` is the Python twin). `-Run` and `manual-test` use `out\release`: run `build` first after a VBA change.
- **User manual.** `src/jira2dashboard/manual.py` (pure text) is written by `flow/sheets.write_manual` at the delivery
  build: the first steps on the Dashboard from T1, and the sheet `Manual`. Update it when a button, sheet or step changes. AL, 2026-11-24: short
  lines (a test pins at most 420 characters a line, 10 500 for the sheet, 1 300 for the first steps), one section per button in the order of the
  Dashboard, and the section "Check the figures" (the guide: status, Reconciliation, the check tables, MetricItems, compare with Jira, correct in
  Workflows then 2 and 3); the counts of controls and data checks come from `reconciliation.CONTROLS` and `checks.CHECKS`.
- **COM layer.** `excel/com.py` holds the pure helpers and `excel_session`; `testbench/` builds, compiles and runs the VBA
  tests; `testbench/children/` scripts run as separate processes by path. Files omitted from coverage because they need
  COM: `flow/sheets.py`, `cli/check_machine.py`, `cli/diagnose.py`, `mockjira/__main__.py`, and the `build*`/`main` functions (see
  `pyproject.toml`).
