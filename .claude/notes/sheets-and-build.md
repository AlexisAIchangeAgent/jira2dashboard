# Sheets, build, parameters, Dashboard

Part of CLAUDE.md (section Architecture), moved here on 2026-11-29 to keep CLAUDE.md short: read this note before changing one of its subjects. The text is the one CLAUDE.md held; keep it up to date as CLAUDE.md was.

- **Sheet names say where the data comes from (AL, 2026-11-13).** `_from_user` = typed by the person (Config, Projects, Iterations, PIs, Workflows,
  Transitions), `_from_Jira` = read from the Jira API (Issues, StatusIntervals, IssueLinks, the `Jira...` proposals), `_from_excel` = calculated,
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
- **Parameters live in the workbook, never in code.** `params/*.md` (config, projects, workflows, transitions,
  iterations) are read and validated by `src/jira2dashboard/params/`, written into sheets, and read by VBA
  (`modParams`). Status names, team names and extract columns must not appear as literals in VBA (a guard test enforces it).
  `Config` columns: Parameter | Value | Example | Mandatory | Description (formulas read A and B; the rest by header). An empty Mandatory=True value
  stops the buttons before any call to Jira (`modParams.RequireMandatory`, error 608).
  A new Config parameter: its row in `params/config.md` and `params/model.CONFIG_PARAMETERS` (`test_params_match_docs`), `modLog.SHOWN_PARAMETERS`,
  the row count of `params.feature`, `mockjira/config.py` when the fake Jira answers it, and the parts `keep`/`skip` of `rovo_prompt` if Rovo must not ask it.
- **Controls of the parameter sheets (AL, 2026-11-29).** `src/jira2dashboard/params/controls.py` (pure spec), written by `params.write.write_controls` at the DELIVERY
  build only (the vba-tests workbook has none): a check box IN the cell (`Range.CellControl.SetCheckbox`, Microsoft 365) for ProxyWindowsAuth,
  IsUserProjectAdmin, OpenLogOnError, whose cell holds TRUE/FALSE (`IsYes` reads "Vrai"; `ParameterText` logs True/False); **a writer of such a cell
  writes a boolean** (`RovoCsvApply` when the cell is a Boolean, `mock_workbook.write_config`, `set_config` of the Excel steps): a text hides the box.
  Lists (data validation) for FlowLoadMode, PredictabilityMode, LogLevel; a date validation 2000-2099 on AsOf and Start/End of Iterations and PIs (rows
  2-500); three Form spinners right of AsOf (`spinAsOfYear/Day/Hour` -> `modActions.SpinAsOf*` -> `modParams.SpinAsOf`, `ShiftMoment`): a spinner
  holds at most 30 000, so it has NO linked cell, its macro reads how far it moved from `SPIN_MIDDLE` and puts it back. **A validation formula is read
  in the language of Excel** (COM too): "73050.99999" is refused on the French PC, a list is joined with `Application.International[xlListSeparator]`
  (";" here): keep the bounds whole serials. Scenarios: `config_controls.feature`.
- **Dashboard and Charts.** Top left, one under the other (AL's order): the progress bar `A2`, the buttons Prompt for Rovo
  `A3`, Load settings CSV `A5`, Read the Jira configuration `A7`, Propose values from Jira `A9`, then the three steps `1. Extract from Jira` `A11`,
  `2. Compute the metrics` `A13`, `3. Draw the charts` `A15`, Cancel `A17`, and last Figures for Rovo `A19` (AL, 2026-11-29) (cells and captions in
  `dashboard_spec`, the captions also in `modActions`: a test). A
  final status is `Title | Name: value | ...`: `A22` (name `dashStatus`) shows the title and `A23:B42` one row per field (`modText.StatusParts`, `modActions.ShowProgress`; `ProgressSnapshot` rebuilds the line from the
  cells for the tests). The 10 charts, their notes and the team selector `B2` (name `dashTeam`) are on the sheet `Charts`, made
  at build after the Dashboard (`CHARTS_SHEET` of `modFlowBuild`/`modActions` = `dashboard_spec.CHARTS_SHEET`, a test pins it). The 5
  charts of the Features per iteration are on the sheet `IterationCharts` (right after `Charts`; `ChartSpec` has a column `Sheet`, the
  rows of `IterationCharts` come BEFORE the daily curve: its block of `ChartData` is the longest, so it stays last; the helper
  `chart_blocks` of the Excel steps follows that order). **An iteration where nothing was done** (AL, 2026-11-17: every Feature deferred,
  say) has Velocity 0 (no bar) and Flow Time / Flow Efficiency "not computable" (a gap, never 0): `ChartSpec.labels` (plan column `Labels`,
  text "yes", `modFlowBuild` FLB49) writes the value above the bars of the first series (the ART) on the Velocity chart only, and the note
  under the chart says why (`ChartSpec.zeros`: "N of M points are 0 - no item was done (no bar)"; `reason=NO_ITEM_DONE` under Flow Time,
  p85 and Flow Efficiency; `charts_svg.gaps_note` is the Python twin). `-Run` and `manual-test` use `out\release`: run `build` first after a VBA change.
- **User manual.** `src/jira2dashboard/manual.py` (pure text) is written by `flow/sheets.write_manual` at the delivery
  build: the first steps on the Dashboard from T1, and the sheet `Manual`. Update it when a button, sheet or step changes. AL, 2026-11-24: short
  lines (a test pins at most 420 characters a line, 10 500 for the sheet, 1 300 for the first steps), one section per button in the order of the
  Dashboard, and the section "Check the figures" (the guide: status, Reconciliation, the check tables, MetricItems, compare with Jira, correct in
  Workflows then 2 and 3); the counts of controls and data checks come from `reconciliation.CONTROLS` and `checks.CHECKS`.
- **COM layer.** `excel/com.py` holds the pure helpers and `excel_session`; `testbench/` builds, compiles and runs the VBA
  tests; `testbench/children/` scripts run as separate processes by path. Files omitted from coverage because they need
  COM: `flow/sheets.py`, `cli/check_machine.py`, `cli/diagnose.py`, `mockjira/__main__.py`, and the `build*`/`main` functions (see
  `pyproject.toml`).
