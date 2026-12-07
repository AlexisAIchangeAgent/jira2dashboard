# The scenario art-metrics

Part of CLAUDE.md (section Architecture), moved here on 2026-11-29 to keep CLAUDE.md short: read this note before changing one of its subjects. The text is the one CLAUDE.md held; keep it up to date as CLAUDE.md was.

- **Scenario `art-metrics` (AL, 2026-11-16).** `mock-jira --scenario art-metrics` / `mock-workbook --scenario art-metrics`
  (`mockjira/art_metrics.py`, `scenarios.py`): 25 Features of the project `TTT` over 4 PIs (`PI-1`..`PI-4`, 126 days; the data is laid on 6 iterations
  of 21 days per PI, no gap, but every metric is per PI since 2026-12-06 and the workbook has no sheet of the iterations), workflow `program-workflow` (Jira side; the sheets keep `Feature`), PI field history and the Iteration field in the
  changelog/fields (`FieldChange`), 3 teams in the Team field, deferrals (PI emptied or moved to `PI-5`) and ft-25 added during PI-4. Every
  expected number is typed BY HAND in `tests/art_oracle.py` (oracle L0): unit tests, `art_metrics.feature` (Python path) and
  `art_metrics_excel.feature` (the real workbook, also against the reference cell by cell) compare to it, never only to `flow/`.
  **A scenario is a SEPARATE INSTANCE with only its own data (AL, 2026-11-17).** Its parameter sheets are built from its own text
  (`art_metrics.sheets()`): its Filter names the project `TTT` alone (the legends of its charts show `ART` and `TTT`, never `AAA`...),
  Workflows and Transitions = the Feature workflow alone, its own PIs; only Config (the product's list of
  parameters and columns) come from `params/`. Its `FieldIds` keep only the fields it uses (PI, Team, Work type, and a Jira field Iteration that no metric reads; the others are
  `None`: not in `/field`, not in the issues, empty in its Config). The rules of `params/model.shape_problems` need no Team workflow.
  Its 3 sub-tasks of `TTT` (TTT-26..28) are no Feature: since 2026-12-06 they count in the team `TTT` (`art_oracle.SUBTASK_VELOCITY`). Its fake Jira listens on its own
  port (`Scenario.port` = 8101; the generic one keeps 8099, both can run), its copy is `out\manual_test\art-metrics\jira2dashboard4art-metrics.xlsm`
  (own `logs\`; `mock_workbook.copy_path`, `fill_workbook` is the one writer of the parameter sheets, also used by the Excel
  steps). **Run it alone:** `scripts\manual-test.ps1 -Scenario art-metrics` (fake Jira + copy + Excel, you click; `-Python` = no macro) or
  `-Scenario art-metrics -Run` (nothing to click: `mock-workbook --scenario art-metrics --run` serves it in-process, extracts with the
  macros, exports the charts to `out\manual_test\charts\art_metrics\`, saves the copy with its results, closes Excel, opens the page);
  `start-mock.ps1 -Scenario NAME` is the fake Jira alone. The page `index.html` of `charts\art_metrics` opens with the report **expected
  (worked out by hand) / obtained (workbook)**: 60 lines (Feature Predictability of each PI, Velocity per PI of the ART and of `TTT`,
  Flow Time, Flow Efficiency, Cycle time by status, the four accounting tables FlowTimeCheck... of the ART: `CHECK_TABLES`), the sections that differ open and the lines that differ first (`tests/art_report.py`, pure `sections` /
  `render`, `report_for_workbook` reads the tables through COM; the oracle stays in `tests/art_oracle.py`). The Excel test writes it
  and asserts that every line is OK; `--run` loads it from `tests/` by path (`mock_workbook.report_builder`, none outside a checkout). `ps1` ports: `$ScenarioPort` must equal `Scenario.port` (a test pins it).
