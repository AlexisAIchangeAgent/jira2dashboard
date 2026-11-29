# Rovo: prompt, settings CSV, figures, agents

Part of CLAUDE.md (section Architecture), moved here on 2026-11-29 to keep CLAUDE.md short: read this note before changing one of its subjects. The text is the one CLAUDE.md held; keep it up to date as CLAUDE.md was.

- **Prompt for Rovo (button, VBA).** `src/jira2dashboard/rovo_prompt.py` (pure text) is written at build into the sheet
  `RovoPromptSpec` (Part | Name | Text); `modParams.WriteRovoPrompt` (button `modActions.BtnRovoPrompt`, cell `A3`) turns it into the
  sheet `RovoPrompt`: Config read live (name, mandatory, meaning, example, never the Value), each sheet with its header, and the CSV
  format asked of Rovo (Sheet, Row, Column, Value, Note). No clipboard call (the VBA creates only two COM objects): the lines are selected.
  Rovo knows no data-check code: the Config descriptions (`params/config.md`, copied into the prompt as they are) name a check by its
  exact title, never DC01 (`tests/unit/test_rovo_prompt.py` pins it). **Since 2026-11-23 (AL) the prompt asks only what the workbook cannot read
  in Jira:** no connection parameter at all, not even named (spec part `keep`: `PROTECTED`, which the CSV load refuses; part `skip`: `CONNECTION_SETTINGS`
  IsUserProjectAdmin, TimeoutSeconds, MaxRetries and `FROM_JIRA`, the field ids, issue-type lists and BlocksLinkType that Propose reads), and no sheet
  Iterations (sprints) nor Transitions (moves): the sheets asked are Projects, PIs and the exceptions of Workflows (Workflow = Team or Feature). Part
  `load` (`LOADED_TOO`) keeps Iterations and Transitions loadable from a CSV (the configuration CSV of the fake Jira, `mock_workbook.CSV_SHEETS`).
  The button Load settings CSV (`BtnLoadRovoCsv`, cell `A5`: a dialog at each click, opened in the folder of the workbook, the CSV in any folder; `ImportRovoCsvFile(path)` is its work without the dialogs) reads Rovo's CSV
  (`modParams.ParseCsv`, `RovoCsvRead`, `RovoCsvApply`: comma, semicolon or tab, UTF-8 with or without BOM): Config gets the Value
  of each parameter named, every other sheet of the file has all its rows replaced; UNKNOWN, empty and the token placeholder are
  not loaded.
- **Figures for Rovo (button, VBA, AL 2026-11-29: the code file of v0.21.0 was about 505 000 characters; "the simplest: give every table of computed
  metrics the charts are made from").** It REPLACES VBA code for Rovo (v0.21.0: the hidden sheet `VbaCode` and `vba_code.py` are gone, `git show cfa2e6d:src/jira2dashboard/vba_code.py`;
  its error 635 `J2D-ROVO-006` is retired), which replaced the Debug prompt for Rovo of v0.20.0. The button (`modActions.BtnRovoDebug`, cell `A19`, caption
  `Figures for Rovo`) runs `modRovoDebug.WriteFigures`: the title, the version, what the file holds (which chart reads which table), then one section per
  table of `FIGURE_TABLES` = `rovo_figures.TABLES` (Metrics, PIMetrics, IterationFeatures, PIStatusTime, DailyLoad, the five check tables, Reconciliation):
  `===== <sheet> (n rows) =====`, the header, one line per row (a blank row left out), cells joined by " | ", into `rovo-debug\figures.txt` next to the
  workbook (`RovoDebugFolder`; UTF-8 without BOM by `WriteUtf8File`, LF; the lines joined once; `vba-code.txt` of the old button deleted). A cell by
  `FigureCell` = `rovo_figures.cell_text`, the same in every language: a number rounded to 6 decimals with a dot, no exponent (`Str$`, never `CStr`), a
  date ISO to the nearest second, True/False, an error as Excel shows it. A missing table = error 712 `J2D-FLOW-007` (2. Compute first), before anything is
  written. The log gets counts only (no path). `rovo_figures.feature` compares the file of the real workbook (art-metrics, about 43 000 characters) with
  `file_text` of the same tables read through COM, character by character; `T_RovoFigures` (right after `T_FlowBuild`) the small cases.
- **Rovo side (md only, no code).** `rovo/` holds the master copies of the Rovo Studio agents. `rovo/rovo-guide.md` is
  the current guide; `docs/rovo-guide.md` is frozen. Steering is hybrid: the workbook computes, and the RTE publishes
  the figures on the page `rovo/confluence_flow_metrics_page.md`. The agent `rovo/rovo_train_steering.md` reads that
  page and never computes a metric; its skills are in `rovo/skills/`. The page template copies the column names of
  `METRICS_COLUMNS` and `DATACHECKS_COLUMNS` and the chart titles: update it when they change.
  Label every Rovo fact Documented / Community / Verify in UI / Proposal; the check coverage of `rovo/rovo-guide.md`
  section 3 (11 exact, 8 partial, 1 to test, 8 workbook only; DC29 removed 2026-11-25) is the reference for the other `rovo/` files. Research
  behind them: `C:\dev\reports\Agents Rovo Studio et métriques.md` (outside the repo).
