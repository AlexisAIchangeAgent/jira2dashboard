# Support codes, logs, health, column types

Part of CLAUDE.md (section Architecture), moved here on 2026-11-29 to keep CLAUDE.md short: read this note before changing one of its subjects. The text is the one CLAUDE.md held; keep it up to date as CLAUDE.md was.

- **Support codes.** Every error shown or logged carries `J2D-<AREA>-<NNN>` (`CFG`, `JIRA`, `NET`, `DATA`, `FLOW`, `ROVO`, `SYS`, `VBA`, `GEN`):
  the table is `src/jira2dashboard/error_codes.py` (code, vba number, meaning, cause, check, what support asks), shown in the sheet
  `ErrorCodes`; `modLog.ErrorCode(number, description)` is the VBA rule (602 has two causes: BaseUrl check, HTTP status = `JIRA-<status>`,
  status 0 = `NET-<WinHTTP error>`), `error_codes.code_of_vba` and `standalone.support_code` the Python one. A new `Err.Raise vbObjectError + n`
  needs its `Case n` in `ErrorCode` and a row in the table (`test_error_codes.py` fails otherwise); a code is never reused or renumbered:
  a retired one keeps its row and its `Case`, its meaning starting `Retired on <date> (vX.Y.Z only): `.
  The scripts use `J2D-SCR-nnn` (every `Fail`, `throw` and unknown-argument message of `scripts\*.ps1` carries one: a test pins it), `diagnose` lists
  its `Findings` as `J2D-SYS-02x` with the line `Codes to quote to the support`, `check-machine` prints `J2D-SYS-040` on a FAIL.
- **Logs.** VBA (`modLog`): the version of the workbook on the `RUN` line (hidden name `J2D_Version`, written at build by
  `version.py`: commit and date, plus the version given by `release.ps1`), `PARAM` lines right after `RUN` (`LogParameters`: each Config row in clear
  but BaseUrl, Email, ApiToken, ProxyServer and ProxyBypass, which read `(set)`/`(empty)`; the Filter in clear since 2026-11-26, AL: the scope
  of the figures, and `diagnose` leaves the PARAM lines out of a support ticket; `SHOWN_PARAMETERS`, compared with
  `CONFIG_PARAMETERS` by `test_vba_log_guard.py`: a new parameter is masked until added there), the time at the end of each `END` line and of
  `RUN end`, a `RETRY` line before each new attempt of a call to Jira (`modHttp.RetryText`), the code on `RUN end stopped <code>`, and a `WARN J2D-DATA-003` line when status changes are left out because their date cannot be read (the count and the
  shape of the values, digits and letters masked: `modFlow.DateShape`, `mapping.date_shape`; an Empty date once made a negative DATE of a duration, which Excel
  refuses to write: error 7 "Out of memory" at the write of `StatusIntervals`). Python: the same,
  every Config value but the token. Keep a new step in a `LogBegin`/`LogEnd` pair; the Excel scenarios check the shape of a run (`logged_run` in
  `tests/steps/test_flow_excel.py`). `diagnose` quotes the end of the VBA log without its `PARAM` lines (it goes into a support ticket).
  What 1. Extract from Jira wrote into the parameter sheets (AL, 2026-12-07), counts only, the same words on both paths: `END Jira fields and link
  types: n fields, n cells of Config_from_user from Jira`, `INFO issue types from Jira: n types, n rows of IssueTypes_from_user from Jira`,
  `INFO PIs of the Features without a row of PIs_from_user: n` (only when the sheet PIs exists and the parameter sheets are written).
  Every Excel test (marker `excel`, all modules) leaves `out\inter\logs\excel-test_<test>.log` (fixture `keep_excel_logs` of `tests/conftest.py`,
  `testbench/keep_log.py`): result and time, its lines of each log of `out\inter\logs` (the VBA log, `vba-tests.log` of the VBA test runner), its
  `python.log`. `clean` keeps `out\inter\logs`, so a build does not delete them. `run.ps1` writes `scripts\logs\run_<command>.log` (one per command:
  the fake Jira of `start-mock` runs `run.ps1 mock-jira` in its own process) and sends the output of Python through PowerShell (`2>&1 | Show-Line`,
  UTF-8 console meanwhile), or the transcript would hold no result of pytest.
- **After an extraction (modHealth, AL 2026-11-13).** The statuses of the three buttons append `HealthFields` (Extract: only the column types, the
  tables come with Compute; Compute and Draw: every field), each field only when there is something to see:
  `Done outside the PIs: N of M` (no metric counts a ticket done outside every PI of good dates: the usual cause of empty charts), `PIs left out`
  (each PI of the sheet whose dates cannot be read, with why), `No PI with dates`, `No PI read` (a wrong header: the headers found),
  `Statuses not in Workflows` (their names), `Cells in error: Table.Column x n` (a formula that fails on real data; the charts' own #N/A are not read).
  Since 2026-11-22 (AL: "flow metrics are still not computable") also, in this order: `No start status: Feature, Team` and `No Wait status` first, then
  `Started in the second of the backlog entry`, `AsOf before the data`, `VelocityCheck gap`; they run in a log step `health`. Since 2026-11-27 (AL, after a reading of the
  client's log), right after `Statuses not in Workflows`: `Statuses unknown to Jira` (an exception or a start status whose key no catalog, current status or history
  holds: the client's "À déployer" for Jira's "A déployer"; `WARN J2D-CFG-017`) and `Fields empty in every ticket` (a `...Field` of Config set while its Issues column
  is empty, "not a field id" for a name such as "Activité"; `health.FIELD_COLUMNS` = the pairs of `modHealth.EmptyFields`; `WARN J2D-CFG-018`). **The Python twin is `flow/health.py`**
  (same fields, order and words, `tests/unit/test_health.py` reads `modHealth.bas`): the Python path writes them in its sheet `Run` (row Health) and `python.log`.
  The cause they named most until 2026-11-27: no IsStart status (now only: no status in progress, or start statuses of Config that Jira does not know; the scenario
  art-metrics "statut de départ que Jira ne connaît pas" holds it) leaves every done ticket without StartUtc: Flow Time, Flow Efficiency
  and Flow Load not computable while Velocity counts; the log says it at the extraction (`INFO status rules | Feature: start n, active n, wait n, end n | Team: ...`,
  `WARN J2D-FLOW-010` / `J2D-FLOW-011`), `IsUserProjectAdmin` False skips Jira's workflows at the extraction too, a refusal is `WARN J2D-JIRA-030`; `WhyNotInFlowTime`
  says "No start status in the rules", "Never entered the start status" (FirstStartUtc empty) or "Back to the backlog after the start"; Flow Load is not computable (DailyLoad empty, never a false 0) when the workflow of the team
  has no start status. Numbers and status names only, never a value of a ticket; it never raises. The synchronous `ExtractAndCompute` (tests) does not write it. The fake data holds tickets
  done before the first PI of the scenarios (9 of 26 on 2026-11-13): a "clean run" assertion checks the other fields (`Column types` included) only.
- **Column types of the raw sheets (AL, 2026-11-15).** After v0.7.0 wrote an empty date column and nobody saw it, the first FILLED cell of each column written from Jira
  (Issues, StatusIntervals, IssueLinks, Changelog; not the `Jira...` proposals) is checked against the type its label promises (a `...Utc` column holds a datetime). The spec is data:
  `flow/raw_types.py` (`RAW_TYPES`: Table, Column, Type, Required, Source, Allowed; a test pins that every raw column has a row and every `...Utc` is a datetime), written at build
  into the sheet `RawTypesSpec` (`Required` is `yes`/`no` text: `CStr(True)` is "Vrai" on a French PC) and read by `modHealth.TypeProblems`, called by `HealthFields` (also by the Python path:
  `standalone/__main__.log_column_types`). **One support code per data type:** `J2D-DATA-004` datetime, `005` date (midnight), `006` id (digits as text), `007` key (`ABC-12`), `008` integer,
  `009` number, `010` boolean, `011` enum (closed list: sprint state, status category), `012` list (no empty item), `013` text. A problem never stops the run: a status field
  ` | Column types: n column(s), first Issues.CreatedUtc expected datetime found number` and, in the log, three lines per problem with the same code: a WARN (column, expected, found, Jira's source
  path, first cell), an INFO (rows, filled, empty, the kinds of the first 20 filled cells, the SHAPE of the first value, the cell format on the VBA side), an INFO hint (a fixed sentence per
  type and kind found: 13 digits = epoch milliseconds...). Never a value: shapes only (`Double:9999999999999`). A required column with no filled cell is a problem too (`found empty`); an
  optional empty column is silent but shows in the `INFO types <Table> | rows N | filled: ...` line (continued on a next line: **the VBA log cuts a line at 300 characters**, `LOG_MAX_TEXT`,
  so a long message is several lines). `INFO wire types issue|configured fields|changelog | ...` says the JSON type Jira really sent for each field read (`modJira.WireTypesLines`,
  `mapping.wire_lines`): the line that shows a v0.7.0 at once. `HealthFields` is called BEFORE `LogRunEnd` so that its step and lines belong to the run. The hint sentences and the
  `FitsType`/`fits` rules exist on both sides: `test_raw_types.py` compares every `HintFor` literal with the Python hints. Not covered: only the first filled value is read (a bad value later
  in a column is not seen; the kinds of the first 20 are counted in the log). **The sheet `Changelog` is a plain range, not an Excel table** (`WriteTable`; the flow tables are
  made by `modFlowBuild.CreateTable`): `modHealth.TableShape` reads a table or, without one, the range from A1 (a first version read tables only and never saw `Changelog`,
  the column of the v0.7.0 failure: found by the two reviewer agents, hidden by a test that built a table the real workbook does not have: **a test of a reader builds the
  sheet as the real build does**). An empty table keeps one blank row (not a row). The filled cells are counted by `CountA` and the first 20 read by blocks of 2000 rows
  (`T_TypeBlocks`), so that 1 000 000 changelog rows cost almost nothing. The log lines come per table: its problems, then its fill lines (`raw_types.log_lines`).
