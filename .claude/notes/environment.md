# Environment gotchas

Part of CLAUDE.md (section Environment gotchas), moved here on 2026-12-08 (AL) to keep CLAUDE.md short: read this note before running or debugging the tests, Excel, the scripts or the fake Jira. The text is the one CLAUDE.md held; keep it up to date as CLAUDE.md was.

- **Excel vanishes in the Excel scenarios ("RPC server unavailable")**: watch the `EXCEL.EXE` exit code. `0xC0000005` is
  a crash; Office's crash recovery can also end it with 0 and start a new `EXCEL.EXE` in the same millisecond (do not
  read that as an Office update). The Application event log (Application Error, event 1000) names the faulting module:
  ask AL before reading it. It also hits `vba-tests`. Before blaming a change for a flaky Excel run, run the last commit
  the same number of times: `git worktree add --detach <scratchpad>\wt HEAD`, then pytest there with the main `.venv`
  python and `PYTHONPATH=<wt>\src` (`git stash` leaves new untracked files in place). With a failure rate near 40 %, a
  fix is proven only by 5 green module runs in a row.
- **Open defect:** Excel crashes (`0xC0000005`, a DEP fault inside VBA's engine, module "unknown") during the
  extraction, always right after the last search page (`END search page 30: 150 issues` in the local log). The button
  scenario alone crashed 7 times out of 10 on 2026-11-05 (`test-excel tests/steps/test_flow_excel.py -k bouton`): that is
  the quickest repro. It predates the 2026-11-04 review. Read section 8b of the deleted handoff (see above) before chasing it.
  Since 2026-11-05 the event log names `ntdll.dll`, code `0xc0000028` or `0xc00000ff` (a failed stack unwind), offset
  `0x1d3df`; it also hits `BEGIN flow sheets: charts` of a second build in the same Excel (scenario "second calcul": 1 in 5
  at 61507d1 on 2026-11-12, `T_FlowBuild` alone 0 in 10). Measured as this defect then; still run the A/B above before
  dismissing a new crash there. `vba-tests` loses Excel at `BEGIN flow sheets: charts` (T_FlowBuild) too: 4 runs in about 14 on
  2026-11-13, none tied to a change: rerun up to 3 times. A `T_` test that builds the tables again AFTER `T_FlowBuild` lost Excel at its
  `BEGIN flow sheets: prepare` 7 runs in 7 as the LAST test of `vba-tests --offline` (`T_RovoDebug`, 2026-11-26, since removed), and passed right after `T_FlowBuild`: keep
  such a test there. The cause was not found. Rerun before suspecting a change.
- **Jira API documentation:** the Atlassian MCP is not connected (only its authenticate tools) and a real site is never authenticated (hard constraint). Read the
  official OpenAPI schema with Context7 (`/openapi/dac-static_atlassian_cloud_jira_platform_swagger-v3_v3_json`, and Jira Software `.../swagger.v3.json`) or WebFetch of
  `https://dac-static.atlassian.com/cloud/jira/platform/swagger-v3.v3.json`: the developer.atlassian.com pages need JavaScript.
- **Leftover or hung Excel** (skill `excel-hygiene`, AL's rule): after every Excel run `tasklist | grep -c EXCEL` is back to what it was. Stop only
  the Excel the run started, by PID (`Get-Process EXCEL | Select Id, StartTime, MainWindowTitle`; PowerShell `Stop-Process -Id`, `taskkill /PID` is
  mangled by Git Bash), never an older one: the recovery Excel Office starts in the same second as a crash (title "Excel" or "... - Récupération"),
  or a run hung on a VBA error dialog (title "Microsoft Visual Basic": `vba-tests` prints no `summary:` and its log ends at a `BEGIN`; run it with
  `timeout 420`, read the end of `out\inter\logs\vba-tests.log`). A new raw table needs its fixture written by hand in `modTests` (2026-11-16:
  `PrepareRaw` found `PIIntervals` empty and opened that dialog); a check that reads Excel objects must not raise: wrap it like `AxisEnds`.
- **Long runs in the background:** `cmd &` inside a background call notifies at once, not at the end: wait with
  `until grep -qE "passed|failed" log; do sleep 15; done` in a background Bash. The harness kills background shells when the machine is low
  on memory: run the test groups one after the other, and rerun a killed one only when asked.
- **Git Bash rewrites `/switch` arguments** of Windows programs into paths (`/update` -> `C:/.../Git/update`, also
  `wevtutil /q:`): prefix the command with `MSYS_NO_PATHCONV=1`.
- The PowerShell tool is slow here (CIM / event-log queries time out): use Bash `tasklist` for processes.
- Reading PowerShell output from Python (`Get-Help`, the scripts): `encoding="oem", errors="replace"`, not UTF-8.
- **Edit scripts** (quotes, apostrophes, backslashes, `\r\n`): a Bash heredoc can apply NOTHING ("unexpected EOF ... `'`" on French text or VBA
  comments) or turn `tests\\features` into a form feed. Write a `.py` with the Write tool in the scratchpad, run it with `.venv/Scripts/python.exe`:
  `assert s.count(old) == 1` before each replace, write with `newline="\n"`, raw strings `r'''...'''` (VBA `""` ends a `"""` early; `\v`, `\b`, `\r`,
  `\t` in `out\release` or `\vba-tests.log` become control characters), a backslash as `chr(92)`. Before: `python -W error -m py_compile` the script.
  After: `grep -cP '[\x00-\x08\x0b-\x1f]' file` gives 0, and `grep -nP '[A-Za-z]\\[rntbvf][A-Za-z]' file` for an escape left in a Python SOURCE
  (`scripts\run.ps1` in a `print` compiles and prints a carriage return). A line with a Windows path in a `.ps1` or a doc: the Edit tool. The script
  writes file by file: start from a clean tree (`git checkout -- .` restores it), or back the work up first.
- Never name a test module like another one of `tests/` (`tests/steps/test_art_metrics.py` vs `tests/unit/test_art_metrics.py`: "imported module has
  this `__file__`"): the Python-path steps are `test_art_metrics_python.py`.
- A local variable must not have the name of a procedure of the same module (`piRows` hid `PiRows`: VBA ignores case); a check of a test that
  reads Excel cells goes through a function that returns "?" on an error or an error value (`TableCell`, `CellSerial`, as `AxisEnds`).
- While `test-excel` / `vba-tests` run in the background, do not edit `src/` or `vba/`: each Excel module builds its
  workbook from `vba/*.bas` when it starts, and the child processes import `src`.
- Pester fakes of python are functions: a line they write to stderr lands in the transcript as a decorated error record,
  which `python.exe` called with `2>&1 | Show-Line` does not do. Assert the text, not the absence of decoration.
- `Windows fatal exception: code 0x800706be` (or `0x800706ba`) printed after Excel scenarios is teardown noise, also in
  green runs: only the test result counts.
- **While a change adds `Cov` markers,** the hook `bas_guard` prints "VBA guard tests failed" after each `.bas` edit until
  `test_run_vba_tests_pure` pins the new marker total and `FLB`/`MEX`... range: expected; finish the edits, then update those two numbers.
- **Removing or adding a column of a parameter sheet** (`params/*.md`) shifts two things silently: the tuples read by INDEX in Python (`row[2]` in `mockjira/`, `flow/model.py`, `checks.py`, tests) and
  the formulas that read the sheet by COLUMN LETTER (`formulas.INTERVAL_HELPERS` on `Workflows_from_user!$D:$F`): only the `flow_excel.feature` scenarios catch the second (empty `StartUtc`). grep both.
- **A `T_` check on a range** must not raise on an error cell: `Application.WorksheetFunction.Sum` of a column with `#N/A` raises (opens the VB dialog): use `ColumnSum` (returns "?").
  A check whose only possible answers are "1" or "?" proves nothing (an `IFERROR(...,"")` formula hides its failure): seed a ticket or leave it to the Excel scenarios.
- **Look at the results of a scenario without a click:** `PYTHONPATH=src .venv/Scripts/python.exe -m jira2dashboard.mock_workbook --scenario art-metrics --run` (needs `build` first), then
  `standalone.xlsx_read.read_sheets(Path(copy))` shows the cached values of every sheet. A `python -` heredoc that imports `jira2dashboard` needs `PYTHONPATH=src`.
- **AL's Excel is French and shows dates as `45474,49546`:** to give him a filter, convert with `(date - dt.date(1899, 12, 30)).days` (2026-10-28 = 46323) and say that the End is excluded.
- **Mutation proof of a Python reference:** `cp file $TEMP/x.bak`, replace one expression (`assert s.count(old) == 1`), run the unit test file, `cp` back; one mutation per behaviour. A mutation that
  survives means the test data cannot tell it (a tautology: add the case, or let the function take the ledger as a parameter so a test can feed a wrong one).
  A mutation script that runs pytest in a subprocess passes `env={**os.environ, "PYTHONPATH": ...}`: a bare env breaks pywin32
  (`PermissionError ... C:\Windows\gen_py`) and every mutation looks KILLED. Run the unmutated control first.
  A guard that lives only in a formula (the clamp `IF(SUMIFS(...)>0,1,0)`) has no twin in the reference: pin its text in `test_flow_formulas`,
  or only the Excel scenarios see it go.
- **A scenario must not hold what Jira gives in its parameter sheets** (2026-11-18): `Dataset.jira_sheets` = Jira's full Workflows/Transitions, `sheets` = the exceptions. References
  come from `flow_adapter.jira_rules(ds)` / `jira_workflows(ds)`, never `Rules.from_params(list(ds.sheets))`; a test whose dataset still has complete sheets cannot see an exceptions-only workbook.
- **A sheet that a formula reads must exist from the build** (`flow/sheets.py`, list of `add_sheet_after_last`), even empty: the formula written at the build of the flow sheets would
  otherwise ask Excel for a file. A new ItemFlow column goes LAST (`formulas.ITEMFLOW_COLUMNS` after `ITEMFLOW_CHECK_COLUMNS`, `results.ITEMFLOW` and the positional tuple of `itemflow_rows`).
- **A new `Cov` marker takes the next free number of its prefix** (`grep -o 'Cov "FLB[0-9]*"' vba/*.bas | sort`): FLB50-57 were taken when new ones were numbered FLB53-55 by mistake. Pins: total +
  range of the prefix in `test_run_vba_tests_pure.py`. `StatusNames(wb)` and any build-time reader see the RAW sheets only (formulas are not calculated yet).
- The scenario "Annuler pendant l'extraction" is the usual victim of the Excel crash (open defect): rerun it alone with `-k annuler` (30 s) before suspecting a change; green twice = noise.
- 1. Extract from Jira fills the EMPTY field ids of Config from the fake Jira (AL, 2026-12-07): a scenario that leaves them empty gets them filled; its
  reference takes them from the dataset (`jira_field_ids` in `test_flow_excel.py`), never back from the workbook. To keep a field empty, refuse `GET field`.
  The fake Jira names its work type field "Work type" and the rule looks for "Work type category" or "TypeCategorie" (`modPropose`, `config_from_jira`):
  after an extraction WorkTypeField stays empty (7 of 8 field ids), as expected.
- **The click path without a person:** `app.Run("..modActions.BtnExtract")`, then poll `modActions.ProgressSnapshot` (the text after `|`) until it starts with
  `Extracted`/`Stopped`, retrying a `com_error` (Excel busy); then `BtnComputeMetrics`, `BtnDrawCharts`. `ExtractAndCompute` (synchronous) writes no button status.
  Use a fake Jira on another port (`MockJira(ds, port=8100, ...)`) and a scratch copy, never AL's manual-test copy.
- **Where the time of an Excel test goes:** the first line of `out\inter\logs\excel-test_<test>.log` is `# test | result | time`; `run.ps1 test-excel ... --durations=0` adds setup and teardown
  (that is how the 5.3 s teardown showed). cProfile tells nothing here (the main thread waits in COM; `select` is the fake Jira's thread): time the steps with `date +%s` or the VBA log `END ... | n s` lines.
- **Excel never leaves while the caller holds `app`** (it always does inside `with excel_session()`), and needs about 3 s to leave even without a reference: `com.EXIT_GRACE_S = 0.5` ends
  this session's own process (pid + `excel.exe` checked) right after Quit; waiting 5 s only delayed the same kill, 5 s for each of the 70 Excel tests. `check-machine` keeps 5 s.
- **Timings of the full pass (2026-11-19, 14 cores):** coverage 73 s, vba-tests 41 s, test-excel flow `-n 4` 119 s, the other Excel modules 77 s, test-scripts 104 s, build 9 s = about 7 min;
  `test-excel` flow without `-n` is 290 s. A step far above that is worth a look (a leftover Excel, a machine under load: the first symptom is every test 2 to 3 times slower).
  2026-12-08: test-excel flow `-n 4` took 306 s for 40 tests, the other modules 74 s for 28 tests, vba-tests about 60 s.
- **Look at a chart:** `start-mock.ps1 -Port 8100`, a scratch copy of `out\release\jira2dashboard.xlsm` filled by
  `mock_workbook.fill_copy(copy, base_url(8100))`, `modActions.ExtractAndCompute`, then in the same session Activate the
  ChartObject, `Chart.Export` to the scratchpad and Read the PNG; `stop-mock.ps1 -Port 8100` after (8099 may be AL's).
- **Look at the charts page** (`out\manual_test\charts\<scenario>\index.html`): the Playwright MCP refuses `file:`. Serve the folder with
  `( cd out/manual_test/charts && .venv/Scripts/python.exe -m http.server 8123 --bind 127.0.0.1 & )`, open `http://127.0.0.1:8123/<scenario>/index.html`,
  `browser_take_screenshot` with a `filename` under `C:\dev\jira2dashboard\.playwright-mcp\` (other roots are refused), Read it; then stop the
  server by its PID, `browser_close`, `rm -rf .playwright-mcp` (the tool leaves that folder in the working directory).
- **A Bash call that `cd`s away from the repo moves the working directory of the session** (a `cd` into `out\manual_test\charts` put the
  browser tool's `.playwright-mcp` folder there): start each Bash command with `cd /c/dev/jira2dashboard`, or use a subshell `( cd x && ... )`.
- **Excel's writes undone (a machine with an endpoint protection):** `build` prints `built ...` then Excel cannot open the file, or
  `mock-workbook` leaves the copy empty (`J2D-SYS-012` / `J2D-SYS-013`, then `J2D-CFG-002` in the scenario), while a workbook saved by
  hand stays and the macros of a downloaded release run. `run.ps1 check-machine` tests it (`save: ...`, 3 s after the write). Fix: an
  allow-list on the repository folder for `python.exe` and `EXCEL.EXE`; or use the workbook of a release, no build needed.
- The Excel that `manual-test.ps1` opens is AL's: leave it open; when AL says done, check `tasklist`, then `stop-mock.ps1 -Port 8099`.
- `com_error -2146959355` ("Echec de l'execution du serveur") at `DispatchEx` = Excel failed to start: transient, rerun.
- Excel rounds the position of a form control down to a whole point: a column of 124.5 pt put every button one cell to the
  left (`TopLeftCell` N1 for O1). `com.add_macro_button` rounds up.
- **A few VBA tests only:** copy `modTests.bas`, cut `TestNames()` to the tests wanted, run `vba-tests --offline`, restore with `cp`
  (`vba-tests` takes about 1 minute whole, measured 2026-11-18: rarely worth it; never commit the cut list).
- **Mutation of a VBA test:** no `summary:` line = no proof; that line is on the output of `run.ps1` and in `scripts\logs\run_vba-tests.log`, never in
  `out\inter\logs\vba-tests.log` (a mutation that raises inside a test, e.g. a type mismatch, loses the run:
  pick one that changes a result without raising). `Check` takes (area, label, input, expected, actual); the log cuts a line at 300 characters.
  Copy the module to `$TEMP`, mutate it with a Python script (`assert count == 1`), run, restore with `cp` in the same command (skill `vba-mutation`).
- pywin32: `Range.Address` is a property (`cell.Address.replace("$", "")`), not a call with arguments; `ws.Cells(1, n).Value` reads a one-cell range as a scalar.
  `app.International` is a tuple, not a call: `app.International[XL_LIST_SEPARATOR - 1]`.
- Feeding a hook JSON from Git Bash: `echo '{"p":"C:\\x"}'` turns `\\` into `\` (invalid JSON, the hook says nothing): send it from Python (`subprocess.run(input=json.dumps(...))`).
- pytest-bdd `{n:d}` does not match "100 000": write numbers without a space in a step.
- A `timeout` that kills `run.ps1 test-excel -n 4` leaves its xdist workers running: they start Excel (`/automation -Embedding`, no window) after the
  command has ended. `triage.py excel --since` names them; stop them by PID.
- `tests/steps/test_build_workbook.py` holds only `@pipeline` scenarios: with `-k "not pipeline"` it selects none (exit 5): expected.
- `test-network` runs ONE scenario (`build_workbook.feature`, `@network @pipeline`, about 45 s); `test-excel tests/steps/test_build_workbook.py` runs
  the other `@pipeline` one: together they are the `@pipeline` part of a release pass.
- In `tests/steps/test_flow_excel.py`, `param_rows(sheet)` reads `params/*.md` (the repo defaults), not the workbook: a step that changed a
  parameter sheet reads it back through COM.
- A text the client reports dates its release: `git log -S"<text>" --oneline -- src`, then `git tag --contains <sha>` ("No valid start" = v0.12.0-v0.13.0).
- `mock-workbook --run` needs `--scenario` (only a scenario runs unattended). For the generic data against Python, the Excel step
  "compute --check sur une copie enregistrée" does it.
- **`test-excel` by groups** (the whole run was killed once for memory, leaving an orphan `EXCEL.EXE`: stop it by PID): `tests/steps/test_build_workbook.py` (2 min),
  `test_macro_check.py` + `test_manual_test.py` (2 min), `test_params.py` + `test_standalone.py` (2 min), `test_flow_excel.py` (2 min with `-n 4`, 5 min without; foreground, `timeout 595`).
  The other modules in one command: `test-excel -q -k "not pipeline" --ignore=tests/steps/test_flow_excel.py` (28 tests on 2026-12-08); a hand list misses some.
  **`-n 4` (pytest-xdist) is for the flow module only** (2026-11-19, 5 runs in 5 green, 130 s against 290 s): each worker builds and opens its own workbook `out\inter\flow_gwN\` (`WORKER` in `test_flow_excel.py`),
  so the VBA log and the files of a scenario are never shared; the other modules share workbook paths, never give them `-n`. `com.start_excel` tries again on "Server execution failed" (several Excel starting together).
  `-k` matches function AND module names: `-k scenario` ran all the tests of `test_flow_excel.py` (40 on 2026-12-08); the two chart scenarios are
  `-k "art_metrics or png or PNG or graphiques"` (30 s). Read the `N passed` count: a `-k` that selects nothing or too much looks green.
- **Calling a `scripts\*.ps1` with optional arguments: do not splat.** A hashtable splat shows as `-Port: 8100` in the Pester fakes
  (`Calls`), and an array of `"-Port", $p` strings is caught by `$Rest` (J2D-SCR-001). Write the two calls:
  `if ($Scenario) { & x -Port $Port -Scenario $Scenario } else { & x -Port $Port }`. A default that depends on another parameter is
  `[int]$Port = 0` then `if ($Port -eq 0) { $Port = ... }` (`$ScenarioPort` = `Scenario.port`, pinned by a test).
- **Read the parameter sheets of a saved copy without Excel:** `standalone.params_book.read_params(Path(copy))` (a zip read; the keys are the
  LOGICAL names `Config`, `PIs`, `Workflows`, `Transitions`, not `PIs_from_user`); `xlsx_read.read_sheets` reads any
  sheet by its real name. Use it to check what a run left in `out\manual_test\<scenario>\` (the calendar was checked so on 2026-11-17).
- `_launch.cmd` traps: a `for` list drops `/?` (wildcard), so it is tested apart; a launcher starts the helper without `call`
  (`call` swallows `/?`); from a test, `cmd /c` needs `.\name.cmd`.
- After moving code between `.bas` modules: `Private` names (Const, Function) used from the new module break the compile of
  the test workbook only (`build` compiles the delivered modules, `vba-tests` adds `modTests`). `--bisect` loads the
  modules in order, so a forward reference shows as a false failure at an early module: scan for `Private` names instead.
  Python steps call `modX.Name` explicitly (`tests/steps/test_params.py`): update them.
- The VBA guard hook also runs after a Bash/PowerShell command that changed a `.bas`, but only from the second command
  of a machine (the first one records the modules).
- `test_vba_log_guard.py` reads the whole line of a log call, its trailing comment too: "URL", "body" or "resp" in a
  comment on a `LogLine` line fails it.
- **Checked facts (Microsoft Learn MCP, `mcp__claude_ai_Microsoft_Learn__*`):** entering a formula in manual calculation
  calculates it, so `CalculateFull` after the switch back to automatic is needed only when Excel was manual;
  `WinHttpSetTimeouts` does not bound proxy auto-detection (WPAD); `Application.StatusBar` reads `False` or the text
  "FALSE" (compare with `UCase$(CStr(...))`).
