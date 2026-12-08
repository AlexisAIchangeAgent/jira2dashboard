# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this is

**jira2dashboard** builds an Excel workbook (`.xlsm`) that extracts Jira data, computes the six SAFe flow metrics
(Velocity, Flow Time, Flow Load, Flow Efficiency, Flow Distribution, Flow Predictability) and shows them on a dashboard
with native charts. Python (pywin32 + stdlib at runtime) **builds** the workbook and its VBA; the delivered workbook then
works **without Python**: VBA reads Jira, builds the tables, formulas and charts.

Platform: Windows 11, PowerShell 5.1, Python 3.14, Excel Microsoft 365 (French UI on the dev machine). Runtime = pywin32 +
stdlib only; pytest, pytest-bdd and pytest-cov are in the same `requirements.txt` (one install, no `-Dev`; `pyproject.toml` has no `dev` group, and `pywin32`'s version is written in both files: change both). The repo is self-contained: child Excel processes import
`jira2dashboard` through `PYTHONPATH=<repo>\src` (no `pip install`).

Docs and code are in English. Conversation with the user (AL) is in French, short simple sentences.

## Commands

Always go through `scripts\run.ps1` (PowerShell 5.1, no venv activation needed); extra arguments reach pytest/Python.

```powershell
powershell -ExecutionPolicy Bypass -File scripts\setup.ps1        # create .venv (py -3.14) and install requirements.txt (pywin32 + test tools)
.\scripts\activate.ps1            # optional: activate .venv in this console (run.ps1 needs none)
.\scripts\bootstrap.ps1         # all in one: setup, check-machine, test, build the .xlsm, the .xlsx (scenario); -Full adds vba-tests + test-excel; log bootstrap.log
                                # not the full pass of a release: coverage, test-network and test-scripts stay to run apart
.\scripts\run.ps1 test            # fast unit + Gherkin tests, no Excel (the inner loop)
.\scripts\run.ps1 coverage        # same + coverage of the pure code; fails under 93 %
.\scripts\run.ps1 test-excel      # scenarios that drive Excel (marker `excel`, no network)
.\scripts\run.ps1 test-network    # Excel + network scenarios (marker `network`)
.\scripts\run.ps1 vba-tests       # build + compile + run the VBA test suite; --offline, --bisect, --out name.xlsm
.\scripts\run.ps1 check-machine   # 24 checks of the machine (Excel, VBA trust, what Excel writes stays, macro of the workbook)
.\scripts\run.ps1 diagnose        # paste-ready report when the macros are blocked (hashes, Mark of the Web, Office, security products)
.\scripts\run.ps1 mock-jira       # fake Jira on http://127.0.0.1:8099 (--anomalies: with the known data anomalies)
.\scripts\run.ps1 mock-workbook   # the filled copy out\manual_test\jira2dashboard4manualtest.xlsm (--port, --workbook)
.\scripts\run.ps1 build           # delivery workbook out\release\jira2dashboard.xlsm (--out name.xlsm: to out\inter)
.\scripts\run.ps1 clean           # empty out\inter except the test caches and the logs (build and vba-tests do it first)
.\scripts\run.ps1 extract         # Python path without VBA: Jira -> jira2dashboard.xlsx (values + SVG charts)
.\scripts\run.ps1 compute         # the same results again from the sheets of a filled workbook, no call to Jira (dev PC, fake data only); --check: against what Excel calculated
.\scripts\manual-test.ps1         # manual try: fake Jira + pre-filled copy (mock-workbook), opened in a new Excel
.\scripts\stop-mock.ps1           # kill the fake Jira that start-mock.ps1 / manual-test.ps1 started
.\scripts\scenario.ps1            # unattended scenario: fake Jira, filled copy, Python extraction, checks, clean-up (-Excel: + test-excel)
.\scripts\run.ps1 test-scripts    # Pester 3.4 tests of scripts\*.ps1 (tests\ps), in process, with fakes; fails under 93 % command coverage
.\scripts\release.ps1 -Version v1.0.0 [-Publish]   # built workbook in out\release (no zip of the code); -Publish = GitHub release
```

Every `scripts\*.ps1` has a double-click launcher `scripts\<name>.cmd` (shared helper `_launch.cmd`: `-ExecutionPolicy Bypass`
for that run only, waits for a key only on a double-click or with `J2D_PAUSE=1`, `--help`, exit code kept). A new `.ps1` needs
one: copy `stop-mock.cmd` and change its `set` lines. `.cmd` files are ASCII with CRLF and their description line has no
`<>|&^%!` (cmd would take them for operators); `tests/unit/test_cmd_launchers.py` pins all this. From Git Bash call them with
`MSYS_NO_PATHCONV=1 cmd.exe /c .\scripts\x.cmd`: otherwise `/c` becomes a path and an interactive cmd opens.
A new `.ps1` also needs: its name in the two lists of "help of every script" and a `Describe` in `tests/ps/Scripts.Tests.ps1` (the
scripts it runs are faked by functions named like their full path), its `J2D-SCR-nnn` rows in `error_codes.py`, a row in the README table.

A release holds the workbook only (AL, 2026-11-12: no zip of the code); the "Source code" archives that GitHub adds to every
release (they cannot be removed) leave out the `export-ignore` paths of `.gitattributes` (CLAUDE.md, `archive/`,
`.claude/`, `.venv/`); `tests/unit/test_release_contents.py` pins the list. `-Publish` is outward-facing: ask AL first
(AL's own "fais une release vX.Y.Z" is the yes for that number: run the checklist, dry run included, and publish without asking again).
Releases: the version is `vX.Y.Z` only (`v0.0.0-dryrun` is refused) and the number is AL's choice. The dry run
(`release.ps1 -Version v0.0.0`) needs a clean tree, builds with Excel and leaves `out\release\<version>`: delete it afterwards
(only that dry-run folder: a real release keeps its `out\release\<version>`, whose `notes.md` holds the SHA-256 and MD5). The release body
starts with `(commit <40 hex>)`: take the MD5 to give AL from the line ending `bytes)` or from `md5sum out\release\<version>\jira2dashboard.xlsm`, never "the first 32 hex".
`-Publish` also needs HEAD == origin/main and `gh` logged in.
Published: `v0.5.0` to `v0.23.0` (the last: 2026-12-08, commit af125ae). `gh release list` lists them; the body of each starts with its commit and gives
the MD5, as `out\release\<v>\notes.md`. AL removed `v0.1.0` to `v0.4.0` (2026-11-13): never used again; the next one is above `v0.23.0`. What a
version changed: its commit message; a text the client reports dates its release (`git log -S`, Environment gotchas).
A clone may keep old tags (`git fetch --tags`): `version.py` stamps the commit, never `git describe`.
`diagnose` never opens the workbook, never reads `python.log` (JQL, Jira's messages) nor the Windows event log, and masks the home
folder: keep it that way when adding a section. Allow-lists of an endpoint protection ask for the MD5 (`notes.md` has it) or, lasting longer, the path and name:
the workbook is always `jira2dashboard.xlsm` (`paths.DELIVERED_NAME`), never with the version in its name.

`test` and `coverage` skip the `excel` and `network` markers by default (`addopts` in `pyproject.toml`): use `test-excel` /
`test-network` for those.

Every script and command answers `--help` (and every `.ps1` also `-Help`; `tests/unit/test_help.py` checks each
file of `scripts\`). A new Python entry point parses its arguments first with `cli/args.parser` (the module docstring is the help), so `--help` runs nothing. A new
`.ps1` gets comment-based help (`.SYNOPSIS`...) and `[CmdletBinding(PositionalBinding = $false)]` with a `$Help`
switch and a `ValueFromRemainingArguments` `$Rest` (so `--help` lands in `$Rest`, never in `-Port`); `-?` works in
a PowerShell console, not through `powershell -File`.

Single test: `.\scripts\run.ps1 test tests/unit/test_checks.py::test_name` or
`.\scripts\run.ps1 test-excel tests/steps/test_flow_excel.py -k "contr" -q`. Call `run.ps1` directly from PowerShell: do not
wrap it in `cmd /c` or redirect with `2>&1` (it stops on `$ErrorActionPreference='Stop'`).
From Bash: `powershell -NoProfile -ExecutionPolicy Bypass -File scripts/run.ps1 test-excel > "$TEMP/x.log" 2>&1` works
(the redirect is outside PowerShell). Write logs, benches and scratch files to `$TEMP` or the scratchpad, never to
`out/`. `out\release` holds what is delivered (the workbook of `build`, the packages of `release.ps1`) and is never
cleaned; `out\manual_test` holds the manual-test copy `jira2dashboard4manualtest.xlsm` (and its `-Python` xlsx),
never cleaned either; `out\inter` holds the rest (test workbooks, exports, `.coverage`, `.pytest_cache`, `logs`),
emptied by `build` / `vba-tests` except the caches and `logs` (`src/jira2dashboard/clean.py`). Tests write to `INTER_DIR`, with one
exception (AL, 2026-11-17): the chart PNG that the Excel scenarios export to be looked at go to `out\manual_test\charts\<scenario>\`
(`paths.CHARTS_DIR`, `flow/sheets.export_charts_to_look_at`; `flow` = the 10 charts of `flow_excel.feature`, `art_metrics` = the
scenario art-metrics), so `build` and `vba-tests` do not erase them. Each chart is exported twice: `<name>.png` and `<name>.svg` (Excel
writes the SVG itself: `Chart.Export(path, "SVG")`, a vector, so a zoom stays sharp). Each run empties the folder first (no image of a
removed chart) and writes AFTER the export `_exported.txt` (UTC time, commit, image list) and `index.html`, a dashboard of the SVG with a
click-to-zoom (wheel, drag, Esc; no script or font from outside: `chart_images.index_html`); `out\manual_test\charts\index.html` links the
scenarios. No note, or an old time, = the last run did not reach the export. Open the page by double-click. Rerun the scenario to
refresh: `test-excel tests/steps/test_flow_excel.py -k "art_metrics or png"` (the second test is the `flow` one).

Before finishing a change run the full pass: `coverage`, `vba-tests`, `test-excel` (flow module with `-n 4`, then the rest; both `-k "not pipeline"`), `test-scripts`, `build`
(skill `/full-pass`; `test-network` and the `@pipeline` scenarios only when the build pipeline changes: they replay the VBA suite that `vba-tests` runs; a pass takes about 10 min, measured step by step 2026-11-29). The Claude config is versioned in `.claude/` (like this file) but left out of the release
(`export-ignore`); only `.claude/settings.local.json`, the personal settings, is gitignored. Hooks (`.claude/hooks`):
`bas_guard.py` runs the VBA guard tests after an edit of `vba/*.bas`, and after a Bash/PowerShell command that changed a
module (sizes and times kept in `%TEMP%\jira2dashboard\bas_guard.json`); `excel_kill_guard.py` asks before a command that
stops Excel by its name (`taskkill /IM`, `Stop-Process -Name`); `edit_lock_guard.py` (AL, 2026-11-29) refuses an Edit/Write of `src/` or `vba/`
while a run reads them: the pytest session of the Excel scenarios (`tests/conftest.py`, the controller only, `-m "excel ..."`), `vba-tests` and
`build` hold `src/jira2dashboard/edit_lock.py` (`%TEMP%\jira2dashboard\edit_lock_<pid>.json`, a dead pid holds nothing); an edit by a command is
not seen, the rule above stays. Skills: `full-pass` (one step per tool call, Excel counted around each), `add-data-check`, `read-logs` (summary
of the logs: `summarize_logs.py`), `release` (user only), `excel-hygiene` (Claude only: count `EXCEL.EXE` before and after a run, stop
only the recovery or VBA-dialog Excel the run started, by PID), `excel-crash-triage` (Claude only: `triage.py excel --since` names each Excel
a red run left, orphans of a killed pytest too; `triage.py rerun <module> -k <expr>` reruns a scenario alone until green twice = the known crash,
else A/B against HEAD), `vba-mutation` (user only: `mutate.py apply|restore|status`, the mutation proof of a
`T_` test; run `status` before a commit). Agents (`.claude/agents`, read-only): `vba-reviewer` (a `.bas`
change against the VBA traps, before `vba-tests`), `parity-checker` (VBA vs Python path, formulas vs `flow/`, modLog vs
python.log). `tests/unit/test_claude_hooks.py` and `test_claude_skills.py` test the scripts (skipped without `.claude`).

## Architecture (big picture)

The detail of each subject (its rules, history, reference functions, hand-typed oracles) is in `.claude/notes/`: **read the note of a subject
before changing it, and update it in the same change.** The rules below are those every change must keep.

| Note | Subjects |
|---|---|
| [`sheets-and-build.md`](.claude/notes/sheets-and-build.md) | sheet names and their suffixes, Python generates / Excel computes, formulas and charts as data, parameters in the workbook, the controls of Config, Dashboard and Charts, the user manual, the COM layer |
| [`metrics.md`](.claude/notes/metrics.md) | Feature Predictability, Cycle time by status, VelocityCheck, the ART counts Features only, Jira-first status rules, MetricItems and Reconciliation, the accounting table of each flow metric, the Python reference as oracle |
| [`art-metrics.md`](.claude/notes/art-metrics.md) | the scenario art-metrics: a separate instance, its hand-typed oracle (`tests/art_oracle.py`), its report expected / obtained |
| [`extraction.md`](.claude/notes/extraction.md) | AsOf empty = the clock of Jira, the VBA extraction and its three buttons, the Changelog sheet, dates and times, Config from Jira (the field ids, BlocksLinkType), the roles of the issue types (`IssueTypes`), the PIs of the Features, the Jira configuration, the fake Jira |
| [`python-path.md`](.claude/notes/python-path.md) | `run.ps1 extract` (Python without VBA) and `run.ps1 compute` (`--check`) |
| [`support-and-logs.md`](.claude/notes/support-and-logs.md) | support codes `J2D-...`, the logs (VBA and python.log), the health fields after a run, the column types of the raw sheets |

- **Python generates, Excel computes.** `build_workbook.py` writes the parameter sheets, the plan (`FlowFormulas`, `ChartSpec`, `ChecksSpec`) and
  the VBA; VBA writes only raw data; **every figure is an Excel formula**. Add a metric or a check by editing the plan (`flow/formulas.py`,
  `flow/dashboard_spec.py`), not VBA.
- **The Python reference `flow/` is the oracle.** A formula change needs the reference change and vice versa; the Excel scenarios compare the
  real workbook with it cell by cell, and the hand-typed oracle `tests/art_oracle.py` judges both.
- **Sheet names:** the code keeps LOGICAL names (`Config`, `Issues`) and converts at the edge (`sheet_names.of` / `modText.SheetName`); the three
  lists (`sheet_names.EXCEL`, `modText.EXCEL_SHEETS`, `flow/sheets.error_cells`) stay equal. **A text the person sees names the REAL sheet**
  (`Config_from_user`): `tests/unit/test_sheet_names_in_messages.py` refuses "the Config sheet".
- **Parameters live in the workbook, never in code** (no status, team or column literal in VBA: a guard test). A new Config parameter: its row in
  `params/config.md` and `params/model.CONFIG_PARAMETERS`, `modLog.SHOWN_PARAMETERS`, the row count of `params.feature`, `mockjira/config.py` if the
  fake Jira answers it. A check box of Config holds a boolean: its writers write one.
- **Dates are UTC**; `modText.ParseJiraDate` = `mapping.parse_jira_date`, a date of a history is found by its value. AsOf empty = the moment of
  the EXTRACTION (kept in `J2D_AsOfUsed`), never a new now at 2. Compute.
- **Every error carries a support code** (`error_codes.py`): a new `Err.Raise vbObjectError + n` needs its `Case n` in `modLog.ErrorCode` and a row;
  a code is never reused or renumbered (a retired one keeps its row). Never pass a token, URL, JQL or Jira answer to `modLog`.
- **Two paths, one rule each:** the VBA extraction and the Python path (`standalone/`) map Jira the same way (`mapping` = `modExtract`/`modFlow`);
  keep them in step when an extraction rule changes (agent `parity-checker`).
- **The real workbook is the proof:** `-Run` and `manual-test` use `out\release`: run `build` after a VBA change. The manual (`manual.py`) has
  pinned limits (420 characters a line, 10 500 in all).

Domain decisions and the metric definitions are in `docs/` (6 md files; since 2026-12-06 AL allows editing them without asking: keep them in step with the code). The handoff file `claude-code-handoff.md` was deleted
on 2026-11-06; its last version is `git show 6a93cdd:claude-code-handoff.md` (section 7: COM traps, 8b: open defect, 8c: Jira calls, and the roadmap).
`README.md` (English) is the engineering guide: keep it concise,
tables rather than code blocks for lists, never the word "client" nor the vendor or product name of the endpoint protection
(public repo: say EPDR or "endpoint protection"), prose lines <= 120 characters, ASCII for the architecture,
Mermaid for the workflows. Check a Mermaid edit with the real parser (`npm i mermaid jsdom` in the scratchpad,
then `mermaid.parse`), and check every `](#anchor)` link against the headings.

## Adding a derived table or a chart

1. Python: the formulas (`flow/formulas.py`: `*_COLUMNS` + `TABLES`), the reference (`flow/<name>.py`) with a hand-typed oracle in `tests/art_oracle.py`,
   the chart spec (`dashboard_spec.CHARTS`, before the daily curve), `blueprint.formula_rows` / `_chart_row`.
2. A new sheet name in the THREE lists (`sheet_names.EXCEL`, `modText.EXCEL_SHEETS`, `flow/sheets.error_cells`); with its suffix it fits the 31 characters of Excel
   (`_from_excel` takes 11: `test_sheet_names` fails otherwise, and the Python path stops at the write of its xlsx), then `modHealth` (cells in error),
   `DeleteDerived` and `BuildAll` of `modFlowBuild`.
3. Python path: `standalone/results.py` (+ its `Sheet(...)` in `__main__`) and `charts_svg.chart_pictures` (a new SERIES branch goes BEFORE the PI-axis one); its keys in `standalone/check.TABLE_KEYS` (compute --check).
4. Pinned numbers: `test_run_vba_tests_pure` (markers, `FLB` range), `T_FlowBuild` ("N charts"), `test_blueprint` (`[CHARTS_SHEET] * n`), `test_dashboard_spec`
   (the chart list), `chart_blocks` / `_series` / the "== N" check of `tests/steps/test_flow_excel.py`, "N charts" in README, `manual.py`,
   `tests/art_report.py` (the figure count).
5. Then `build` before `manual-test -Run`, `vba-reviewer` before `vba-tests`, and the generic `flow_excel.feature` compares the new table with the
   reference cell by cell (check that its data holds real figures, not only gaps).
6. **A column of `ItemFlow` reads only columns defined BEFORE it** (`test_flow_formulas` enforces it: `Team` read `[@IsFeature]`, defined later; use `check_formulas.in_list`
   inline). A formula typed in ONE cell of a table column fills the whole column: write per-row formulas (the `Reconciliation` Expected/Found) BEFORE `CreateTable`.

## Adding a data check

1. `flow/checks.py`: a `Check` row in `CHECKS` and the rule in `run_checks` (`_status_history`, `_field_checks`,
   `_link_flags` or `fill_rates`): the Python reference.
2. `flow/check_formulas.py`: the `DCnn` entry of `FLAGS`, which `ITEMFLOW_COLUMNS` turns into an `ItemFlow` column
   (helper columns in `HELPERS`, or `INTERVAL_HELPERS` of `flow/formulas.py`). Skill: `/add-data-check`.
3. If it needs a new Jira field: a raw column in `ISSUES`, `ExtractFields` and the row in `modExtract.bas`, the fixtures in
   `modTests.bas`, and the field in `mockjira/` (`FlowIssue` and `flow_adapter.py`).
4. `mockjira/anomalies.py`: a known case with the ids it must trigger; the data-check scenario of `flow_excel.feature`
   compares it with the workbook.
5. Update the counts (marker test, the Config row count in `params.feature` if a parameter is added).

## Development practices

- **BDD outer loop, TDD inner loop.** Start from a Gherkin scenario (`tests/features/*.feature`, French keywords,
  `# language: fr`, steps in `tests/steps/`, pytest-bdd), then drive the code with unit tests (`tests/unit/`, pure Python,
  fast) in red-green-refactor steps. A feature is done when its scenario passes on the real workbook, not only its unit tests.
- **Craftsmanship.** KISS, YAGNI, DDD vocabulary (`flow/model.py`: Issue, Interval, ItemFlow, Rules...). Keep logic in pure
  modules and push COM/IO to thin edges so it can be tested without Excel. Prove that a new test discriminates: break the
  code on purpose (mutation) and watch it fail, then restore.
- **Coverage.** Pure Python >= 93 % (currently about 98.5 %), enforced by `run.ps1 coverage`. VBA branches carry
  `Cov "ID"` markers; `vba-tests` requires **100 % of markers hit** and the unit test
  `test_real_vba_modules_are_ascii_and_have_unique_markers` pins the marker count and ranges: update it when adding markers.
  Trivial entry points (`modActions`, `modButtons`) carry none. A new `.bas` module or `Cov` marker changes numbers pinned in tests:
  `test_run_vba_tests_pure` (modules, marker total, ranges of LOG/JCF/PRM/MEX/FLB), `test_child_env` (count of `*.bas`),
  `test_delivered_vba_com_objects` (`len(MODULES)`), and the lists `build_workbook.MODULES` and `run_vba_tests.ORDER`.
- **VBA conventions.** ASCII only, LF line endings, `Option Explicit`; offline tests `T_*` and fake-Jira tests `M_*` in
  `modTests.bas`; button macros are Public Subs without arguments. A `T_` test that writes dates into `TestScratch` ends with
  `ws.Cells.Clear`: `ClearContents` keeps the number format, and the next test reads 0/1 as dates. In a `T_` test never compare `CStr(Boolean)` or
  `CStr(Double)` ("Vrai", "1,5" on the French PC): use `IIf(x, "yes", "no")` or an Integer.
- **VBA traps.** A one-cell `Range.Value` is not an array; assigning an object to a Variant needs `Set` (error 450);
  `Application.OnTime` has a 1 s granularity; a COM call to an Excel that runs a macro is rejected (see `retry()` in
  `tests/steps/test_flow_excel.py`). `Empty - Date` is a negative DATE in VBA, and a `Range.Value = block` that holds one fails with
  error 7 "Out of memory" (it is no memory error): subtract through `CDbl` (`modFlow.DaysBetween`). A `Const` (or any module-level declaration) written
  after a procedure is COMPILE_FAILED (`--bisect` then blames an early module): declarations go at the top. A test cell that held a date keeps the date format:
  a number written there later (20261120) makes `.Value` fail before the code under test runs; set `NumberFormat = "General"` first.
  `Format$(d, "hh:nn:ss")`: ":" is the time separator of Windows, "/" the date separator: write `"yyyy\-mm\-dd hh\:nn\:ss"` for a text read back.
  `ReDim x(1 To n) As String` on a variable declared `As Variant` does not compile: declare `Dim x() As String`. A variable named `typeOf` (a keyword) is COMPILE_FAILED. `Str$(0.00005)` = "0.00005"
  (no exponent; Python `format(.15g)` gives "5e-05"); `Val(CStr(x))` of a Double reads "46355,5" as 46355 on the French PC: test `VarType` instead.
- **VBA speed traps** (measured on the dev machine, 2026-11-07: the full extraction of the fake Jira, 1 244 issues, went from
  245 s to 24 s). `TypeName(object)` costs about 0.3 ms: use `TypeOf x Is Collection` or an `On Error` probe, never in a loop
  (`JGet` was 300 us, now 2 us). The first call on a fresh `Scripting.Dictionary` costs about 0.65 ms, even `Exists`
  (a `Collection` costs nothing), and `d.CompareMode = 0` on a new one about 0.3 ms: the default is already 0. Each JSON
  object is a Dictionary, so `JsonParse` still takes about 15 s of the 24 (a lighter JSON object is the next lever). `COUNTIFS`
  on a whole column (`Sheet!$A:$A`) scans its 1 048 576 rows (10 s for 7 284 cells; `SUMIFS`/`MATCH` stop at the used
  range, `COUNTIFS` does not): cut it at the last row with `refs.bounded` and a control cell (`test_no_countifs_reads_a_whole_column`).
  A step of the extraction job must stay short (about 1 s): `CHANGELOG_CHUNK` (50 issues) and `ROW_BATCH` (100 issues; a test
  sets `gRowBatch`). A slice writes as few cells as it can: clearing the 40 status cells at each slice brought the crash of
  the open defect back (3 runs in 5 on 2026-11-11), so `ShowProgress` touches the status rows only at the end of a run. Profile with the log (`BEGIN`/`END` of each sub-step) and a scratch copy of the workbook that gets a
  temporary benchmark module through `VBProject.VBComponents.Add` (never commit it).
- **Test markers.** `excel` and `network` tests are excluded from the default run; Excel scenarios build the delivered
  workbook once per module and open it in a fresh Excel per scenario. Each leaves `out\inter\logs\excel-test_<test>.log`.
- **pytest-bdd binding.** Steps are local to their module: a new `.feature` that reuses Excel steps is bound with a second
  `scenarios()` call in `tests/steps/test_flow_excel.py`. A `.feature` bound by no `scenarios()` call is not run (used for
  scenarios written ahead, e.g. `workflow_by_type.feature`).
- **Test hooks in VBA:** a wait or a failure that tests cannot trigger gets a `Public` flag read behind a `Cov` marker
  (`gHttpFake`, `gHttpCancelInWait` in `modHttp`). `modActions` has no markers: only `flow_excel.feature` covers it.
- **`M_` tests** (VBA against the fake Jira) run only in the `@excel` scenario of `mock_jira.feature`, not in `vba-tests`
  (`T_` and `N_` only). `MockReset` clears the fake Jira's request log, which that scenario reads after the proxy tests:
  keep tests that reset before `M_ThroughProxy` in `RunMockTests`.

## Hard constraints

- **Nothing from the client may leave the client machine** (no scripts, no data). Client values (`BaseUrl`, `Email`,
  `ApiToken`, `ProxyServer`, `ProxyBypass`, `Filter`, `WorkTypeField`, `AsOf`, the PI calendar) stay **empty** in the
  repo; the API token must never be written to `params/config.md` (a test refuses it).
- **Never kill an `EXCEL.EXE` the scripts did not start** (the user may have their own), except one hung for long on a
  VBA error dialog (AL allows it). A modal VB dialog (an untrapped VBA error) is the usual cause of a hung Excel run.
- **Do not call a real Jira.** Use the fake Jira.
- **The delivered VBA creates only `WinHttp.WinHttpRequest.5.1` and `Scripting.Dictionary`** (`tests/unit/test_delivered_vba_com_objects.py`): an endpoint
  protection reads `ADODB.Stream` (next to an HTTP client) and `MSXML2` (as a Base64 codec) as a downloader. UTF-8 and Base64 are plain VBA
  in `modText`; `modTests` keeps ADODB and MSXML only as the oracle of `T_Utf8Oracle` and `T_Base64Oracle`.
- **Excel functions: only those of `tests/unit/test_blueprint.ALLOWED_FUNCTIONS`** (2026-11-24). The newest, TEXTSPLIT (the lists of Config such as ParentRequiredTypes, since 2026-11-04),
  needs Excel for Microsoft 365 or Excel 2024, NOT Excel 2021 (support.microsoft.com, checked 2026-11-24); `modFlowBuild.RequireDynamicArrays` probes it
  (error 708, J2D-FLOW-005). The client runs Microsoft 365, version 2610 (AL, 2026-11-24): it has TEXTSPLIT. Every test runs on a current Microsoft 365, so a function the
  client lacks only shows there as an empty list or a control to REVIEW (the IFERROR hides the #NAME?): add one to the list on purpose, after checking which Excel has it.
- Excel: LET names `r`, `c` are refused (R1C1 references): use `rw`, `cl`. A COUNTIF(S) criterion is a pattern (`*?~`, a leading `=<>`) and fails
  over 255 characters: count exact texts with `MMULT(--(un=TRANSPOSE(rs)),SEQUENCE(ROWS(rs),1,1,0))`.
- Excel formula traps: a formula typed in one cell of a table column fills the whole column (write key columns as values
  before creating the table); a structured reference to a column whose name contains `_` is refused; compare dates with a
  half-second margin; a blank result is `""`, never `0`. Load settings CSV writes dates as ISO text (`SafeCell`): a formula
  that reads a date of the sheet PIs takes text too (`DATEVALUE`, as `formulas._pi_date` and DC18's `_date`).
- Mind the COM traps (section 7 of the deleted handoff, see above): positional arguments only, `put_en_us` for number formats,
  leading apostrophe on text written to cells (`as_cell` / `SafeCell`), read `.Value2`, `Comment.Text` is a call in pywin32 (`.Text()`), activate a chart's sheet and its ChartObject before export (else an empty PNG).
- **Git.** Repo `AlexisAIchangeAgent/jira2dashboard` (public), branch `main`. `.gitattributes` disables line-ending
  conversion (`* -text`, `*.bas text eol=lf`) so the tracked MD5 hold; Excel binaries (`*.xlsm`, `out/`) are ignored.
  Commit messages end with the `Co-Authored-By` line of the model in use (e.g. `Claude Opus 5.5 <noreply@anthropic.com>`). If SSH push is refused, push over
  HTTPS with the `gh` token: `git -c credential.helper= -c "credential.helper=!gh auth git-credential" push https://github.com/AlexisAIchangeAgent/jira2dashboard.git main`.
  A push refused with `fatal error in commit_refs_rules` is a GitHub-side glitch (the repo has no ruleset): retry
  a few minutes later, do not chase it.

## Environment gotchas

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
  this session's own process (pid + `excel.exe` checked) right after Quit; waiting 5 s only delayed the same kill, 5 s for each of the 66 Excel tests. `check-machine` keeps 5 s.
- **Timings of the full pass (2026-11-19, 14 cores):** coverage 73 s, vba-tests 41 s, test-excel flow `-n 4` 119 s, the other Excel modules 77 s, test-scripts 104 s, build 9 s = about 7 min;
  `test-excel` flow without `-n` is 290 s. A step far above that is worth a look (a leftover Excel, a machine under load: the first symptom is every test 2 to 3 times slower).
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
  `-k` matches function AND module names: `-k scenario` ran all 26 tests of `test_flow_excel.py` (5 min); the two chart scenarios are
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

## Roadmap not done yet (ask before starting)

Real test at the client machine is still to be done by AL.
Pending: a workflow per issue type (scenarios written, not bound; bind them once the client confirms the need).
Rovo (the buttons Prompt for Rovo, Load settings CSV, Figures for Rovo and the agents of `rovo/`) was removed on 2026-12-06 (AL).
Pending, asked of AL (2026-11-07), not started: a lighter JSON object. The extraction of the fake Jira (1 244 issues) takes
24 s, of which the parse of the JSON is about 15 s (5 s for the search, 10 s for the changelogs): each JSON object is a
`Scripting.Dictionary`, and the first call on a fresh one costs about 0.65 ms on the dev machine (a `Collection` costs
nothing). Replacing it by a `Collection` with keys would save about 10 to 12 s, but it touches every reader of a parsed
object (`.Exists`, `.Keys`, `Item`: `modJson`, `modJira`, `modJiraConfig`, `modExtract`, `modText`, the `T_` tests), so
ask AL before starting. Measure first with the log and a scratch benchmark module (see the VBA speed traps).
A manual run on 2026-11-11 (log with the time of each step) took 16.8 s for the same 1 244 issues: 13 search pages
about 0.3 s each, 25 changelog chunks about 0.3 s each, ItemFlow formulas 1.9 s. Re-measure the share of `JsonParse`
before starting (the 2026-11-07 figures above predate it).
Also pending, offered to AL: when the macro loses its state (Esc then End during a long step), the Dashboard stays on its
last status and Cancel does nothing; `AbortExtraction` and a slice that finds `mBusy` False could write a log line and
"Stopped" in `A22` (`dashStatus`).
