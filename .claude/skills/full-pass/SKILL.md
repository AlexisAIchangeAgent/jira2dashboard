---
name: full-pass
description: Run the full verification pass of jira2dashboard (coverage, vba-tests, test-excel, test-scripts, build) in order, tell the known Excel crash apart from a real failure, and report the result in French.
disable-model-invocation: true
---

# Full pass

The pass CLAUDE.md requires before finishing a change. Run the steps **in this order**, one at a time, from Bash, each
with its log in `$TEMP` (never in `out/`). Do not stop at the first red step: run them all, then report.

| # | Step | Command (from the repository folder) | Log |
|---|---|---|---|
| 1 | coverage | `powershell -NoProfile -ExecutionPolicy Bypass -File scripts/run.ps1 coverage -q` | `$TEMP/fp_coverage.log` |
| 2 | vba-tests | `powershell -NoProfile -ExecutionPolicy Bypass -File scripts/run.ps1 vba-tests` | `$TEMP/fp_vba.log` |
| 3a | test-excel, the flow module in 4 parallel workers (2 min) | `powershell -NoProfile -ExecutionPolicy Bypass -File scripts/run.ps1 test-excel tests/steps/test_flow_excel.py -n 4 -q -k "not pipeline"` | `$TEMP/fp_excel_flow.log` |
| 3b | test-excel, the other modules (about 2.5 min) | `powershell -NoProfile -ExecutionPolicy Bypass -File scripts/run.ps1 test-excel -q -k "not pipeline" --ignore=tests/steps/test_flow_excel.py` | `$TEMP/fp_excel_rest.log` |
| 4 | test-scripts | `powershell -NoProfile -ExecutionPolicy Bypass -File scripts/run.ps1 test-scripts` | `$TEMP/fp_scripts.log` |
| 5 | build | `powershell -NoProfile -ExecutionPolicy Bypass -File scripts/run.ps1 build` | `$TEMP/fp_build.log` |

- Redirect outside PowerShell: `... > "$TEMP/fp_x.log" 2>&1; echo "exit $?"`. Never `cmd /c`, never `2>&1` inside
  PowerShell.
- **One step per tool call, never a chain of steps in one command** (2026-11-29: a chain of 3a to 5 in one background command let the
  `timeout` of 3a kill pytest; its xdist workers went on and left 6 EXCEL.EXE, and 3b to 5 wrote nothing). Each step gets its own `timeout`
  (595 s at most inside a 600000 ms call), its own log and its own result line. Run a long step (3a, 3b) with `run_in_background` and wait for
  the notification; do not poll. Run 3a and 3b one after the other, never together (3b shares workbook paths).
- **Count Excel around each Excel step** (2, 3a, 3b, 5): `date "+%H:%M:%S"; tasklist | grep -c EXCEL` before, `tasklist | grep -c EXCEL` after.
  A count that went up: skill `excel-crash-triage` (step 1 of it) before the next step, so that no Excel of a crash slows the next one.
- While a step runs, do not edit `src/` or `vba/`: the hook `edit_lock_guard` refuses it (the runs hold `edit_lock.py`); edit tests and docs.
- **Not in the pass (2026-11-18, measured):** `coverage` already runs every fast test, so `test` before it is a repeat (75 s); the two scenarios tagged `@pipeline`
  (`build_workbook.feature`: the offline VBA tests through the build pipeline, 55 s, and with the network, 46 s) rerun the whole VBA suite that step 2 just ran
  (`vba-tests` reports `net: n OK` and the marker coverage itself). Run them (`test-excel -k pipeline`, `test-network`) only after a change of `build_workbook.py`,
  `testbench/`, `excel/com.py`, `flow/sheets.py` or `scripts/run.ps1`. Also run `test-network -q` once before a release.
- Read each result from the log: the exit code, the pytest summary line (`passed`, `failed`, `error`), the coverage
  total (`Required test coverage of 93.0% reached`), `COMPILED_OK` and the marker coverage for `vba-tests`,
  `built ...` and `COMPILED_OK` for `build`.

## When an Excel step is red

Use the skill `excel-crash-triage` (the Excel left, then `triage.py rerun` of each red scenario alone until it decides). Its steps, in short:

1. List the failures: `grep -E "^(FAILED|ERROR)" <log>`. `Windows fatal exception: code 0x800706be/0x800706ba` is
   teardown noise, not a failure.
2. Read the end of the VBA log: `tail -5 out/inter/logs/jira2dashboard.log   # the folder logs next to the workbook under test`. If the last line is
   `END search page N: ...` (or the next run says `previous run did not end`), it is the **known open defect** (Excel
   crash after the last search page, handoff section 8b), not the change.
3. Rerun only the failing scenario once (`run.ps1 test-excel <file> -k "<name>" -q`).
4. Still red: before blaming the change, run the last commit the same number of times in a worktree, as CLAUDE.md says
   (`git worktree add --detach <scratchpad>/wt HEAD`, then pytest there with the main `.venv` python and
   `PYTHONPATH=<wt>/src`). Remove the worktree afterwards.
5. Never kill an `EXCEL.EXE` the tests did not start. Ask AL before reading the Windows event log.

## Report (in French, short sentences)

A table: step, result (vert / rouge / défaut connu), counts, log path. Then, for each red step, the failing tests and
the evidence (VBA log line, rerun result, HEAD comparison). Claim green only for steps whose log you read in this run.
If everything is green and the work is finished, commit and push as AL allows; never `release.ps1 -Publish`.
