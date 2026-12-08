---
name: excel-crash-triage
description: Triage a red Excel scenario of jira2dashboard (test-excel, test-network, the full pass) - find and stop by PID the Excel the run left (recovery Excel, VBA dialog, orphans of a killed pytest), rerun the scenario alone until the rule of CLAUDE.md decides (green twice = the known Excel crash), else A/B against HEAD in a worktree. Use as soon as an Excel scenario is red or a run left an EXCEL.EXE.
user-invocable: false
---

# Excel crash triage

The open defect (`.claude/notes/environment.md`: Excel crashes inside VBA, `0xC0000005`, "RPC server unavailable", "Excel gone?") turns a good change red now and then:
"Annuler pendant l'extraction" and "second calcul" are its usual victims. This skill tells it apart from a real failure, and leaves no Excel behind.
It goes with `excel-hygiene` (the rules of who may be stopped) and `read-logs`. Talk to AL in French, short sentences.

## 1. The Excel the run left

Right after the red run (note its start time before any Excel run: `date "+%H:%M:%S"`):

```bash
cd /c/dev/jira2dashboard && .venv/Scripts/python.exe .claude/skills/excel-crash-triage/triage.py excel --since <HH:MM:SS>
```

One line per EXCEL.EXE: PID, start, title, what it is, what to do. The script stops nothing.

| It says | Why | Do |
|---|---|---|
| the recovery Excel that Office started after a crash | title `Excel` or `... - Récupération`, after the start | stop it by PID: the crash is confirmed |
| a VBA error dialog of the run | title `Microsoft Visual Basic` | stop it by PID, then `read-logs` for the line before the stop |
| an orphan of the run | `/automation -Embedding`, no window, no python.exe left (a pytest killed by a timeout: its xdist workers went on and started Excel) | stop it by PID |
| an Excel of the run | no window and a python.exe still runs | wait, then look again |
| older than the run / with a window | AL's, or not ours | leave it |

Stop with `powershell -NoProfile -Command "Stop-Process -Id <id1>,<id2>"` (never by name: the hook `excel_kill_guard` asks), then
`tasklist | grep -c EXCEL` must be back to the count before the run.

## 2. Rerun the red scenarios alone

One scenario at a time, by a `-k` that selects it alone (check the `1 passed` / `1 failed` count; `-k` also matches module names):

```bash
cd /c/dev/jira2dashboard && .venv/Scripts/python.exe .claude/skills/excel-crash-triage/triage.py rerun tests/steps/test_flow_excel.py -k annuler --times 3
```

It runs `run.ps1 test-excel <module> -k <expr> -q` up to `--times` times, stops at two greens in a row, prints the Excel count after each run, then:

- **noise** (green twice in a row): the known crash. Say it with the evidence (the recovery Excel of step 1, the reruns). Go on.
- **red every time**: look at the change. Read the failure (`grep -nE "^E   " <log>`), then step 3.
- **not decided**: rerun once more, or step 3.

Between two reruns, step 1 again if the count went up. Run reruns in the foreground (each takes 10 to 60 s; `timeout` 600000 ms).

## 3. A/B against the last commit

The change is guilty only if the same scenario is green at HEAD the same number of times (CLAUDE.md):

```bash
cd /c/dev/jira2dashboard && git worktree add --detach "$SCRATCH/wt" HEAD
cd "$SCRATCH/wt" && PYTHONPATH="$SCRATCH/wt/src" /c/dev/jira2dashboard/.venv/Scripts/python.exe -m pytest tests/steps/test_flow_excel.py -m "excel and not network" -k "<expr>" -q
cd /c/dev/jira2dashboard && git worktree remove --force "$SCRATCH/wt"
```

(`$SCRATCH` = the scratchpad folder of the session; `git stash` would leave new files in place.) With a failure rate near 40 %, a fix is proven
only by 5 green module runs in a row.

## Never

- stop an Excel that started before the run, or one with a window you cannot explain: ask AL;
- read the Windows event log without asking AL;
- call a scenario green from a run whose summary line you did not read.

## Report (French)

One line per scenario: name, reruns (rouge / vert), verdict, the Excel stopped (PID, title, start). Then what is left to do.
