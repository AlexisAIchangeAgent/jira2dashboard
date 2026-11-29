"""Triage of a red Excel scenario of jira2dashboard (skill excel-crash-triage): which EXCEL.EXE a run left, and whether a red scenario is the
known Excel crash (the open defect of CLAUDE.md) or the change.

  python triage.py excel --since 19:30:00          the Excel processes, each with what it is and what to do (nothing is stopped)
  python triage.py rerun tests/steps/test_flow_excel.py -k annuler [--times 3]
                                                   the scenario alone, n times, the Excel count after each run, then the verdict

The verdict follows CLAUDE.md: green twice in a row = noise (the known crash); red every time = look at the change (A/B against HEAD in a
worktree); else not decided. Only `classify` and `verdict` decide: they are pure and tested (tests/unit/test_claude_skills.py).
"""
import argparse
import json
import re
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[3]
STOP, LEAVE, WAIT = "stop it by PID", "leave it", "wait: a run still uses it"


def classify(process: dict, since: str, python_running: bool) -> tuple[str, str]:
    """(what it is, what to do) for one EXCEL.EXE: {"id", "start" HH:MM:SS, "title", "automation" bool}. `since`: the start of the run."""
    title = (process.get("title") or "").strip()
    if process["start"] < since:
        return "older than the run (AL's, or another one)", LEAVE
    if "Microsoft Visual Basic" in title:
        return "a VBA error dialog of the run (an untrapped error)", STOP
    if title == "Excel" or "cup" in title.lower():                      # "... - Récupération": the recovery Office starts after a crash
        return "the recovery Excel that Office started after a crash", STOP
    if process.get("automation") and not title:
        return ("an Excel of the run", WAIT) if python_running else ("an orphan of the run (its Python is gone)", STOP)
    return "started during the run, with a window: ask AL", LEAVE


def verdict(results: list[bool]) -> str:
    """The verdict of the reruns of one scenario (True = green), in the order they ran."""
    if len(results) >= 2 and results[-1] and results[-2]:
        return "noise: green twice in a row (the known Excel crash, CLAUDE.md)"
    if results and not any(results):
        return "red every time: look at the change (A/B against HEAD in a worktree, CLAUDE.md)"
    return "not decided: rerun, or A/B against HEAD"


def excel_processes() -> list[dict]:
    """Every EXCEL.EXE with its start time, window title and command line (PowerShell, a few seconds)."""
    script = ("$t=@{}; Get-Process EXCEL -ErrorAction SilentlyContinue | % { $t[$_.Id]=$_.MainWindowTitle }; "
              "Get-CimInstance Win32_Process -Filter \"Name='EXCEL.EXE'\" | % { [pscustomobject]@{id=$_.ProcessId; "
              "start=$_.CreationDate.ToString('HH:mm:ss'); title=$t[[int]$_.ProcessId]; cmd=$_.CommandLine} } | ConvertTo-Json")
    out = subprocess.run(["powershell", "-NoProfile", "-Command", script], capture_output=True, text=True, encoding="oem", errors="replace").stdout
    rows = json.loads(out) if out.strip() else []
    rows = rows if isinstance(rows, list) else [rows]
    return [{"id": r["id"], "start": r["start"], "title": r.get("title") or "", "automation": "/automation" in (r.get("cmd") or "")} for r in rows]


def python_running() -> bool:
    out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq python.exe"], capture_output=True, text=True, encoding="oem", errors="replace").stdout
    return "python.exe" in out.lower()


def excel_count() -> int:
    out = subprocess.run(["tasklist"], capture_output=True, text=True, encoding="oem", errors="replace").stdout
    return sum(1 for line in out.splitlines() if line.lower().startswith("excel.exe"))


def rerun(module: str, expression: str, times: int) -> list[bool]:
    results = []
    for n in range(1, times + 1):
        done = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(ROOT / "scripts" / "run.ps1"), "test-excel",
                               module, "-k", expression, "-q"], capture_output=True, text=True, encoding="oem", errors="replace", cwd=ROOT)
        summary = next((line for line in reversed(done.stdout.splitlines()) if re.search(r"\d+ (passed|failed)", line)), "no summary")
        green = done.returncode == 0 and "passed" in summary and "failed" not in summary and "error" not in summary
        results.append(green)
        print(f"run {n}: {'green' if green else 'red'} | {summary.strip()} | EXCEL.EXE now: {excel_count()}", flush=True)
        if len(results) >= 2 and results[-1] and results[-2]:
            break
    return results


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="triage.py", description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    commands = parser.add_subparsers(dest="command", required=True)
    excel = commands.add_parser("excel", help="the Excel processes and what to do with each")
    excel.add_argument("--since", required=True, metavar="HH:MM:SS", help="the start of the run")
    again = commands.add_parser("rerun", help="the scenario alone, n times, then the verdict")
    again.add_argument("module")
    again.add_argument("-k", required=True, dest="expression")
    again.add_argument("--times", type=int, default=3)
    args = parser.parse_args(argv)
    if args.command == "excel":
        running = python_running()
        processes = excel_processes()
        for process in processes:
            what, action = classify(process, args.since, running)
            print(f"{process['id']} | started {process['start']} | {process['title'] or '(no window)'} | {what} | {action}")
        print(f"{len(processes)} EXCEL.EXE; stop one with: powershell -NoProfile -Command \"Stop-Process -Id <id>\"")
        return 0
    results = rerun(args.module, args.expression, args.times)
    print("verdict:", verdict(results))
    return 0


if __name__ == "__main__":
    sys.exit(main())
