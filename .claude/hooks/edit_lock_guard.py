"""PreToolUse hook (Edit, Write, NotebookEdit): refuse an edit of src/ or vba/ while a run reads them (AL, 2026-11-29).

CLAUDE.md: while test-excel / vba-tests run, do not edit src/ or vba/: each Excel module builds its workbook from vba/*.bas when it starts, and the
child processes import src. The runs hold a lock file (src/jira2dashboard/edit_lock.py: the pytest session of the Excel scenarios, vba-tests,
build); a lock whose process has ended holds nothing. Only the tools that edit a file are guarded: a command that edits (a Python script, sed) is
not seen, so the rule of CLAUDE.md stays. The hook refuses (deny): the edit waits for the end of the run, it is never lost.
"""
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
GUARDED = ("src", "vba")


def guarded(file_path: str, root: Path = ROOT) -> bool:
    """True for a file under src/ or vba/ of the repository."""
    if not file_path:
        return False
    try:
        relative = Path(file_path).resolve().relative_to(root.resolve())
    except ValueError:
        return False
    return bool(relative.parts) and relative.parts[0] in GUARDED


def lock_module():
    """src/jira2dashboard/edit_lock.py, the one rule of the lock (the hook runs without PYTHONPATH)."""
    sys.path.insert(0, str(ROOT / "src"))
    from jira2dashboard import edit_lock
    return edit_lock


def main(lock=None) -> int:
    try:
        payload = json.loads(sys.stdin.read() or "{}")
    except json.JSONDecodeError:
        return 0
    tool_input = payload.get("tool_input") or {}
    if not guarded(str(tool_input.get("file_path") or tool_input.get("notebook_path") or "")):
        return 0
    lock = lock or lock_module()
    running = lock.holders()
    if running:
        print(json.dumps({"hookSpecificOutput": {"hookEventName": "PreToolUse", "permissionDecision": "deny",
                                                 "permissionDecisionReason": lock.message(running[0])}}))
    return 0


if __name__ == "__main__":
    sys.exit(main())
