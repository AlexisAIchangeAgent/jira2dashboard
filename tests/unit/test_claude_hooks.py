"""The hooks of .claude/hooks (the Claude config of the repository): the guard against stopping Excel by its name, and
the VBA guard tests after a module changed through a command. Skipped where .claude is missing (the release zip)."""
import importlib.util
import json
from pathlib import Path

import pytest

from jira2dashboard.paths import REPO_ROOT

HOOKS = REPO_ROOT / ".claude" / "hooks"


def load(name: str):
    path = HOOKS / f"{name}.py"
    if not path.is_file():
        pytest.skip(".claude/hooks is not in this copy of the code")
    spec = importlib.util.spec_from_file_location(f"hook_{name}", path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


@pytest.mark.parametrize("command", [
    "taskkill /IM EXCEL.EXE /F", "MSYS_NO_PATHCONV=1 taskkill //F //IM excel.exe", "Stop-Process -Name EXCEL -Force",
    "Get-Process excel | Stop-Process", "pkill -f excel",
    # a PID next to a name or a pipe does not make it safe (security review of c7be0dc)
    "taskkill /PID 123 /IM EXCEL.EXE /F", "Stop-Process -Id 1; Stop-Process -Name EXCEL", "spps -Name excel",
    "tskill excel", "wmic process where name='EXCEL.EXE' call terminate",
    "Get-CimInstance Win32_Process -Filter \"Name='EXCEL.EXE'\" | Invoke-CimMethod -MethodName Terminate",
    "(Get-Process -Id 42).Kill()  # the test Excel", "Get-Process EXCEL | % { $_.Kill() }",
    "Stop-Process -Id 5 -ProcessName EXCEL",
    # each part that kills must give a PID number, and no filter or object may stand for it (second review)
    'taskkill /PID 1 /FI "IMAGENAME eq EXCEL.EXE"', "Stop-Process -InputObject (Get-Process excel)",
    "Stop-Process -Id (Get-Process excel).Id", "Stop-Process -Id 1; kill excel", "taskkill /PID 1 && taskkill excel",
    "Stop-Process -Id 1\nStop-Process excel"])
def test_a_command_that_stops_excel_by_its_name_is_asked(command):
    assert load("excel_kill_guard").kills_excel_by_name(command)


@pytest.mark.parametrize("command", [
    "taskkill /PID 36044 /F", "Stop-Process -Id 1234 -Force", "tasklist | grep -c EXCEL", "taskkill /PID 99 /T",
    "powershell -File scripts/stop-mock.ps1 -Port 8099", "taskkill /PID 36044 /F  # the hung test Excel",
    "Get-Process EXCEL | Select Id, StartTime, MainWindowTitle",
    "taskkill /PID 36044 /F; tasklist | grep -c EXCEL", "taskkill /PID 1 /T && taskkill /PID 2 /F  # two test Excel"])
def test_a_command_that_names_one_process_or_kills_nothing_passes(command):
    assert not load("excel_kill_guard").kills_excel_by_name(command)


def test_the_guard_answers_ask_with_the_rule(monkeypatch, capsys):
    guard = load("excel_kill_guard")
    monkeypatch.setattr("sys.stdin", __import__("io").StringIO(json.dumps({"tool_input": {"command": "taskkill /IM EXCEL.EXE"}})))
    guard.main()
    answer = json.loads(capsys.readouterr().out)["hookSpecificOutput"]
    assert answer["permissionDecision"] == "ask" and "/PID" in answer["permissionDecisionReason"]


def test_a_module_changed_by_a_command_is_found_once(tmp_path):
    guard = load("bas_guard")
    vba, state = tmp_path / "vba", tmp_path / "state" / "bas_guard.json"
    vba.mkdir()
    (vba / "modA.bas").write_text("Option Explicit\n")
    assert guard.changed_modules(vba, state) == []                     # the first check only records
    assert guard.changed_modules(vba, state) == []
    (vba / "modA.bas").write_text("Option Explicit\n' changed\n")
    (vba / "modB.bas").write_text("Option Explicit\n")
    assert guard.changed_modules(vba, state) == ["modA.bas", "modB.bas"]
    assert guard.changed_modules(vba, state) == []                     # already tested
    (vba / "modB.bas").unlink()
    assert guard.changed_modules(vba, state) == ["modB.bas"]


def test_only_a_bas_of_the_vba_folder_is_an_edited_module(tmp_path):
    guard = load("bas_guard")
    vba = tmp_path / "vba"
    vba.mkdir()
    assert guard.edited_bas({"tool_input": {"file_path": str(vba / "modA.bas")}}, vba) == (vba / "modA.bas").resolve()
    assert guard.edited_bas({"tool_input": {"file_path": str(tmp_path / "modA.bas")}}, vba) is None
    assert guard.edited_bas({"tool_input": {"file_path": str(vba / "notes.md")}}, vba) is None
    assert guard.edited_bas({}, vba) is None


# --- edit_lock_guard: no edit of src/ or vba/ while a run reads them (AL, 2026-11-29) ---------------------------------------------------------

class FakeLock:
    def __init__(self, running):
        self.running = running

    def holders(self):
        return self.running

    def message(self, lock):
        return f"run {lock['command']}"


def ask_edit(guard, monkeypatch, capsys, file_path, running, tool="Edit"):
    key = "notebook_path" if tool == "NotebookEdit" else "file_path"
    monkeypatch.setattr("sys.stdin", __import__("io").StringIO(json.dumps({"tool_name": tool, "tool_input": {key: str(file_path)}})))
    guard.main(FakeLock(running))
    out = capsys.readouterr().out
    return json.loads(out)["hookSpecificOutput"] if out else None


@pytest.mark.parametrize("relative", ["src/jira2dashboard/manual.py", "vba/modParams.bas", "src/x/../jira2dashboard/flow/formulas.py"])
def test_an_edit_of_src_or_vba_during_a_run_is_refused(monkeypatch, capsys, relative):
    guard = load("edit_lock_guard")
    answer = ask_edit(guard, monkeypatch, capsys, REPO_ROOT / relative, [{"command": "vba-tests"}])
    assert answer["permissionDecision"] == "deny" and answer["permissionDecisionReason"] == "run vba-tests"


@pytest.mark.parametrize("relative", ["tests/unit/test_manual.py", "CLAUDE.md", ".claude/hooks/bas_guard.py", "params/config.md"])
def test_an_edit_outside_src_and_vba_passes_during_a_run(monkeypatch, capsys, relative):
    guard = load("edit_lock_guard")
    assert ask_edit(guard, monkeypatch, capsys, REPO_ROOT / relative, [{"command": "test-excel"}]) is None


def test_an_edit_of_src_passes_when_no_run_holds_the_lock_and_a_notebook_is_guarded_too(monkeypatch, capsys, tmp_path):
    guard = load("edit_lock_guard")
    assert ask_edit(guard, monkeypatch, capsys, REPO_ROOT / "vba" / "modText.bas", []) is None
    assert ask_edit(guard, monkeypatch, capsys, tmp_path / "src" / "x.py", [{"command": "build"}]) is None          # another src/
    assert ask_edit(guard, monkeypatch, capsys, REPO_ROOT / "src" / "n.ipynb", [{"command": "build"}], tool="NotebookEdit")["permissionDecision"] == "deny"


def test_the_guard_reads_the_real_lock_of_the_repository():
    guard = load("edit_lock_guard")
    assert guard.lock_module().LOCK_DIR.name == "jira2dashboard"
