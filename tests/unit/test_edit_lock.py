"""The edit lock (AL, 2026-11-29): the runs that read src/ and vba/ hold it, .claude/hooks/edit_lock_guard.py refuses an edit meanwhile."""
import os
import subprocess
import sys

import pytest

from jira2dashboard import edit_lock as L


def ended_pid() -> int:
    """The pid of a process that has ended."""
    child = subprocess.Popen([sys.executable, "-c", "pass"])
    child.wait()
    return child.pid


def test_a_process_is_alive_while_it_runs():
    assert L.pid_alive(os.getpid())
    assert not L.pid_alive(ended_pid())


def test_a_run_holds_the_lock_while_it_runs_and_gives_it_back(tmp_path):
    assert L.holders(tmp_path) == []
    with L.held("vba-tests", tmp_path):
        (lock,) = L.holders(tmp_path)
        assert (lock["pid"], lock["command"]) == (os.getpid(), "vba-tests") and len(lock["started"]) == 8
    assert L.holders(tmp_path) == [] and list(tmp_path.iterdir()) == []


def test_the_lock_is_given_back_when_the_run_fails(tmp_path):
    with pytest.raises(RuntimeError), L.held("build", tmp_path):
        raise RuntimeError("the build failed")
    assert list(tmp_path.iterdir()) == []


def test_the_lock_of_a_run_that_has_ended_holds_nothing_and_is_removed(tmp_path):
    L.acquire("test-excel", tmp_path, pid=ended_pid())
    (tmp_path / "edit_lock_9.json").write_text("not json", encoding="utf-8")            # a file cut by a crash
    assert L.holders(tmp_path) == [] and list(tmp_path.iterdir()) == []


def test_two_runs_each_hold_their_own_lock(tmp_path):
    L.acquire("a", tmp_path, pid=1)
    L.acquire("b", tmp_path, pid=2)
    assert [lock["command"] for lock in L.holders(tmp_path, alive=lambda pid: True)] == ["a", "b"]
    L.release(tmp_path, pid=1)
    assert [lock["command"] for lock in L.holders(tmp_path, alive=lambda pid: True)] == ["b"]


def test_the_decorator_holds_the_lock_around_the_main(tmp_path, monkeypatch):
    monkeypatch.setattr(L, "held", lambda command: _held(command, tmp_path))
    seen = []

    @L.holding("vba-tests")
    def main(argv=None):
        seen.append([lock["command"] for lock in L.holders(tmp_path)])
        return 7
    assert main() == 7 and seen == [["vba-tests"]] and L.holders(tmp_path) == []


def _held(command, folder):
    from contextlib import contextmanager

    @contextmanager
    def block():
        L.acquire(command, folder)
        try:
            yield
        finally:
            L.release(folder)
    return block()


def test_the_message_names_the_run_and_the_rule():
    text = L.message({"pid": 12, "command": "test-excel excel and not network", "started": "19:00:01"})
    assert "test-excel excel and not network, pid 12, started 19:00:01" in text and "vba/*.bas" in text


def test_the_runs_that_read_src_and_vba_hold_the_lock():
    from jira2dashboard import build_workbook
    from jira2dashboard.testbench import run_vba_tests
    assert run_vba_tests.main.__wrapped__ and build_workbook.main.__wrapped__        # @edit_lock.holding
    import importlib.util
    from pathlib import Path
    spec = importlib.util.spec_from_file_location("tests_conftest", Path(__file__).parents[1] / "conftest.py")
    conftest = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(conftest)
    config = type("Config", (), {"option": type("Option", (), {"markexpr": "excel and not network"})()})()
    assert conftest.holds_the_edit_lock(config)
    config.option.markexpr = "not excel and not network"
    assert not conftest.holds_the_edit_lock(config)
    config.option.markexpr = "excel and network"
    config.workerinput = {}                                                           # a worker of pytest-xdist: the controller holds it
    assert not conftest.holds_the_edit_lock(config)
