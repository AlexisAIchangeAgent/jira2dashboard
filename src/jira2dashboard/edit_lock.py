"""The edit lock (AL, 2026-11-29): while a run reads src/ and vba/ (test-excel, test-network, vba-tests, build), it holds a lock file, and the hook
.claude/hooks/edit_lock_guard.py refuses an edit of src/ or vba/ meanwhile. CLAUDE.md: each Excel module builds its workbook from vba/*.bas when it
starts and the child processes import src, so an edit during the run makes its result false.

One file per run, %TEMP%\\jira2dashboard\\edit_lock_<pid>.json: {pid, command, started}. Two runs side by side each hold their own. A file whose
process has ended (a run killed before it could remove it) holds nothing: `holders` leaves it out, and removes it.
"""
import ctypes
import datetime as dt
import functools
import json
import os
import tempfile
from contextlib import contextmanager
from pathlib import Path

LOCK_DIR = Path(tempfile.gettempdir()) / "jira2dashboard"
PREFIX = "edit_lock_"
PROCESS_QUERY_LIMITED_INFORMATION, STILL_ACTIVE = 0x1000, 259


def lock_path(pid: int, folder: Path = LOCK_DIR) -> Path:
    return folder / f"{PREFIX}{pid}.json"


def pid_alive(pid: int) -> bool:
    """True while the process `pid` runs (Windows: OpenProcess and its exit code; a pid that no process holds gives False)."""
    kernel = ctypes.windll.kernel32
    handle = kernel.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, int(pid))
    if not handle:
        return False
    try:
        code = ctypes.c_ulong()
        return bool(kernel.GetExitCodeProcess(handle, ctypes.byref(code))) and code.value == STILL_ACTIVE
    finally:
        kernel.CloseHandle(handle)


def acquire(command: str, folder: Path = LOCK_DIR, pid: int | None = None) -> Path:
    """The lock of this run: its file, written at once."""
    pid = os.getpid() if pid is None else pid
    folder.mkdir(parents=True, exist_ok=True)
    path = lock_path(pid, folder)
    path.write_text(json.dumps({"pid": pid, "command": command, "started": dt.datetime.now().strftime("%H:%M:%S")}), encoding="utf-8")
    return path


def release(folder: Path = LOCK_DIR, pid: int | None = None) -> None:
    lock_path(os.getpid() if pid is None else pid, folder).unlink(missing_ok=True)


@contextmanager
def held(command: str, folder: Path = LOCK_DIR):
    """The lock for the time of a `with` block, removed even when the run fails."""
    acquire(command, folder)
    try:
        yield
    finally:
        release(folder)


def holding(command: str):
    """A decorator: the function holds the lock while it runs (the main of vba-tests and of build)."""
    def wrap(function):
        @functools.wraps(function)
        def run(*args, **kwargs):
            with held(command):
                return function(*args, **kwargs)
        return run
    return wrap


def holders(folder: Path = LOCK_DIR, alive=pid_alive) -> list[dict]:
    """The runs that hold the lock now, oldest file first; the file of a process that has ended is removed."""
    found = []
    for path in sorted(folder.glob(f"{PREFIX}*.json"), key=lambda p: p.stat().st_mtime) if folder.is_dir() else ():
        try:
            lock = json.loads(path.read_text(encoding="utf-8"))
            running = alive(int(lock["pid"]))
        except (OSError, ValueError, KeyError, TypeError):
            lock, running = None, False
        if running:
            found.append(lock)
        else:
            path.unlink(missing_ok=True)
    return found


def message(lock: dict) -> str:
    """Why an edit is refused, for the hook."""
    return (f"A run that reads src/ and vba/ is going on ({lock.get('command')}, pid {lock.get('pid')}, started {lock.get('started')}): an edit "
            "now would make its result false (CLAUDE.md: each Excel module builds its workbook from vba/*.bas when it starts, the child "
            "processes import src). Wait for its end, then edit.")
