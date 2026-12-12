"""
hermit_queue.py - one Grammar Hermit run on the GPU at a time, a status view, and GPU checks.

Part of Grammar Hermit - Copyright 2026 Filipe José Dias Vieira - https://github.com/filipejdvieira/grammar-hermit
Licensed under the PolyForm Strict License 1.0.0. See LICENSE.

Runs that need the model take a shared lock before their first model request. Others wait, and start
automatically when it's free. The lock belongs to the running process, so it is released automatically
if a run finishes, crashes or is stopped: the queue can't get stuck.
"""

import datetime as _dt
import fcntl
import getpass
import json
import os
import subprocess
import sys
import tempfile
import time
from pathlib import Path

QUEUE_DIR = Path("/opt/grammar-hermit")


def _paths():
    if QUEUE_DIR.is_dir() and os.access(QUEUE_DIR / "queue.lock", os.R_OK):
        return QUEUE_DIR / "queue.lock", QUEUE_DIR / "queue.status"
    base = Path(tempfile.gettempdir())   # fallback, e.g. when running from a checkout
    return base / "grammar-hermit.lock", base / "grammar-hermit.status"


def _open_lock(path: Path) -> int:
    try:
        fd = os.open(path, os.O_RDWR | os.O_CREAT, 0o666)
        try:
            os.chmod(path, 0o666)
        except PermissionError:
            pass
        return fd
    except PermissionError:
        return os.open(path, os.O_RDONLY)   # flock works on read-only descriptors too


def _read_status(path: Path) -> dict:
    try:
        return json.loads(path.read_text())
    except Exception:
        return {}


def _write_status(path: Path, data: dict):
    try:
        with open(path, "w") as f:
            json.dump(data, f)
    except OSError:
        pass   # status is a convenience; never fail a run because of it


def _other_runs() -> list[str]:
    """Command lines of other Grammar Hermit processes on this machine (running or waiting)."""
    out = []
    me = os.getpid()
    for pid in os.listdir("/proc"):
        if not pid.isdigit() or int(pid) == me:
            continue
        try:
            cmd = Path(f"/proc/{pid}/cmdline").read_bytes().replace(b"\0", b" ").decode(errors="replace")
        except OSError:
            continue
        if "grammar_hermit.py" in cmd and "--status" not in cmd:
            out.append(cmd)
    return out


class GpuQueue:
    def __init__(self, files: list[str]):
        self.files = files
        self.lock_path, self.status_path = _paths()
        self.fd = None
        self._last = 0.0
        self.info = {}

    def acquire(self):
        self.fd = _open_lock(self.lock_path)
        try:
            fcntl.flock(self.fd, fcntl.LOCK_EX | fcntl.LOCK_NB)
        except BlockingIOError:
            st = _read_status(self.status_path)
            who = st.get("user", "someone")
            since = st.get("started", "")[11:16]
            print(f"  Waiting: Grammar Hermit is checking another document (started by {who}"
                  f"{' at ' + since if since else ''}). Your run starts automatically when it's done.", flush=True)
            t0 = time.time()
            fcntl.flock(self.fd, fcntl.LOCK_EX)
            print(f"  Your turn now (waited {(time.time() - t0) / 60:.0f} min).", flush=True)
        self.info = {"user": getpass.getuser(), "pid": os.getpid(), "files": self.files,
                     "started": _dt.datetime.now().isoformat(timespec="seconds"), "step": "starting"}
        _write_status(self.status_path, self.info)

    def update(self, step: str):
        if self.fd is None or time.time() - self._last < 2:
            return
        self._last = time.time()
        self.info["step"] = step
        _write_status(self.status_path, self.info)

    def release(self):
        if self.fd is not None:
            _write_status(self.status_path, {})
            os.close(self.fd)
            self.fd = None


def show_status():
    lock_path, status_path = _paths()
    fd = _open_lock(lock_path)
    try:
        fcntl.flock(fd, fcntl.LOCK_EX | fcntl.LOCK_NB)
        busy = False
        fcntl.flock(fd, fcntl.LOCK_UN)
    except BlockingIOError:
        busy = True
    os.close(fd)
    others = _other_runs()
    if not busy:
        print("Grammar Hermit is free: a new run starts immediately.")
        if others:
            print(f"({len(others)} run(s) are reading their documents and will start shortly.)")
        return
    st = _read_status(status_path)
    files = ", ".join(Path(f).name for f in st.get("files", [])) or "a document"
    print(f"Running now: {files}")
    print(f"  started by {st.get('user', '?')} at {st.get('started', '?').replace('T', ' ')}")
    print(f"  progress:   {st.get('step', '?')}")
    waiting = max(0, len(others) - 1)
    print(f"Waiting:      {waiting} run(s)" if waiting else "Waiting:      nobody")
    print("GPU:          " + (gpu_summary() or "unknown"))


# ---------------------------------------------------------------- GPU checks

def _smi(args: list[str]) -> list[list[str]]:
    try:
        out = subprocess.run(["nvidia-smi", *args, "--format=csv,noheader,nounits"],
                             capture_output=True, text=True, timeout=10).stdout
    except (OSError, subprocess.SubprocessError):
        return []
    return [[c.strip() for c in line.split(",")] for line in out.strip().splitlines() if line.strip()]


def gpu_summary() -> str:
    rows = _smi(["--query-gpu=utilization.gpu,memory.used,memory.total"])
    if not rows:
        return ""
    util, used, total = rows[0][:3]
    return f"{util}% busy, {used} of {total} MiB memory in use"


def foreign_gpu_jobs() -> list[str]:
    """GPU programs other than Ollama that use a noticeable amount of memory."""
    jobs = []
    for row in _smi(["--query-compute-apps=pid,process_name,used_memory"]):
        if len(row) < 3:
            continue
        pid, name, mem = row[:3]
        if "ollama" in name.lower() or "llama-server" in name.lower():
            continue
        try:
            if int(mem) >= 300:
                jobs.append(f"{Path(name).name} (pid {pid}, {mem} MiB)")
        except ValueError:
            continue
    return jobs
