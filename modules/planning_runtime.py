"""Recursos y ciclo de vida de LIT. No contiene reglas de abasto."""
from contextvars import ContextVar
from datetime import datetime, timezone
from functools import partial, wraps
from pathlib import Path
from threading import Lock
import gc
import io
import json
import os
import resource
import sys
import time
import traceback

_RUN_LOCK = Lock()
_DOWNLOAD_LOCK = Lock()
_MONITOR = ContextVar("lit_monitor", default=None)
LOG_PREVIEW_CHARS = 64_000
MIN_HEADROOM_MIB = 64


def memory_snapshot():
    """RSS real y margen del contenedor, incluyendo límites cgroup ancestros."""
    rss = None
    try:
        rss = int(Path("/proc/self/statm").read_text().split()[1]) * os.sysconf("SC_PAGE_SIZE")
    except (OSError, ValueError, IndexError):
        pass
    headrooms = []
    roots = {Path("/sys/fs/cgroup")}
    try:
        for line in Path("/proc/self/cgroup").read_text().splitlines():
            _hierarchy, _controllers, relative = line.split(":", 2)
            current = Path("/sys/fs/cgroup") / relative.lstrip("/")
            if ".." not in current.parts:
                roots.add(current)
                roots.update(parent for parent in current.parents if Path("/sys/fs/cgroup") in (parent, *parent.parents))
    except (OSError, ValueError):
        pass
    for root in roots:
        try:
            limit = (root / "memory.max").read_text().strip()
            if limit != "max":
                headrooms.append(max(int(limit) - int((root / "memory.current").read_text()), 0))
        except (OSError, ValueError):
            pass
    try:
        root = Path("/sys/fs/cgroup/memory")
        headrooms.append(max(int((root / "memory.limit_in_bytes").read_text()) -
                             int((root / "memory.usage_in_bytes").read_text()), 0))
    except (OSError, ValueError):
        pass
    return {"rss_mib": round(rss / 1024**2, 2) if rss is not None else None,
            "peak_rss_mib": round(resource.getrusage(resource.RUSAGE_SELF).ru_maxrss / 1024, 2),
            "headroom_mib": round(min(headrooms) / 1024**2, 2) if headrooms else None}


def phase(name, *, guard=False, **counts):
    """Escribe inmediatamente en Cloud logs y en disco, nunca sólo en StringIO."""
    monitor = _MONITOR.get()
    snapshot = memory_snapshot()
    event = {"utc": datetime.now(timezone.utc).isoformat(), "phase": name,
             "elapsed_s": round(time.monotonic() - monitor["started"], 3) if monitor else 0,
             **snapshot, **counts}
    line = "LIT " + json.dumps(event, ensure_ascii=False, default=str)
    print(line, file=sys.stderr, flush=True)
    if monitor and monitor.get("log_path"):
        with Path(monitor["log_path"]).open("a", encoding="utf-8") as handle:
            handle.write(line + "\n")
    if guard and snapshot["headroom_mib"] is not None and snapshot["headroom_mib"] < MIN_HEADROOM_MIB:
        gc.collect()
        remaining = memory_snapshot()["headroom_mib"]
        if remaining is not None and remaining < MIN_HEADROOM_MIB:
            raise RuntimeError(f"Memoria insuficiente antes de {name}: quedan {remaining:.0f} MiB. "
                               "Se detuvo la corrida de forma preventiva; la última exitosa se conserva.")
    return event


def set_workspace(path):
    monitor = _MONITOR.get()
    if monitor is not None:
        monitor["log_path"] = str(Path(path) / "Diagnostico_Planeacion.log")
    phase("workspace.ready")


class BoundedRunLog(io.TextIOBase):
    """Tee hacia logs en vivo; la vista de Streamlit retiene como máximo 64k."""
    def __init__(self, limit=LOG_PREVIEW_CHARS):
        self.limit = limit
        self._tail = ""

    def write(self, value):
        value = str(value)
        sys.stderr.write(value)
        sys.stderr.flush()
        monitor = _MONITOR.get()
        if monitor and monitor.get("log_path"):
            with Path(monitor["log_path"]).open("a", encoding="utf-8") as handle:
                handle.write(value)
        self._tail = (self._tail + value)[-self.limit:]
        return len(value)

    def flush(self):
        sys.stderr.flush()

    def getvalue(self):
        return self._tail


_MANIFEST_KEYS = (
    "workspace", "simulation", "files", "zip", "tasks", "units", "requirements",
    "input_requirements", "run_date", "build", "origins", "swa_report", "status_counts",
    "planned_by_engine_rows", "engine_summary_rows", "cuts_detail_rows", "no_recommendation_rows",
    "fountain9_comparison", "venom", "analytics", "insumos", "naked", "input_consolidation",
    "diagnostic_log", "fountain9_audit_count", "fountain9_audit_file", "fountain9_audit",
    "warnings", "logs",
)


def save_manifest(run):
    """Checkpoint pequeño. Los entregables completos ya están en disco."""
    path = Path(run["workspace"]) / "last_success.json"
    payload = {key: run[key] for key in _MANIFEST_KEYS if key in run}
    temporary = path.with_suffix(".tmp")
    with temporary.open("w", encoding="utf-8") as handle:
        json.dump(payload, handle, ensure_ascii=False, default=lambda value: list(value) if isinstance(value, set) else str(value))
    os.replace(temporary, path)
    return str(path)


def restore_manifest(path):
    if not path:
        return None
    try:
        with Path(path).open(encoding="utf-8") as handle:
            run = json.load(handle)
        return run if run.get("zip") and Path(run["zip"]).is_file() else None
    except (OSError, ValueError, TypeError):
        return None


def serialized_planning(function):
    """Una sola corrida pesada por proceso; conserva el resultado previo al fallar."""
    @wraps(function)
    def wrapped(*args, **kwargs):
        if not _RUN_LOCK.acquire(blocking=False):
            raise RuntimeError("Ya hay una planeación ejecutándose en este servidor. Espera a que termine antes de iniciar otra.")
        token = _MONITOR.set({"started": time.monotonic(), "log_path": None})
        state = function.__globals__["st"].session_state
        previous_manifest = state.get("last_success_manifest")
        previous = state.pop("last_run", None)
        try:
            if previous and previous.get("workspace") and previous.get("zip") and Path(previous["zip"]).is_file():
                previous_manifest = save_manifest(previous)
                state["last_success_manifest"] = previous_manifest
            del previous
            gc.collect()
            phase("run.started", guard=True)
            run = function(*args, **kwargs)
            if not run.get("simulation"):
                state["last_success_manifest"] = save_manifest(run)
            state["last_workspace"] = run["workspace"]
            phase("run.completed", tasks=run.get("tasks"), units=run.get("units"))
            return run
        except BaseException:
            phase("run.failed")
            traceback.print_exc(file=sys.stderr)
            restored = restore_manifest(previous_manifest)
            if restored:
                state["last_run"] = restored
                state["last_workspace"] = restored["workspace"]
            raise
        finally:
            _MONITOR.reset(token)
            _RUN_LOCK.release()
    return wrapped


def _read_download(path):
    path = Path(path)
    with _DOWNLOAD_LOCK:
        if not _RUN_LOCK.acquire(blocking=False):
            raise RuntimeError("Hay una planeación en proceso. Descarga el archivo cuando termine para evitar duplicar el pico de memoria.")
        try:
            size_mib = path.stat().st_size / 1024**2
            headroom = memory_snapshot()["headroom_mib"]
            if headroom is not None and headroom < MIN_HEADROOM_MIB + size_mib * 2:
                raise RuntimeError("No hay memoria suficiente para preparar esta descarga completa. Usa los archivos individuales o publica el paquete en Drive.")
            phase("download.read", file=path.name, file_mib=round(size_mib, 2))
            return path.read_bytes()
        finally:
            _RUN_LOCK.release()


def deferred_download(path):
    """Callable de cero argumentos compatible con st.download_button 1.62."""
    return partial(_read_download, str(path))
