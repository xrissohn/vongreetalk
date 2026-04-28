from __future__ import annotations

import threading
import traceback
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path


@dataclass
class LogBundle:
    log_dir: Path
    activity_log_path: Path
    traceback_log_path: Path


class LogManager:
    """Writes activity and traceback logs under a date-based folder."""

    def __init__(self, base_dir: str | Path) -> None:
        root_dir = Path(base_dir)
        date_dir = root_dir / datetime.now().strftime("%Y-%m-%d")
        date_dir.mkdir(parents=True, exist_ok=True)

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        self.bundle = LogBundle(
            log_dir=date_dir,
            activity_log_path=date_dir / f"activity_{timestamp}.log",
            traceback_log_path=date_dir / f"traceback_{timestamp}.log",
        )
        self._lock = threading.Lock()
        self.bundle.activity_log_path.touch(exist_ok=True)
        self.bundle.traceback_log_path.touch(exist_ok=True)

    @property
    def log_dir(self) -> Path:
        return self.bundle.log_dir

    def info(self, message: str) -> None:
        self._write(self.bundle.activity_log_path, "INFO", message)

    def warning(self, message: str) -> None:
        self._write(self.bundle.activity_log_path, "WARN", message)

    def error(self, message: str) -> None:
        self._write(self.bundle.activity_log_path, "ERROR", message)

    def log_exception(self, error: Exception, context: str) -> None:
        details = (
            f"{context}\n"
            f"예외 타입: {type(error).__name__}\n"
            f"예외 메시지: {error}\n"
            f"{traceback.format_exc()}\n"
        )
        self._write(self.bundle.traceback_log_path, "TRACEBACK", details)

    def log_failure_detail(self, context: str, detail: str) -> None:
        details = f"{context}\n{detail}\n"
        self._write(self.bundle.traceback_log_path, "FAILURE", details)

    def _write(self, path: Path, level: str, message: str) -> None:
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with self._lock:
            with path.open("a", encoding="utf-8") as file:
                file.write(f"[{timestamp}] [{level}] {message}\n")
