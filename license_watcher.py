from __future__ import annotations

import threading
from typing import Callable

from license_storage import load_license
from vongreet_api import validate_license


class LicenseWatcher:
    """Periodically revalidates the saved license without blocking the UI."""

    def __init__(
        self,
        on_failure: Callable[[dict], None],
        interval_seconds: int = 6 * 60 * 60,
    ) -> None:
        self.on_failure = on_failure
        self.interval_seconds = interval_seconds
        self._stop_event = threading.Event()
        self._thread: threading.Thread | None = None

    def start(self) -> None:
        if self._thread and self._thread.is_alive():
            return
        if self._stop_event.is_set():
            self._stop_event = threading.Event()
        self._thread = threading.Thread(target=self._run, daemon=True)
        self._thread.start()

    def stop(self) -> None:
        self._stop_event.set()

    def _run(self) -> None:
        while not self._stop_event.wait(self.interval_seconds):
            key = load_license()
            if not key:
                self.on_failure(
                    {
                        "valid": False,
                        "reason": "invalid_key",
                        "message": "저장된 라이선스가 없습니다. 다시 인증해 주세요.",
                        "license": None,
                    }
                )
                return

            result = validate_license(key)
            if not result.get("valid"):
                self.on_failure(result)
                return
