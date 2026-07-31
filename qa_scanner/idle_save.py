import threading
import time
from typing import Callable


class IdleSaveController:
    def __init__(self, idle_seconds: int, callback: Callable[[], None], clock: Callable[[], float] | None = None):
        self.idle_seconds = idle_seconds
        self.callback = callback
        self.clock = clock or time.monotonic
        self._last_activity_at = self.clock()
        self._timer_started = False
        self._has_pending_activity = False
        self._lock = threading.Lock()

    def mark_activity(self, now: float | None = None) -> None:
        current_time = self.clock() if now is None else now
        with self._lock:
            self._last_activity_at = current_time
            self._timer_started = True
            self._has_pending_activity = True

    def check_idle(self, now: float | None = None) -> None:
        current_time = self.clock() if now is None else now
        with self._lock:
            if not self._timer_started:
                self._last_activity_at = current_time
                self._timer_started = True
                self._has_pending_activity = False
                return

            if current_time - self._last_activity_at >= self.idle_seconds:
                if self._has_pending_activity:
                    self.callback()
                    self._has_pending_activity = False
                self._last_activity_at = current_time
