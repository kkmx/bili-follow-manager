"""Privacy-safe per-task timing and transport counters."""

import contextvars
import time
from collections import defaultdict
from contextlib import contextmanager
from functools import wraps
from threading import Lock
from runtime_models import TaskCancelled


_ACTIVE_METRICS = contextvars.ContextVar("bili_follow_active_metrics", default=None)
_ACTIVE_CANCEL = contextvars.ContextVar("bili_follow_active_cancel", default=None)


class TaskMetrics:
    def __init__(self, clock=time.monotonic):
        self._clock = clock
        self._started = clock()
        self._durations = defaultdict(float)
        self._counts = defaultdict(int)
        self._lock = Lock()

    @contextmanager
    def measure(self, stage):
        started = self._clock()
        try:
            yield
        finally:
            elapsed = max(0.0, self._clock() - started)
            with self._lock:
                self._durations[str(stage)] += elapsed

    def increment(self, name, amount=1):
        with self._lock:
            self._counts[str(name)] += int(amount)

    def wait(self, seconds, category, sleeper=time.sleep):
        self.increment("wait_calls." + str(category))
        self.increment("wait_requested_ms." + str(category), round(float(seconds) * 1000))
        with self.measure("wait_actual_seconds." + str(category)):
            sleeper(seconds)

    def snapshot(self):
        with self._lock:
            result = {"elapsed_seconds": round(max(0.0, self._clock() - self._started), 3)}
            result.update({"stage_seconds." + key: round(value, 3) for key, value in self._durations.items()})
            result.update(self._counts)
            return tuple(sorted(result.items()))


@contextmanager
def activate_metrics(metrics, cancel_event=None):
    token = _ACTIVE_METRICS.set(metrics)
    cancel_token = _ACTIVE_CANCEL.set(cancel_event)
    try:
        yield
    finally:
        _ACTIVE_CANCEL.reset(cancel_token)
        _ACTIVE_METRICS.reset(token)


def active_metrics():
    return _ACTIVE_METRICS.get()


@contextmanager
def measure_active(stage):
    metrics = active_metrics()
    if metrics is None:
        yield
    else:
        with metrics.measure(stage):
            yield


def measured_sleep(seconds, category="active"):
    metrics = active_metrics()
    cancel = _ACTIVE_CANCEL.get()

    def sleeper(duration):
        if cancel is None:
            time.sleep(duration)
        elif cancel.wait(duration):
            raise TaskCancelled("用户请求停止任务")

    if metrics is None:
        sleeper(seconds)
    else:
        metrics.wait(seconds, category, sleeper=sleeper)


def timed_active(stage):
    def decorate(function):
        @wraps(function)
        def wrapped(*args, **kwargs):
            with measure_active(stage):
                return function(*args, **kwargs)
        return wrapped
    return decorate


def timed_by_args(stage_for):
    def decorate(function):
        @wraps(function)
        def wrapped(*args, **kwargs):
            stage = stage_for(*args, **kwargs)
            with measure_active(stage):
                return function(*args, **kwargs)
        return wrapped
    return decorate
