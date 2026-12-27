"""Business-originated progress events, independent of stdout and Tk."""
import contextvars
import time
from contextlib import contextmanager
from runtime_models import TaskEvent

_TRACKER = contextvars.ContextVar("bili_task_progress", default=None)


@contextmanager
def activate_task_events(sink, task_id, command, account_uid=""):
    state = {"sink": sink, "task_id": task_id, "command": command,
             "account_uid": account_uid, "sequence": 0}
    token = _TRACKER.set(state)
    try:
        yield
    finally:
        _TRACKER.reset(token)


def emit_progress(stage, processed, total, **counts):
    state = _TRACKER.get()
    if state is None:
        return
    state["sequence"] += 1
    event = TaskEvent(state["task_id"], state["command"], str(stage), int(processed), int(total),
                      payload=tuple(sorted(counts.items())), account_uid=state["account_uid"],
                      sequence=state["sequence"], monotonic_seconds=time.monotonic())
    state["sink"](event)
