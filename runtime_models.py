"""Shared immutable task/result/event models used by CLI and GUI."""

from dataclasses import dataclass, field
from enum import Enum
from uuid import uuid4


class TaskStatus(str, Enum):
    RUNNING = "running"
    STOPPING = "stopping"
    AWAITING_CONFIRMATION = "awaiting_confirmation"
    COMPLETED = "completed"
    PARTIAL = "partial"
    CANCELLED = "cancelled"
    PAUSED_RISK = "paused_risk"
    PAUSED_SCHEMA = "paused_schema"
    FAILED = "failed"
    BUSY = "busy"


CLI_EXIT_CODES = {
    TaskStatus.COMPLETED: 0,
    TaskStatus.PARTIAL: 4,
    TaskStatus.CANCELLED: 5,
    TaskStatus.PAUSED_RISK: 6,
    TaskStatus.FAILED: 7,
    TaskStatus.PAUSED_SCHEMA: 8,
    TaskStatus.BUSY: 3,
}


def new_task_id():
    return uuid4().hex


class TaskInterruption(RuntimeError):
    def __init__(self, message, status, reason_code):
        super().__init__(message)
        self.status = TaskStatus(status)
        self.reason_code = str(reason_code)


class TaskCancelled(TaskInterruption):
    """Explicit cooperative cancellation, never inferred from error text."""
    def __init__(self, message="用户请求停止任务"):
        super().__init__(message, TaskStatus.CANCELLED, "cancelled")


@dataclass(frozen=True)
class TaskEvent:
    task_id: str
    command: str
    stage: str
    processed: int = 0
    total: int = 0
    event_type: str = "progress"
    message: str = ""
    payload: object = field(default=None, repr=False, compare=False)
    account_uid: str = ""
    sequence: int = 0
    monotonic_seconds: float = 0.0


@dataclass(frozen=True)
class TaskContext:
    task_id: str
    account_uid: str
    data_root: str
    read_only: bool
    max_requests: int = None
    cancel_event: object = field(default=None, repr=False, compare=False)
    coordination_dir: str = ""


@dataclass(frozen=True)
class TaskResult:
    task_id: str
    command: str
    status: TaskStatus
    total: int = 0
    attempted: int = 0
    succeeded: int = 0
    failed: int = 0
    skipped: int = 0
    reason_code: str = ""
    safe_message: str = ""
    outputs: tuple = field(default_factory=tuple)
    metrics: tuple = field(default_factory=tuple)

    @property
    def exit_code(self):
        return CLI_EXIT_CODES.get(self.status, 7)

    @classmethod
    def create(cls, command, status, **kwargs):
        task_id = kwargs.pop("task_id", None) or new_task_id()
        return cls(task_id=task_id, command=command,
                   status=TaskStatus(status), **kwargs)
