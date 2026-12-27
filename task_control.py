"""Cross-process task lock backed by an OS-released file lock."""

import contextlib
import os


class TaskLockError(RuntimeError):
    pass


@contextlib.contextmanager
def _file_lock(root, filename, message):
    root = os.path.abspath(root)
    os.makedirs(root, exist_ok=True)
    path = os.path.join(root, filename)
    handle = open(path, "a+b")
    locked = False
    try:
        if os.path.getsize(path) == 0:
            handle.write(b"\0")
            handle.flush()
        handle.seek(0)
        try:
            if os.name == "nt":
                import msvcrt

                msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl

                fcntl.flock(handle.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
            locked = True
        except (OSError, BlockingIOError) as exc:
            raise TaskLockError(message) from exc
        yield
    finally:
        if locked:
            try:
                handle.seek(0)
                if os.name == "nt":
                    import msvcrt

                    msvcrt.locking(handle.fileno(), msvcrt.LK_UNLCK, 1)
                else:
                    import fcntl

                    fcntl.flock(handle.fileno(), fcntl.LOCK_UN)
            finally:
                handle.close()
        else:
            handle.close()


@contextlib.contextmanager
def task_lock(data_dir):
    """Per-data-root lock for network and offline operations."""
    with _file_lock(data_dir, ".task.lock", "当前数据目录已有任务正在运行；请等待后重试"):
        yield


@contextlib.contextmanager
def network_task_lock(coordination_dir):
    """Same-user shared lock preventing network tasks across data roots."""
    with _file_lock(coordination_dir, ".network-task.lock",
                    "本用户下已有 BiliFollowManager 联网任务正在运行；请等待后重试"):
        yield


@contextlib.contextmanager
def task_context(data_dir, coordination_dir, *, network):
    """Acquire locks in the required order: shared network, then data root."""
    if network:
        with network_task_lock(coordination_dir):
            with task_lock(data_dir):
                yield
    else:
        with task_lock(data_dir):
            yield
