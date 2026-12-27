import os
import subprocess
import sys
import tempfile
import unittest
from contextlib import contextmanager
from unittest.mock import patch

import task_control as tc


class TaskCoordinationTests(unittest.TestCase):
    def test_network_lock_precedes_data_lock(self):
        order = []

        @contextmanager
        def fake_network(_root):
            order.append("network-enter")
            yield
            order.append("network-exit")

        @contextmanager
        def fake_data(_root):
            order.append("data-enter")
            yield
            order.append("data-exit")

        with patch.object(tc, "network_task_lock", fake_network), patch.object(tc, "task_lock", fake_data):
            with tc.task_context("root-a", "coord", network=True):
                order.append("work")
        self.assertEqual(order, ["network-enter", "data-enter", "work", "data-exit", "network-exit"])

    def test_separate_process_and_data_root_share_network_mutex(self):
        with tempfile.TemporaryDirectory(prefix="task-lock-", dir=os.path.dirname(__file__)) as root:
            data_a = os.path.join(root, "data-a")
            data_b = os.path.join(root, "data-b")
            shared = os.path.join(root, "shared")
            code = r'''import sys
from task_control import TaskLockError, task_context
try:
    with task_context(sys.argv[1], sys.argv[2], network=True):
        print("acquired")
except TaskLockError:
    print("busy")
'''
            with tc.task_context(data_a, shared, network=True):
                child = subprocess.run([sys.executable, "-c", code, data_b, shared],
                                       cwd=os.path.dirname(os.path.dirname(__file__)),
                                       capture_output=True, text=True, timeout=15, check=True)
                self.assertEqual(child.stdout.strip(), "busy")
                self.assertFalse(os.path.exists(os.path.join(data_b, ".task.lock")))
            after_release = subprocess.run([sys.executable, "-c", code, data_b, shared],
                                           cwd=os.path.dirname(os.path.dirname(__file__)),
                                           capture_output=True, text=True, timeout=15, check=True)
            self.assertEqual(after_release.stdout.strip(), "acquired")


if __name__ == "__main__":
    unittest.main()
