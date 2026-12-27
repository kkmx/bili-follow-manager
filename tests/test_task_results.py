import os
import queue
import io
import tempfile
import threading
import time
import unittest
from contextlib import redirect_stdout
from contextlib import contextmanager, nullcontext
from unittest.mock import patch

import requests
import bili_follow_manager as bm
import bili_follow_manager_gui as gui
from runtime_models import CLI_EXIT_CODES, TaskContext, TaskEvent, TaskResult, TaskStatus, new_task_id
from execution_review import make_execution_review
from version import VERSION


class TaskResultTests(unittest.TestCase):
    def preserve_bm_roots(self):
        names = ("DATA_DIR", "COORDINATION_DIR", "COOKIE_FILE", "FOLLOW_FILE", "ANALYSIS_FILE",
                 "UNFOLLOW_STATE", "SELECTED_FILE", "ACCOUNTS_DIR", "CURRENT_ACCOUNT_FILE")
        values = {name: getattr(bm, name) for name in names}
        self.addCleanup(lambda: [setattr(bm, name, value) for name, value in values.items()])

    def test_cli_exit_codes_cover_terminal_states(self):
        self.assertEqual(CLI_EXIT_CODES[TaskStatus.COMPLETED], 0)
        self.assertEqual(CLI_EXIT_CODES[TaskStatus.BUSY], 3)
        self.assertEqual(CLI_EXIT_CODES[TaskStatus.PARTIAL], 4)
        self.assertEqual(CLI_EXIT_CODES[TaskStatus.CANCELLED], 5)
        self.assertEqual(CLI_EXIT_CODES[TaskStatus.PAUSED_RISK], 6)
        self.assertEqual(CLI_EXIT_CODES[TaskStatus.FAILED], 7)
        self.assertEqual(CLI_EXIT_CODES[TaskStatus.PAUSED_SCHEMA], 8)

    def test_cli_gui_and_version_file_share_one_release_identifier(self):
        project = os.path.dirname(os.path.dirname(__file__))
        with open(os.path.join(project, "VERSION"), encoding="utf-8") as handle:
            self.assertEqual(handle.read().strip(), VERSION)
        self.assertEqual(gui.VERSION, VERSION)
        output = io.StringIO()
        with redirect_stdout(output), self.assertRaises(SystemExit) as result:
            bm.build_parser().parse_args(["--version"])
        self.assertEqual(result.exception.code, 0)
        self.assertIn(VERSION, output.getvalue())

    def test_legacy_boolean_outcomes_are_command_aware(self):
        login = bm.task_result_for("login", raw=True)
        risk = bm.task_result_for("analyze", raw=True)
        self.assertEqual(login.status, TaskStatus.COMPLETED)
        self.assertEqual(risk.status, TaskStatus.PAUSED_RISK)
        self.assertEqual(risk.exit_code, 6)

    def test_failure_counts_produce_partial_and_schema_is_distinct(self):
        client = type("Client", (), {"_last_task_counts": {
            "total": 3, "attempted": 2, "succeeded": 1, "failed": 1, "skipped": 1,
        }})()
        partial = bm.task_result_for("analyze", raw=False, client=client)
        schema_client = type("Client", (), {"last_error_kind": "schema"})()
        schema = bm.task_result_for("fetch", client=schema_client, exc=RuntimeError("bad shape"))
        self.assertEqual(partial.status, TaskStatus.PARTIAL)
        self.assertEqual(partial.exit_code, 4)
        self.assertEqual(schema.status, TaskStatus.PAUSED_SCHEMA)
        self.assertEqual(schema.exit_code, 8)

    def test_cli_does_not_report_empty_analysis_as_success(self):
        self.preserve_bm_roots()
        with tempfile.TemporaryDirectory(prefix="task-cli-", dir=os.path.dirname(os.path.dirname(__file__))) as root:
            with patch.object(requests.sessions.Session, "request",
                              side_effect=AssertionError("HTTP forbidden")):
                code = bm.run_cli(["--data-dir", root, "--coordination-dir", os.path.join(root, "shared"),
                                   "analyze"])
        self.assertEqual(code, 7)

    def test_cli_lock_busy_has_dedicated_exit_code(self):
        self.preserve_bm_roots()
        @contextmanager
        def busy(*_args, **_kwargs):
            raise bm.TaskLockError("busy")
            yield

        with tempfile.TemporaryDirectory(prefix="task-busy-", dir=os.path.dirname(os.path.dirname(__file__))) as root:
            with patch.object(bm, "task_context", busy):
                code = bm.run_cli(["--data-dir", root, "--coordination-dir", os.path.join(root, "shared"), "status"])
        self.assertEqual(code, 3)

    def test_offline_status_does_not_construct_network_client(self):
        self.preserve_bm_roots()
        with tempfile.TemporaryDirectory(prefix="task-status-", dir=os.path.dirname(os.path.dirname(__file__))) as root:
            with patch.object(bm, "BiliClient", side_effect=AssertionError("offline command must not load credentials")):
                code = bm.run_cli(["--data-dir", root, "--coordination-dir", os.path.join(root, "shared"), "status"])
        self.assertEqual(code, 0)

    def test_cli_clear_credentials_is_offline_and_requires_explicit_confirmation(self):
        self.preserve_bm_roots()
        with tempfile.TemporaryDirectory(prefix="task-clear-creds-", dir=os.path.dirname(os.path.dirname(__file__))) as root:
            account_dir = os.path.join(root, "accounts", "42")
            os.makedirs(account_dir)
            cookie = os.path.join(account_dir, "cookies.json")
            with open(cookie, "w", encoding="utf-8") as handle:
                handle.write('{"DedeUserID":"42","SESSDATA":"synthetic"}')
            shared = os.path.join(root, "coordination")
            with patch.object(requests.sessions.Session, "request",
                              side_effect=AssertionError("offline credential management must not use HTTP")):
                refused = bm.run_cli(["--data-dir", root, "--coordination-dir", shared,
                                      "clear-credentials", "--account-uid", "42"])
                self.assertTrue(os.path.isfile(cookie))
                accepted = bm.run_cli(["--data-dir", root, "--coordination-dir", shared,
                                       "clear-credentials", "--account-uid", "42", "--confirm"])
            self.assertEqual(refused, 7)
            self.assertEqual(accepted, 0)
            self.assertFalse(os.path.exists(cookie))

    def test_cli_execute_yes_is_refused_before_client_or_transport_in_noninteractive_mode(self):
        with patch.object(bm.sys, "stdin", io.StringIO("")), \
                patch.object(bm, "BiliClient", side_effect=AssertionError("must refuse before client creation")):
            code = bm.run_cli(["unfollow", "--execute", "--yes"])
        self.assertEqual(code, 7)

    def test_argument_error_keeps_argparse_exit_code(self):
        with tempfile.TemporaryDirectory(prefix="task-args-", dir=os.path.dirname(os.path.dirname(__file__))):
            with self.assertRaises(SystemExit) as error:
                bm.run_cli(["fetch", "--start", "2"])
        self.assertEqual(error.exception.code, 2)

    def test_gui_progress_log_becomes_structured_event(self):
        app = gui.App.__new__(gui.App)
        app.task_id = "task-1"
        app.task_command = "analyze"
        event = app._progress_event("[3/10] 分析 mock")
        self.assertEqual(event, TaskEvent("task-1", "analyze", "analyze", 3, 10, "progress", "进度"))

    def test_gui_unfollow_defaults_to_read_only_and_forced_mode_cannot_enable_write(self):
        app = gui.App.__new__(gui.App)
        app.allow_actual_unfollow_var = type("Value", (), {"value": False, "get": lambda self: self.value})()
        app.run = lambda args: setattr(app, "last_args", args)
        with patch.object(gui, "READ_ONLY_MODE", False):
            app.run_unfollow()
            self.assertEqual(app.last_args, ["unfollow", "--read-only"])
            app.allow_actual_unfollow_var.value = True
            app.run_unfollow()
            self.assertEqual(app.last_args, ["unfollow", "--execute"])
        with patch.object(gui, "READ_ONLY_MODE", True):
            app.run_unfollow()
            self.assertEqual(app.last_args, ["unfollow", "--read-only"])

    def test_gui_worker_forces_read_only_for_normal_commands(self):
        app = gui.App.__new__(gui.App)
        app.log_queue = queue.Queue()
        app.cancel_event = threading.Event()
        app.task_id = "gui-default-readonly"
        app.task_generation = 1
        app.worker_running = True
        app.allow_actual_unfollow_var = type("Value", (), {"get": lambda self: False})()
        captured = {}
        with tempfile.TemporaryDirectory(prefix="task-gui-mode-", dir=os.path.dirname(os.path.dirname(__file__))) as root:
            with patch.object(bm, "DATA_DIR", root), patch.object(bm, "COORDINATION_DIR", os.path.join(root, "shared")), \
                    patch.object(bm, "task_context", side_effect=lambda *_a, **_k: nullcontext()), \
                    patch.object(bm, "client_for_command", side_effect=lambda args, **_k: captured.setdefault("read_only", args.read_only) or object()), \
                    patch.object(bm, "dispatch_command", return_value=None):
                app._run_worker(["status"], app.task_id, app.task_generation)
        self.assertTrue(captured["read_only"])

    def test_gui_worker_emits_terminal_result_instead_of_implying_success(self):
        app = gui.App.__new__(gui.App)
        app.log_queue = queue.Queue()
        app.cancel_event = threading.Event()
        app.task_id = "task-worker"
        app.task_generation = 4
        app.worker_running = True
        with tempfile.TemporaryDirectory(prefix="task-gui-", dir=os.path.dirname(os.path.dirname(__file__))) as root:
            with patch.object(bm, "DATA_DIR", root), patch.object(bm, "COORDINATION_DIR", os.path.join(root, "shared")), \
                    patch.object(bm, "task_lock", side_effect=lambda _root: nullcontext()), \
                    patch.object(bm, "BiliClient", return_value=object()), \
                    patch.object(bm, "dispatch_command", side_effect=RuntimeError("synthetic failure")):
                app._run_worker(["status"], "task-worker", 4)
        values = []
        while not app.log_queue.empty():
            values.append(app.log_queue.get_nowait())
        result = next(value for value in values if isinstance(value, TaskResult))
        self.assertEqual(result.task_id, "task-worker")
        self.assertEqual(result.status, TaskStatus.FAILED)
        self.assertFalse(app.worker_running)

    def test_result_is_immutable_and_has_unique_task_id(self):
        result = TaskResult.create("export", TaskStatus.COMPLETED)
        self.assertTrue(result.task_id)
        with self.assertRaises(Exception):
            result.status = TaskStatus.FAILED

    def test_task_context_is_an_immutable_account_and_root_snapshot(self):
        context = TaskContext(new_task_id(), "42", "C:/synthetic-root", True, 12)
        with self.assertRaises(Exception):
            context.account_uid = "43"
        with self.assertRaises(Exception):
            context.data_root = "C:/another-root"

    def test_gui_final_review_waits_on_queue_and_cancel_returns_false(self):
        app = gui.App.__new__(gui.App)
        app.log_queue = queue.Queue()
        app.cancel_event = threading.Event()
        app.task_generation = 8
        app.task_id = "review-task"
        review = make_execution_review(
            task_id="review-task", account_uid="42", selected_uids=("7",), approved_uids=("7",),
            skipped=(), display_items=(("7", "mock"),), followings_digest="f", snapshot_fetched_at=1,
            analysis_digest="a", whitelist_digest="w", execution_state_digest="u",
            selection_digest="s", selection_source="direct",
            days_threshold=180,
        )
        result = []
        worker = threading.Thread(target=lambda: result.append(
            app._await_execution_confirmation(review, "review-task", "unfollow", 8)))
        worker.start()
        event = app.log_queue.get(timeout=2)
        self.assertIsInstance(event, TaskEvent)
        self.assertEqual(event.event_type, "execution_review")
        _, answered, response = event.payload
        response.put(True)
        answered.set()
        worker.join(timeout=2)
        self.assertEqual(result, [True])

        app.cancel_event.set()
        self.assertFalse(app._await_execution_confirmation(review, "review-task", "unfollow", 8))
        app.cancel_event.clear()
        with patch.object(gui.time, "monotonic", side_effect=[0.0, 301.0]):
            self.assertFalse(app._await_execution_confirmation(review, "review-task", "unfollow", 8))


if __name__ == "__main__":
    unittest.main()
