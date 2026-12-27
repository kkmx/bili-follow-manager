"""Behavior regressions from the independent R7 review; synthetic data only."""
import os
import queue
import tempfile
import threading
import time
import unittest
from unittest.mock import Mock, patch

import requests
from openpyxl import Workbook
import bili_follow_manager as bm
import bili_follow_manager_gui as gui
from runtime_models import TaskContext, TaskEvent, TaskResult, TaskStatus, new_task_id


class ReworkTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix="rework-", dir=os.path.dirname(os.path.dirname(__file__)))
        self.addCleanup(self.temp.cleanup)
        self.root = self.temp.name
        roots = patch.multiple(bm, DATA_DIR=self.root, COORDINATION_DIR=os.path.join(self.root, "shared"),
                               CURRENT_ACCOUNT_FILE=os.path.join(self.root, "current_account.json"),
                               COOKIE_FILE=os.path.join(self.root, "cookies.json"),
                               ACCOUNTS_DIR=os.path.join(self.root, "accounts"))
        roots.start()
        self.addCleanup(roots.stop)
        guard = patch.object(requests.sessions.Session, "request", side_effect=AssertionError("REAL HTTP FORBIDDEN"))
        guard.start()
        self.addCleanup(guard.stop)
        context = TaskContext(new_task_id(), "99000071", self.root, False, None, threading.Event())
        self.client = bm.BiliClient(context=context, coordination_dir=bm.COORDINATION_DIR)
        self.addCleanup(self.client.sess.close)
        self.relation = {"mid": 42, "uname": "Synthetic", "attribute": 2, "special": 0}
        bm.save_json(bm.CURRENT_ACCOUNT_FILE, {"uid": self.client.uid})

    def seed(self, relations=None):
        relations = relations or [self.relation]
        meta = bm.save_followings_snapshot(self.client, relations)
        analysis = {str(r["mid"]): dict(r, status="ok", done=True, latest_post_ts=1, latest_video_ts=1,
            activity_schema=2, activity_checked_at=meta["fetched_at"], video_total=0, top_videos=[],
            activity_state={"video": "ok", "dynamic": "empty"}) for r in relations}
        bm.save_json(self.client.account_file("analysis.json"), analysis)
        return meta, analysis

    def app_stub(self):
        app = gui.App.__new__(gui.App)
        app.log_queue = queue.Queue()
        app.cancel_event = threading.Event()
        app.task_id = "rework-gui"
        app.task_generation = 1
        app.worker_running = True
        app.allow_actual_unfollow_var = Mock(get=lambda: False)
        return app

    def approval(self, targets):
        context = bm.load_policy_context(self.client)
        meta = bm.validate_followings_snapshot(self.client, context[0])
        selected, digest = bm._selection_snapshot(self.client, "direct", targets)
        review = bm._build_execution_review(self.client, selected, context, meta, 180, "direct", digest)
        vault = bm.ApprovalVault()
        self.client._execution_snapshot = (meta["account_uid"], meta["sha256"], meta["fetched_at"])
        return dict(context=context, review=review, approval=vault.issue(review), approval_vault=vault)

    def test_incremental_failure_counts_and_result(self):
        bm.save_followings_snapshot(self.client, [])
        bm.save_json(self.client.account_file("analysis.json"), {})
        self.client.fetch_followings = Mock(return_value=[self.relation])
        rec = {"mid": "42", "status": "error", "done": False, "api_error_code": -996}
        with patch.object(bm, "ensure_login", return_value=self.client.uid), \
                patch.object(bm, "analyze_one", return_value=rec):
            raw = bm.cmd_incremental_sync(self.client, bm.build_parser().parse_args(
                ["incremental-sync", "--no-dynamic-update"]))
        result = bm.task_result_for("incremental-sync", raw=raw, client=self.client)
        self.assertEqual(result.status, TaskStatus.FAILED)
        self.assertEqual((result.total, result.attempted, result.succeeded, result.failed), (1, 1, 0, 1))

    def test_wait_floor_blocks_cli_and_direct_calls_before_http(self):
        for command in ("fetch", "analyze", "run", "incremental-sync", "unfollow", "unfollow-cancelled"):
            flags = ["--delay", "0"] if command == "fetch" else ["--delay-min", "0", "--delay-max", "0"]
            args = bm.build_parser().parse_args([command] + flags)
            with self.subTest(command=command), self.assertRaises(ValueError):
                bm.validate_args(args)
        self.client.sess.get = Mock(side_effect=AssertionError("transport must not run"))
        with self.assertRaises(ValueError):
            self.client.fetch_followings(self.client.uid, delay=0)
        for command in ("fetch", "analyze", "run", "incremental-sync"):
            flags = ["--delay", "0"] if command == "fetch" else ["--delay-min", "0", "--delay-max", "0"]
            args = bm.build_parser().parse_args([command] + flags)
            with self.subTest(direct=command), self.assertRaises(ValueError):
                bm.dispatch_command(self.client, args)
        self.seed()
        with self.assertRaises(ValueError):
            bm.run_unfollow(self.client, ["42"], 0, 0, execute=True, **self.approval(["42"]))
        self.client.sess.get.assert_not_called()

    def test_paging_baseline_trace_keeps_original_jitter(self):
        first = [dict(self.relation, mid=mid) for mid in range(1, 51)]
        self.client.get = Mock(side_effect=[{"code": 0, "data": {"total": 51, "list": first}},
                                           {"code": 0, "data": {"total": 51, "list": [dict(self.relation, mid=51)]}}])
        with patch.object(bm.time, "sleep") as sleep, patch.object(bm.random, "random", return_value=0.5):
            self.assertEqual(len(self.client.fetch_followings(self.client.uid)), 51)
        sleep.assert_called_once_with(1.15)
        self.assertEqual(self.client.get.call_args_list[0].args[1]["ps"], 50)

    def test_post_success_then_timeout_is_partial_and_keeps_unknown(self):
        self.seed([self.relation, dict(self.relation, mid=43)])
        response = Mock(status_code=200)
        response.json.return_value = {"code": 0}
        self.client.sess.post = Mock(side_effect=[response, requests.Timeout("synthetic")])
        with patch.object(bm.time, "sleep"):
            raw = bm.run_unfollow(self.client, ["42", "43"], 2, 4, execute=True, **self.approval(["42", "43"]))
        result = bm.task_result_for("unfollow", raw=raw, client=self.client)
        self.assertEqual(result.status, TaskStatus.PARTIAL)
        self.assertEqual((result.attempted, result.succeeded, result.failed), (2, 1, 1))
        self.assertEqual(self.client.sess.post.call_count, 2)
        self.assertEqual(bm._load_unfollow_state(self.client)["unknown"], ["43"])

    def test_single_unknown_post_is_failed_not_completed(self):
        self.seed()
        self.client.sess.post = Mock(side_effect=requests.Timeout("synthetic"))
        raw = bm.run_unfollow(self.client, ["42"], 2, 4, execute=True, **self.approval(["42"]))
        result = bm.task_result_for("unfollow", raw=raw, client=self.client)
        self.assertEqual(result.status, TaskStatus.FAILED)
        self.assertEqual((result.attempted, result.failed), (1, 1))
        self.assertEqual(result.reason_code, "unknown_result")
        self.assertEqual(bm._load_unfollow_state(self.client)["unknown"], ["42"])

    def test_active_wait_is_cancellable_and_keeps_original_requested_duration(self):
        cancel = threading.Event()
        started = threading.Event()
        outcome = []
        metrics = bm.TaskMetrics()
        def wait():
            try:
                with bm.activate_metrics(metrics, cancel):
                    started.set()
                    bm.measured_sleep(20, "analysis_spacing")
            except bm.TaskCancelled:
                outcome.append("cancelled")
        worker = threading.Thread(target=wait)
        before = time.monotonic()
        worker.start()
        self.assertTrue(started.wait(1))
        cancel.set()
        worker.join(1)
        self.assertFalse(worker.is_alive())
        self.assertEqual(outcome, ["cancelled"])
        self.assertLess(time.monotonic() - before, 1.5)
        self.assertEqual(dict(metrics.snapshot())["wait_requested_ms.analysis_spacing"], 20000)

    def test_pause_and_auth_are_never_inferred_as_user_cancel(self):
        for kind, expected in (("auth", TaskStatus.PAUSED_RISK), ("risk", TaskStatus.PAUSED_RISK),
                               ("schema", TaskStatus.PAUSED_SCHEMA), (None, TaskStatus.FAILED)):
            self.client.last_error_kind = kind
            result = bm.task_result_for("analyze", client=self.client,
                                       exc=RuntimeError("请求失败；已停止请求"))
            self.assertEqual(result.status, expected)
        bm.save_json(self.client.account_file("risk_pause.json"), {"error_kind": "risk"})
        code = bm.run_cli(["--data-dir", self.root, "--coordination-dir", bm.COORDINATION_DIR, "fetch"])
        self.assertEqual(code, 6)

    def test_unreadable_pause_is_preserved_and_blocks_transport(self):
        path = self.client.account_file("risk_pause.json")
        with open(path, "w", encoding="utf-8") as handle:
            handle.write("malformed synthetic JSON")
        self.client.sess.get = Mock()
        with self.assertRaises(bm.TaskInterruption) as caught:
            self.client.get("https://api.example.invalid/test")
        self.assertEqual(caught.exception.reason_code, "pause_state_unreadable")
        self.client.sess.get.assert_not_called()
        with open(path, encoding="utf-8") as handle:
            self.assertEqual(handle.read(), "malformed synthetic JSON")

    def test_schema_breaker_blocks_auto_export_in_run_and_incremental(self):
        for command in ("run", "incremental-sync"):
            with self.subTest(command=command):
                self.client._schema_streaks = {}
                self.client._schema_breaker_triggered = False
                self.client._task_status_override = None
                self.client.last_error_kind = None
                bm.save_followings_snapshot(self.client, [])
                bm.save_json(self.client.account_file("analysis.json"), {})
                follows = [dict(self.relation, mid=mid) for mid in (42, 43, 44, 45)]
                self.client.fetch_followings = Mock(return_value=follows)
                def malformed(client, item, **kwargs):
                    client._note_schema_failure(item["mid"], "dynamic", "time")
                    return {"mid": str(item["mid"]), "status": "error", "done": False,
                            "api_error_code": -996, "error_kind": "schema"}
                args = bm.build_parser().parse_args([command] + (["--export"] if command == "incremental-sync" else []))
                with patch.object(bm, "ensure_login", return_value=self.client.uid), \
                        patch.object(bm, "analyze_one", side_effect=malformed) as analyze, \
                        patch.object(bm.time, "sleep"), patch.object(bm, "cmd_export") as export:
                    raw = bm.dispatch_command(self.client, args)
                result = bm.task_result_for(command, raw=raw, client=self.client)
                self.assertEqual(result.status, TaskStatus.PAUSED_SCHEMA)
                self.assertEqual((result.attempted, result.failed, result.skipped), (3, 3, 1))
                self.assertEqual(analyze.call_count, 3)
                export.assert_not_called()

    def test_schema_breaker_stops_existing_dynamic_refresh(self):
        follows = [dict(self.relation, mid=mid) for mid in (42, 43, 44, 45)]
        self.seed(follows)
        self.client.fetch_followings = Mock(return_value=follows)
        def malformed(mid):
            self.client._note_schema_failure(mid, "dynamic", "time")
            return None, -996, "synthetic malformed timestamp"
        with patch.object(bm, "ensure_login", return_value=self.client.uid), \
                patch.object(self.client, "get_latest_dynamic", side_effect=malformed) as dynamic, \
                patch.object(bm.time, "sleep"), patch.object(bm, "cmd_export") as export:
            raw = bm.cmd_incremental_sync(self.client, bm.build_parser().parse_args(["incremental-sync", "--export"]))
        self.assertEqual(raw.status, TaskStatus.PAUSED_SCHEMA)
        self.assertEqual(dynamic.call_count, 3)
        self.assertEqual((raw.total, raw.attempted, raw.failed), (4, 3, 3))
        export.assert_not_called()

    def test_resumed_analysis_emits_pending_count_without_logs(self):
        follows = [dict(self.relation, mid=mid) for mid in range(1, 101)]
        _, analysis = self.seed(follows)
        analysis["100"]["done"] = False
        bm.save_json(self.client.account_file("analysis.json"), analysis)
        events = []
        args = bm.build_parser().parse_args(["analyze", "--start", "90", "--limit", "10", "--only-new"])
        with bm.activate_task_events(events.append, "resume", "analyze", self.client.uid), \
                patch.object(bm, "analyze_one", return_value=dict(analysis["100"], done=True)), \
                patch.object(bm.time, "sleep"), patch("builtins.print"):
            result = bm.cmd_analyze(self.client, args)
        self.assertEqual((result.total, result.attempted, result.skipped), (10, 1, 9))
        self.assertEqual([(v.stage, v.processed, v.total) for v in events], [("analyze", 0, 1), ("analyze", 1, 1)])
        self.assertEqual(dict(events[0].payload)["skipped"], 9)
        self.assertEqual(events[-1].account_uid, self.client.uid)

    def test_gui_progress_rejects_stale_and_duplicate_events_and_resets_eta(self):
        app = self.app_stub()
        app.progress, app.eta_var = Mock(), Mock()
        app._last_progress_sequence, app._progress_stage, app._stage_started = 0, "", None
        def event(seq, processed, stamp, stage="analyze", task="rework-gui"):
            return TaskEvent(task, "analyze", stage, processed, 3,
                             sequence=seq, monotonic_seconds=stamp)
        self.assertTrue(app._accept_progress(event(1, 0, 10)))
        self.assertFalse(app._accept_progress(event(200, 3, 11, task="old")))
        self.assertTrue(app._accept_progress(event(2, 1, 12)))
        self.assertIn("估算中", app.eta_var.set.call_args.args[0])
        self.assertFalse(app._accept_progress(event(2, 3, 20)))
        self.assertEqual(app.batch_progress, 1)
        self.assertTrue(app._accept_progress(event(3, 2, 14)))
        self.assertIn("约 0分2秒", app.eta_var.set.call_args.args[0])
        self.assertTrue(app._accept_progress(event(4, 0, 100, stage="export")))
        self.assertIn("估算中", app.eta_var.set.call_args.args[0])

    def test_log_writer_does_not_determine_progress(self):
        app = self.app_stub()
        writer = gui._LogWriter(app)
        writer.write("[3/10] 分析 synthetic\n")
        self.assertIsInstance(app.log_queue.get_nowait(), str)
        self.assertTrue(app.log_queue.empty())

    def test_offline_self_test_covers_gui_workers_and_failed_tasks(self):
        from offline_self_test import run_offline_self_test
        report = run_offline_self_test()
        self.assertTrue(report["passed"])
        self.assertEqual(report["rework_checks"]["gui_preview_states"], ["completed"] * 3)
        self.assertEqual(report["rework_checks"]["unknown_result_status"], "failed")
        self.assertEqual(report["rework_checks"]["schema_pipeline_status"], "paused_schema")
        self.assertEqual(report["fake_post_calls"], 0)
        self.assertEqual(report["real_http"], 0)

    def test_forced_read_only_applies_to_direct_context_and_blocks_post(self):
        with patch.dict(os.environ, {"BILI_FOLLOW_READ_ONLY": "1"}):
            client = bm.BiliClient(context=self.client.task_context, coordination_dir=bm.COORDINATION_DIR)
        self.addCleanup(client.sess.close)
        self.assertTrue(client.task_context.read_only)
        client.sess.post = Mock()
        with self.assertRaises(RuntimeError):
            client.post("https://api.example.invalid/modify")
        client.sess.post.assert_not_called()

    def test_post_failure_categories_stop_batch_and_have_nonzero_result(self):
        cases = [(200, {"code": -101}, TaskStatus.PAUSED_RISK),
                 (412, {}, TaskStatus.PAUSED_RISK), (200, ["malformed"], TaskStatus.PAUSED_SCHEMA),
                 (200, {"code": -400}, TaskStatus.FAILED)]
        for status, payload, expected in cases:
            with self.subTest(status=status, payload=payload):
                for name in ("risk_pause.json", "unfollow_state.json"):
                    path = self.client.account_file(name)
                    if os.path.exists(path):
                        os.remove(path)
                shared = self.client._shared_risk_pause_path()
                if os.path.exists(shared):
                    os.remove(shared)
                self.client._task_status_override = None
                self.client._task_reason_override = None
                self.seed([self.relation, dict(self.relation, mid=43)])
                response = Mock(status_code=status)
                response.json.return_value = payload
                self.client.sess.post = Mock(return_value=response)
                raw = bm.run_unfollow(self.client, ["42", "43"], 2, 4,
                                      execute=True, **self.approval(["42", "43"]))
                result = bm.task_result_for("unfollow", raw=raw, client=self.client)
                self.assertEqual(result.status, expected)
                self.assertNotEqual(result.exit_code, 0)
                self.assertEqual((result.attempted, result.failed, result.skipped), (1, 1, 1))
                self.assertEqual(self.client.sess.post.call_count, 1)

    def test_cancel_after_committed_user_keeps_counts_and_data(self):
        self.seed([self.relation, dict(self.relation, mid=43)])
        def complete(client, item, **kwargs):
            client.cancel_event.set()
            return {"mid": str(item["mid"]), "status": "ok", "done": True}
        with patch.object(bm, "analyze_one", side_effect=complete) as analyze, \
                bm.activate_metrics(self.client.metrics, self.client.cancel_event):
            with self.assertRaises(bm.TaskCancelled) as caught:
                bm.cmd_analyze(self.client, bm.build_parser().parse_args(["analyze"]))
        result = bm.task_result_for("analyze", client=self.client, exc=caught.exception)
        self.assertEqual(result.status, TaskStatus.CANCELLED)
        self.assertEqual((result.attempted, result.succeeded, result.failed), (1, 1, 0))
        self.assertTrue(bm.read_json_strict(self.client.account_file("analysis.json"))["42"]["done"])
        self.assertEqual(analyze.call_count, 1)

    def test_gui_pending_and_stopping_states_survive_poll_and_layout_does_not_overlap(self):
        root = gui.tk.Tk()
        root.withdraw()
        flag = os.path.join(self.root, "guide.flag")
        with open(flag, "w", encoding="utf-8") as handle:
            handle.write("synthetic")
        try:
            with patch.object(gui, "GUIDE_FLAG", flag):
                app = gui.App(root)
            app._toggle_advanced()
            self.assertNotEqual(app.advanced_frame.grid_info()["row"], app.hint_label.grid_info()["row"])
            app.worker_running = True
            app.pending_review = (object(), threading.Event(), queue.Queue())
            app.poll()
            self.assertIn("等待最终名单确认", app.status_var.get())
            app.stop()
            app.poll()
            self.assertIn("停止中", app.status_var.get())
        finally:
            root.destroy()

    def test_gui_close_waits_for_inflight_commit_and_refuses_new_tasks(self):
        root = gui.tk.Tk()
        root.withdraw()
        def cleanup_window():
            try:
                root.destroy()
            except gui.tk.TclError:
                pass
        self.addCleanup(cleanup_window)
        flag = os.path.join(self.root, "guide.flag")
        with open(flag, "w", encoding="utf-8") as handle:
            handle.write("synthetic")
        entered, release = threading.Event(), threading.Event()
        saved = self.client.account_file("cancel_state.json")
        def fake_request_then_commit(client, args):
            entered.set()
            if not release.wait(2):
                raise RuntimeError("test did not release request")
            bm.save_json(saved, {"committed": True})
        with patch.object(gui, "GUIDE_FLAG", flag), patch.object(bm, "dispatch_command", side_effect=fake_request_then_commit) as dispatch:
            app = gui.App(root)
            with patch.object(root, "destroy", wraps=root.destroy) as destroy:
                app.run(["status"])
                self.assertTrue(entered.wait(1))
                app.on_close()
                self.assertTrue(app.cancel_event.is_set())
                destroy.assert_not_called()
                app.run(["status"])
                self.assertEqual(dispatch.call_count, 1)
                release.set()
                app.worker_thread.join(2)
                self.assertFalse(app.worker_thread.is_alive())
                self.assertTrue(bm.read_json_strict(saved)["committed"])
                app._wait_for_shutdown()
                destroy.assert_called_once()

    def test_gui_three_preview_routes_reach_worker_with_no_http(self):
        self.seed()
        bm.save_json(self.client.account_file("selected_unfollow.json"), ["42"])
        book = Workbook()
        book.active.append(["UID", "确认取关(是/否)"])
        book.active.append(["42", "是"])
        book.save(self.client.account_file("unfollow_plan.xlsx"))
        book.close()
        app = self.app_stub()
        commands = []
        app.run = commands.append
        app._save_selection = Mock(return_value=True)
        with patch.object(gui, "READ_ONLY_MODE", False):
            app.run_unfollow()
            app.run_unfollow_cancelled()
            app._start_selected([], Mock())
        for command in commands:
            with self.subTest(command=command):
                args = bm.build_parser().parse_args(command)
                self.assertTrue(args.read_only)
                self.assertFalse(bm.command_requires_network(args))
                with patch.object(bm, "BiliClient", side_effect=AssertionError("preview created network client")):
                    app._run_worker(command, app.task_id, app.task_generation)
                entries = []
                while not app.log_queue.empty():
                    entries.append(app.log_queue.get_nowait())
                result = next(v for v in entries if isinstance(v, TaskResult))
                self.assertEqual(result.status, TaskStatus.COMPLETED)
                self.assertEqual(dict(result.metrics).get("http_attempts", 0), 0)
        self.assertTrue(bm.build_parser().parse_args(["--read-only", "unfollow"]).read_only)


if __name__ == "__main__":
    unittest.main()
