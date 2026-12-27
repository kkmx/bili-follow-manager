"""Packaged-code end-to-end self-test with synthetic transport and data only."""

import os
import queue
import tempfile
import threading
import time
from unittest.mock import patch
from urllib.parse import urlsplit

import requests

import bili_follow_manager as bm
from runtime_models import TaskContext, new_task_id
from version import VERSION


def _rework_checks(parent, coordination, uid):
    """Drive GUI-generated args through its worker and assert failed task paths."""
    import bili_follow_manager_gui as gui

    names = ("DATA_DIR", "COORDINATION_DIR", "COOKIE_FILE", "FOLLOW_FILE", "ANALYSIS_FILE",
             "UNFOLLOW_STATE", "SELECTED_FILE", "PLAN_FILE", "REPORT_FILE", "ACCOUNTS_DIR", "CURRENT_ACCOUNT_FILE")
    old = {name: getattr(bm, name) for name in names}
    root = os.path.join(parent, "rework-cases")
    try:
        bm.configure_data_dir(root, coordination)
        bm.save_json(bm.CURRENT_ACCOUNT_FILE, {"uid": uid})
        local = bm.LocalDataContext(root)
        relation = {"mid": 701, "uname": "Synthetic rework", "attribute": 2, "special": 0}
        meta = bm.save_followings_snapshot(local, [relation])
        record = dict(relation, status="ok", done=True, activity_schema=2,
                      activity_checked_at=meta["fetched_at"], latest_post_ts=1, latest_video_ts=1,
                      activity_state={"video": "ok", "dynamic": "empty"})
        bm.save_json(local.account_file("analysis.json"), {"701": record})
        bm.save_json(local.account_file("selected_unfollow.json"), ["701"])
        from openpyxl import Workbook
        book = Workbook()
        book.active.append(["UID", "确认取关(是/否)"])
        book.active.append(["701", "是"])
        book.save(local.account_file("unfollow_plan.xlsx"))
        book.close()
        app = gui.App.__new__(gui.App)
        app.allow_actual_unfollow_var = type("Value", (), {"get": lambda self: False})()
        commands = []
        app.run = commands.append
        app._save_selection = lambda _items: True
        with patch.object(gui, "READ_ONLY_MODE", True):
            app.run_unfollow()
            app.run_unfollow_cancelled()
            app._start_selected([], type("Window", (), {"destroy": lambda self: None})())
        app.log_queue = queue.Queue()
        app.task_id, app.task_generation = "packaged-preview", 1
        app.cancel_event = threading.Event()
        preview_states = []
        for command in commands:
            app.worker_running = True
            app._run_worker(command, app.task_id, app.task_generation)
            entries = []
            while not app.log_queue.empty():
                entries.append(app.log_queue.get_nowait())
            result = next(v for v in entries if isinstance(v, bm.TaskResult))
            preview_states.append(result.status.value)
            if result.status != bm.TaskStatus.COMPLETED or dict(result.metrics).get("http_attempts", 0):
                raise AssertionError("GUI preview worker did not complete offline")

        # This is an explicit fake business client: it has no Session or transport.
        local.read_only = False
        local._check_cancelled = lambda: None
        modify_attempts = []
        def unknown_modify(mid):
            modify_attempts.append(str(mid))
            return {"code": -998, "error_kind": "transport", "message": "synthetic unknown modification"}
        local.unfollow = unknown_modify
        context = bm.load_policy_context(local)
        selected, digest = bm._selection_snapshot(local, "direct", ["701"])
        review = bm._build_execution_review(local, selected, context, meta, 180, "direct", digest)
        vault = bm.ApprovalVault()
        local._execution_snapshot = (meta["account_uid"], meta["sha256"], meta["fetched_at"])
        raw = bm.run_unfollow(local, ["701"], 2, 4, execute=True,
                              review=review, approval=vault.issue(review), approval_vault=vault)
        failed = bm.task_result_for("unfollow", raw=raw, client=local)
        if failed.status != bm.TaskStatus.FAILED or failed.failed != 1 or bm._load_unfollow_state(local)["unknown"] != ["701"]:
            raise AssertionError("unknown modification was not reported failed with durable unknown state")

        local._task_reason_override = None
        local._task_status_override = None
        local._schema_breaker_triggered = False
        local.fetch_followings = lambda *args, **kwargs: [dict(relation, mid=n) for n in (711, 712, 713, 714)]
        analyzed = []
        def malformed(client, item, **kwargs):
            analyzed.append(item["mid"])
            client._schema_breaker_triggered = len(analyzed) == 3
            return {"status": "error", "done": False, "api_error_code": -996, "error_kind": "schema"}
        with patch.object(bm, "ensure_login", return_value=uid), patch.object(bm, "analyze_one", side_effect=malformed), \
                patch.object(bm, "cmd_export", side_effect=AssertionError("export after schema pause")):
            stopped = bm.cmd_run(local, bm.build_parser().parse_args(["run"]))
        if stopped.status != bm.TaskStatus.PAUSED_SCHEMA or len(analyzed) != 3:
            raise AssertionError("schema pipeline did not stop after the third malformed user")
        return {"gui_preview_states": preview_states, "unknown_result_status": failed.status.value,
                "mock_modify_attempts": len(modify_attempts), "unknown_preserved": True,
                "schema_pipeline_status": stopped.status.value, "schema_users_attempted": len(analyzed)}
    finally:
        for name, value in old.items():
            setattr(bm, name, value)


class _Response:
    status_code = 200

    def __init__(self, payload=None):
        self.payload = payload

    def json(self):
        return self.payload


class FakeTransport:
    def __init__(self, followings, stale_ts, uid):
        self.followings = followings
        self.stale_ts = stale_ts
        self.uid = uid
        self.calls = []
        self.posts = []

    def get(self, url, params=None, **kwargs):
        path = urlsplit(url).path
        self.calls.append(path)
        if path == "/":
            return _Response(None)
        if path.endswith("/qrcode/generate"):
            return _Response({"code": 0, "data": {"url": "https://example.invalid/synthetic-qr",
                                                      "qrcode_key": "synthetic-key"}})
        if path.endswith("/qrcode/poll"):
            return _Response({"code": 0, "data": {"code": 0,
                "url": ("https://example.invalid/callback?DedeUserID=" + self.uid
                        + "&SESSDATA=synthetic-session&bili_jct=synthetic-csrf")}})
        if path.endswith("/nav"):
            return _Response({"code": 0, "data": {"mid": int(self.uid), "isLogin": True,
                "wbi_img": {"img_url": "https://example.invalid/" + "a" * 32 + ".png",
                            "sub_url": "https://example.invalid/" + "b" * 32 + ".png"}}})
        if path.endswith("/followings"):
            return _Response({"code": 0, "data": {"total": len(self.followings), "list": self.followings}})
        if path.endswith("/card"):
            mid = str((params or {}).get("mid", "0"))
            return _Response({"code": 0, "data": {"card": {"name": "Synthetic " + mid, "fans": 17,
                                                                 "official": {"title": ""}}}})
        if path.endswith("/search"):
            return _Response({"code": 0, "data": {"list": {"vlist": []}, "page": {"count": 0}}})
        if path.endswith("/feed/space"):
            return _Response({"code": 0, "data": {"items": [{"modules": {
                "module_author": {"pub_ts": str(self.stale_ts)},
                "module_dynamic": {"major": {"type": "MAJOR_TYPE_OPUS",
                                                 "opus": {"title": "Synthetic dynamic"}}},
            }}], "has_more": False}})
        raise AssertionError("Unexpected fake endpoint")

    def post(self, url, data=None, **kwargs):
        self.posts.append(urlsplit(url).path)
        return _Response({"code": 0, "message": "synthetic"})


def run_offline_self_test():
    root_names = ("DATA_DIR", "COORDINATION_DIR", "COOKIE_FILE", "FOLLOW_FILE", "ANALYSIS_FILE",
                  "UNFOLLOW_STATE", "SELECTED_FILE", "PLAN_FILE", "REPORT_FILE", "ACCOUNTS_DIR",
                  "CURRENT_ACCOUNT_FILE")
    old_roots = {name: getattr(bm, name) for name in root_names}
    parent = bm.BASE_DIR
    uid = "99000051"
    stale_ts = int(time.time()) - 500 * 86400
    follows = [
        {"mid": 501, "uname": "Synthetic candidate", "attribute": 2, "special": 0, "mtime": stale_ts},
        {"mid": 502, "uname": "Synthetic whitelist", "attribute": 2, "special": 0, "mtime": stale_ts},
        {"mid": 503, "uname": "Synthetic mutual", "attribute": 6, "special": 0, "mtime": stale_ts},
    ]
    try:
        with tempfile.TemporaryDirectory(prefix="packaged-self-test-", dir=parent) as temp_root:
            coordination = os.path.join(temp_root, "coordination")
            bm.configure_data_dir(temp_root, coordination)
            transport = FakeTransport(follows, stale_ts, uid)
            context = TaskContext(new_task_id(), "", temp_root, False, 100, threading.Event())
            with bm.task_context(temp_root, coordination, network=True), patch.object(
                    requests.sessions.Session, "request", side_effect=AssertionError("Real HTTP forbidden in self-test")):
                client = bm.BiliClient(context=context, coordination_dir=coordination)
                client.sess.get = transport.get
                client.sess.post = transport.post
                virtual_waits = []
                def virtual_wait(seconds, category="active"):
                    virtual_waits.append((category, float(seconds)))
                    client.metrics.wait(seconds, category, sleeper=lambda _duration: None)
                with bm.activate_metrics(client.metrics), patch.object(bm, "measured_sleep", side_effect=virtual_wait):
                    if not client.login_qr():
                        raise AssertionError("synthetic QR login did not complete")
                    bm.cmd_fetch(client, bm.build_parser().parse_args(["fetch"]))
                    bm.cmd_analyze(client, bm.build_parser().parse_args(["analyze", "--limit", "3"]))
                    analysis = bm.read_json_strict(client.account_file("analysis.json"), strict=True)
                    if analysis["501"].get("latest_dynamic_ts") != stale_ts:
                        raise AssertionError("numeric-string dynamic timestamp was not preserved")
                    bm.save_whitelist(client.account_file("whitelist.json"), {"502": {"note": "synthetic"}})
                    bm.cmd_export(client, bm.build_parser().parse_args(["export", "--days", "180"]))
                    bm.save_json(client.account_file("selected_unfollow.json"), ["501", "502", "503"])
                    preview = bm.cmd_unfollow(client, bm.build_parser().parse_args(["unfollow", "--from-selected"]))
                    if preview.get("executed") or preview.get("allowed") != ["501"]:
                        raise AssertionError("offline preview did not preserve policy filtering")
                    bm.save_json(client.account_file("selected_unfollow.json"), ["501"])
                    client.confirm_execution = lambda review: False
                    cancelled = bm.cmd_unfollow(client, bm.build_parser().parse_args(
                        ["unfollow", "--execute", "--from-selected"]))
                    if not cancelled.get("confirmation_cancelled"):
                        raise AssertionError("final review was not cancelled as expected")
                    if transport.posts:
                        raise AssertionError("simulated POST occurred after final-review cancellation")
                    rework = _rework_checks(temp_root, coordination, uid)
                client.sess.close()
                result = {
                    "version": VERSION,
                    "steps": ["synthetic_login", "complete_followings", "analysis_numeric_string_dynamic",
                              "whitelist", "report_export", "preview", "cancel_final_confirmation",
                              "gui_preview_workers", "unknown_modify_failure", "schema_pipeline_stop"],
                    "rework_checks": rework,
                    "wait_mode": "virtual; production intervals unchanged",
                    "virtual_wait_calls": len(virtual_waits),
                    "synthetic_followings": len(follows),
                    "fake_get_calls": len(transport.calls),
                    "fake_post_calls": len(transport.posts),
                    "real_http": 0,
                    "real_cookie_access": 0,
                    "real_unfollow": 0,
                    "passed": True,
                }
                return result
    finally:
        for name, value in old_roots.items():
            setattr(bm, name, value)
