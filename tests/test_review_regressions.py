"""Adversarial regressions found during the independent r5 review.

All HTTP is mocked and all persistent paths are under one temporary root.
"""
import argparse
import io
import os
import subprocess
import sys
import tempfile
import threading
import unittest
from unittest.mock import Mock, patch

import requests
import bili_follow_manager as bm
from follow_policy import assess_user
from runtime_models import TaskContext, new_task_id


class Response:
    def __init__(self, payload, status=200):
        self.payload, self.status_code = payload, status

    def json(self):
        return self.payload


class ReviewRegressions(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix="review-", dir=os.path.dirname(os.path.dirname(__file__)))
        self.addCleanup(self.temp.cleanup)
        root = self.temp.name
        self.paths = patch.multiple(bm, DATA_DIR=root, ACCOUNTS_DIR=os.path.join(root, "accounts"),
                                    CURRENT_ACCOUNT_FILE=os.path.join(root, "current_account.json"),
                                    COOKIE_FILE=os.path.join(root, "cookies.json"),
                                    COORDINATION_DIR=os.path.join(root, "shared"))
        self.paths.start()
        self.addCleanup(self.paths.stop)
        self.network = patch.object(requests.sessions.Session, "request", side_effect=AssertionError("Real HTTP forbidden"))
        self.network.start()
        self.addCleanup(self.network.stop)
        self.client = bm.BiliClient()
        self.client.uid = "1000"
        self.relation = {"mid": 42, "attribute": 2, "special": 0, "uname": "mock"}

    def test_nickname_is_not_proof_of_account_cancellation(self):
        self.client.get_card = Mock(return_value=({"name": "已注销但还活着", "fans": 1}, False, None))
        self.client.get_videos = Mock(return_value=([], 0, "", 0))
        self.client.get_latest_dynamic = Mock(return_value=(None, 0, ""))
        with patch.object(bm.time, "sleep"):
            result = bm.analyze_one(self.client, dict(self.relation, uname="已注销但还活着"))
        self.assertNotEqual(result["status"], "cancelled")

    def test_legacy_cancelled_flag_is_review_only(self):
        result = assess_user("42", self.relation, {"status": "cancelled", "done": True}, {}, 180)
        self.assertEqual(result["action"], "review")

    def test_dynamic_validation_failure_keeps_specific_reason(self):
        self.client.get_card = Mock(return_value=({"name": "mock", "fans": 1}, False, None))
        self.client.get_videos = Mock(return_value=([], 0, "", 0))
        self.client.get_latest_dynamic = Mock(return_value=(None, -996, "动态发布时间无法确认，保留待复核"))
        with patch.object(bm.time, "sleep"):
            result = bm.analyze_one(self.client, self.relation)
        self.assertEqual(result["status"], "error")
        self.assertFalse(result["done"])
        self.assertEqual(result["api_error_code"], -996)
        self.assertIn("动态发布时间无法确认", result["error"])
        self.assertEqual(assess_user("42", self.relation, result, {}, 180)["action"], "review")

    def test_pinned_old_dynamic_cannot_hide_a_newer_item(self):
        self.client.get = Mock(return_value={"code": 0, "data": {"has_more": False, "items": [
            {"modules": {"module_author": {"pub_ts": 100}}},
            {"modules": {"module_author": {"pub_ts": 200}}},
        ]}})
        timestamp, _, _ = self.client.get_latest_dynamic("42")
        self.assertEqual(timestamp, 200)

    def test_dynamic_accepts_numeric_string_timestamps_and_keeps_newest(self):
        self.client.get = Mock(return_value={"code": 0, "data": {"has_more": False, "items": [
            {"type": "DYNAMIC_TYPE_AV", "modules": {"module_author": {"pub_ts": "100"}}},
            {"type": "DYNAMIC_TYPE_DRAW", "modules": {"module_author": {"pub_ts": "200"}}},
            {"modules": {"module_author": {"pub_ts": 150}}},
        ]}})
        timestamp, _, _ = self.client.get_latest_dynamic("42")
        self.assertEqual(timestamp, 200)
        self.assertIsInstance(timestamp, int)

    def test_dynamic_invalid_timestamp_remains_an_error(self):
        for stamp in (None, "", "0", "-1", "1.5", "1e9", "unknown", True, 1.5, {}, []):
            with self.subTest(stamp=stamp):
                self.client.get = Mock(return_value={"code": 0, "data": {"items": [
                    {"modules": {"module_author": {"pub_ts": stamp}}},
                ]}})
                self.assertEqual(self.client.get_latest_dynamic("42")[1], -996)

    def test_dynamic_invalid_author_returns_error_instead_of_crashing(self):
        self.client.get = Mock(return_value={"code": 0, "data": {"items": [
            {"modules": {"module_author": "invalid"}},
        ]}})
        self.assertEqual(self.client.get_latest_dynamic("42")[1], -996)

    def test_missing_success_payload_is_not_successful_empty_activity(self):
        self.client.get = Mock(return_value={"code": 0, "data": {}})
        self.client.wbi_sign = Mock(return_value={})
        self.assertNotEqual(self.client.get_videos("42", "pubdate", 1)[1], 0)
        self.assertNotEqual(self.client.get_latest_dynamic("42")[1], 0)

    def test_login_is_not_committed_when_nav_is_invalid(self):
        self.client.nav_mid = Mock(return_value="")
        valid_url = "https://passport.bilibili.com/callback?DedeUserID=2000&SESSDATA=mock&bili_jct=mockcsrf"
        self.assertFalse(self.client._save_login_from_cross_domain(valid_url))
        self.assertFalse(os.path.exists(bm.CURRENT_ACCOUNT_FILE))
        self.assertFalse(os.path.exists(os.path.join(bm.ACCOUNTS_DIR, "2000", "cookies.json")))

    def test_new_login_prefers_new_complete_url_and_decodes_cookie_only_once(self):
        self.client.sess.cookies.set("SESSDATA", "old-cookie", domain=".bilibili.com")
        self.client.sess.cookies.set("bili_jct", "old-csrf", domain=".bilibili.com")
        self.client.sess.cookies.set("DedeUserID", "1000", domain=".bilibili.com")
        self.client.nav_mid = Mock(return_value="2000")
        url = "https://passport.bilibili.com/callback?DedeUserID=2000&SESSDATA=new%252Ctoken&bili_jct=newcsrf"
        self.assertTrue(self.client._save_login_from_cross_domain(url))
        self.assertEqual(self.client.cookies["SESSDATA"], "new%2Ctoken")
        self.assertEqual(self.client.uid, "2000")

    def test_unbound_risk_response_persists_and_blocks_more_http(self):
        self.client.uid = ""
        self.client.sess.get = Mock(return_value=Response({}, 429))
        self.client.get("https://mock.invalid/api")
        with self.assertRaises(RuntimeError):
            self.client.get("https://mock.invalid/api")
        self.assertEqual(self.client.sess.get.call_count, 1)

    def test_auth_failure_stops_subsequent_requests(self):
        self.client.sess.get = Mock(return_value=Response({"code": -101, "message": "not logged in"}))
        self.client.get("https://mock.invalid/api")
        with self.assertRaises(RuntimeError):
            self.client.get("https://mock.invalid/api")
        self.assertEqual(self.client.sess.get.call_count, 1)

    def test_api_risk_412_persists_pause_and_stops_subsequent_requests(self):
        self.client.sess.get = Mock(return_value=Response({"code": -412, "message": "risk"}))
        result = self.client.get("https://mock.invalid/api")
        self.assertEqual(result.get("error_kind"), "risk")
        self.assertTrue(os.path.isfile(self.client.account_file("risk_pause.json")))
        with self.assertRaises(RuntimeError):
            self.client.get("https://mock.invalid/api")
        self.assertEqual(self.client.sess.get.call_count, 1)

        child_code = r'''import os
import requests
from unittest.mock import patch
with patch.object(requests.sessions.Session, "request", side_effect=AssertionError("network forbidden")):
    import bili_follow_manager as bm
    c = bm.BiliClient()
    c.uid = "1000"
    calls = []
    c.sess.get = lambda *a, **k: calls.append(1)
    try:
        c.get("https://mock.invalid/api")
    except RuntimeError:
        print("blocked", len(calls))
'''
        env = dict(os.environ, BILI_FOLLOW_DATA_DIR=self.temp.name,
                   BILI_FOLLOW_COORDINATION_DIR=os.path.join(self.temp.name, "shared"))
        child = subprocess.run([sys.executable, "-c", child_code], cwd=os.path.dirname(os.path.dirname(__file__)),
                               env=env, capture_output=True, text=True, timeout=15, check=True)
        self.assertIn("blocked 0", child.stdout)

    def test_shared_risk_pause_blocks_same_account_in_another_data_root_only(self):
        root_a = os.path.join(self.temp.name, "root-a")
        root_b = os.path.join(self.temp.name, "root-b")
        shared = os.path.join(self.temp.name, "shared-runtime")

        def client_for(root, uid):
            context = TaskContext(new_task_id(), uid, root, False)
            return bm.BiliClient(context=context, coordination_dir=shared)

        first = client_for(root_a, "42")
        first.sess.get = Mock(return_value=Response({"code": -412, "message": "synthetic risk"}))
        first.get("https://mock.invalid/api")
        self.assertTrue(os.path.isfile(os.path.join(shared, "risks", "42.json")))

        same_account = client_for(root_b, "42")
        same_account.sess.get = Mock(return_value=Response({"code": 0}))
        with self.assertRaises(RuntimeError):
            same_account.get("https://mock.invalid/api")
        same_account.sess.get.assert_not_called()

        other_account = client_for(root_b, "99")
        other_account.sess.get = Mock(return_value=Response({"code": 0}))
        self.assertEqual(other_account.get("https://mock.invalid/api")["code"], 0)
        other_account.sess.get.assert_called_once()

    def test_unbound_shared_pause_blocks_all_accounts(self):
        root_a = os.path.join(self.temp.name, "unbound-a")
        root_b = os.path.join(self.temp.name, "unbound-b")
        shared = os.path.join(self.temp.name, "unbound-shared")
        unbound = bm.BiliClient(context=TaskContext(new_task_id(), "", root_a, False),
                                coordination_dir=shared)
        unbound.sess.get = Mock(return_value=Response({}, 429))
        unbound.get("https://mock.invalid/api")
        self.assertTrue(os.path.isfile(os.path.join(shared, "risks", "unbound.json")))

        selected = bm.BiliClient(context=TaskContext(new_task_id(), "77", root_b, False),
                                 coordination_dir=shared)
        selected.sess.get = Mock(return_value=Response({"code": 0}))
        with self.assertRaises(RuntimeError):
            selected.get("https://mock.invalid/api")
        selected.sess.get.assert_not_called()

    def test_client_account_paths_are_frozen_to_task_data_root(self):
        root_a = os.path.join(self.temp.name, "frozen-a")
        root_b = os.path.join(self.temp.name, "frozen-b")
        client = bm.BiliClient(context=TaskContext(new_task_id(), "42", root_a, True),
                               coordination_dir=os.path.join(self.temp.name, "shared-runtime"))
        with patch.object(bm, "DATA_DIR", root_b):
            self.assertEqual(client.account_file("analysis.json"),
                             os.path.join(root_a, "accounts", "42", "analysis.json"))

    def test_recognized_api_auth_and_risk_codes_all_persist_pause(self):
        for code, expected in ((-352, "risk"), (-101, "auth"), (-102, "auth"), (-111, "auth"),
                               (-401, "auth"), (-403, "auth"), (-412, "risk"), (-429, "risk")):
            with self.subTest(code=code):
                marker = self.client.account_file("risk_pause.json")
                if os.path.exists(marker):
                    os.remove(marker)
                shared_marker = os.path.join(bm.COORDINATION_DIR, "risks", "1000.json")
                if os.path.exists(shared_marker):
                    os.remove(shared_marker)
                self.client.sess.get = Mock(return_value=Response({"code": code}))
                result = self.client.get("https://mock.invalid/api?private=query")
                self.assertEqual(result.get("error_kind"), expected)
                self.assertTrue(os.path.isfile(marker))
                self.assertNotIn("private", result.get("endpoint", ""))

    def test_http_auth_and_risk_statuses_persist_with_distinct_classification(self):
        for status, expected in ((401, "auth"), (403, "auth"), (412, "risk"), (429, "risk")):
            with self.subTest(status=status):
                marker = self.client.account_file("risk_pause.json")
                if os.path.exists(marker):
                    os.remove(marker)
                shared_marker = os.path.join(bm.COORDINATION_DIR, "risks", "1000.json")
                if os.path.exists(shared_marker):
                    os.remove(shared_marker)
                self.client.sess.get = Mock(return_value=Response({}, status))
                result = self.client.get("https://mock.invalid/api")
                self.assertEqual(result.get("error_kind"), expected)
                self.assertEqual(result.get("error_source"), "http")
                self.assertTrue(os.path.isfile(marker))

    def test_unexpected_json_shape_is_schema_pause(self):
        self.client.sess.get = Mock(return_value=Response({"message": "missing code"}))
        result = self.client.get("https://mock.invalid/api")
        self.assertEqual(result.get("error_kind"), "schema")
        self.assertTrue(os.path.isfile(self.client.account_file("risk_pause.json")))
        with self.assertRaises(RuntimeError):
            self.client.get("https://mock.invalid/api")
        self.assertEqual(self.client.sess.get.call_count, 1)

    def test_dynamic_schema_breaker_counts_distinct_users_and_stops_requests(self):
        malformed = {
            "code": 0,
            "data": {
                "items": [{
                    "modules": {
                        "module_author": {"pub_ts": "not-a-time"},
                        "module_dynamic": {"major": {}},
                    }
                }]
            },
        }
        self.client.get = Mock(return_value=malformed)
        for uid in ("101", "102", "103"):
            result = self.client.get_latest_dynamic(uid)
            self.assertEqual(result[1], -996)
        self.assertTrue(self.client._schema_breaker_triggered)
        self.assertEqual(self.client.get.call_count, 3)
        with self.assertRaisesRegex(RuntimeError, "结构异常"):
            self.client._before_request("https://mock.invalid/next")
        self.assertEqual(self.client.get.call_count, 3)

    def test_dynamic_schema_breaker_resets_after_valid_response(self):
        malformed = {
            "code": 0,
            "data": {
                "items": [{
                    "modules": {
                        "module_author": {"pub_ts": "not-a-time"},
                        "module_dynamic": {"major": {}},
                    }
                }]
            },
        }
        valid_empty = {"code": 0, "data": {"items": [], "has_more": False}}
        self.client.get = Mock(side_effect=[malformed, malformed, valid_empty,
                                            malformed, malformed, malformed])
        for uid in ("101", "102"):
            self.assertEqual(self.client.get_latest_dynamic(uid)[1], -996)
        self.assertEqual(self.client.get_latest_dynamic("103")[1], 0)
        self.assertFalse(self.client._schema_breaker_triggered)
        for uid in ("104", "105"):
            self.assertEqual(self.client.get_latest_dynamic(uid)[1], -996)
        self.assertFalse(self.client._schema_breaker_triggered)
        self.assertEqual(self.client.get_latest_dynamic("106")[1], -996)
        self.assertTrue(self.client._schema_breaker_triggered)

    def test_analyze_stops_after_third_user_schema_breaker(self):
        follows = [dict(self.relation, mid=mid) for mid in (101, 102, 103, 104)]
        bm.save_followings_snapshot(self.client, follows)
        calls = []

        def malformed_record(client, item, **kwargs):
            calls.append(item["mid"])
            if len(calls) == 3:
                client._schema_breaker_triggered = True
            return {"mid": str(item["mid"]), "status": "error", "done": False,
                    "api_error_code": -996, "error_kind": "schema", "error": "synthetic schema error"}

        args = bm.build_parser().parse_args(["analyze", "--no-dynamic"])
        with patch.object(bm, "analyze_one", side_effect=malformed_record), patch.object(bm.time, "sleep"):
            outcome = bm.cmd_analyze(self.client, args)
        result = bm.task_result_for("analyze", raw=outcome, client=self.client)
        self.assertEqual(calls, [101, 102, 103])
        self.assertEqual(result.status, bm.TaskStatus.PAUSED_SCHEMA)
        self.assertEqual(result.attempted, 3)
        self.assertEqual(result.skipped, 1)

    def test_warm_up_accepts_html_homepage_without_json_parsing(self):
        self.client.sess.get = Mock(return_value=Response("<html>synthetic homepage</html>", 200))
        self.client.warm_up()
        self.assertFalse(os.path.exists(self.client.account_file("risk_pause.json")))

    def test_get_transport_exhaustion_is_not_mislabeled_as_platform_risk(self):
        self.client.sess.get = Mock(side_effect=requests.Timeout("synthetic timeout"))
        waits = []
        with patch.object(bm.time, "sleep", side_effect=waits.append):
            result = self.client.get("https://mock.invalid/api", retries=2)
        self.assertEqual(result.get("error_kind"), "transport")
        self.assertNotIn(result.get("code"), bm.STOP_CODES)
        self.assertFalse(os.path.exists(self.client.account_file("risk_pause.json")))
        self.assertEqual(self.client.sess.get.call_count, 2)
        self.assertEqual(waits, [2, 4])
        metrics = dict(self.client.metrics.snapshot())
        self.assertEqual(metrics["http_attempts"], 2)
        self.assertEqual(metrics["http_get_attempts"], 2)
        self.assertEqual(metrics["http_retries"], 1)
        self.assertEqual(metrics["http_endpoint.other"], 2)
        self.assertFalse(any("mock.invalid" in key or "42" in key for key in metrics))

    def test_cancel_saves_already_completed_analysis(self):
        follows = [self.relation, dict(self.relation, mid=43)]
        bm.save_json(self.client.account_file("followings.json"), follows)
        args = bm.build_parser().parse_args(["analyze"])
        checks = Mock(side_effect=[None, RuntimeError("cancelled")])
        self.client._check_cancelled = checks
        record = {"mid": "42", "status": "ok", "done": True}
        with patch.object(bm, "analyze_one", return_value=record), patch.object(bm.time, "sleep"):
            with self.assertRaisesRegex(RuntimeError, "cancelled"):
                bm.cmd_analyze(self.client, args)
        saved = bm.read_json_strict(self.client.account_file("analysis.json"), default={})
        self.assertIn("42", saved)

    def test_incremental_export_does_not_force_overwrite_of_manual_plan(self):
        bm.save_json(self.client.account_file("followings.json"), [])
        bm.save_json(self.client.account_file("analysis.json"), {})
        self.client.fetch_followings = Mock(return_value=[])
        args = bm.build_parser().parse_args(["incremental-sync", "--no-dynamic-update", "--export"])
        with patch.object(bm, "ensure_login", return_value="1000"), patch.object(bm, "cmd_export") as export:
            bm.cmd_incremental_sync(self.client, args)
        self.assertFalse(getattr(export.call_args.args[1], "refresh_plan", False))

    def test_explicit_unknown_relationship_does_not_fall_back_to_old_analysis(self):
        record = dict(self.relation, status="ok", done=True, latest_post_ts=None, activity_schema=2,
                      activity_state={"video": "empty", "dynamic": "empty"})
        _, action = bm.make_reason(record, 180, relationship=None)
        self.assertNotEqual(action, "建议取关")

    def test_claimed_timestamp_success_without_a_timestamp_is_not_candidate(self):
        result = assess_user("42", self.relation, {
            "activity_schema": 2,
            "status": "ok", "done": True, "latest_post_ts": None,
            "activity_state": {"video": "ok", "dynamic": "empty"},
        }, {}, 180)
        self.assertEqual(result["action"], "review")

    def test_corrupt_analysis_is_preserved_instead_of_silently_replaced(self):
        bm.save_json(self.client.account_file("followings.json"), [self.relation])
        path = self.client.account_file("analysis.json")
        with open(path, "w", encoding="utf-8") as handle:
            handle.write("{broken")
        with patch.object(bm, "analyze_one", side_effect=AssertionError("must not start HTTP")):
            with self.assertRaises(bm.DataFileError):
                bm.cmd_analyze(self.client, bm.build_parser().parse_args(["analyze"]))
        with open(path, encoding="utf-8") as handle:
            self.assertEqual(handle.read(), "{broken")

    def test_read_only_blocks_post_and_unlisted_get_before_transport(self):
        self.client.read_only = True
        self.client.sess.post = Mock()
        self.client.sess.get = Mock()
        with self.assertRaisesRegex(RuntimeError, "只读"):
            self.client.unfollow("42")
        with self.assertRaisesRegex(RuntimeError, "只读"):
            self.client.get("https://api.bilibili.com/unapproved")
        self.client.sess.post.assert_not_called()
        self.client.sess.get.assert_not_called()

    def test_request_budget_blocks_next_transport_without_changing_intervals(self):
        self.client.max_requests = 1
        self.client.sess.get = Mock(return_value=Response({"code": 0}))
        self.client.get("https://mock.invalid/api")
        with self.assertRaisesRegex(RuntimeError, "预算"):
            self.client.get("https://mock.invalid/api")
        self.assertEqual(self.client.sess.get.call_count, 1)

    def test_post_timeout_is_unknown_and_never_retried(self):
        self.client.sess.post = Mock(side_effect=requests.Timeout("simulated"))
        result = self.client.post("https://mock.invalid/modify", retries=4)
        self.assertEqual(result["code"], -998)
        self.assertEqual(self.client.sess.post.call_count, 1)

    def test_post_http_failure_cannot_claim_success_from_json(self):
        self.client.sess.post = Mock(return_value=Response({"code": 0}, status=500))
        self.assertEqual(self.client.post("https://mock.invalid/modify")["code"], -998)

    def test_explicit_empty_payloads_are_accepted(self):
        self.client.wbi_sign = Mock(return_value={})
        self.client.get = Mock(return_value={"code": 0, "data": {"list": {"vlist": []}, "page": {"count": 0}}})
        self.assertEqual(self.client.get_videos("42", "pubdate", 1)[1], 0)
        self.client.get = Mock(return_value={"code": 0, "data": {"items": [], "has_more": False}})
        self.assertEqual(self.client.get_latest_dynamic("42")[1], 0)

    def test_latest_video_risk_stops_before_dynamic_request(self):
        self.client.get_card = Mock(return_value=({"name": "mock"}, False, None))
        self.client.get_videos = Mock(side_effect=[([], 0, "", 0), (None, -429, "risk", 0)])
        self.client.get_latest_dynamic = Mock()
        with patch.object(bm.time, "sleep"):
            result = bm.analyze_one(self.client, self.relation)
        self.assertEqual(result["status"], "error")
        self.client.get_latest_dynamic.assert_not_called()

    def test_r5_activity_evidence_cannot_authorize_new_candidates(self):
        old = {"status": "ok", "done": True, "latest_post_ts": 1,
               "activity_state": {"video": "ok", "dynamic": "ok"}}
        self.assertEqual(assess_user("42", self.relation, old, {}, 180)["action"], "review")

    def _seed_execution(self, checked_at=None):
        meta = bm.save_followings_snapshot(self.client, [self.relation])
        record = dict(self.relation, status="ok", done=True, latest_post_ts=1, latest_video_ts=1, activity_schema=2,
                      activity_checked_at=meta["fetched_at"] if checked_at is None else checked_at,
                      activity_state={"video": "ok", "dynamic": "empty"})
        bm.save_json(self.client.account_file("analysis.json"), {"42": record})
        self.client.unfollow = Mock(return_value={"code": 0})

    def _direct_approval(self, targets):
        context = bm.load_policy_context(self.client, strict=True)
        meta = bm.validate_followings_snapshot(self.client, context[0])
        selected, digest = bm._selection_snapshot(self.client, "direct", fallback_targets=targets)
        review = bm._build_execution_review(self.client, selected, context, meta, 180, "direct", digest)
        vault = bm.ApprovalVault()
        approval = vault.issue(review)
        self.client._execution_snapshot = (meta["account_uid"], meta["sha256"], meta["fetched_at"])
        return context, review, approval, vault

    def test_old_activity_cannot_execute_despite_valid_relationship_marker(self):
        self._seed_execution(checked_at=1)
        context, review, approval, vault = self._direct_approval(["42"])
        result = bm.run_unfollow(self.client, ["42"], 2, 4, execute=True, context=context,
                                 review=review, approval=approval, approval_vault=vault)
        self.assertFalse(result["executed"])
        self.client.unfollow.assert_not_called()

    def test_execution_layer_rejects_legacy_boolean_confirmation(self):
        self._seed_execution()
        with self.assertRaisesRegex(bm.DataFileError, "最终名单确认"):
            bm.run_unfollow(self.client, ["42"], 2, 4, execute=True, confirmed_snapshot=True)
        self.client.unfollow.assert_not_called()

    def test_noninteractive_execute_yes_is_rejected_before_any_request(self):
        self._seed_execution()
        bm.save_json(self.client.account_file("selected_unfollow.json"), ["42"])
        args = bm.build_parser().parse_args(["unfollow", "--execute", "--yes", "--from-selected"])
        self.client.sess.get = Mock()
        self.client.sess.post = Mock()
        with patch.object(bm.sys, "stdin", io.StringIO("")):
            with self.assertRaisesRegex(RuntimeError, "非交互环境"):
                bm.cmd_unfollow(self.client, args)
        self.client.sess.get.assert_not_called()
        self.client.sess.post.assert_not_called()
        self.client.unfollow.assert_not_called()

    def test_selection_or_whitelist_change_after_review_invalidates_approval(self):
        for mutation in ("selection", "whitelist"):
            with self.subTest(mutation=mutation):
                self._seed_execution()
                bm.save_json(self.client.account_file("selected_unfollow.json"), ["42"])
                context = bm.load_policy_context(self.client, strict=True)
                meta = bm.validate_followings_snapshot(self.client, context[0])
                selected, digest = bm._selection_snapshot(self.client, "selected")
                review = bm._build_execution_review(self.client, selected, context, meta, 180, "selected", digest)
                vault = bm.ApprovalVault()
                approval = vault.issue(review)
                self.client._execution_snapshot = (meta["account_uid"], meta["sha256"], meta["fetched_at"])
                if mutation == "selection":
                    bm.save_json(self.client.account_file("selected_unfollow.json"), ["42", "43"])
                else:
                    bm.save_whitelist(self.client.account_file("whitelist.json"), {"42": {"note": "changed"}})
                with self.assertRaises(bm.DataFileError):
                    bm.run_unfollow(self.client, ["42"], 2, 4, execute=True, context=context,
                                    review=review, approval=approval, approval_vault=vault)
                self.client.unfollow.assert_not_called()

    def test_execution_state_change_after_review_invalidates_approval(self):
        self._seed_execution()
        bm.save_json(self.client.account_file("selected_unfollow.json"), ["42"])
        context = bm.load_policy_context(self.client, strict=True)
        meta = bm.validate_followings_snapshot(self.client, context[0])
        selected, digest = bm._selection_snapshot(self.client, "selected")
        review = bm._build_execution_review(self.client, selected, context, meta, 180, "selected", digest)
        vault = bm.ApprovalVault()
        approval = vault.issue(review)
        self.client._execution_snapshot = (meta["account_uid"], meta["sha256"], meta["fetched_at"])
        bm.save_json(self.client.account_file("unfollow_state.json"), {"done": ["43"]})
        with self.assertRaisesRegex(bm.DataFileError, "变化"):
            bm.run_unfollow(self.client, ["42"], 2, 4, execute=True, context=context,
                            review=review, approval=approval, approval_vault=vault)
        self.client.unfollow.assert_not_called()

    def test_final_review_cancel_stops_without_mock_post(self):
        self._seed_execution()
        bm.save_json(self.client.account_file("selected_unfollow.json"), ["42"])
        context, review, _, _ = self._direct_approval(["42"])
        self.client._execution_snapshot = None
        self.client.confirm_execution = Mock(return_value=False)
        args = bm.build_parser().parse_args(["unfollow", "--execute", "--from-selected"])
        with patch.object(bm, "prepare_execution", return_value=(review, context)):
            result = bm.cmd_unfollow(self.client, args)
        self.assertTrue(result["confirmation_cancelled"])
        self.client.unfollow.assert_not_called()

    def test_threshold_or_analysis_change_after_review_invalidates_approval(self):
        for mutation in ("threshold", "analysis"):
            with self.subTest(mutation=mutation):
                self._seed_execution()
                bm.save_json(self.client.account_file("selected_unfollow.json"), ["42"])
                context = bm.load_policy_context(self.client, strict=True)
                meta = bm.validate_followings_snapshot(self.client, context[0])
                selected, digest = bm._selection_snapshot(self.client, "selected")
                review = bm._build_execution_review(self.client, selected, context, meta, 180, "selected", digest)
                vault = bm.ApprovalVault()
                approval = vault.issue(review)
                self.client._execution_snapshot = (meta["account_uid"], meta["sha256"], meta["fetched_at"])
                days = 120
                if mutation == "analysis":
                    context[1]["42"]["uname"] = "changed after review"
                    bm.save_json(self.client.account_file("analysis.json"), context[1])
                    days = 180
                with self.assertRaises(bm.DataFileError):
                    bm.run_unfollow(self.client, ["42"], 2, 4, execute=True, context=context,
                                    days_threshold=days, review=review,
                                    approval=approval, approval_vault=vault)
                self.client.unfollow.assert_not_called()

    def test_crash_with_pending_intent_prevents_automatic_resubmission(self):
        self._seed_execution()
        context, review, approval, vault = self._direct_approval(["42"])
        self.client.unfollow.side_effect = RuntimeError("simulated crash after dispatch")
        with self.assertRaisesRegex(RuntimeError, "simulated crash"):
            bm.run_unfollow(self.client, ["42"], 2, 4, execute=True, context=context,
                            review=review, approval=approval, approval_vault=vault)
        state = bm.read_json_strict(self.client.account_file("unfollow_state.json"), strict=True)
        self.assertEqual(state["pending"], "42")
        self._seed_execution()
        context, review, approval, vault = self._direct_approval(["42"])
        with self.assertRaisesRegex(bm.DataFileError, "超出用户确认名单"):
            bm.run_unfollow(self.client, ["42"], 2, 4, execute=True, context=context,
                            review=review, approval=approval, approval_vault=vault)
        self.client.unfollow.assert_not_called()

    def test_report_and_plan_exclude_all_protected_users(self):
        from openpyxl import load_workbook
        follows = [self.relation, dict(self.relation, mid=43, attribute=6),
                   dict(self.relation, mid=44, special=1), dict(self.relation, mid=45)]
        bm.save_json(self.client.account_file("followings.json"), follows)
        analysis = {str(item["mid"]): dict(item, status="ok", done=True, latest_post_ts=1, latest_video_ts=1, activity_schema=2,
                                         activity_state={"video": "ok", "dynamic": "empty"}) for item in follows}
        bm.save_json(self.client.account_file("analysis.json"), analysis)
        bm.save_whitelist(self.client.account_file("whitelist.json"), {"45": {"note": "mock keep"}})
        bm.cmd_export(self.client, argparse.Namespace(days=180, refresh_plan=False))
        wb = load_workbook(self.client.account_file("unfollow_plan.xlsx"), read_only=True)
        try:
            self.assertEqual([str(row[0]) for row in wb.active.iter_rows(min_row=2, values_only=True)], ["42"])
        finally:
            wb.close()

    def test_isolated_client_never_moves_reports_from_source_directory(self):
        source = os.path.join(self.temp.name, "source")
        os.makedirs(source)
        report = os.path.join(source, "unfollow_plan.xlsx")
        with open(report, "wb") as handle:
            handle.write(b"private report sentinel")
        bm.save_json(bm.CURRENT_ACCOUNT_FILE, {"uid": "1000"})
        with patch.object(bm, "BASE_DIR", source):
            bm.BiliClient()
        self.assertTrue(os.path.exists(report))
        self.assertFalse(os.path.exists(self.client.account_file("unfollow_plan.xlsx")))

    def test_legacy_migration_copies_only_matching_account_and_preserves_source(self):
        bm.save_json(bm.COOKIE_FILE, {"DedeUserID": "1000", "SESSDATA": "mock"})
        bm.save_json(os.path.join(bm.DATA_DIR, "followings.json"), [self.relation])
        bm.migrate_account("2000")
        self.assertFalse(os.path.exists(os.path.join(bm.ACCOUNTS_DIR, "2000", "cookies.json")))
        bm.migrate_account("1000")
        self.assertTrue(os.path.exists(bm.COOKIE_FILE))
        self.assertTrue(os.path.exists(self.client.account_file("cookies.json")))

    def test_logout_deselects_account_but_keeps_local_credentials(self):
        bm.save_json(bm.CURRENT_ACCOUNT_FILE, {"uid": "1000"})
        bm.save_json(self.client.account_file("cookies.json"), {"DedeUserID": "1000", "SESSDATA": "synthetic"})
        bm.save_json(bm.COOKIE_FILE, {"DedeUserID": "1000", "SESSDATA": "legacy-synthetic"})
        bm.cmd_logout(self.client, argparse.Namespace())
        self.assertEqual(bm.current_uid(self.temp.name), "")
        self.assertTrue(os.path.isfile(self.client.account_file("cookies.json")))
        self.assertTrue(os.path.isfile(bm.COOKIE_FILE))
        self.assertEqual(bm.read_json_strict(bm.CURRENT_ACCOUNT_FILE, strict=True), {"uid": ""})

    def test_clear_credentials_removes_only_owned_cookie_and_preserves_other_data(self):
        bm.save_json(bm.CURRENT_ACCOUNT_FILE, {"uid": "42"})
        bm.save_json(bm.account_file("42", "cookies.json"), {"DedeUserID": "42", "SESSDATA": "synthetic-42"})
        bm.save_json(bm.account_file("43", "cookies.json"), {"DedeUserID": "43", "SESSDATA": "synthetic-43"})
        bm.save_json(bm.COOKIE_FILE, {"DedeUserID": "43", "SESSDATA": "legacy-43"})
        bm.save_whitelist(bm.account_file("42", "whitelist.json"), {"9": {"note": "keep"}})
        bm.save_json(bm.account_file("42", "risk_pause.json"), {"reason": "synthetic"})
        report = bm.account_file("42", "bili_follow_report.xlsx")
        with open(report, "wb") as handle:
            handle.write(b"synthetic report")
        args = argparse.Namespace(account_uid="42", confirm=True)
        bm.cmd_clear_credentials(bm.LocalDataContext(self.temp.name), args)
        self.assertFalse(os.path.exists(bm.account_file("42", "cookies.json")))
        self.assertTrue(os.path.isfile(bm.account_file("43", "cookies.json")))
        self.assertTrue(os.path.isfile(bm.COOKIE_FILE))
        self.assertEqual(bm.current_uid(self.temp.name), "")
        self.assertIn("9", bm.load_whitelist(bm.account_file("42", "whitelist.json")))
        self.assertTrue(os.path.isfile(bm.account_file("42", "risk_pause.json")))
        with open(report, "rb") as handle:
            self.assertEqual(handle.read(), b"synthetic report")

    def test_clear_credentials_requires_confirm_and_reports_delete_failure(self):
        cookie = bm.account_file("42", "cookies.json")
        bm.save_json(cookie, {"DedeUserID": "42", "SESSDATA": "synthetic"})
        with self.assertRaisesRegex(ValueError, "--confirm"):
            bm.cmd_clear_credentials(bm.LocalDataContext(self.temp.name),
                                     argparse.Namespace(account_uid="42", confirm=False))
        self.assertTrue(os.path.isfile(cookie))
        with patch.object(bm.os, "remove", side_effect=PermissionError("synthetic denied")):
            with self.assertRaises(PermissionError):
                bm.cmd_clear_credentials(bm.LocalDataContext(self.temp.name),
                                         argparse.Namespace(account_uid="42", confirm=True))
        self.assertTrue(os.path.isfile(cookie))

    def test_full_read_only_flow_with_mocked_transport(self):
        self.client.uid = ""
        self.client.read_only = True
        self.client.max_requests = 40
        follows = [self.relation, dict(self.relation, mid=43, attribute=6), dict(self.relation, mid=44)]
        callback = "https://passport.bilibili.com/callback?DedeUserID=1000&SESSDATA=mock&bili_jct=mockcsrf"

        def route(url, **kwargs):
            if url.endswith("qrcode/generate"):
                return Response({"code": 0, "data": {"url": "https://passport.bilibili.com/mock-qr", "qrcode_key": "mock"}})
            if url.endswith("qrcode/poll"):
                return Response({"code": 0, "data": {"code": 0, "url": callback}})
            if url.endswith("/nav"):
                return Response({"code": 0, "data": {"mid": 1000, "isLogin": True, "wbi_img": {
                    "img_url": "https://mock.invalid/" + "a" * 32 + ".png",
                    "sub_url": "https://mock.invalid/" + "b" * 32 + ".png"}}})
            if url.endswith("/followings"):
                return Response({"code": 0, "data": {"total": len(follows), "list": follows}})
            if url.endswith("/card"):
                return Response({"code": 0, "data": {"card": {"name": "mock", "fans": 1}}})
            if url.endswith("/search"):
                return Response({"code": 0, "data": {"list": {"vlist": []}, "page": {"count": 0}}})
            if url.endswith("/space"):
                return Response({"code": 0, "data": {"items": [], "has_more": False}})
            if url == "https://www.bilibili.com/":
                return Response(None)
            raise AssertionError("Unexpected endpoint: " + url)

        self.client.sess.get = Mock(side_effect=route)
        self.client.sess.post = Mock(side_effect=AssertionError("No POST allowed"))
        with patch.object(bm.time, "sleep"):
            self.assertTrue(self.client.login_qr())
            bm.cmd_fetch(self.client, bm.build_parser().parse_args(["fetch"]))
            bm.cmd_analyze(self.client, bm.build_parser().parse_args(["analyze", "--limit", "3"]))
            bm.save_whitelist(self.client.account_file("whitelist.json"), {"44": {"note": "mock"}})
            bm.cmd_export(self.client, argparse.Namespace(days=180, refresh_plan=False))
            bm.save_json(self.client.account_file("selected_unfollow.json"), ["42", "43", "44"])
            result = bm.cmd_unfollow(self.client, bm.build_parser().parse_args(["unfollow", "--from-selected"]))
        self.assertFalse(result["executed"])
        self.assertEqual(result["allowed"], [])  # Empty public content now requires manual review.
        self.client.sess.post.assert_not_called()
        self.assertLessEqual(self.client.request_count, 40)

    def test_tk_whitelist_and_preview_controls_use_temporary_data(self):
        import tkinter as tk
        from tkinter import ttk
        import bili_follow_manager_gui as gui

        bm.save_json(bm.CURRENT_ACCOUNT_FILE, {"uid": "1000"})
        follows = [self.relation, dict(self.relation, mid=43, attribute=6)]
        bm.save_json(self.client.account_file("followings.json"), follows)
        bm.save_json(self.client.account_file("analysis.json"), {
            str(item["mid"]): dict(item, status="ok", done=True, latest_post_ts=1, latest_video_ts=1, activity_schema=2,
                                   activity_state={"video": "ok", "dynamic": "empty"}) for item in follows})
        flag = os.path.join(self.temp.name, "guide_shown.flag")
        with open(flag, "w", encoding="utf-8") as handle:
            handle.write("shown")

        def descendants(widget):
            for child in widget.winfo_children():
                yield child
                yield from descendants(child)

        with patch.object(gui, "GUIDE_FLAG", flag), patch.object(gui, "READ_ONLY_MODE", True), \
                patch.object(gui.messagebox, "showinfo"), patch.object(gui.messagebox, "showerror") as errors:
            root = tk.Tk()
            root.withdraw()
            try:
                app = gui.App(root)
                self.assertIn(gui.VERSION, root.title())
                self.assertFalse(app.allow_actual_unfollow_var.get())
                self.assertIn("强制只读", app.mode_var.get())
                self.assertIn("disabled", app.write_toggle.state())
                app.manage_whitelist()
                win = next(child for child in root.winfo_children() if isinstance(child, tk.Toplevel))
                # Simulate another editor adding a user after this window opened.
                bm.save_whitelist(self.client.account_file("whitelist.json"), {"45": {"note": "external mock"}})
                with patch.object(gui.simpledialog, "askstring", side_effect=["44", "mock", "keep"]):
                    next(widget for widget in descendants(win) if isinstance(widget, ttk.Button) and widget.cget("text") == "添加").invoke()
                self.assertEqual(set(bm.load_whitelist(self.client.account_file("whitelist.json"))), {"44", "45"})
                win.destroy()
                app.open_unfollow_manager()
                trees = [widget for widget in descendants(root) if isinstance(widget, ttk.Treeview)]
                self.assertEqual(len(trees), 1)
                self.assertEqual(len(trees[0].get_children()), 1)
                app.run = Mock()
                app.run_unfollow()
                self.assertNotIn("--execute", app.run.call_args.args[0])
                errors.assert_not_called()
            finally:
                root.destroy()


if __name__ == "__main__":
    unittest.main()
