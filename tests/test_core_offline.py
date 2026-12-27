import argparse
import os
import subprocess
import sys
import tempfile
import threading
import time
import unittest
from unittest.mock import patch

import bili_follow_manager as bm
from task_control import TaskLockError, task_lock


class FakeClient:
    def __init__(self, root, followings):
        self.uid = "1000"
        self.root = root
        self.followings = followings
        self.posts = []
        self.cancel_event = threading.Event()

    def account_file(self, name):
        os.makedirs(self.root, exist_ok=True)
        return os.path.join(self.root, name)

    def _check_cancelled(self):
        if self.cancel_event.is_set():
            raise RuntimeError("任务已请求停止")

    def fetch_followings(self, uid, **kwargs):
        return self.followings

    def unfollow(self, mid):
        self.posts.append(mid)
        return {"code": 0}


class FakeResponse:
    status_code = 429


class FakeSession:
    def __init__(self):
        self.headers = {}
        self.calls = 0

    def get(self, *args, **kwargs):
        self.calls += 1
        return FakeResponse()


class CoreOfflineTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix="bili-core-", dir=os.path.dirname(os.path.dirname(__file__)))
        self.account_dir = os.path.join(self.temp.name, "account")
        os.makedirs(self.account_dir)

    def tearDown(self):
        self.temp.cleanup()

    def test_incomplete_snapshot_does_not_overwrite_or_save(self):
        client = bm.BiliClient.__new__(bm.BiliClient)
        client.uid = "1000"
        client.data_root = self.temp.name
        client.cancel_event = threading.Event()
        client.account_file = lambda name: os.path.join(self.account_dir, name)
        old_items = [{"mid": 999, "uname": "old"}]
        bm.save_followings_snapshot(client, old_items)
        client.get = lambda *args, **kwargs: {
            "code": 0,
            "data": {"total": 51, "list": [{"mid": i} for i in range(1, 51)]},
        }
        with patch.object(bm.time, "sleep", return_value=None):
            with self.assertRaisesRegex(RuntimeError, "部分关注页"):
                client.fetch_followings("1000", max_pages=1)
        with open(client.account_file("followings.json"), encoding="utf-8") as handle:
            self.assertEqual(bm.json.load(handle), old_items)
        bm.validate_followings_snapshot(client, old_items)

    def test_command_execution_rechecks_mutual_whitelist_and_special_with_mock_api(self):
        followings = [
            {"mid": 11, "attribute": 2, "special": 0},
            {"mid": 12, "attribute": 6, "special": 0},
            {"mid": 13, "attribute": 2, "special": 1},
            {"mid": 14, "attribute": 2, "special": 0},
        ]
        client = FakeClient(self.account_dir, followings)
        client.confirm_execution = lambda review: True
        old = int(bm.time.time()) - 400 * 86400
        analysis = {
            str(item["mid"]): {
                "activity_schema": 2, "activity_checked_at": int(bm.time.time()),
                "mid": str(item["mid"]), "status": "ok", "done": True,
                "latest_post_ts": old,
                "activity_state": {"video": "empty", "dynamic": "empty"},
            }
            for item in followings
        }
        bm.save_json(client.account_file("followings.json"), followings)
        bm.save_json(client.account_file("analysis.json"), analysis)
        bm.save_whitelist(client.account_file("whitelist.json"), {"11": {"note": "keep"}})
        bm.save_json(client.account_file("selected_unfollow.json"), ["11", "12", "13", "14"])
        args = argparse.Namespace(
            cancelled_only=False, from_selected=True, execute=True, yes=True,
            delay_min=2, delay_max=4, days=180,
        )
        with patch.object(bm, "ensure_login", return_value="1000"), patch.object(bm.time, "sleep", return_value=None), \
                patch.object(bm, "analyze_one", side_effect=lambda client, item, **kwargs: dict(analysis[str(item["mid"])], activity_checked_at=bm.now_ts())):
            bm.cmd_unfollow(client, args)
        self.assertEqual(client.posts, ["14"])
        bm.validate_followings_snapshot(client, followings)

    def test_cli_whitelist_uses_explicit_temp_data_root_and_never_builds_client(self):
        root = os.path.join(self.temp.name, "isolated-data")
        cmd = [sys.executable, os.path.join(os.path.dirname(os.path.dirname(__file__)), "bili_follow_manager.py"),
               "--data-dir", root, "whitelist", "add", "--account-uid", "1000", "00042", "--name", "mock"]
        added = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", timeout=10)
        self.assertEqual(added.returncode, 0, added.stderr)
        listed = subprocess.run(
            [sys.executable, cmd[1], "--data-dir", root, "whitelist", "list", "--account-uid", "1000"],
            capture_output=True, text=True, encoding="utf-8", timeout=10,
        )
        self.assertEqual(listed.returncode, 0, listed.stderr)
        self.assertIn("42", listed.stdout)
        self.assertTrue(os.path.isfile(os.path.join(root, "accounts", "1000", "whitelist.json")))

    def test_risk_response_persists_pause_and_blocks_later_requests(self):
        client = bm.BiliClient.__new__(bm.BiliClient)
        client.uid = "1000"
        client.data_root = self.temp.name
        client.cancel_event = threading.Event()
        client.coordination_dir = os.path.join(self.temp.name, "shared")
        client.sess = FakeSession()
        client.account_file = lambda name: os.path.join(self.account_dir, name)
        first = client.get("https://mock.invalid/api")
        self.assertEqual(first["code"], -429)
        self.assertTrue(os.path.isfile(client.account_file("risk_pause.json")))
        with self.assertRaisesRegex(RuntimeError, "风险暂停"):
            client.get("https://mock.invalid/api")
        self.assertEqual(client.sess.calls, 1)

    def test_login_uid_does_not_fall_back_to_cookie_when_nav_fails(self):
        client = bm.BiliClient.__new__(bm.BiliClient)
        client.cookies = {"DedeUserID": "1000"}
        client.get = lambda *args, **kwargs: {"code": -101, "message": "not logged in"}
        self.assertEqual(client.nav_mid(), "")

    def test_wbi_rejects_short_keys_but_accepts_valid_32_character_halves(self):
        client = bm.BiliClient.__new__(bm.BiliClient)
        client.wbi_cache = None
        client.wbi_cache_time = 0
        client.get = lambda *args, **kwargs: {"code": 0, "data": {"wbi_img": {
            "img_url": "https://mock.invalid/" + "a" * 32 + ".png",
            "sub_url": "https://mock.invalid/" + "b" * 32 + ".png",
        }}}
        self.assertEqual(client._wbi_keys(), ("a" * 32, "b" * 32))
        client.wbi_cache = None
        client.get = lambda *args, **kwargs: {"code": 0, "data": {"wbi_img": {
            "img_url": "https://mock.invalid/short.png", "sub_url": "https://mock.invalid/short.png",
        }}}
        with self.assertRaisesRegex(RuntimeError, "WBI 签名密钥"):
            client._wbi_keys()

    def test_argument_validation_rejects_unsafe_values_before_client_creation(self):
        parser = bm.build_parser()
        args = parser.parse_args(["analyze", "--delay-min", "-1"])
        with self.assertRaisesRegex(ValueError, "不能为负数"):
            bm.validate_args(args)
        args = parser.parse_args(["fetch", "--start", "2"])
        with self.assertRaisesRegex(ValueError, "只能从第一页"):
            bm.validate_args(args)

    def test_only_new_rechecks_partial_scope_when_dynamic_is_requested(self):
        client = FakeClient(self.account_dir, [{"mid": 21, "uname": "mock", "attribute": 2, "special": 0}])
        bm.save_json(client.account_file("followings.json"), client.followings)
        bm.save_json(client.account_file("analysis.json"), {"21": {
            "mid": "21", "status": "ok", "done": True, "top_videos": [{"title": "cached"}],
            "video_total": 1, "activity_state": {"video": "ok", "dynamic": "not_requested"},
        }})
        args = bm.build_parser().parse_args(["analyze", "--only-new", "--top-n", "1", "--delay-min", "1.2", "--delay-max", "2.5"])
        renewed = {"mid": "21", "status": "ok", "done": True, "top_videos": [{"title": "cached"}],
                   "video_total": 1, "activity_state": {"video": "ok", "dynamic": "empty"}}
        with patch.object(bm, "analyze_one", return_value=renewed) as analyze, patch.object(bm.time, "sleep", return_value=None):
            bm.cmd_analyze(client, args)
        analyze.assert_called_once()

    def test_incremental_sync_repairs_an_existing_failed_record(self):
        follow = {"mid": 31, "uname": "mock", "attribute": 2, "special": 0}
        client = FakeClient(self.account_dir, [follow])
        bm.save_json(client.account_file("followings.json"), [follow])
        bm.save_json(client.account_file("analysis.json"), {"31": {"mid": "31", "status": "error", "done": False}})
        args = bm.build_parser().parse_args(["incremental-sync", "--no-dynamic-update", "--top-n", "1"])
        completed = {"mid": "31", "status": "ok", "done": True, "top_videos": [],
                     "video_total": 0, "activity_state": {"video": "empty", "dynamic": "not_requested"}}
        with patch.object(bm, "ensure_login", return_value="1000"), patch.object(bm, "analyze_one", return_value=completed) as analyze:
            bm.cmd_incremental_sync(client, args)
        analyze.assert_called_once()

    def test_task_lock_excludes_an_independent_process_and_releases_on_exit(self):
        ready = os.path.join(self.temp.name, "child-ready.flag")
        script = "import sys,time; from task_control import task_lock\n" \
                 "root,ready=sys.argv[1:]\n" \
                 "with task_lock(root):\n" \
                 " open(ready,'w').write('ready')\n" \
                 " time.sleep(1.5)\n"
        project = os.path.dirname(os.path.dirname(__file__))
        child = subprocess.Popen(
            [sys.executable, "-c", script, self.temp.name, ready],
            cwd=project, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding="utf-8",
        )
        deadline = time.time() + 5
        while not os.path.exists(ready) and child.poll() is None and time.time() < deadline:
            time.sleep(0.05)
        self.assertTrue(os.path.exists(ready), child.stderr.read() if child.poll() is not None else "child did not acquire lock")
        with self.assertRaises(TaskLockError):
            with task_lock(self.temp.name):
                pass
        stdout, stderr = child.communicate(timeout=10)
        self.assertEqual(child.returncode, 0, stderr or stdout)
        with task_lock(self.temp.name):
            pass


if __name__ == "__main__":
    unittest.main()
