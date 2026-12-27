"""Repeatable offline benchmark using only synthetic 5,000-account data."""

import os
import platform
import tempfile
import time
from types import SimpleNamespace
from unittest.mock import patch

import requests
import openpyxl

import bili_follow_manager as bm
import bili_follow_manager_gui as gui
from follow_policy import filter_targets
from storage import save_whitelist


def elapsed(function):
    started = time.perf_counter()
    result = function()
    return round(time.perf_counter() - started, 4), result


def main():
    root_base = os.path.dirname(os.path.abspath(__file__))
    with tempfile.TemporaryDirectory(prefix="r6-synthetic-", dir=root_base) as root:
        uid = "99000001"
        account_dir = os.path.join(root, "accounts", uid)
        os.makedirs(account_dir)
        bm.save_json(os.path.join(root, "current_account.json"), {"uid": uid})
        follows = []
        analysis = {}
        whitelist = {}
        for index in range(5000):
            mid = str(3000000 + index)
            attribute = 6 if index % 20 == 0 else 2
            special = 1 if index % 30 == 0 else 0
            follows.append({"mid": mid, "uname": f"Synthetic {index:04d}", "attribute": attribute,
                            "special": special, "mtime": 1700000000 + index})
            analysis[mid] = {
                "mid": mid, "uname": f"Synthetic {index:04d}", "status": "ok", "done": True,
                "fans": index % 10000, "category": "Synthetic", "latest_post_ts": None,
                "activity_schema": 2, "activity_state": {"video": "empty", "dynamic": "empty"},
                "activity_checked_at": 1700000000 + index,
            }
            if index % 40 == 0:
                whitelist[mid] = {"name": "", "note": "synthetic keep"}

        def policy_run():
            return filter_targets([item["mid"] for item in follows], follows, analysis, whitelist, 180)

        policy_seconds, policy_result = elapsed(policy_run)
        allowed, skipped = policy_result
        client = bm.LocalDataContext(root)
        def write_synthetic_data():
            bm.save_followings_snapshot(client, follows)
            bm.save_json(client.account_file("analysis.json"), analysis)
            save_whitelist(client.account_file("whitelist.json"), whitelist)
        write_seconds, _ = elapsed(write_synthetic_data)
        def gui_read():
            return (gui.load_json(client.account_file("followings.json"), []),
                    gui.load_json(client.account_file("analysis.json"), {}))
        gui_read_seconds, loaded = elapsed(gui_read)

        args = SimpleNamespace(days=180, refresh_plan=False)
        with patch.object(requests.sessions.Session, "request",
                          side_effect=AssertionError("benchmark must remain offline")):
            export_seconds, _ = elapsed(lambda: bm.cmd_export(client, args))
        expected_files = [client.account_file("bili_follow_report.xlsx"), client.account_file("unfollow_plan.xlsx")]
        result = {
            "python": platform.python_version(),
            "platform": platform.platform(),
            "openpyxl": openpyxl.__version__,
            "synthetic_followings": len(follows),
            "synthetic_analysis_records": len(analysis),
            "policy_allowed": len(allowed),
            "policy_skipped": len(skipped),
            "policy_filter_seconds": policy_seconds,
            "json_write_analysis_seconds": write_seconds,
            "gui_json_read_seconds": gui_read_seconds,
            "gui_read_followings": len(loaded[0]),
            "gui_read_analysis": len(loaded[1]),
            "excel_export_seconds": export_seconds,
            "report_files_created": all(os.path.isfile(path) for path in expected_files),
            "temporary_root_only": True,
            "real_http": 0,
            "real_cookie_access": 0,
            "real_unfollow": 0,
        }
        for key, value in result.items():
            print(f"{key}={value}")


if __name__ == "__main__":
    main()
