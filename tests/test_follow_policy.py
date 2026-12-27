import unittest

from follow_policy import (
    PolicyError,
    assess_user,
    canonical_uid,
    filter_targets,
    protection_reason,
    uid_from_space_url,
)


class FollowPolicyTests(unittest.TestCase):
    def setUp(self):
        self.normal = {"mid": "101", "attribute": 2, "special": 0}
        self.stale = {
            "activity_schema": 2,
            "status": "ok", "done": True, "latest_post_ts": 1,
            "activity_state": {"video": "ok", "dynamic": "ok"},
        }
        self.now = 200 * 86400

    def test_normalizes_positive_decimal_uids(self):
        self.assertEqual(canonical_uid("00042"), "42")
        self.assertEqual(canonical_uid(42), "42")

    def test_rejects_unsafe_uid_inputs(self):
        for value in (None, True, False, "", "1.0", "-1", 0, 1.5, float("inf"), float(2 ** 54)):
            with self.subTest(value=value), self.assertRaises(PolicyError):
                canonical_uid(value)

    def test_accepts_only_explicit_bilibili_space_links(self):
        self.assertEqual(uid_from_space_url("https://space.bilibili.com/00042"), "42")
        for value in (
            "https://evil.example/42", "https://bilibili.com/video/42",
            "https://space.bilibili.com/42/path", "javascript:42",
        ):
            with self.subTest(value=value), self.assertRaises(PolicyError):
                uid_from_space_url(value)

    def test_whitelist_precedes_unknown_relationship_and_cancelled_status(self):
        self.assertEqual(protection_reason("101", None, {"101": {}}), (True, "用户白名单"))
        result = assess_user("101", self.normal, {"status": "cancelled"}, {"101": {}}, 180, self.now)
        self.assertEqual(result, {"action": "keep", "reason": "用户白名单"})

    def test_mutual_and_special_are_protected_even_with_stale_data(self):
        for relation, expected in (
            ({"attribute": 6, "special": 0}, "互相关注"),
            ({"attribute": 2, "special": 1}, "特别关注"),
            ({"attribute": "6", "special": "1"}, "互相关注"),
        ):
            with self.subTest(relation=relation):
                self.assertEqual(protection_reason("101", relation, {}), (True, expected if relation["attribute"] == 6 or relation["attribute"] == "6" else "特别关注"))
                result = assess_user("101", relation, self.stale, {}, 180, self.now)
                self.assertEqual(result["action"], "keep")

    def test_unknown_relationship_fails_closed(self):
        for relation in (None, {}, {"attribute": 0, "special": 0}, {"attribute": 2}, {"attribute": 2, "special": None}):
            with self.subTest(relation=relation):
                self.assertEqual(protection_reason("101", relation, {}), (True, "关注关系未知"))

    def test_recent_activity_keeps_legacy_record_without_full_scope(self):
        record = {"status": "ok", "done": True, "latest_post_ts": self.now - 30 * 86400}
        self.assertEqual(assess_user("101", self.normal, record, {}, 180, self.now)["action"], "keep")

    def test_old_legacy_activity_is_review_not_candidate(self):
        record = {"status": "ok", "done": True, "latest_post_ts": 1}
        result = assess_user("101", self.normal, record, {}, 180, self.now)
        self.assertEqual(result["action"], "review")
        self.assertIn("复核", result["reason"])

    def test_old_activity_is_candidate_only_when_both_sources_succeeded(self):
        self.assertEqual(assess_user("101", self.normal, self.stale, {}, 180, self.now)["action"], "candidate")
        partial = dict(self.stale, activity_state={"video": "ok", "dynamic": "error"})
        self.assertEqual(assess_user("101", self.normal, partial, {}, 180, self.now)["action"], "review")

    def test_successful_empty_and_unknown_activity_both_require_review(self):
        complete_empty = dict(self.stale, latest_post_ts=None, activity_state={"video": "empty", "dynamic": "empty"})
        unknown_empty = dict(self.stale, latest_post_ts=None, activity_state={"video": "error", "dynamic": "not_requested"})
        self.assertEqual(assess_user("101", self.normal, complete_empty, {}, 180, self.now)["action"], "review")
        self.assertEqual(assess_user("101", self.normal, unknown_empty, {}, 180, self.now)["action"], "review")

    def test_failed_unfinished_and_future_records_are_not_candidates(self):
        for record in (
            {"status": "error", "done": False, "latest_post_ts": 1},
            {"status": "ok", "done": False, "latest_post_ts": 1},
            dict(self.stale, latest_post_ts=self.now + 1),
        ):
            with self.subTest(record=record):
                self.assertNotEqual(assess_user("101", self.normal, record, {}, 180, self.now)["action"], "candidate")

    def test_filter_applies_all_protections_and_rejects_unfollowed_ids(self):
        follows = [
            {"mid": "101", "attribute": 2, "special": 0},
            {"mid": "102", "attribute": 6, "special": 0},
            {"mid": "103", "attribute": 2, "special": 1},
        ]
        analysis = {"101": self.stale, "102": self.stale, "103": self.stale}
        allowed, skipped = filter_targets(["101", "102", "103", "104", "101"], follows, analysis, {"103": {}}, 180, self.now)
        self.assertEqual(allowed, ["101"])
        reasons = {uid: reason for uid, reason in skipped}
        self.assertEqual(reasons["102"], "互相关注")
        self.assertEqual(reasons["103"], "用户白名单")
        self.assertIn("不在当前关注快照", reasons["104"])

    def test_duplicate_relationships_are_not_trusted(self):
        follows = [self.normal, dict(self.normal)]
        allowed, skipped = filter_targets(["101"], follows, {"101": self.stale}, {}, 180, self.now)
        self.assertEqual(allowed, [])
        self.assertIn("关系重复", skipped[0][1])

    def test_unknown_activity_state_never_becomes_candidate(self):
        for state in (
            None, {}, {"video": "ok"},
            {"video": "ok", "dynamic": "not_requested"},
            {"video": "error", "dynamic": "ok"},
        ):
            record = dict(self.stale, activity_state=state)
            with self.subTest(state=state):
                self.assertEqual(assess_user("101", self.normal, record, {}, 180, self.now)["action"], "review")

    def test_invalid_snapshot_aborts_filter(self):
        for follows, analysis in (({}, {}), ([{}], {}), ([], [])):
            with self.subTest(follows=follows, analysis=analysis), self.assertRaises(PolicyError):
                filter_targets(["101"], follows, analysis, {}, 180, self.now)

    def test_5000_synthetic_candidates_filter_without_network(self):
        followings = [{"mid": str(uid), "attribute": 2, "special": 0} for uid in range(1, 5001)]
        analysis = {
            str(uid): {
                "status": "ok", "done": True, "latest_post_ts": 1,
                "activity_schema": 2,
                "activity_state": {"video": "empty", "dynamic": "empty"},
            }
            for uid in range(1, 5001)
        }
        allowed, skipped = filter_targets(
            [str(uid) for uid in range(1, 5001)], followings, analysis, {}, 180, self.now
        )
        self.assertEqual(len(allowed), 5000)
        self.assertEqual(skipped, [])


if __name__ == "__main__":
    unittest.main()
