import dataclasses
import unittest

from execution_review import ApprovalVault, make_execution_review


def sample_review(created=100.0):
    return make_execution_review(
        task_id="task-x", account_uid="42", selected_uids=("7", "8"),
        approved_uids=("7",), skipped=(("8", "white-list"),), display_items=(("7", "mock user"),),
        followings_digest="follows-hash", snapshot_fetched_at=111,
        analysis_digest="analysis-hash", whitelist_digest="whitelist-hash",
        execution_state_digest="execution-state-hash",
        selection_digest="selection-hash", selection_source="selected", days_threshold=180,
        created_monotonic=created,
    )


class ExecutionReviewTests(unittest.TestCase):
    def test_approval_is_bound_to_review_and_can_be_consumed_once(self):
        review = sample_review()
        vault = ApprovalVault(clock=lambda: 100.0)
        approval = vault.issue(review)
        self.assertTrue(vault.consume(approval, review))
        self.assertFalse(vault.consume(approval, review))

    def test_changed_review_digest_invalidates_approval(self):
        review = sample_review()
        vault = ApprovalVault(clock=lambda: 100.0)
        approval = vault.issue(review)
        changed = dataclasses.replace(review, approved_uids=("7", "9"))
        self.assertFalse(vault.consume(approval, changed))
        self.assertFalse(vault.consume(approval, review))

    def test_review_approval_expires_after_five_minutes(self):
        now = [100.0]
        vault = ApprovalVault(ttl_seconds=300, clock=lambda: now[0])
        review = sample_review(created=100.0)
        approval = vault.issue(review)
        now[0] = 400.01
        self.assertFalse(vault.consume(approval, review))


if __name__ == "__main__":
    unittest.main()
