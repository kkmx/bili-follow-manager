"""Immutable local review data and one-use confirmation approvals."""

import hashlib
import json
import secrets
import time
from dataclasses import dataclass


def _digest(value):
    payload = json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(",", ":"), default=str)
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()


@dataclass(frozen=True)
class ExecutionReview:
    task_id: str
    account_uid: str
    selected_uids: tuple
    approved_uids: tuple
    skipped: tuple
    display_items: tuple
    followings_digest: str
    snapshot_fetched_at: int
    analysis_digest: str
    whitelist_digest: str
    execution_state_digest: str
    selection_digest: str
    selection_source: str
    days_threshold: int
    created_monotonic: float

    @property
    def digest(self):
        return _digest({
            "task_id": self.task_id,
            "account_uid": self.account_uid,
            "selected_uids": self.selected_uids,
            "approved_uids": self.approved_uids,
            "skipped": self.skipped,
            "display_items": self.display_items,
            "followings_digest": self.followings_digest,
            "snapshot_fetched_at": self.snapshot_fetched_at,
            "analysis_digest": self.analysis_digest,
            "whitelist_digest": self.whitelist_digest,
            "execution_state_digest": self.execution_state_digest,
            "selection_digest": self.selection_digest,
            "selection_source": self.selection_source,
            "days_threshold": self.days_threshold,
            "created_monotonic": self.created_monotonic,
        })


@dataclass(frozen=True)
class ExecutionApproval:
    nonce: str
    review_digest: str


def make_execution_review(*, task_id, account_uid, selected_uids, approved_uids, skipped,
                          display_items, followings_digest, analysis_digest, whitelist_digest,
                          execution_state_digest, selection_digest, selection_source, days_threshold,
                          snapshot_fetched_at,
                          created_monotonic=None):
    return ExecutionReview(
        task_id=str(task_id), account_uid=str(account_uid),
        selected_uids=tuple(map(str, selected_uids)),
        approved_uids=tuple(map(str, approved_uids)),
        skipped=tuple((str(uid), str(reason)) for uid, reason in skipped),
        display_items=tuple((str(uid), str(name)) for uid, name in display_items),
        followings_digest=str(followings_digest), analysis_digest=str(analysis_digest),
        snapshot_fetched_at=int(snapshot_fetched_at),
        whitelist_digest=str(whitelist_digest), execution_state_digest=str(execution_state_digest),
        selection_digest=str(selection_digest),
        selection_source=str(selection_source), days_threshold=int(days_threshold),
        created_monotonic=time.monotonic() if created_monotonic is None else float(created_monotonic),
    )


class ApprovalVault:
    """Stores approvals only in memory and consumes each token exactly once."""

    def __init__(self, ttl_seconds=300, clock=time.monotonic):
        self.ttl_seconds = float(ttl_seconds)
        self._clock = clock
        self._issued = {}

    def issue(self, review):
        nonce = secrets.token_urlsafe(24)
        approval = ExecutionApproval(nonce, review.digest)
        self._issued[nonce] = (review.digest, review.created_monotonic)
        return approval

    def consume(self, approval, review):
        if not isinstance(approval, ExecutionApproval):
            return False
        stored = self._issued.pop(approval.nonce, None)
        if stored is None:
            return False
        digest, issued_at = stored
        age = self._clock() - issued_at
        return (approval.review_digest == digest == review.digest
                and 0 <= age <= self.ttl_seconds)
