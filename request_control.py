"""Request error classification helpers with no dependency on the client or UI."""

from enum import Enum
import math
from urllib.parse import urlsplit


class ErrorKind(str, Enum):
    RISK = "risk"
    AUTH = "auth"
    TRANSPORT = "transport"
    HTTP_ERROR = "http_error"
    SCHEMA = "schema"
    API_ERROR = "api_error"


API_RISK_CODES = frozenset({-352, -412, -429})
API_AUTH_CODES = frozenset({-101, -102, -111, -401, -403})
HTTP_PAUSE_STATUSES = frozenset({401, 403, 412, 429})

# Verified against the pre-v2 parser and actual command paths, not fallback prose.
PAGING_DELAY_MIN = 0.8
WAIT_BASELINES = {
    "analyze": (1.2, 2.5), "run": (1.2, 2.5),
    "incremental-sync": (0.8, 1.8),
    "unfollow": (2.0, 4.0), "unfollow-cancelled": (2.0, 4.0),
}


def validate_paging_delay(value):
    if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value) or value < PAGING_DELAY_MIN:
        raise ValueError("关注分页等待不得低于原基线 0.8 秒")
    return value


def validate_task_delays(command, low, high):
    baseline_low, baseline_high = WAIT_BASELINES[command]
    low = baseline_low if low is None else low
    high = baseline_high if high is None else high
    if (any(isinstance(v, bool) or not isinstance(v, (int, float)) or not math.isfinite(v) for v in (low, high))
            or low < baseline_low or high < baseline_high or high < low):
        raise ValueError(f"{command} 等待不得低于原基线 {baseline_low:g}–{baseline_high:g} 秒，且上限不得低于下限")
    return low, high


def classify_api_code(code):
    if code in API_RISK_CODES:
        return ErrorKind.RISK
    if code in API_AUTH_CODES:
        return ErrorKind.AUTH
    return ErrorKind.API_ERROR


def classify_http_status(status):
    if status in (401, 403):
        return ErrorKind.AUTH
    if status in (412, 429):
        return ErrorKind.RISK
    return ErrorKind.HTTP_ERROR


def endpoint_id(url):
    """Return a query-free endpoint label suitable for local diagnostics."""
    parsed = urlsplit(str(url))
    path = parsed.path or "/"
    return path[:160]


def failure_payload(code, kind, message, *, source, url, http_status=None, api_code=None):
    payload = {
        "code": code,
        "message": str(message)[:200],
        "error_kind": ErrorKind(kind).value,
        "error_source": str(source)[:16],
        "endpoint": endpoint_id(url),
    }
    if http_status is not None:
        payload["http_status"] = int(http_status)
    if api_code is not None:
        payload["api_error_code"] = int(api_code)
    return payload
