"""Pure, fail-closed policy helpers shared by CLI and GUI."""

import math
import re
import time
from urllib.parse import urlsplit


class PolicyError(ValueError):
    pass


def canonical_uid(value):
    if isinstance(value, bool) or value is None:
        raise PolicyError("UID 必须是正整数")
    if isinstance(value, int):
        number = value
    elif isinstance(value, float):
        if not math.isfinite(value) or not value.is_integer() or abs(value) > 2 ** 53:
            raise PolicyError("UID 数值不精确")
        number = int(value)
    elif isinstance(value, str) and re.fullmatch(r"[0-9]+", value.strip()):
        number = int(value.strip())
    else:
        raise PolicyError("UID 格式无效")
    if number <= 0:
        raise PolicyError("UID 必须大于 0")
    return str(number)


def uid_from_space_url(value):
    try:
        parsed = urlsplit(value.strip())
        host = (parsed.hostname or "").lower()
        if parsed.scheme not in ("http", "https") or host not in (
            "space.bilibili.com", "www.bilibili.com", "bilibili.com"
        ):
            raise PolicyError("请输入 B站个人空间链接")
        parts = [p for p in parsed.path.split("/") if p]
        if len(parts) != 1:
            raise PolicyError("个人空间链接格式无效")
        return canonical_uid(parts[0])
    except (AttributeError, TypeError, ValueError) as exc:
        if isinstance(exc, PolicyError):
            raise
        raise PolicyError("个人空间链接格式无效") from exc


def _strict_int(value):
    if isinstance(value, bool):
        return None
    if isinstance(value, int):
        return value
    if isinstance(value, str) and re.fullmatch(r"-?[0-9]+", value.strip()):
        return int(value.strip())
    return None


def protection_reason(uid, relationship, whitelist):
    """Return (protected, reason); None reason with protected=False means unprotected."""
    try:
        mid = canonical_uid(uid)
    except PolicyError:
        return True, "UID 无效"
    if not isinstance(whitelist, dict):
        return True, "白名单状态无效"
    if mid in whitelist:
        return True, "用户白名单"
    if not isinstance(relationship, dict):
        return True, "关注关系未知"

    attribute = _strict_int(relationship.get("attribute"))
    special = _strict_int(relationship.get("special"))
    # Check positive protections before rejecting incomplete legacy data.
    if attribute == 6:
        return True, "互相关注"
    if special == 1:
        return True, "特别关注"
    if attribute != 2 or special != 0:
        return True, "关注关系未知"
    return False, None


def assess_user(uid, relationship, analysis, whitelist, days_threshold, now=None):
    """Conservatively classify a user as candidate, keep, or review."""
    protected, reason = protection_reason(uid, relationship, whitelist)
    if protected:
        return {"action": "keep", "reason": reason}

    if not isinstance(analysis, dict):
        return {"action": "review", "reason": "分析数据无效"}
    status = analysis.get("status")
    if status == "cancelled":
        # Historical records used a display-name substring as evidence. Neither
        # that flag nor a single -404 proves that an account was cancelled.
        return {"action": "review", "reason": "历史注销标记未经可靠确认，需复核"}
    if status != "ok" or analysis.get("done") is not True:
        return {"action": "review", "reason": "分析未成功完成"}

    # Legacy records have no per-source completion marker. A timestamp alone
    # can prove recent activity, but cannot prove that an old account is stale.
    state = analysis.get("activity_state")
    if not isinstance(state, dict):
        state = {}
    video_state = state.get("video")
    dynamic_state = state.get("dynamic")
    timestamp = analysis.get("latest_post_ts")
    if timestamp is not None:
        ts = _strict_int(timestamp)
        now_ts = int(time.time() if now is None else now)
        if ts is None or ts <= 0 or ts > now_ts:
            return {"action": "review", "reason": "最新活动时间无效"}
        if days_threshold < 0:
            return {"action": "review", "reason": "未更新阈值无效"}
        if now_ts - ts < days_threshold * 86400:
            return {"action": "keep", "reason": "近期有投稿或动态"}
        if (analysis.get("activity_schema") == 2 and video_state in ("ok", "empty")
                and dynamic_state in ("ok", "empty")):
            return {"action": "candidate", "reason": "超过阈值未更新"}
        return {"action": "review", "reason": "活动数据不完整，需复核"}

    if analysis.get("activity_schema") == 2 and video_state == "empty" and dynamic_state == "empty":
        return {"action": "review", "reason": "无公开投稿或动态，需人工复核"}
    return {"action": "review", "reason": "活动数据未知，需复核"}


def filter_targets(requested, followings, analysis, whitelist, days_threshold, now=None):
    """Filter requested UIDs against one relationship snapshot and the policy."""
    if not isinstance(followings, list) or not isinstance(analysis, dict):
        raise PolicyError("当前关注或分析数据无效，已阻止取关")
    if not isinstance(requested, (list, tuple, set)):
        raise PolicyError("取关名单格式无效，已阻止取关")
    relations = {}
    for item in followings:
        if not isinstance(item, dict):
            raise PolicyError("关注列表包含无效记录，已阻止取关")
        mid = canonical_uid(item.get("mid"))
        if mid in relations:
            relations[mid] = None
        else:
            relations[mid] = item

    allowed, skipped, seen = [], [], set()
    for value in requested:
        try:
            mid = canonical_uid(value)
        except PolicyError as exc:
            skipped.append((str(value), "UID 无效"))
            continue
        if mid in seen:
            continue
        seen.add(mid)
        relationship = relations.get(mid)
        if relationship is None:
            skipped.append((mid, "不在当前关注快照或关系重复，需同步"))
            continue
        result = assess_user(mid, relationship, analysis.get(mid), whitelist, days_threshold, now)
        if result["action"] == "candidate":
            allowed.append(mid)
        else:
            skipped.append((mid, result["reason"]))
    return allowed, skipped

