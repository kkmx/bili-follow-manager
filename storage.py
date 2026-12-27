"""Small atomic JSON helpers and account-scoped whitelist storage."""

import json
import os
import tempfile

from follow_policy import PolicyError, canonical_uid
from task_metrics import measure_active


class DataFileError(ValueError):
    pass


_MISSING = object()


def atomic_write_json(path, value):
    with measure_active("storage_write"):
        _atomic_write_json(path, value)


def _atomic_write_json(path, value):
    directory = os.path.dirname(os.path.abspath(path))
    os.makedirs(directory, exist_ok=True)
    fd, temporary = tempfile.mkstemp(prefix="." + os.path.basename(path) + ".", suffix=".tmp", dir=directory)
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as handle:
            json.dump(value, handle, ensure_ascii=False, indent=2)
            handle.write("\n")
            handle.flush()
            os.fsync(handle.fileno())
        os.replace(temporary, path)
    except Exception:
        try:
            os.unlink(temporary)
        except OSError:
            pass
        raise


def read_json(path, default=None, strict=False):
    if not os.path.exists(path):
        return default
    try:
        with measure_active("storage_read"):
            with open(path, "r", encoding="utf-8") as handle:
                return json.load(handle)
    except (OSError, UnicodeError, json.JSONDecodeError) as exc:
        if strict:
            raise DataFileError("文件读取失败或 JSON 已损坏：" + os.path.basename(path)) from exc
        return default


def load_whitelist(path):
    raw = read_json(path, default=_MISSING, strict=True)
    if raw is _MISSING:
        return {}
    if not isinstance(raw, dict) or raw.get("schema_version") != 1 or not isinstance(raw.get("users"), dict):
        raise DataFileError("白名单格式无效；已保留原文件并阻止取关")
    users = {}
    for raw_uid, item in raw["users"].items():
        try:
            uid = canonical_uid(raw_uid)
        except PolicyError as exc:
            raise DataFileError("白名单包含无效 UID；已阻止取关") from exc
        if uid in users or not isinstance(item, dict):
            raise DataFileError("白名单条目重复或格式无效；已阻止取关")
        if any(not isinstance(item.get(key, ""), str) for key in ("name", "note")):
            raise DataFileError("白名单昵称或备注格式无效；已阻止取关")
        users[uid] = {
            "name": item.get("name", "")[:100],
            "note": item.get("note", "")[:500],
            "added_at": item.get("added_at", 0),
        }
    return users


def save_whitelist(path, users):
    if not isinstance(users, dict):
        raise DataFileError("白名单数据无效")
    validated = {}
    for raw_uid, item in users.items():
        try:
            uid = canonical_uid(raw_uid)
        except PolicyError as exc:
            raise DataFileError("白名单 UID 无效") from exc
        if not isinstance(item, dict):
            raise DataFileError("白名单条目格式无效")
        name, note = item.get("name", ""), item.get("note", "")
        if not isinstance(name, str) or not isinstance(note, str):
            raise DataFileError("昵称和备注必须是文本")
        validated[uid] = {"name": name[:100], "note": note[:500], "added_at": item.get("added_at", 0)}
    atomic_write_json(path, {"schema_version": 1, "users": validated})
    return validated

