#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""B站关注列表清理与分析工具（仅本地运行，遵守 B站用户协议）。"""

import argparse
import datetime
import hashlib
import json
import math
import os
import random
import re
import sys
import threading
import time
import urllib.parse
import unicodedata
from dataclasses import replace

import requests
import activity_analysis
from ai_advice import AI_HINT, AI_PROMPT
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from follow_policy import PolicyError, assess_user, canonical_uid, filter_targets, protection_reason
from execution_review import ApprovalVault, ExecutionApproval, ExecutionReview, make_execution_review
from request_control import (
    ErrorKind,
    HTTP_PAUSE_STATUSES,
    classify_api_code,
    classify_http_status,
    failure_payload,
    validate_paging_delay,
    validate_task_delays,
)
from runtime_models import TaskCancelled, TaskContext, TaskInterruption, TaskResult, TaskStatus, new_task_id
from storage import DataFileError, atomic_write_json, load_whitelist, read_json as read_json_strict, save_whitelist
from task_control import TaskLockError, task_context, task_lock
from task_metrics import (TaskMetrics, activate_metrics, measure_active, measured_sleep,
                          timed_active, timed_by_args)
from version import VERSION
from task_progress import activate_task_events, emit_progress

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
    RESOURCE_DIR = getattr(sys, "_MEIPASS", BASE_DIR)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
    RESOURCE_DIR = BASE_DIR


def _pick_data_dir():
    configured = os.environ.get("BILI_FOLLOW_DATA_DIR")
    if configured:
        return os.path.abspath(os.path.expanduser(configured))
    base = os.path.join(BASE_DIR, "data")
    return base


def _pick_coordination_dir():
    configured = os.environ.get("BILI_FOLLOW_COORDINATION_DIR")
    if configured:
        return os.path.abspath(os.path.expanduser(configured))
    if os.name == "nt":
        base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    else:
        base = os.environ.get("XDG_STATE_HOME") or os.path.join(os.path.expanduser("~"), ".local", "state")
    return os.path.abspath(os.path.join(base, "BiliFollowManager", "runtime"))


DATA_DIR = _pick_data_dir()
COORDINATION_DIR = _pick_coordination_dir()
COOKIE_FILE = os.path.join(DATA_DIR, "cookies.json")
FOLLOW_FILE = os.path.join(DATA_DIR, "followings.json")
ANALYSIS_FILE = os.path.join(DATA_DIR, "analysis.json")
UNFOLLOW_STATE = os.path.join(DATA_DIR, "unfollow_state.json")
SELECTED_FILE = os.path.join(DATA_DIR, "selected_unfollow.json")
PLAN_FILE = os.path.join(BASE_DIR, "unfollow_plan.xlsx")
REPORT_FILE = os.path.join(BASE_DIR, "bili_follow_report.xlsx")
ACCOUNTS_DIR = os.path.join(DATA_DIR, "accounts")
CURRENT_ACCOUNT_FILE = os.path.join(DATA_DIR, "current_account.json")


def configure_data_dir(path=None, coordination_dir=None):
    """Set the data root after CLI parsing; importing this module stays read-only."""
    global DATA_DIR, COOKIE_FILE, FOLLOW_FILE, ANALYSIS_FILE, UNFOLLOW_STATE
    global SELECTED_FILE, PLAN_FILE, REPORT_FILE, ACCOUNTS_DIR, CURRENT_ACCOUNT_FILE, COORDINATION_DIR
    chosen = os.path.abspath(os.path.expanduser(path)) if path else _pick_data_dir()
    try:
        os.makedirs(chosen, exist_ok=True)
    except OSError:
        if path:
            raise
        chosen = os.path.join(os.path.expanduser("~"), ".bili_follow_manager", "data")
        os.makedirs(chosen, exist_ok=True)
    DATA_DIR = chosen
    COOKIE_FILE = os.path.join(DATA_DIR, "cookies.json")
    FOLLOW_FILE = os.path.join(DATA_DIR, "followings.json")
    ANALYSIS_FILE = os.path.join(DATA_DIR, "analysis.json")
    UNFOLLOW_STATE = os.path.join(DATA_DIR, "unfollow_state.json")
    SELECTED_FILE = os.path.join(DATA_DIR, "selected_unfollow.json")
    PLAN_FILE = os.path.join(BASE_DIR, "unfollow_plan.xlsx")
    REPORT_FILE = os.path.join(BASE_DIR, "bili_follow_report.xlsx")
    ACCOUNTS_DIR = os.path.join(DATA_DIR, "accounts")
    CURRENT_ACCOUNT_FILE = os.path.join(DATA_DIR, "current_account.json")
    COORDINATION_DIR = (os.path.abspath(os.path.expanduser(coordination_dir)) if coordination_dir
                        else _pick_coordination_dir())
    return DATA_DIR

UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
)

# 分区名/关键词 -> 主分类
CATEGORY_RULES = [
    ("动画", ["动画", "番剧", "国创", "MAD", "MMD", "手书", "配音"]),
    ("音乐", ["音乐", "原创音乐", "翻唱", "演奏", "VOCALOID", "MV", "乐评"]),
    ("舞蹈", ["舞蹈", "宅舞", "街舞", "明星舞蹈", "中国舞"]),
    ("游戏", ["游戏", "单机", "电子竞技", "手机游戏", "网络游戏", "桌游", "音游", "Mugen", "电竞"]),
    ("知识", ["知识", "科学", "科普", "社科", "法律", "心理", "人文", "历史", "校园", "学习", "职业", "职场", "财经", "商业", "设计", "创意"]),
    ("科技", ["科技", "数码", "软件", "计算机", "编程", "AI", "智能", "极客", "科工"]),
    ("运动", ["运动", "篮球", "足球", "健身", "竞技体育", "体育"]),
    ("汽车", ["汽车", "赛车", "改装", "新能源", "摩托车"]),
    ("生活", ["生活", "日常", "搞笑", "亲子", "出行", "三农", "家居", "手工", "绘画", "挑战"]),
    ("动物圈", ["动物", "喵星人", "汪星人", "熊猫", "野生", "爬宠", "萌宠"]),
    ("美食", ["美食", "美食制作", "美食测评", "田园美食"]),
    ("鬼畜", ["鬼畜", "音MAD", "人力VOCALOID"]),
    ("时尚", ["时尚", "美妆", "穿搭", "仿妆", "潮流"]),
    ("资讯", ["资讯", "热点", "环球", "社会", "新闻"]),
    ("娱乐", ["娱乐", "综艺", "明星", "韩国", "杂谈"]),
    ("影视", ["影视", "影视剪辑", "影视杂谈", "短片", "预告"]),
    ("纪录片", ["纪录片", "探索", "自然", "军事"]),
    ("电影", ["电影", "华语电影", "欧美电影", "日本电影"]),
    ("电视剧", ["电视剧", "国产剧", "海外剧"]),
]


def load_json(path, default):
    try:
        with measure_active("storage_read"):
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
    except Exception:
        return default


def save_json(path, obj):
    atomic_write_json(path, obj)


def _client_uid(client):
    uid = getattr(client, "uid", "") or ""
    if uid:
        return str(uid)
    return current_uid(getattr(client, "data_root", None),
                       allow_legacy_cookie=getattr(client, "allow_legacy_cookie_lookup", True))


def _snapshot_digest(items):
    payload = json.dumps(items, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()


def save_followings_snapshot(client, items, total=None):
    uid = canonical_uid(_client_uid(client))
    path = client.account_file("followings.json")
    save_json(path, items)
    meta = {
        "schema_version": 1,
        "account_uid": uid,
        "complete": True,
        "count": len(items),
        "reported_total": len(items) if total is None else int(total),
        "fetched_at": now_ts(),
        "sha256": _snapshot_digest(items),
    }
    # Commit marker goes last. If interrupted between the two replacements,
    # its digest will no longer match and destructive actions will fail closed.
    save_json(client.account_file("followings_meta.json"), meta)
    return meta


def validate_followings_snapshot(client, items):
    uid = canonical_uid(_client_uid(client))
    meta = read_json_strict(client.account_file("followings_meta.json"), strict=True)
    if not isinstance(meta, dict) or meta.get("schema_version") != 1:
        raise DataFileError("关注快照版本无效；请重新同步")
    if meta.get("account_uid") != uid or meta.get("complete") is not True:
        raise DataFileError("关注快照不完整或账号不匹配；请重新同步")
    if meta.get("count") != len(items) or meta.get("reported_total") != len(items):
        raise DataFileError("关注快照条数不匹配；请重新同步")
    if meta.get("sha256") != _snapshot_digest(items):
        raise DataFileError("关注快照校验失败；请重新同步")
    return meta


def current_uid(data_root=None, *, allow_legacy_cookie=True):
    root = os.path.abspath(data_root or DATA_DIR)
    info = read_json_strict(os.path.join(root, "current_account.json"), default={}, strict=True)
    if not isinstance(info, dict):
        raise DataFileError("当前账号文件格式无效")
    uid = info.get("uid")
    # An explicit empty account marker means the user signed out. Do not
    # resurrect a legacy root Cookie as the selected account in that case.
    if "uid" not in info and allow_legacy_cookie:
        legacy = read_json_strict(os.path.join(root, "cookies.json"), default={}, strict=True)
        if not isinstance(legacy, dict):
            raise DataFileError("旧凭证文件格式无效")
        uid = legacy.get("DedeUserID")
    return canonical_uid(uid) if uid else ""


def account_dir(uid, data_root=None):
    uid = canonical_uid(uid)
    root = os.path.abspath(data_root or DATA_DIR)
    d = os.path.join(root, "accounts", uid)
    os.makedirs(d, exist_ok=True)
    return d


def account_file(uid, name, data_root=None):
    if name not in {
        "cookies.json", "followings.json", "analysis.json", "unfollow_state.json",
        "selected_unfollow.json", "bili_follow_report.xlsx", "unfollow_plan.xlsx",
        "whitelist.json", "followings_meta.json", "cancel_state.json", "risk_pause.json", "last_outputs.json",
        "activity.json", "activity_report.xlsx", "activity_recommendations.json",
    }:
        raise ValueError("非法账号数据文件名")
    return os.path.join(account_dir(uid, data_root=data_root), name)


def migrate_account(uid, data_root=None):
    uid = canonical_uid(uid)
    root = os.path.abspath(data_root or DATA_DIR)
    legacy = read_json_strict(os.path.join(root, "cookies.json"), default=None, strict=True)
    if not isinstance(legacy, dict) or not legacy.get("DedeUserID"):
        return
    if canonical_uid(legacy["DedeUserID"]) != uid:
        # A selected account does not prove ownership of unrelated root files.
        return
    d = account_dir(uid, data_root=root)
    for name in ("cookies.json", "followings.json", "analysis.json", "unfollow_state.json", "selected_unfollow.json"):
        dst = os.path.join(d, name)
        src = os.path.join(root, name)
        if os.path.exists(src) and not os.path.exists(dst):
            value = read_json_strict(src, strict=True)
            save_json(dst, value)
    # Never move reports from BASE_DIR during client construction: even an
    # isolated --data-dir used to reach outside its root through this path.
    save_json(os.path.join(root, "current_account.json"), {"uid": uid})


PARTITION_FILE = os.path.join(RESOURCE_DIR, "partition_map.json")
TID_TO_CATEGORY = {int(k): v for k, v in load_json(PARTITION_FILE, {}).items()}


def now_ts():
    return int(time.time())


def to_int(v):
    try:
        return int(v)
    except (TypeError, ValueError):
        return None


def fmt_ts(ts):
    if not ts:
        return ""
    return datetime.datetime.fromtimestamp(int(ts)).strftime("%Y-%m-%d %H:%M")


def days_since(ts):
    if not ts:
        return None
    return max(0, (now_ts() - int(ts)) // 86400)


def human_days(days):
    if days is None:
        return "无"
    days = int(days)
    if days < 30:
        return f"{days}天"
    years, rem = divmod(days, 365)
    months, rem = divmod(rem, 30)
    parts = []
    if years:
        parts.append(f"{years}年")
    if months:
        parts.append(f"{months}个月")
    if rem or not parts:
        parts.append(f"{rem}天")
    return "".join(parts)


def classify_name(name, title=""):
    text = f"{name} {title}".lower()
    for cat, kws in CATEGORY_RULES:
        for kw in kws:
            if kw.lower() in text:
                return cat
    return None


def classify_videos(videos):
    counts = {}
    for v in videos:
        cat = None
        tid = v.get("typeid")
        if tid:
            try:
                cat = TID_TO_CATEGORY.get(int(tid))
            except (TypeError, ValueError):
                cat = None
        if cat is None:
            cat = classify_name(v.get("tname") or "", v.get("title") or "")
        if cat is None:
            cat = "其他/未知"
        counts[cat] = counts.get(cat, 0) + 1
    if not counts:
        return "其他/未知", "无视频"
    top = max(counts, key=lambda k: (counts[k], k))
    detail = "、".join(f"{k}×{v}" for k, v in sorted(counts.items(), key=lambda kv: -kv[1]))
    return top, detail


def video_label(v):
    tid = v.get("typeid")
    try:
        part = TID_TO_CATEGORY.get(int(tid), "未知")
    except (TypeError, ValueError):
        part = "未知"
    title = v.get("title") or "（无标题）"
    return f"【{part}】{title}"


READ_ONLY_URLS = {
    "https://www.bilibili.com/",
    "https://passport.bilibili.com/x/passport-login/web/qrcode/generate",
    "https://passport.bilibili.com/x/passport-login/web/qrcode/poll",
    "https://api.bilibili.com/x/web-interface/nav",
    "https://api.bilibili.com/x/relation/followings",
    "https://api.bilibili.com/x/web-interface/card",
    "https://api.bilibili.com/x/space/wbi/arc/search",
    "https://api.bilibili.com/x/polymer/web-dynamic/v1/feed/space",
}
METRIC_ENDPOINTS = {
    "/": "warmup",
    "/x/passport-login/web/qrcode/generate": "qr_generate",
    "/x/passport-login/web/qrcode/poll": "qr_poll",
    "/x/web-interface/nav": "account_validation",
    "/x/relation/followings": "followings_page",
    "/x/web-interface/card": "profile_card",
    "/x/space/wbi/arc/search": "video_list",
    "/x/polymer/web-dynamic/v1/feed/space": "dynamic_feed",
    "/x/relation/modify": "relation_modify",
}
STOP_CODES = {-352, -101, -102, -111, -401, -403, -412, -429, -995, -999}


class BiliClient:
    def __init__(self, read_only=None, max_requests=None, *, context=None, coordination_dir=None):
        if context is None:
            effective_read_only = (os.environ.get("BILI_FOLLOW_READ_ONLY") == "1") if read_only is None else read_only
            context = TaskContext(task_id=new_task_id(), account_uid=current_uid(), data_root=DATA_DIR,
                                  read_only=bool(effective_read_only), max_requests=max_requests)
        self.task_context = replace(context, read_only=bool(context.read_only or os.environ.get("BILI_FOLLOW_READ_ONLY") == "1"))
        self.data_root = os.path.abspath(context.data_root)
        self.coordination_dir = os.path.abspath(context.coordination_dir or coordination_dir or COORDINATION_DIR)
        self.cancel_event = context.cancel_event or threading.Event()
        self.read_only = self.task_context.read_only
        configured_budget = os.environ.get("BILI_FOLLOW_MAX_REQUESTS")
        context_budget = context.max_requests if context.max_requests is not None else max_requests
        self.max_requests = context_budget if context_budget is not None else (int(configured_budget) if configured_budget else None)
        if self.max_requests is not None and self.max_requests <= 0:
            raise ValueError("请求预算必须大于 0")
        self.request_count = 0
        self.metrics = TaskMetrics()
        self.last_error_kind = None
        self._schema_streaks = {}
        self._schema_breaker_triggered = False
        self.sess = requests.Session()
        self.sess.headers.update({"User-Agent": UA, "Referer": "https://www.bilibili.com/"})
        self.uid = context.account_uid or ""
        if self.uid:
            migrate_account(self.uid, data_root=self.data_root)
            self.cookies = read_json_strict(self.account_file("cookies.json"), default={}, strict=True)
        else:
            self.cookies = read_json_strict(os.path.join(self.data_root, "cookies.json"), default={}, strict=True)
        if not isinstance(self.cookies, dict) or any(not isinstance(key, str) or not isinstance(value, str)
                                                     for key, value in self.cookies.items()):
            raise DataFileError("凭证文件格式无效；未发起网络请求")
        self._apply_cookies(self.cookies)
        self.wbi_cache = None
        self.wbi_cache_time = 0

    def _apply_cookies(self, cookies):
        for k, v in cookies.items():
            if v:
                self.sess.cookies.set(k, v, domain=".bilibili.com", path="/")

    def _check_cancelled(self):
        if self.cancel_event.is_set():
            raise TaskCancelled("任务已请求停止")

    def _risk_pause_path(self):
        return self.account_file("risk_pause.json") if self.uid else os.path.join(self.data_root, "risk_pause.json")

    def _shared_risk_pause_path(self, uid=None):
        uid = self.uid if uid is None else uid
        name = f"{canonical_uid(uid)}.json" if uid else "unbound.json"
        return os.path.join(self.coordination_dir, "risks", name)

    def _check_risk_pause(self):
        local = [os.path.join(self.data_root, "risk_pause.json"), self._risk_pause_path()]
        shared = [self._shared_risk_pause_path()]
        if self.uid:
            shared.append(self._shared_risk_pause_path(""))
        for path in dict.fromkeys(local + shared):
            try:
                os.stat(path)
            except FileNotFoundError:
                continue
            except OSError as exc:
                raise TaskInterruption("无法确认暂停状态；已拒绝联网", TaskStatus.PAUSED_RISK,
                                       "pause_state_unreadable") from exc
            try:
                marker = read_json_strict(path, default={}, strict=True)
            except DataFileError as exc:
                raise TaskInterruption("暂停文件无法读取；已拒绝联网并保留原文件", TaskStatus.PAUSED_RISK,
                                       "pause_state_unreadable") from exc
            kind = marker.get("error_kind", "risk") if isinstance(marker, dict) else "risk"
            self.last_error_kind = kind
            status = (TaskStatus.PAUSED_SCHEMA if kind == "schema" else
                      TaskStatus.FAILED if kind in ("transport", "http_error", "api_error") else TaskStatus.PAUSED_RISK)
            raise TaskInterruption("本地或共享协调目录存在风险暂停标记；请先离线确认并手动恢复",
                                   status, "persistent_pause")

    def _record_risk_pause(self, reason, http_status=None, *, error_kind=None, api_code=None, source=None):
        self.last_error_kind = ErrorKind(error_kind).value if error_kind else ErrorKind.RISK.value
        self._task_status_override = (TaskStatus.PAUSED_SCHEMA.value if self.last_error_kind == "schema" else
                                      TaskStatus.PAUSED_RISK.value if self.last_error_kind in ("risk", "auth")
                                      else TaskStatus.FAILED.value)
        path = self._risk_pause_path()
        if not path:
            return
        marker = {"created_at": now_ts(), "reason": str(reason)[:200], "http_status": http_status}
        if error_kind is not None:
            marker["error_kind"] = ErrorKind(error_kind).value
        if api_code is not None:
            marker["api_error_code"] = int(api_code)
        if source is not None:
            marker["source"] = str(source)[:16]
        save_json(path, marker)
        save_json(self._shared_risk_pause_path(), marker)

    def _before_request(self, url):
        self._check_cancelled()
        if getattr(self, "_schema_breaker_triggered", False):
            raise TaskInterruption("同一接口连续出现结构异常，任务已暂停；不会追加探测请求",
                                   TaskStatus.PAUSED_SCHEMA, "schema_breaker")
        self._check_risk_pause()
        if getattr(self, "read_only", False) and url not in READ_ONLY_URLS:
            raise RuntimeError("只读验证模式禁止此接口")
        count = getattr(self, "request_count", 0)
        limit = getattr(self, "max_requests", None)
        if limit is not None and count >= limit:
            status = TaskStatus.PARTIAL if getattr(self, "_last_task_counts", {}).get("succeeded") else TaskStatus.FAILED
            raise TaskInterruption("本轮请求预算已用完；已停止，不会自动继续", status, "request_budget_exhausted")
        self.request_count = count + 1

    def _record_transport_attempt(self, method, url, retry=False):
        if not hasattr(self, "metrics"):
            self.metrics = TaskMetrics()
        endpoint = METRIC_ENDPOINTS.get(urllib.parse.urlsplit(url).path, "other")
        self.metrics.increment("http_attempts")
        self.metrics.increment("http_" + method.lower() + "_attempts")
        self.metrics.increment("http_endpoint." + endpoint)
        if retry:
            self.metrics.increment("http_retries")

    def _note_schema_failure(self, uid, endpoint, validator):
        key = (str(endpoint), str(validator))
        seen = self._schema_streaks.setdefault(key, set())
        seen.add(str(uid))
        self.last_error_kind = ErrorKind.SCHEMA.value
        if len(seen) >= 3:
            self._schema_breaker_triggered = True
            self._task_status_override = TaskStatus.PAUSED_SCHEMA.value
            self._schema_breaker_key = key
            return True
        return False

    def _note_schema_success(self, endpoint, validator):
        self._schema_streaks.pop((str(endpoint), str(validator)), None)

    def save_cookies(self):
        uid = str(self.cookies.get("DedeUserID") or "")
        if uid:
            self.uid = uid
            save_json(account_file(uid, "cookies.json", data_root=self.data_root), self.cookies)
            save_json(os.path.join(self.data_root, "current_account.json"), {"uid": uid})
        else:
            save_json(os.path.join(self.data_root, "cookies.json"), self.cookies)

    def account_file(self, name):
        if self.uid:
            return account_file(self.uid, name, data_root=self.data_root)
        if name not in {
            "cookies.json", "followings.json", "analysis.json", "unfollow_state.json",
            "selected_unfollow.json", "bili_follow_report.xlsx", "unfollow_plan.xlsx",
            "whitelist.json", "followings_meta.json", "cancel_state.json", "risk_pause.json", "last_outputs.json",
        "activity.json", "activity_report.xlsx", "activity_recommendations.json",
        }:
            raise ValueError("非法账号数据文件名")
        return os.path.join(self.data_root, name)

    @timed_active("warmup")
    def warm_up(self):
        # 获取匿名 buvid3，降低部分接口触发 412 的概率
        self._before_request("https://www.bilibili.com/")
        try:
            self._record_transport_attempt("GET", "https://www.bilibili.com/")
            response = self.sess.get("https://www.bilibili.com/", timeout=10)
            if response.status_code in HTTP_PAUSE_STATUSES:
                kind = classify_http_status(response.status_code)
                self._record_risk_pause("预热请求收到认证/限流信号", response.status_code,
                                        error_kind=kind, source="http")
                raise RuntimeError("预热请求收到认证/风险信号，已暂停后续请求")
        except requests.RequestException:
            pass

    def get(self, url, params=None, referer=None, retries=4):
        self.last_error_kind = None
        headers = self.sess.headers.copy()
        if referer:
            headers["Referer"] = referer
        for attempt in range(retries):
            self._before_request(url)
            try:
                self._record_transport_attempt("GET", url, retry=attempt > 0)
                r = self.sess.get(url, params=params, headers=headers, timeout=20)
            except requests.RequestException:
                measured_sleep(2 * (attempt + 1), "get_retry")
                continue
            if not 200 <= r.status_code < 300:
                kind = classify_http_status(r.status_code)
                self.last_error_kind = kind.value
                self._record_risk_pause("接口 HTTP 异常", r.status_code,
                                        error_kind=kind, source="http")
                return failure_payload(-r.status_code if r.status_code in HTTP_PAUSE_STATUSES else -995,
                                       kind, "接口 HTTP 异常；本地已暂停后续请求",
                                       source="http", url=url, http_status=r.status_code)
            try:
                data = r.json()
            except Exception:
                self.last_error_kind = ErrorKind.SCHEMA.value
                self._record_risk_pause("接口响应不是有效 JSON", r.status_code,
                                        error_kind=ErrorKind.SCHEMA, source="schema")
                return failure_payload(-999, ErrorKind.SCHEMA, "接口响应不是有效 JSON；本地已暂停后续请求",
                                       source="schema", url=url, http_status=r.status_code)
            if not isinstance(data, dict) or not isinstance(data.get("code"), int) or isinstance(data.get("code"), bool):
                self.last_error_kind = ErrorKind.SCHEMA.value
                self._record_risk_pause("接口 JSON 结构无效", error_kind=ErrorKind.SCHEMA, source="schema")
                return failure_payload(-999, ErrorKind.SCHEMA, "接口 JSON 结构无效；本地已暂停后续请求",
                                       source="schema", url=url, http_status=r.status_code)
            if data.get("code") != 0:
                kind = classify_api_code(data.get("code"))
                self.last_error_kind = kind.value
                data.setdefault("error_kind", kind.value)
                data.setdefault("error_source", "api")
                data.setdefault("endpoint", failure_payload(0, kind, "", source="api", url=url)["endpoint"])
                if kind in (ErrorKind.RISK, ErrorKind.AUTH):
                    self._record_risk_pause("接口返回已识别的认证/风险代码", error_kind=kind,
                                            api_code=data.get("code"), source="api")
                    print("  接口返回认证/风险信号，已暂停后续请求。", file=sys.stderr)
            return data
        self.last_error_kind = ErrorKind.TRANSPORT.value
        return failure_payload(-997, ErrorKind.TRANSPORT, f"传输失败，已尝试 {retries} 次",
                               source="transport", url=url)

    def post(self, url, data=None, referer=None, retries=1):
        self.last_error_kind = None
        if getattr(self, "read_only", False):
            raise RuntimeError("只读验证模式禁止所有 POST 和取关操作")
        headers = self.sess.headers.copy()
        headers["Origin"] = "https://space.bilibili.com"
        headers["Content-Type"] = "application/x-www-form-urlencoded"
        if referer:
            headers["Referer"] = referer
        for attempt in range(retries):
            self._before_request(url)
            try:
                self._record_transport_attempt("POST", url, retry=attempt > 0)
                r = self.sess.post(url, data=data, headers=headers, timeout=20)
            except requests.RequestException:
                self.last_error_kind = ErrorKind.TRANSPORT.value
                return failure_payload(-998, ErrorKind.TRANSPORT, "请求结果未知；为避免重复提交，未自动重试",
                                       source="transport", url=url)
            if not 200 <= r.status_code < 300:
                kind = classify_http_status(r.status_code)
                self.last_error_kind = kind.value
                self._record_risk_pause("修改请求 HTTP 异常，结果无法确认", r.status_code,
                                        error_kind=kind, source="http")
                return failure_payload(-998, kind, "HTTP 异常，修改结果无法确认；未重试",
                                       source="http", url=url, http_status=r.status_code)
            try:
                resp = r.json()
            except Exception:
                self.last_error_kind = ErrorKind.SCHEMA.value
                self._record_risk_pause("修改响应无法解析，结果未知", r.status_code,
                                        error_kind=ErrorKind.SCHEMA, source="schema")
                return failure_payload(-998, ErrorKind.SCHEMA, "请求结果未知；服务器未返回可确认响应",
                                       source="schema", url=url, http_status=r.status_code)
            if not isinstance(resp, dict) or not isinstance(resp.get("code"), int) or isinstance(resp.get("code"), bool):
                self.last_error_kind = ErrorKind.SCHEMA.value
                self._record_risk_pause("修改响应 JSON 结构无效，结果未知",
                                        error_kind=ErrorKind.SCHEMA, source="schema")
                return failure_payload(-998, ErrorKind.SCHEMA, "修改响应无法确认；未重试",
                                       source="schema", url=url)
            if resp.get("code") != 0:
                kind = classify_api_code(resp.get("code"))
                self.last_error_kind = kind.value
                resp.setdefault("error_kind", kind.value)
                resp.setdefault("error_source", "api")
                if kind in (ErrorKind.RISK, ErrorKind.AUTH):
                    self._record_risk_pause("修改接口返回已识别的认证/风险代码",
                                            error_kind=kind, api_code=resp.get("code"), source="api")
                    print("  修改接口返回认证/风险信号，已暂停后续请求。", file=sys.stderr)
            return resp
        return failure_payload(-997, ErrorKind.TRANSPORT, "修改请求结果未知；未自动重试",
                               source="transport", url=url)

    def login_qr(self):
        os.makedirs(self.data_root, exist_ok=True)
        d = self.get("https://passport.bilibili.com/x/passport-login/web/qrcode/generate",
                     referer="https://passport.bilibili.com/")
        if d.get("code") != 0 or not d.get("data"):
            print("生成登录二维码失败：", d.get("message"), file=sys.stderr)
            return False
        qr_url = d["data"]["url"]
        qrcode_key = d["data"]["qrcode_key"]
        try:
            import qrcode

            qr = qrcode.QRCode(border=2, box_size=10)
            qr.add_data(qr_url)
            qr.make(fit=True)
            img = qr.make_image()
            qr_path = os.path.join(self.data_root, "login_qr.png")
            os.makedirs(self.data_root, exist_ok=True)
            img.save(qr_path)
            print(f"二维码图片已保存：{qr_path}")
        except Exception:
            pass
        print("请用手机 B站 App 扫码登录。如果二维码图片显示不清，也可以在浏览器打开下面的链接再扫：")
        print(qr_url)
        print("等待扫码……")
        while True:
            self._check_cancelled()
            measured_sleep(2, "login_poll")
            p = self.get("https://passport.bilibili.com/x/passport-login/web/qrcode/poll",
                         {"qrcode_key": qrcode_key},
                         referer="https://passport.bilibili.com/")
            if p.get("code") != 0 or not isinstance(p.get("data"), dict):
                print("登录轮询失败，已停止：", p.get("message"), file=sys.stderr)
                return False
            code = p["data"].get("code")
            if code == 0:
                return self._save_login_from_cross_domain(p["data"].get("url"))
            if code == 86038:
                print("二维码已失效，请重新运行 login。", file=sys.stderr)
                return False
            if code == 86090:
                print("已扫码，请在手机上确认登录……")
            elif code == 86101:
                print("等待扫码……")

    def _save_login_from_cross_domain(self, url):
        keys = ("SESSDATA", "bili_jct", "DedeUserID", "DedeUserID__ckMd5")
        # Callback values belong to this QR scan. Never mix them with a previous
        # account's jar, and decode the URL query exactly once (cookies are opaque).
        query = urllib.parse.parse_qs(urllib.parse.urlsplit(url or "").query)
        if any(key in query for key in keys):
            cookies = {key: query[key][0] for key in keys if query.get(key)}
        else:
            cookies = {}
            for key in keys:
                values = {cookie.value for cookie in self.sess.cookies
                          if cookie.name == key and (cookie.domain.lstrip(".") == "bilibili.com"
                                                    or cookie.domain.endswith(".bilibili.com"))}
                if len(values) > 1:
                    print("登录凭证存在冲突，已停止。", file=sys.stderr)
                    return False
                if values:
                    cookies[key] = values.pop()
        if not all(cookies.get(key) for key in ("SESSDATA", "bili_jct", "DedeUserID")):
            print("登录凭证不完整，请重试。", file=sys.stderr)
            return False
        try:
            expected_uid = canonical_uid(cookies["DedeUserID"])
        except PolicyError:
            print("登录返回的账号标识无效。", file=sys.stderr)
            return False
        old_uid, old_cookies = self.uid, self.cookies
        old_jar = self.sess.cookies.copy()
        self.uid = expected_uid
        self.cookies = cookies
        self.sess.cookies.clear()
        self._apply_cookies(cookies)
        try:
            mid = self.nav_mid()
            verified = canonical_uid(mid) if mid else ""
        except Exception:
            self.uid, self.cookies = old_uid, old_cookies
            self.sess.cookies = old_jar
            raise
        if verified != expected_uid:
            self.uid, self.cookies = old_uid, old_cookies
            self.sess.cookies = old_jar
            print("扫码后的登录校验失败或账号不匹配；未保存新凭证。", file=sys.stderr)
            return False
        self.save_cookies()
        print(f"登录校验成功，当前 UID：{verified}")
        return True

    def nav_mid(self):
        d = self.get("https://api.bilibili.com/x/web-interface/nav")
        data = d.get("data")
        if d.get("code") == 0 and isinstance(data, dict) and data.get("isLogin") is True:
            return data.get("mid") or ""
        return ""

    def _wbi_keys(self):
        if self.wbi_cache and now_ts() - self.wbi_cache_time < 3600:
            return self.wbi_cache
        d = self.get("https://api.bilibili.com/x/web-interface/nav")
        data = d.get("data")
        if d.get("code") != 0 or not isinstance(data, dict) or not isinstance(data.get("wbi_img"), dict):
            raise RuntimeError("WBI 签名认证或数据失败；已停止请求")
        wbi = data["wbi_img"]
        img_url = wbi.get("img_url")
        sub_url = wbi.get("sub_url")
        img = img_url.rsplit("/", 1)[-1].split(".")[0] if isinstance(img_url, str) else ""
        sub = sub_url.rsplit("/", 1)[-1].split(".")[0] if isinstance(sub_url, str) else ""
        if img and sub and len(img + sub) >= 64:
            self.wbi_cache = (img, sub)
            self.wbi_cache_time = now_ts()
            return self.wbi_cache
        raise RuntimeError("WBI 签名密钥缺失或格式无效；已停止请求")

    def wbi_sign(self, params):
        mixin_tab = [46, 47, 18, 2, 53, 8, 23, 32, 15, 50, 10, 31, 58, 3, 45, 35,
                     27, 43, 5, 49, 33, 9, 42, 19, 29, 28, 14, 39, 12, 38, 41, 13,
                     37, 48, 7, 16, 24, 55, 40, 61, 26, 17, 0, 1, 60, 51, 30, 4,
                     22, 25, 54, 21, 56, 59, 6, 63, 57, 62, 11, 36, 20, 34, 44, 52]
        img, sub = self._wbi_keys()
        mixin_key = "".join((img + sub)[i] for i in mixin_tab)[:32]
        clean = {k: "".join(ch for ch in str(v) if ch not in "!'()*") for k, v in params.items()}
        clean["wts"] = now_ts()
        clean = dict(sorted(clean.items()))
        query = urllib.parse.urlencode(clean)
        clean["w_rid"] = hashlib.md5((query + mixin_key).encode()).hexdigest()
        return clean

    @timed_active("paging")
    def fetch_followings(self, uid, delay=0.8, start_page=1, max_pages=None):
        validate_paging_delay(delay)
        if start_page != 1:
            raise RuntimeError("从非第一页开始的结果不构成完整关注列表；未覆盖本地快照")
        items = []
        page = start_page
        expected_total = None
        seen = set()
        while True:
            params = {"vmid": uid, "pn": page, "ps": 50, "order": "desc",
                      "order_type": "attention", "jsonp": "jsonp"}
            d = self.get("https://api.bilibili.com/x/relation/followings", params,
                         referer=f"https://space.bilibili.com/{uid}/fans/follow")
            if d.get("code") != 0:
                raise RuntimeError(f"拉取关注列表失败（第 {page} 页）：{d.get('message')}")
            data = d.get("data") or {}
            lst = data.get("list") or []
            total = data.get("total")
            if not isinstance(total, int) or isinstance(total, bool) or total < 0 or not isinstance(lst, list):
                raise RuntimeError(f"关注列表分页数据无效（第 {page} 页）；未覆盖本地快照")
            if expected_total is None:
                expected_total = total
            elif total != expected_total:
                raise RuntimeError("拉取期间关注总数发生变化；未覆盖本地快照，请稍后重试")
            if any(not isinstance(item, dict) or not item.get("mid") for item in lst):
                raise RuntimeError(f"关注列表包含无效记录（第 {page} 页）；未覆盖本地快照")
            page_mids = [canonical_uid(item.get("mid")) for item in lst]
            if any(mid in seen for mid in page_mids) or len(page_mids) != len(set(page_mids)):
                raise RuntimeError(f"关注列表分页出现重复 UID（第 {page} 页）；未覆盖本地快照")
            seen.update(page_mids)
            items.extend(lst)
            print(f"已拉取 {len(items)}/{total}")
            emit_progress("fetch", len(items), total)
            if total == 0 and not lst:
                break
            if len(items) == total:
                break
            if not lst or len(items) > total:
                raise RuntimeError(f"关注列表提前结束或超出服务器总数（第 {page} 页）；未覆盖本地快照")
            if max_pages and page - start_page + 1 >= max_pages:
                raise RuntimeError("本次仅拉取了部分关注页；未覆盖本地快照")
            page += 1
            measured_sleep(delay + random.random() * 0.7, "paging")
        return items

    @timed_active("card")
    def get_card(self, mid):
        d = self.get("https://api.bilibili.com/x/web-interface/card", {"mid": mid},
                     referer=f"https://space.bilibili.com/{mid}/video")
        if d.get("code") == -404:
            return None, False, (-404, d.get("message"))
        payload = d.get("data")
        card = payload.get("card") if isinstance(payload, dict) else None
        card = card or {}
        error = None if d.get("code") == 0 and card else (d.get("code"), d.get("message"))
        if d.get("code") == 0:
            if error:
                self._note_schema_failure(mid, "card", "card_object")
            else:
                self._note_schema_success("card", "card_object")
        return card, False, error

    @timed_by_args(lambda self, mid, order, ps: "latest_post" if order == "pubdate" else "hot_videos")
    def get_videos(self, mid, order, ps):
        params = self.wbi_sign({"mid": mid, "ps": ps, "pn": 1, "order": order})
        d = self.get("https://api.bilibili.com/x/space/wbi/arc/search", params,
                     referer=f"https://space.bilibili.com/{mid}/video")
        if d.get("code") != 0:
            return None, d.get("code"), d.get("message"), 0
        data = d.get("data")
        listing = data.get("list") if isinstance(data, dict) else None
        page = data.get("page") if isinstance(data, dict) else None
        vlist = listing.get("vlist") if isinstance(listing, dict) else None
        total = page.get("count") if isinstance(page, dict) else None
        if (not isinstance(vlist, list) or not isinstance(total, int) or isinstance(total, bool)
                or total < 0 or len(vlist) > total or (not vlist and total > 0)):
            self._note_schema_failure(mid, "videos", order)
            return None, -996, "投稿数据结构或条数无效，不能当作无投稿", 0
        if any(not isinstance(video, dict) for video in vlist):
            self._note_schema_failure(mid, "videos", order)
            return None, -996, "投稿条目结构无效", 0
        if order == "pubdate" and any(not isinstance(video.get("created"), int)
                                     or isinstance(video.get("created"), bool)
                                     or video["created"] <= 0 for video in vlist):
            self._note_schema_failure(mid, "videos", order)
            return None, -996, "最新投稿时间无法确认", 0
        self._note_schema_success("videos", order)
        out = []
        for v in vlist:
            out.append({
                "title": v.get("title", ""),
                "play": v.get("play", 0),
                "tname": v.get("tname") or "",
                "typeid": v.get("typeid", 0),
                "created": v.get("created"),
                "bvid": v.get("bvid", ""),
            })
        return out, 0, "", total

    @timed_active("dynamics")
    def get_latest_dynamic(self, mid):
        d = self.get("https://api.bilibili.com/x/polymer/web-dynamic/v1/feed/space",
                     {"host_mid": mid, "timezone_offset": -480, "features": "itemOpusStyle"},
                     referer=f"https://space.bilibili.com/{mid}/dynamic")
        if d.get("code") != 0:
            return None, d.get("code"), d.get("message")
        data = d.get("data")
        items = data.get("items") if isinstance(data, dict) else None
        if not isinstance(items, list):
            self._note_schema_failure(mid, "dynamic", "dynamic_items_and_time")
            return None, -996, "动态响应缺少明确的列表，不能当作无动态"
        if not items:
            if data.get("has_more") in (False, 0):
                self._note_schema_success("dynamic", "dynamic_items_and_time")
                return None, 0, ""
            self._note_schema_failure(mid, "dynamic", "dynamic_items_and_time")
            return None, -996, "动态列表为空但完整性不明"
        dated = []
        for item in items:
            if not isinstance(item, dict) or not isinstance(item.get("modules"), dict):
                self._note_schema_failure(mid, "dynamic", "dynamic_items_and_time")
                return None, -996, "动态条目结构无效"
            modules = item["modules"]
            author = modules.get("module_author")
            pub_ts = author.get("pub_ts") if isinstance(author, dict) else None
            # The live endpoint also returns Unix seconds as decimal strings.
            # Normalize that representation only; unknown/zero/fractional times
            # remain errors and must never be interpreted as absent activity.
            if isinstance(pub_ts, str) and re.fullmatch(r"[0-9]{1,16}", pub_ts):
                pub_ts = int(pub_ts)
            if not isinstance(pub_ts, int) or isinstance(pub_ts, bool) or pub_ts <= 0:
                self._note_schema_failure(mid, "dynamic", "dynamic_items_and_time")
                return None, -996, "动态发布时间无法确认，保留待复核"
            dated.append((pub_ts, modules))
        # A pinned old item may be first. The newest visible timestamp wins.
        pub_ts, modules = max(dated, key=lambda value: value[0])
        dynamic = modules.get("module_dynamic") or {}
        if not isinstance(dynamic, dict):
            self._note_schema_failure(mid, "dynamic", "dynamic_items_and_time")
            return None, -996, "动态正文结构无法确认"
        major = dynamic.get("major") or {}
        if not isinstance(major, dict):
            self._note_schema_failure(mid, "dynamic", "dynamic_items_and_time")
            return None, -996, "动态正文结构无法确认"
        typ = major.get("type", "DYNAMIC")
        text = ""
        if typ == "MAJOR_TYPE_ARCHIVE":
            text = (major.get("archive") or {}).get("title") or ""
        elif typ == "MAJOR_TYPE_OPUS":
            opus = major.get("opus") or {}
            title = opus.get("title") or ""
            summary = opus.get("summary") or {}
            text = title or (summary.get("text") if isinstance(summary, dict) else "")
        if not text:
            desc = dynamic.get("desc") or {}
            text = (desc.get("text") if isinstance(desc, dict) else desc) or ""
        self._note_schema_success("dynamic", "dynamic_items_and_time")
        return pub_ts, typ, str(text or "").strip()[:80]

    def unfollow(self, mid):
        csrf = self.cookies.get("bili_jct", "")
        data = {"fid": mid, "act": 2, "re_src": 11, "jsonp": "jsonp", "csrf": csrf}
        return self.post("https://api.bilibili.com/x/relation/modify", data,
                         referer=f"https://space.bilibili.com/{mid}/video")


class LocalDataContext:
    """Account-scoped local file view; deliberately does not load credentials or create a Session."""

    def __init__(self, data_root=None, *, context=None):
        self.task_context = context
        self.data_root = os.path.abspath(context.data_root if context else (data_root or DATA_DIR))
        self.allow_legacy_cookie_lookup = False
        self.uid = context.account_uid if context else current_uid(self.data_root, allow_legacy_cookie=False)
        self.read_only = True
        self.cancel_event = context.cancel_event if context and context.cancel_event is not None else threading.Event()
        self.metrics = TaskMetrics()

    def account_file(self, name):
        if self.uid:
            return account_file(self.uid, name, data_root=self.data_root)
        allowed = {
            "cookies.json", "followings.json", "analysis.json", "unfollow_state.json",
            "selected_unfollow.json", "bili_follow_report.xlsx", "unfollow_plan.xlsx",
            "whitelist.json", "followings_meta.json", "cancel_state.json", "risk_pause.json", "last_outputs.json",
        "activity.json", "activity_report.xlsx", "activity_recommendations.json",
        }
        if name not in allowed:
            raise ValueError("非法账号数据文件名")
        return os.path.join(self.data_root, name)


def command_requires_network(args):
    if args.cmd in {"login", "fetch", "analyze", "activity", "incremental-sync", "run"}:
        return True
    if args.cmd in {"unfollow", "unfollow-cancelled"}:
        return bool(getattr(args, "execute", False))
    return False


def make_task_context(args, *, task_id=None, cancel_event=None):
    configured_budget = getattr(args, "max_requests", None)
    if configured_budget is None:
        value = os.environ.get("BILI_FOLLOW_MAX_REQUESTS")
        configured_budget = int(value) if value else None
    return TaskContext(
        task_id=task_id or new_task_id(),
        account_uid=current_uid(DATA_DIR, allow_legacy_cookie=command_requires_network(args)),
        data_root=os.path.abspath(DATA_DIR),
        read_only=bool(getattr(args, "read_only", False) or os.environ.get("BILI_FOLLOW_READ_ONLY") == "1"),
        max_requests=configured_budget,
        cancel_event=cancel_event,
        coordination_dir=os.path.abspath(COORDINATION_DIR),
    )


def client_for_command(args, *, task_id=None, cancel_event=None, context=None):
    if not command_requires_network(args):
        return LocalDataContext(DATA_DIR, context=context)
    context = context or make_task_context(args, task_id=task_id, cancel_event=cancel_event)
    return BiliClient(context=context, coordination_dir=COORDINATION_DIR)


def ensure_login(client):
    client.warm_up()
    mid = client.nav_mid()
    if not mid:
        print("尚未登录，请先运行：python bili_follow_manager.py login", file=sys.stderr)
        kind = getattr(client, "last_error_kind", None)
        status = (TaskStatus.PAUSED_RISK if kind in ("risk", "auth") else
                  TaskStatus.PAUSED_SCHEMA if kind == "schema" else TaskStatus.FAILED)
        raise TaskInterruption("登录未通过校验；任务已停止", status, kind or "login_not_verified")
    verified = canonical_uid(mid)
    local = str(getattr(client, "uid", "") or "")
    if local and canonical_uid(local) != verified:
        raise RuntimeError("当前登录账号与选中的本地账号不一致，已停止操作")
    client.uid = verified
    return verified


@timed_active("login")
def cmd_login(client, args):
    return client.login_qr()


def cmd_logout(client, args):
    root = os.path.abspath(getattr(client, "data_root", DATA_DIR))
    save_json(os.path.join(root, "current_account.json"), {"uid": ""})
    if hasattr(client, "cookies"):
        client.cookies = {}
    client.uid = ""
    session = getattr(client, "sess", None)
    if session is not None:
        session.cookies.clear()
    print("已退出当前账号选择。此数据目录中的本地凭证、分析、报告、白名单和暂停记录均保留；不会调用B站注销接口。")


def cmd_clear_credentials(client, args):
    if not getattr(args, "confirm", False):
        raise ValueError("清除本地凭证需要显式指定 --confirm；未删除任何文件")
    uid = canonical_uid(getattr(args, "account_uid", None))
    root = os.path.abspath(getattr(client, "data_root", DATA_DIR))
    paths = []
    account_cookie = os.path.join(root, "accounts", uid, "cookies.json")
    if os.path.exists(account_cookie):
        cookies = read_json_strict(account_cookie, strict=True)
        if not isinstance(cookies, dict) or not cookies.get("DedeUserID") \
                or canonical_uid(cookies["DedeUserID"]) != uid:
            raise DataFileError("账号目录中的凭证无法证明属于指定 UID；未删除")
        paths.append(account_cookie)
    legacy_cookie = os.path.join(root, "cookies.json")
    if os.path.exists(legacy_cookie):
        cookies = read_json_strict(legacy_cookie, strict=True)
        if not isinstance(cookies, dict) or not cookies.get("DedeUserID"):
            raise DataFileError("旧凭证文件无法确认账号归属；未删除")
        if canonical_uid(cookies["DedeUserID"]) == uid:
            paths.append(legacy_cookie)
    current_path = os.path.join(root, "current_account.json")
    current = read_json_strict(current_path, default={}, strict=True)
    if not isinstance(current, dict):
        raise DataFileError("当前账号文件格式无效；未删除凭证")
    current_uid_value = canonical_uid(current["uid"]) if current.get("uid") else ""
    for path in paths:
        os.remove(path)
    if current_uid_value == uid:
        save_json(current_path, {"uid": ""})
    if canonical_uid(getattr(client, "uid", "") or uid) == uid:
        if hasattr(client, "cookies"):
            client.cookies = {}
        session = getattr(client, "sess", None)
        if session is not None:
            session.cookies.clear()
        client.uid = ""
    print(f"已清除数据目录中明确属于 UID {uid} 的本地凭证（{len(paths)} 个文件）。未扫描其它数据目录，也未调用B站注销接口。")


def cmd_fetch(client, args):
    validate_paging_delay(args.delay)
    uid = ensure_login(client)
    items = client.fetch_followings(uid, delay=args.delay, start_page=args.start, max_pages=args.max_pages)
    meta = save_followings_snapshot(client, items)
    path = client.account_file("followings.json")
    print(f"已保存完整关注列表：{len(items)} 人（{meta['fetched_at']}）→ {path}")


def cmd_whitelist(args):
    try:
        with task_lock(DATA_DIR):
            _cmd_whitelist_locked(args)
    except TaskLockError as exc:
        print(str(exc), file=sys.stderr)
        raise SystemExit(3)


def _cmd_whitelist_locked(args):
    try:
        uid = canonical_uid(args.account_uid)
        target = canonical_uid(args.uid) if getattr(args, "uid", None) is not None else None
        path = account_file(uid, "whitelist.json")
        users = load_whitelist(path)
        if args.whitelist_action == "list":
            if not users:
                print("白名单为空。")
            for mid, entry in sorted(users.items()):
                print(f"{mid}\t{entry.get('name') or '（未命名）'}\t{entry.get('note') or ''}")
            print(f"共 {len(users)} 人（账号 UID {uid}）")
            return
        if args.whitelist_action == "add":
            previous = users.get(target, {})
            users[target] = {
                "name": args.name or previous.get("name", ""),
                "note": args.note or previous.get("note", ""),
                "added_at": previous.get("added_at") or now_ts(),
            }
            save_whitelist(path, users)
            print(f"已将 UID {target} 加入账号 {uid} 的白名单。")
            return
        if args.whitelist_action == "remove":
            if users.pop(target, None) is None:
                print(f"UID {target} 不在白名单中。")
            else:
                save_whitelist(path, users)
                print(f"已将 UID {target} 从账号 {uid} 的白名单中移除；不会自动加入取关选择。")
            return
    except (PolicyError, DataFileError, OSError) as exc:
        print(f"白名单操作失败：{exc}", file=sys.stderr)
        raise SystemExit(2)


def cmd_resume_risk(args):
    try:
        with task_lock(DATA_DIR):
            paths = [os.path.join(DATA_DIR, "risk_pause.json")]
            paths.append(os.path.join(COORDINATION_DIR, "risks", "unbound.json"))
            if getattr(args, "account_uid", None):
                uid = canonical_uid(args.account_uid)
                paths.append(account_file(uid, "risk_pause.json"))
                paths.append(os.path.join(COORDINATION_DIR, "risks", f"{uid}.json"))
            cleared = 0
            for path in paths:
                if os.path.exists(path):
                    os.remove(path)
                    cleared += 1
            print(f"已离线清除 {cleared} 个暂停标记；不会自动发起网络请求。")
    except (PolicyError, OSError, TaskLockError) as exc:
        print(f"恢复失败：{exc}", file=sys.stderr)
        raise SystemExit(2)


def analyze_one(client, item, no_dynamic=False, top_n=10, activity_cache=None):
    def jitter():
        measured_sleep(0.6 + random.random() * 0.7, "api_spacing")

    mid = str(item.get("mid"))
    rec = {
        "mid": mid,
        "uname": item.get("uname", ""),
        "sign": item.get("sign", ""),
        "face": item.get("face", ""),
        "mtime": item.get("mtime", 0),
        "special": item.get("special", 0),
        "attribute": item.get("attribute", 0),
        "status": "ok",
        "done": True,
        "activity_state": {"video": "not_requested", "dynamic": "not_requested"},
        "activity_schema": 2,
    }
    card, cancelled, card_error = client.get_card(mid)
    jitter()
    # Names are user-editable and cannot prove account cancellation.
    if card_error or not card:
        rec["status"] = "error"
        rec["error"] = f"用户卡片获取失败 code={card_error[0] if card_error else 'unknown'}"
        if card_error:
            rec["api_error_code"] = card_error[0]
            error_kind = getattr(client, "last_error_kind", None)
            if error_kind:
                rec["error_kind"] = error_kind
        return rec
    rec["uname"] = card.get("name") or rec["uname"]
    rec["fans"] = card.get("fans", 0)
    rec["level"] = card.get("level", 0)
    official = card.get("official") or {}
    rec["official"] = official.get("title") or ""

    top, code, msg, video_total = client.get_videos(mid, "click", top_n)
    jitter()
    if code != 0:
        rec["status"] = "error"
        rec["error"] = f"视频列表获取失败 code={code} {msg}"
        rec["api_error_code"] = code
        error_kind = getattr(client, "last_error_kind", None)
        if error_kind:
            rec["error_kind"] = error_kind
        return rec
    rec["top_videos"] = top or []
    rec["video_total"] = video_total
    cached = activity_analysis.reusable_record(activity_cache)
    if cached and cached.get('mid') != mid:
        cached = None
    if cached and cached['activity_state'].get('video') in activity_analysis.KNOWN:
        ts = cached.get('latest_video_ts')
        latest = [{'created': ts, 'title': cached.get('latest_video_title') or ''}] if ts else []
        code, msg = 0, ''
    else:
        latest, code, msg, _ = client.get_videos(mid, "pubdate", 1)
        jitter()
    if code == 0 and latest:
        rec["latest_video_ts"] = to_int(latest[0].get("created"))
        rec["latest_video_title"] = latest[0].get("title") or ""
        rec["activity_state"]["video"] = "ok"
    elif code == 0:
        rec["latest_video_ts"] = None
        rec["latest_video_title"] = ""
        rec["activity_state"]["video"] = "empty"
    else:
        rec["latest_video_ts"] = None
        rec["latest_video_title"] = ""
        rec["activity_state"]["video"] = "error"
        rec["api_error_code"] = code
        rec["status"] = "error"
        rec["done"] = False
        rec["error"] = f"最新投稿获取失败 code={code}；本用户停止后续查询"
        error_kind = getattr(client, "last_error_kind", None)
        if error_kind:
            rec["error_kind"] = error_kind
        return rec

    rec["latest_dynamic_ts"] = None
    rec["latest_dynamic_type"] = None
    rec["latest_dynamic_text"] = ""
    if not no_dynamic:
        if cached and cached['activity_state'].get('dynamic') in activity_analysis.KNOWN:
            dyn_ts = cached.get('latest_dynamic_ts')
            dyn_type = cached.get('latest_dynamic_type') if dyn_ts else 0
            dyn_text = cached.get('latest_dynamic_text') or ''
        else:
            dyn_ts, dyn_type, dyn_text = client.get_latest_dynamic(mid)
            jitter()
        if dyn_ts:
            rec["latest_dynamic_ts"] = to_int(dyn_ts)
            rec["latest_dynamic_type"] = dyn_type
            rec["latest_dynamic_text"] = dyn_text
            rec["activity_state"]["dynamic"] = "ok"
        elif dyn_type == 0:
            rec["activity_state"]["dynamic"] = "empty"
        else:
            rec["activity_state"]["dynamic"] = "error"
            rec["api_error_code"] = dyn_type
            rec["error"] = f"动态获取或解析失败 code={dyn_type}：{str(dyn_text or '原因未提供')[:200]}"
            error_kind = getattr(client, "last_error_kind", None)
            if error_kind:
                rec["error_kind"] = error_kind

    candidates = [ts for ts in (rec.get("latest_dynamic_ts"), rec.get("latest_video_ts")) if ts]
    rec["latest_post_ts"] = max(candidates) if candidates else None
    rec["category"], rec["category_detail"] = classify_videos(rec.get("top_videos") or [])
    rec["fans"] = int(rec.get("fans") or 0)
    if rec["activity_state"]["video"] == "error" or rec["activity_state"]["dynamic"] == "error":
        rec["status"] = "error"
        rec["done"] = False
        rec["error"] = rec.get("error") or "活动数据接口未能完整确认；保留已成功字段，等待续传"
    elif not no_dynamic:
        rec["activity_checked_at"] = cached['activity_checked_at'] if cached else now_ts()
    rec['analysis_scope'] = 'detail'
    rec['content_checked_at'] = now_ts()
    return rec


def has_enough_videos(record, top_n):
    if not isinstance(record, dict):
        return False
    videos = record.get("top_videos")
    have = len(videos) if isinstance(videos, list) else 0
    total = record.get("video_total")
    try:
        total = int(total) if total is not None else None
    except (TypeError, ValueError, OverflowError):
        total = None
    if total is not None and total < 0:
        total = None
    return have >= min(top_n, total) if total is not None else have >= top_n


def load_analysis_inputs(client):
    follows = read_json_strict(client.account_file("followings.json"), default=[], strict=True)
    analysis = read_json_strict(client.account_file("analysis.json"), default={}, strict=True)
    if not isinstance(follows, list) or not isinstance(analysis, dict):
        raise DataFileError("关注/分析文件格式无效；原文件保留")
    relationship_map(follows)
    normalized = {}
    for raw_uid, record in analysis.items():
        try:
            uid = canonical_uid(raw_uid)
        except PolicyError as exc:
            raise DataFileError("分析文件包含无效 UID；原文件保留") from exc
        if (uid in normalized or not isinstance(record, dict)
                or ("top_videos" in record and not isinstance(record["top_videos"], list))
                or ("activity_state" in record and not isinstance(record["activity_state"], dict))):
            raise DataFileError("分析文件条目无效或重复；原文件保留")
        normalized[uid] = record
    return follows, normalized


def start_task_counts(client, total, skipped=0, *, stage="analyze"):
    client._last_task_counts = {"total": int(total), "attempted": 0, "succeeded": 0,
                                "failed": 0, "skipped": int(skipped)}
    client._progress_stage = stage
    client._progress_total = max(0, int(total) - int(skipped))
    emit_progress(stage, 0, client._progress_total, skipped=skipped)
    return client._last_task_counts


def progress_after_commit(client):
    counts = client._last_task_counts
    emit_progress(client._progress_stage, counts["succeeded"] + counts["failed"], client._progress_total,
                  attempted=counts["attempted"], skipped=counts["skipped"])


def analyze_and_commit(client, item, analysis, *, no_dynamic=False, top_n=10, activity_cache=None):
    """Count an attempt and durably save its result before reporting completion."""
    counts = client._last_task_counts
    counts["attempted"] += 1
    try:
        cache_args = {'activity_cache': activity_cache} if activity_cache is not None else {}
        record = analyze_one(client, item, no_dynamic=no_dynamic, top_n=top_n, **cache_args)
        record["done"] = record.get("status") != "error"
        record["updated"] = now_ts()
        analysis[canonical_uid(item["mid"])] = record
        save_json(client.account_file("analysis.json"), analysis)
    except BaseException:
        counts["failed"] += 1
        raise
    counts["failed" if record.get("status") == "error" else "succeeded"] += 1
    progress_after_commit(client)
    record_requires_stop(client, record)
    return record


def record_requires_stop(client, record=None):
    if record and record.get("status") == "error":
        code = record.get("api_error_code")
        kind = record.get("error_kind") or classify_api_code(code).value
        if kind in ("risk", "auth"):
            client.last_error_kind = kind
            client._task_status_override = TaskStatus.PAUSED_RISK.value
        elif code in (-995, -999):
            client._task_status_override = TaskStatus.PAUSED_SCHEMA.value if code == -999 else TaskStatus.FAILED.value
    if getattr(client, "_schema_breaker_triggered", False):
        client._task_status_override = TaskStatus.PAUSED_SCHEMA.value
    return getattr(client, "_task_status_override", None) in {
        TaskStatus.PAUSED_RISK.value, TaskStatus.PAUSED_SCHEMA.value, TaskStatus.FAILED.value,
        TaskStatus.CANCELLED.value,
    }


def analysis_needs_work(record, args):
    if not (args.only_new and isinstance(record, dict) and record.get("done") and record.get("status") == "ok"):
        return True
    state = record.get("activity_state")
    scope_complete = not isinstance(state, dict) or (
        state.get("video") in ("ok", "empty")
        and (args.no_dynamic or state.get("dynamic") in ("ok", "empty")))
    return not (has_enough_videos(record, args.top_n) and scope_complete)


@timed_active("analysis")
def cmd_analyze(client, args):
    delay_low, delay_high = validate_task_delays("analyze", args.delay_min, args.delay_max)
    follows, analysis = load_analysis_inputs(client)
    if not follows:
        print("关注列表为空，请先运行 fetch。", file=sys.stderr)
        sys.exit(1)
    follows = activity_analysis.selected_followings(follows, getattr(args, 'uids', None))
    activity_cache = activity_analysis.load_activity(client) if getattr(args, 'use_activity_cache', False) else {}
    start = args.start
    limit = args.limit if args.limit else (len(follows) - start)
    segment = follows[start:start + limit]
    todo = [item for item in segment if analysis_needs_work(analysis.get(str(item["mid"])), args)]
    skipped = len(segment) - len(todo)
    print(f"本轮待分析 {len(todo)} 人；续传跳过 {skipped} 人（范围从第 {start} 个开始）")
    counts = start_task_counts(client, len(segment), skipped=skipped)
    for i, item in enumerate(todo):
        client._check_cancelled()
        mid = str(item.get("mid"))
        print(f"[{i + 1}/{len(todo)}] 分析 {item.get('uname') or mid}")
        cache_args = {'activity_cache': activity_cache.get(str(item['mid']))} if getattr(args, 'use_activity_cache', False) else {}
        rec = analyze_and_commit(client, item, analysis, no_dynamic=args.no_dynamic, top_n=args.top_n, **cache_args)
        # analyze_and_commit saved this item and its counts before any wait.
        status = rec.get("status")
        if status == "error":
            print("  错误：", rec.get("error"))
        elif status == "cancelled":
            print("  历史注销标记（待复核）")
        else:
            print(f"  分类 {rec.get('category')}，粉丝 {rec.get('fans')}")
            if rec.get("latest_video_title"):
                print(f"    最新视频：{rec.get('latest_video_title')}")
            if rec.get("latest_dynamic_ts"):
                dyn_label = rec.get("latest_dynamic_text") or rec.get("latest_dynamic_type") or "动态"
                print(f"    最新动态：{dyn_label}")
        if record_requires_stop(client, rec):
            print("任务已因风险、结构或请求异常暂停，不再请求后续用户。")
            break
        lo, hi = delay_low, delay_high
        measured_sleep(lo + random.random() * max(0.0, hi - lo), "analysis_spacing")
    save_json(client.account_file("analysis.json"), analysis)
    counts["skipped"] = max(skipped, len(segment) - counts["attempted"])
    result = task_result_for("analyze", client=client)
    print(f"分析阶段 {result.status.value}，结果保存在 {client.account_file('analysis.json')}")
    return result


def load_policy_context(client, strict=True):
    follow_path = client.account_file("followings.json")
    analysis_path = client.account_file("analysis.json")
    if strict:
        follows, analysis = load_analysis_inputs(client)
    else:
        follows = load_json(follow_path, [])
        analysis = load_json(analysis_path, {})
    uid = str(_client_uid(client))
    if not uid:
        raise DataFileError("无法确认当前账号，已阻止取关")
    whitelist = load_whitelist(client.account_file("whitelist.json"))
    return follows, analysis, whitelist


def relationship_map(follows):
    result = {}
    for item in follows:
        if not isinstance(item, dict):
            raise DataFileError("关注列表包含无效记录，已阻止取关")
        try:
            mid = canonical_uid(item.get("mid"))
        except PolicyError as exc:
            raise DataFileError("关注列表包含无效 UID，已阻止取关") from exc
        if mid in result:
            result[mid] = None
        else:
            result[mid] = item
    return result


def record_with_relationship(record, relationship):
    merged = dict(record)
    if isinstance(relationship, dict):
        merged["attribute"] = relationship.get("attribute")
        merged["special"] = relationship.get("special")
    return merged


_UNSPECIFIED_RELATIONSHIP = object()


def make_reason(rec, days_threshold, relationship=_UNSPECIFIED_RELATIONSHIP, whitelist=None, now=None):
    relation = rec if relationship is _UNSPECIFIED_RELATIONSHIP else relationship
    decision = assess_user(
        rec.get("mid"), relation, rec, whitelist or {}, days_threshold, now=now
    )
    reason = decision["reason"]
    if decision["action"] == "candidate":
        days = days_since(rec.get("latest_post_ts"))
        if reason == "超过阈值未更新" and days is not None:
            reason = f"超过{days_threshold}天未更新（{human_days(days)}）"
            if int(rec.get("fans") or 0) < 1000:
                reason += "，且粉丝较少"
        return reason, "建议取关"
    if decision["action"] == "review":
        return reason, "待复核"
    return reason, "保留"


def autofit(ws, widths=None):
    widths = widths or {}
    for idx, col in enumerate(ws.columns, 1):
        letter = get_column_letter(idx)
        if idx in widths:
            ws.column_dimensions[letter].width = widths[idx]
        else:
            try:
                max_len = max(len(str(c.value or "")) for c in col)
                ws.column_dimensions[letter].width = min(max(8, max_len + 2), 40)
            except Exception:
                ws.column_dimensions[letter].width = 12


def style_header(ws, ncols):
    fill = PatternFill("solid", fgColor="4472C4")
    font = Font(color="FFFFFF", bold=True)
    for c in range(1, ncols + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "C2"


def safe_sheet_name(name):
    name = re.sub(r"[\\/*?:\[\]]", "", str(name))[:31] or "其他"
    return name


def clean_display_name(name):
    name = str(name or "")
    name = "".join(ch for ch in name if unicodedata.category(ch)[0] != "C" or ch == "\t")
    name = name.strip()
    return name or "（无显示昵称）"


def append_text_row(ws, row):
    ws.append(row)
    for cell in ws[ws.max_row]:
        if isinstance(cell.value, str):
            cell.data_type = "s"


@timed_active("excel_write")
def save_workbook(wb, path):
    try:
        wb.save(path)
        return path
    except PermissionError:
        alt = re.sub(r"\.xlsx$", "", path) + "_" + datetime.datetime.now().strftime("%Y%m%d_%H%M%S") + ".xlsx"
        wb.save(alt)
        return alt


@timed_active("report")
def cmd_export(client, args):
    if getattr(client, "cancel_event", None) is not None and client.cancel_event.is_set():
        raise TaskCancelled()
    follows, analysis, whitelist = load_policy_context(client, strict=True)
    if not follows:
        print("没有关注列表数据，请先运行 fetch。", file=sys.stderr)
        sys.exit(1)
    wb = Workbook()
    wb.remove(wb.active)

    # 使用说明
    ws0 = wb.create_sheet("使用说明")
    lines = [
        "B站关注列表分析报告",
        "",
        "各工作表说明：",
        "全部UP主：所有正常账号的汇总表。",
        "历史注销标记（待复核）：旧记录中的标记，仅供人工复核，不代表本程序已可靠确认注销。",
        "取关建议：只列未受保护的关注账号；状态为“建议取关”才可确认。失败或资料不全的账号标为“待复核”。",
        "保护名单：互相关注、特别关注和用户白名单，仅供查看，不会出现在取关表。",
        "分类表：按主要分类拆分的表。",
        f"本次分析覆盖：{sum(1 for item in follows if isinstance(item, dict) and str(item.get('mid')) in analysis)}/{len(follows)} 个关注账号；仅统计已有本地分析记录，不表示完成了完整检查。",
        "",
        "注意：本文件仅保存在你的电脑上，请勿外传。",
        AI_HINT,
        "完整详细分析和轻量活跃筛选是不同报告；请核对本表覆盖率、失败记录和采集时间后再交给 AI。",
    ]
    for i, line in enumerate(lines, 1):
        ws0.cell(row=i, column=1, value=line)

    normal = []
    cancelled = []
    errors = []
    protected_records = []
    relations = relationship_map(follows)
    current_analysis = {}
    for mid, item in relations.items():
        if item is None:
            protected_records.append((mid, "关注关系重复"))
            continue
        rec = analysis.get(mid)
        if not rec:
            continue
        rec = record_with_relationship(rec, item)
        current_analysis[mid] = rec
        is_protected, protection = protection_reason(mid, item, whitelist)
        if is_protected:
            protected_records.append((mid, protection))
        if rec.get("status") == "cancelled":
            cancelled.append(rec)
            continue
        if rec.get("status") == "ok":
            normal.append(rec)
        else:
            errors.append(rec)

    max_top = max((len(r.get("top_videos") or []) for r in normal), default=0)
    main_header = ["UID", "名字", "主要分类", "分类依据", "当前粉丝数", "官方认证", "特别关注",
                   "互相关注", "关注时间", "已关注时长", "最新投稿时间", "距今天数",
                   "最新动态时间", "距今天数(动态)", "活动检查时间", "详细资料采集时间", "资料范围"]
    for i in range(1, max_top + 1):
        main_header.extend([f"热度Top{i}", f"播放量{i}"])

    print("开始生成报告……")

    # 全部UP主
    ws = wb.create_sheet("全部UP主")
    append_text_row(ws, main_header)
    print(f"正在写入“全部UP主”表（{len(normal)} 人）……")
    emit_progress("export_rows", 0, len(normal))
    for idx, rec in enumerate(sorted(normal, key=lambda r: r.get("mtime") or 0, reverse=True), 1):
        top = rec.get("top_videos") or []
        row = [
            rec.get("mid"), clean_display_name(rec.get("uname")), rec.get("category"), rec.get("category_detail"),
            rec.get("fans"), rec.get("official"),
            "是" if rec.get("special") == 1 else "",
            "是" if rec.get("attribute") == 6 else "",
            fmt_ts(rec.get("mtime")),
            human_days(days_since(rec.get("mtime"))),
            fmt_ts(rec.get("latest_video_ts")),
            human_days(days_since(rec.get("latest_video_ts"))),
            fmt_ts(rec.get("latest_dynamic_ts")),
            human_days(days_since(rec.get("latest_dynamic_ts"))),
            fmt_ts(rec.get("activity_checked_at")),
            fmt_ts(rec.get("content_checked_at") or rec.get("updated")),
            "详细（双来源已查）" if all((rec.get("activity_state") or {}).get(source) in ("ok", "empty") for source in ("video", "dynamic")) else "详细资料不完整",
        ]
        for v in top:
            row.extend([video_label(v), v.get("play")])
        while len(row) < len(main_header):
            row.append("")
        append_text_row(ws, row[:len(main_header)])
        if idx % 500 == 0:
            print(f"  已写入 {idx}/{len(normal)}")
        if idx % 100 == 0 or idx == len(normal):
            if client.cancel_event.is_set():
                raise TaskCancelled()
            emit_progress("export_rows", idx, len(normal))
    style_header(ws, len(main_header))
    autofit(ws, {1: 12, 2: 18, 3: 10, 4: 24, 5: 12, 9: 18, 10: 12, 11: 18, 12: 10, 13: 18, 14: 12})

    # 分类表
    by_cat = {}
    for rec in normal:
        by_cat.setdefault(rec.get("category") or "其他/未知", []).append(rec)
    print("正在按分类拆分工作表……")
    for cat in sorted(by_cat, key=lambda c: -len(by_cat[c])):
        recs = by_cat[cat]
        print(f"  分类「{cat}」：{len(recs)} 人")
        ws = wb.create_sheet(safe_sheet_name(cat))
        append_text_row(ws, main_header)
        for rec in sorted(recs, key=lambda r: int(r.get("fans") or 0), reverse=True):
            top = rec.get("top_videos") or []
            row = [
                rec.get("mid"), clean_display_name(rec.get("uname")), rec.get("category"), rec.get("category_detail"),
                rec.get("fans"), rec.get("official"),
                "是" if rec.get("special") == 1 else "",
                "是" if rec.get("attribute") == 6 else "",
                fmt_ts(rec.get("mtime")),
                human_days(days_since(rec.get("mtime"))),
                fmt_ts(rec.get("latest_video_ts")),
                human_days(days_since(rec.get("latest_video_ts"))),
                fmt_ts(rec.get("latest_dynamic_ts")),
                human_days(days_since(rec.get("latest_dynamic_ts"))),
                fmt_ts(rec.get("activity_checked_at")),
                fmt_ts(rec.get("content_checked_at") or rec.get("updated")),
                "详细（双来源已查）" if all((rec.get("activity_state") or {}).get(source) in ("ok", "empty") for source in ("video", "dynamic")) else "详细资料不完整",
            ]
            for v in top:
                row.extend([video_label(v), v.get("play")])
            while len(row) < len(main_header):
                row.append("")
            append_text_row(ws, row[:len(main_header)])
        style_header(ws, len(main_header))
        autofit(ws, {1: 12, 2: 18, 3: 10, 4: 24, 5: 12, 9: 18, 10: 12, 11: 18, 12: 10, 13: 18, 14: 12})

    # 已注销
    print(f"正在写入历史注销标记复核表（{len(cancelled)} 人）……")
    ws = wb.create_sheet("历史注销标记")
    append_text_row(ws, ["UID", "名字", "关注时间", "已关注时长", "备注"])
    for rec in cancelled:
        append_text_row(ws, [rec.get("mid"), clean_display_name(rec.get("uname")) or "（无昵称）",
                             fmt_ts(rec.get("mtime")), human_days(days_since(rec.get("mtime"))), "历史标记，需人工复核"])
    style_header(ws, 5)
    autofit(ws, {1: 12, 2: 20, 3: 18, 4: 12, 5: 20})

    # 分析失败
    if errors:
        print(f"正在写入分析失败表（{len(errors)} 人）……")
        ws = wb.create_sheet("分析失败")
        append_text_row(ws, ["UID", "名字", "关注时间", "已关注时长", "错误信息"])
        for rec in errors:
            append_text_row(ws, [rec.get("mid"), clean_display_name(rec.get("uname")), fmt_ts(rec.get("mtime")),
                                 human_days(days_since(rec.get("mtime"))), rec.get("error")])
        style_header(ws, 5)
        autofit(ws, {1: 12, 2: 20, 3: 18, 4: 12, 5: 40})

    if protected_records:
        ws = wb.create_sheet("保护名单（不会取关）")
        append_text_row(ws, ["UID", "保护原因"])
        for mid, reason in sorted(protected_records):
            append_text_row(ws, [mid, reason])
        style_header(ws, 2)
        autofit(ws, {1: 16, 2: 32})

    # 取关建议
    print("正在生成取关建议表……")
    plan_header = ["UID", "名字", "当前粉丝数", "互相关注", "特别关注",
                   "关注时间", "已关注时长", "最新动态/视频时间", "距今天数(天)", "未更新时长", "状态",
                   "建议理由", "建议操作", "确认取关(是/否)", "主要分类",
                   "热门视频Top1", "热门视频Top2", "热门视频Top3"]
    plan_rows = []
    plan_review = 0
    for idx, rec in enumerate(sorted(normal + cancelled + errors, key=lambda r: r.get("mtime") or 0, reverse=True), 1):
        mid = str(rec.get("mid"))
        relation = relations.get(mid)
        if relation is None:
            continue
        protected, _ = protection_reason(mid, relation, whitelist)
        if protected:
            continue
        reason, action = make_reason(rec, args.days, relation, whitelist)
        if action == "待复核":
            plan_review += 1
        top = rec.get("top_videos") or []
        top_labels = []
        for v in top[:3]:
            top_labels.append(f"{video_label(v)}（播放{v.get('play')}）")
        while len(top_labels) < 3:
            top_labels.append("")
        plan_rows.append([
            rec.get("mid"), clean_display_name(rec.get("uname")),
            rec.get("fans") if rec.get("status") != "cancelled" else "",
            "是" if rec.get("attribute") == 6 else "",
            "是" if rec.get("special") == 1 else "",
            fmt_ts(rec.get("mtime")), human_days(days_since(rec.get("mtime"))),
            fmt_ts(rec.get("latest_post_ts")),
            days_since(rec.get("latest_post_ts")),
            human_days(days_since(rec.get("latest_post_ts"))),
            rec.get("status"), reason, action, "否",
            rec.get("category") if rec.get("status") != "cancelled" else "历史标记（待复核）",
            *top_labels,
        ])
        if idx % 1000 == 0:
            print(f"  已处理 {idx}/{len(normal) + len(cancelled) + len(errors)}")

    ws = wb.create_sheet("取关建议")
    append_text_row(ws, plan_header)
    for row in plan_rows:
        append_text_row(ws, row)
    style_header(ws, len(plan_header))
    autofit(ws, {1: 12, 2: 20, 3: 12, 4: 10, 5: 10, 6: 18, 7: 12, 8: 18, 9: 12, 10: 12, 11: 10, 12: 28, 13: 12, 14: 16, 15: 10, 16: 40, 17: 40, 18: 40})

    action_idx = plan_header.index("建议操作")
    suggested_rows = [row for row in plan_rows if row[action_idx] == "建议取关"]
    ws_suggest = wb.create_sheet("仅建议取关")
    append_text_row(ws_suggest, plan_header)
    for row in suggested_rows:
        append_text_row(ws_suggest, row)
    style_header(ws_suggest, len(plan_header))
    autofit(ws_suggest, {1: 12, 2: 20, 3: 12, 4: 10, 5: 10, 6: 18, 7: 12, 8: 18, 9: 12, 10: 12, 11: 10, 12: 28, 13: 12, 14: 16, 15: 10, 16: 40, 17: 40, 18: 40})
    print(f"建议取关共 {len(suggested_rows)} 人；待复核 {plan_review} 人；保护用户已从取关表排除 {len(protected_records)} 人")

    ws_ai = wb.create_sheet('AI辅助建议')
    for line in (AI_HINT, '', *AI_PROMPT.splitlines()):
        append_text_row(ws_ai, [line])
    ws_ai.column_dimensions['A'].width = 110
    for row in ws_ai:
        row[0].alignment = Alignment(wrap_text=True, vertical='top')
        ws_ai.row_dimensions[row[0].row].height = 45
    print(AI_HINT)
    print("正在保存报告文件……")
    if client.cancel_event.is_set():
        raise TaskCancelled()
    emit_progress("export_save", 0, 2)
    report_path = client.account_file("bili_follow_report.xlsx")
    saved_report = save_workbook(wb, report_path)
    emit_progress("export_save", 1, 2)
    print(f"报告已生成：{saved_report}")

    # 生成可编辑的取关计划表（仅含建议取关，便于快速浏览）
    plan_path = client.account_file("unfollow_plan.xlsx")
    if os.path.exists(plan_path) and not getattr(args, "refresh_plan", False):
        print(f"取关计划表已存在，未覆盖：{plan_path}（如需重新生成请加 --refresh-plan）")
        saved_plan = plan_path
    else:
        print("正在生成可编辑取关计划表（仅含建议取关）……")
        wb2 = Workbook()
        ws2 = wb2.active
        ws2.title = "取关计划"
        append_text_row(ws2, plan_header)
        for idx, row in enumerate(suggested_rows, 1):
            append_text_row(ws2, row)
            if idx % 500 == 0:
                print(f"  已写入 {idx}/{len(suggested_rows)}")
        style_header(ws2, len(plan_header))
        autofit(ws2, {1: 12, 2: 20, 3: 12, 4: 10, 5: 10, 6: 18, 7: 12, 8: 18, 9: 12, 10: 12, 11: 10, 12: 28, 13: 12, 14: 16, 15: 10, 16: 40, 17: 40, 18: 40})
        saved_plan = save_workbook(wb2, plan_path)
        print(f"取关计划表已生成：{saved_plan}（仅含建议取关 {len(suggested_rows)} 人）")
    save_json(client.account_file("last_outputs.json"), {
        "report": os.path.basename(saved_report),
        "plan": os.path.basename(saved_plan),
    })
    emit_progress("export_save", 2, 2)


def read_plan_targets(client):
    plan_path = client.account_file("unfollow_plan.xlsx")
    if not os.path.exists(plan_path):
        print("未找到取关计划表，请先运行 export。", file=sys.stderr)
        sys.exit(1)
    from openpyxl import load_workbook

    wb = load_workbook(plan_path, data_only=True, read_only=True)
    try:
        ws = wb["取关计划"] if "取关计划" in wb.sheetnames else wb.active
        header = [c.value for c in ws[1]]
        idx = {name: i for i, name in enumerate(header)}
        uid_col = idx.get("UID")
        confirm_col = idx.get("确认取关(是/否)")
        if uid_col is None or confirm_col is None:
            raise DataFileError("计划表缺少 UID 或“确认取关(是/否)”列")
        targets = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if len(row) <= max(uid_col, confirm_col) or row[confirm_col] is None:
                continue
            val = str(row[confirm_col]).strip().lower()
            if val in ("是", "yes", "true", "1", "y", "取关", "确定"):
                targets.append(row[uid_col])
        return targets
    finally:
        wb.close()


def read_selected_targets(client):
    targets = read_json_strict(client.account_file("selected_unfollow.json"), default=[], strict=True)
    if not isinstance(targets, list):
        raise DataFileError("已选名单格式无效；已阻止取关")
    return targets


def _selection_source_for(args):
    if getattr(args, "cancelled_only", False):
        return "cancelled"
    return "selected" if getattr(args, "from_selected", False) else "plan"


def _selection_snapshot(client, source, fallback_targets=None):
    if source == "direct":
        selected = [canonical_uid(value) for value in (fallback_targets or [])]
        raw = json.dumps(selected, separators=(",", ":")).encode("utf-8")
    else:
        name = {
            "selected": "selected_unfollow.json",
            "plan": "unfollow_plan.xlsx",
            "cancelled": "analysis.json",
        }.get(source)
        if name is None:
            raise DataFileError("取关名单来源无效，已阻止执行")
        path = client.account_file(name)
        with open(path, "rb") as handle:
            raw = handle.read()
        if source == "selected":
            selected = [canonical_uid(value) for value in read_selected_targets(client)]
        elif source == "plan":
            selected = [canonical_uid(value) for value in read_plan_targets(client)]
        else:
            analysis = read_json_strict(path, strict=True)
            if not isinstance(analysis, dict):
                raise DataFileError("分析记录格式无效，已阻止执行")
            selected = [canonical_uid(mid) for mid, rec in analysis.items()
                        if isinstance(rec, dict) and rec.get("status") == "cancelled"]
    return tuple(selected), hashlib.sha256(raw).hexdigest()


def _load_unfollow_state(client):
    state = read_json_strict(client.account_file("unfollow_state.json"), default={}, strict=True)
    if (not isinstance(state, dict) or not isinstance(state.get("done", []), list)
            or not isinstance(state.get("unknown", []), list)):
        raise DataFileError("取关执行记录格式无效；已停止批量操作")
    normalized = dict(state)
    try:
        normalized["done"] = sorted({canonical_uid(uid) for uid in state.get("done", [])})
        normalized["unknown"] = sorted({canonical_uid(uid) for uid in state.get("unknown", [])})
        if state.get("pending") is not None:
            pending = canonical_uid(state["pending"])
            normalized["pending"] = pending
            normalized["unknown"] = sorted(set(normalized["unknown"]) | {pending})
    except PolicyError as exc:
        raise DataFileError("取关记录含无效 UID；已停止操作") from exc
    return normalized


def _json_digest(value):
    return hashlib.sha256(json.dumps(value, ensure_ascii=False, sort_keys=True,
                                     separators=(",", ":"), default=str).encode("utf-8")).hexdigest()


def _build_execution_review(client, targets, context, meta, days_threshold,
                            selection_source, selection_digest, *, created_monotonic=None):
    follows, analysis, whitelist = context
    selected_uids = tuple(canonical_uid(uid) for uid in targets)
    allowed, skipped = filter_targets(selected_uids, follows, analysis, whitelist, days_threshold)
    fresh = []
    for uid in allowed:
        checked_at = analysis[uid].get("activity_checked_at")
        if isinstance(checked_at, int) and not isinstance(checked_at, bool) and checked_at >= meta["fetched_at"]:
            fresh.append(uid)
        else:
            skipped.append((uid, "活动证据早于本轮关系复核，需重新确认"))
    state = _load_unfollow_state(client)
    unknown = set(state.get("unknown", []))
    for uid in tuple(fresh):
        if uid in unknown:
            fresh.remove(uid)
            skipped.append((uid, "上次修改结果未知，需人工核验"))
    relations = relationship_map(follows)
    display_items = tuple((uid, str((analysis.get(uid) or {}).get("uname")
                                    or (relations.get(uid) or {}).get("uname") or "（无昵称）")
                                  .replace("\r", " ").replace("\n", " ")[:80]) for uid in fresh)
    task_id = getattr(getattr(client, "task_context", None), "task_id", "") or "direct"
    return make_execution_review(
        task_id=task_id,
        account_uid=str(getattr(client, "uid", "") or meta["account_uid"]),
        selected_uids=selected_uids,
        approved_uids=tuple(fresh),
        skipped=tuple(skipped),
        display_items=display_items,
        followings_digest=str(meta["sha256"]),
        snapshot_fetched_at=int(meta["fetched_at"]),
        analysis_digest=_json_digest(analysis),
        whitelist_digest=_json_digest(whitelist),
        execution_state_digest=_json_digest(state),
        selection_digest=selection_digest,
        selection_source=selection_source,
        days_threshold=days_threshold,
        created_monotonic=created_monotonic,
    )


def _print_execution_review(review):
    print(f"最终取关名单（{len(review.approved_uids)} 人）：")
    for uid, name in review.display_items:
        print(f"  {uid}\t{name}")
    print(f"保护/资料不足跳过：{len(review.skipped)} 人")
    for uid, reason in review.skipped:
        print(f"  跳过 {uid}：{reason}")
    print(f"名单摘要：{review.digest[:12]}")


def prepare_execution(client, targets, *, days_threshold, selection_source, selection_digest):
    """Refresh relationships and activity, returning a frozen review without executing changes."""
    uid = ensure_login(client)
    current = client.fetch_followings(uid, delay=0.8, start_page=1)
    meta = save_followings_snapshot(client, current)
    context = load_policy_context(client, strict=True)
    validate_followings_snapshot(client, context[0])
    allowed, _ = filter_targets(targets, *context, days_threshold)
    prior_state = _load_unfollow_state(client)
    blocked = set(prior_state.get("unknown", []))
    allowed = [uid for uid in allowed if uid not in blocked]
    relations = relationship_map(context[0])
    emit_progress("execution_review", 0, len(allowed))
    for index, mid in enumerate(allowed, 1):
        client._check_cancelled()
        record = analyze_one(client, relations[mid], no_dynamic=False, top_n=10)
        record["done"] = record.get("status") != "error"
        record["updated"] = now_ts()
        context[1][mid] = record
        save_json(client.account_file("analysis.json"), context[1])
        emit_progress("execution_review", index, len(allowed))
        if record.get("error_kind") in (ErrorKind.RISK.value, ErrorKind.AUTH.value) \
                or record.get("api_error_code") in {-352, -101, -102, -111, -401, -403, -412, -429}:
            client._execution_snapshot = None
            raise RuntimeError("活动复核遇到认证/风险信号，已暂停；本批次未执行取关")
        if getattr(client, "_schema_breaker_triggered", False):
            client._execution_snapshot = None
            client._task_status_override = TaskStatus.PAUSED_SCHEMA.value
            raise RuntimeError("活动复核遇到连续结构异常，已熔断；本批次未执行取关")
        measured_sleep(1.2 + random.random() * 1.3, "execution_review_spacing")
    client._execution_snapshot = (meta["account_uid"], meta["sha256"], meta["fetched_at"])
    context = load_policy_context(client, strict=True)
    source_selected, current_digest = _selection_snapshot(client, selection_source, fallback_targets=targets)
    if source_selected != tuple(canonical_uid(value) for value in targets) or current_digest != selection_digest:
        client._execution_snapshot = None
        raise DataFileError("在线准备期间选择名单发生变化；已停止，请重新开始")
    review = _build_execution_review(client, targets, context, meta, days_threshold,
                                     selection_source, selection_digest)
    _print_execution_review(review)
    return review, context


def request_execution_confirmation(client, review):
    callback = getattr(client, "confirm_execution", None)
    if callable(callback):
        return bool(callback(review))
    print("以上为完成在线复核后的最终名单；旧 --yes 不能替代本次确认。")
    try:
        response = input(f"输入 EXECUTE {review.digest[:8]} 确认执行；其他输入取消：").strip()
    except (EOFError, OSError):
        return False
    return response == f"EXECUTE {review.digest[:8]}"


def run_unfollow(client, targets, delay_min, delay_max, *, execute=False,
                 confirmed_snapshot=False, context=None, days_threshold=180,
                 review=None, approval=None, approval_vault=None):
    if execute and getattr(client, "read_only", False):
        raise RuntimeError("只读验证模式禁止实际取关")
    if execute and not (isinstance(review, ExecutionReview) and isinstance(approval, ExecutionApproval)
                        and isinstance(approval_vault, ApprovalVault)):
        raise DataFileError("缺少本轮最终名单确认凭据，已阻止取关")
    if execute:
        delay_min, delay_max = validate_task_delays("unfollow", delay_min, delay_max)
    if delay_min < 0 or delay_max < delay_min or delay_max < 0:
        raise ValueError("取关间隔参数无效")
    follows, analysis, whitelist = (load_policy_context(client, strict=True) if execute
                                   else (context or load_policy_context(client, strict=True)))
    targets, skipped = filter_targets(targets, follows, analysis, whitelist, days_threshold)
    print(f"最终可取关 {len(targets)} 人；因保护或资料不足跳过 {len(skipped)} 人")
    for mid, reason in skipped:
        print(f"  已跳过 UID {mid}：{reason}")
    if not execute:
        print("当前为预览模式，未发送任何取关请求。")
        return {"executed": False, "allowed": targets, "skipped": skipped}
    # Enforce integrity here as well as in the CLI/UI entry point so direct
    # callers cannot bypass the current complete relationship snapshot.
    meta = validate_followings_snapshot(client, follows)
    proof = getattr(client, "_execution_snapshot", None)
    client._execution_snapshot = None
    if proof != (meta["account_uid"], meta["sha256"], meta["fetched_at"]):
        raise DataFileError("当前客户端没有本轮完整关系校验，已阻止直接调用执行层")
    fresh = []
    for mid in targets:
        checked_at = analysis[mid].get("activity_checked_at")
        if isinstance(checked_at, int) and not isinstance(checked_at, bool) and checked_at >= meta["fetched_at"]:
            fresh.append(mid)
        else:
            skipped.append((mid, "活动证据早于本轮关系复核，需重新确认"))
    targets = fresh

    source_selected, source_digest = _selection_snapshot(client, review.selection_source,
                                                         fallback_targets=review.selected_uids)
    if source_selected != review.selected_uids:
        raise DataFileError("确认后取关名单来源发生变化；已停止，请重新预览和确认")
    expected_review = _build_execution_review(
        client, source_selected, (follows, analysis, whitelist), meta, days_threshold,
        review.selection_source, source_digest, created_monotonic=review.created_monotonic,
    )
    if expected_review.digest != review.digest:
        raise DataFileError("确认后账号、名单、保护数据、阈值或活动证据发生变化；已停止")
    if not set(targets).issubset(set(review.approved_uids)):
        raise DataFileError("执行集合超出用户确认名单；已停止")
    if not approval_vault.consume(approval, review):
        raise DataFileError("最终确认已取消、过期或已使用；已停止")
    if not targets:
        print("没有通过全部保护检查的取关对象。")
        return {"executed": False, "allowed": [], "skipped": skipped}

    state_path = client.account_file("unfollow_state.json")
    state = _load_unfollow_state(client)
    expected_state_digest = _json_digest(state)
    if expected_state_digest != review.execution_state_digest:
        raise DataFileError("确认后取关执行记录发生变化；已停止")
    done = set()
    unknown = {str(uid) for uid in state.get("unknown", [])}
    blocked_unknown = [mid for mid in targets if mid in unknown]
    targets = [mid for mid in targets if mid not in unknown]
    if blocked_unknown:
        print(f"有 {len(blocked_unknown)} 人上次请求结果未知，需人工核验后再重试。")
    todo = targets
    counts = start_task_counts(client, len(todo), stage="unfollow")
    print(f"本次待处理 {len(todo)} 人；历史成功记录仅作审计，实际执行名单以本次完整关注快照为准")
    for i, mid in enumerate(todo):
        client._check_cancelled()
        print(f"[{i + 1}/{len(todo)}] 取关 {mid}")
        if _json_digest(_load_unfollow_state(client)) != expected_state_digest:
            raise DataFileError("批次执行期间本地取关记录发生变化；已停止")
        # Persist intent before sending so a crash after server commit cannot
        # silently resend the same modification on restart.
        state["pending"] = mid
        intended_state = dict(state)
        intended_state["unknown"] = sorted(set(intended_state.get("unknown", [])) | {mid})
        intended_state_digest = _json_digest(intended_state)
        save_json(state_path, state)
        if _json_digest(_load_unfollow_state(client)) != intended_state_digest:
            raise DataFileError("发送修改请求前本地取关记录发生变化；已停止")
        expected_state_digest = intended_state_digest
        counts["attempted"] += 1
        try:
            resp = client.unfollow(mid)
        except BaseException:
            counts["failed"] += 1
            raise
        code = resp.get("code")
        state.pop("pending", None)
        if code == 0:
            print("  成功")
            done.add(mid)
            counts["succeeded"] += 1
        else:
            counts["failed"] += 1
            print(f"  失败 code={code}：{resp.get('message')}")
            print("  本批次已停止，避免在失败/未知状态下继续修改关注关系。")
            if code == -998:
                client._task_reason_override = "unknown_result"
                state.setdefault("unknown", [])
                if mid not in state["unknown"]:
                    state["unknown"].append(mid)
            state["done"] = sorted(set(state.get("done", [])) | done)
            save_json(state_path, state)
            expected_state_digest = _json_digest(_load_unfollow_state(client))
            progress_after_commit(client)
            break
        state["done"] = sorted(set(state.get("done", [])) | done)
        save_json(state_path, state)
        expected_state_digest = _json_digest(_load_unfollow_state(client))
        progress_after_commit(client)
        measured_sleep(delay_min + random.random() * max(0.0, delay_max - delay_min), "unfollow_spacing")
    print(f"处理结束，累计完成 {len(done)} 人。")
    return {"executed": True, "allowed": targets, "skipped": skipped, "done": sorted(done)}


def cmd_unfollow(client, args):
    if args.execute:
        validate_task_delays("unfollow", args.delay_min, args.delay_max)
    if args.execute and getattr(client, "read_only", False):
        raise RuntimeError("只读验证模式禁止实际取关；未发送关系刷新或修改请求")
    client._execution_snapshot = None
    if getattr(args, "cancelled_only", False):
        try:
            cancelled_data = read_json_strict(client.account_file("analysis.json"), strict=True)
        except DataFileError as exc:
            print(f"无法读取注销分析记录：{exc}", file=sys.stderr)
            return
        if not isinstance(cancelled_data, dict):
            print("分析记录格式无效，已停止。", file=sys.stderr)
            return
        targets = [mid for mid, rec in cancelled_data.items()
                   if isinstance(rec, dict) and rec.get("status") == "cancelled"]
    elif args.from_selected:
        targets = read_selected_targets(client)
    else:
        targets = read_plan_targets(client)
    if not targets:
        print("没有可处理的计划对象；未刷新关注列表，也未发送修改请求。")
        return
    if args.execute:
        callback = getattr(client, "confirm_execution", None)
        if not callable(callback) and not (callable(getattr(sys.stdin, "isatty", None)) and sys.stdin.isatty()):
            raise RuntimeError("非交互环境禁止执行取关；请在交互终端完成最终名单确认")
        source = _selection_source_for(args)
        source_selected, selection_digest = _selection_snapshot(client, source, fallback_targets=targets)
        if source_selected != tuple(canonical_uid(value) for value in targets):
            raise DataFileError("当前选择名单已变化；请重新载入后再准备执行")
        review, context = prepare_execution(client, targets, days_threshold=args.days,
                                            selection_source=source, selection_digest=selection_digest)
        if not review.approved_uids:
            client._execution_snapshot = None
            print("最终名单为空；没有执行取关。")
            return {"executed": False, "allowed": [], "skipped": review.skipped}
        if not request_execution_confirmation(client, review):
            client._execution_snapshot = None
            client._task_status_override = TaskStatus.CANCELLED.value
            print("用户取消最终确认；未执行取关。")
            return {"executed": False, "confirmation_cancelled": True,
                    "allowed": list(review.approved_uids), "skipped": review.skipped}
        vault = ApprovalVault(ttl_seconds=300)
        approval = vault.issue(review)
        try:
            return run_unfollow(client, targets, args.delay_min, args.delay_max,
                                execute=True, context=context, days_threshold=args.days,
                                review=review, approval=approval, approval_vault=vault)
        finally:
            client._execution_snapshot = None

    context = load_policy_context(client, strict=True)
    return run_unfollow(client, targets, args.delay_min, args.delay_max,
                        execute=False, context=context, days_threshold=args.days)


def cmd_unfollow_cancelled(client, args):
    if args.execute:
        return cmd_unfollow(client, argparse.Namespace(
            execute=True, yes=args.yes, from_selected=False,
            delay_min=args.delay_min, delay_max=args.delay_max, days=args.days,
            cancelled_only=True,
        ))
    try:
        _, analysis, _ = load_policy_context(client, strict=True)
    except DataFileError as exc:
        print(f"无法读取本地分析记录：{exc}", file=sys.stderr)
        return
    targets = [mid for mid, rec in analysis.items() if rec.get("status") == "cancelled"]
    if not targets:
        print("没有历史注销标记可供复核。")
        return
    print(f"检测到 {len(targets)} 个历史注销标记；这不是可靠注销结论，当前先离线预览并按保护策略复核。")
    follows, analysis, whitelist = load_policy_context(client, strict=True)
    run_unfollow(client, targets, args.delay_min, args.delay_max,
                 execute=False, context=(follows, analysis, whitelist), days_threshold=args.days)


def cmd_status(client, args):
    follows = load_json(client.account_file("followings.json"), [])
    analysis = load_json(client.account_file("analysis.json"), {})
    done = sum(1 for r in analysis.values() if r.get("done"))
    cancelled = sum(1 for r in analysis.values() if r.get("status") == "cancelled")
    errors = sum(1 for r in analysis.values() if r.get("status") == "error")
    print(f"关注总数：{len(follows)}")
    print(f"已分析：{done}，历史注销标记（需复核）：{cancelled}，错误：{errors}")
    print(f"本地账号 UID（线上会话未验证）：{_client_uid(client) or '未选择'}")


@timed_active("incremental_sync")
def cmd_incremental_sync(client, args):
    validate_paging_delay(args.delay)
    delay_low, delay_high = validate_task_delays("incremental-sync", args.delay_min, args.delay_max)
    old, analysis = load_analysis_inputs(client)
    uid = ensure_login(client)
    old_mids = {str(x.get("mid")) for x in old}
    new_items = client.fetch_followings(uid, delay=args.delay, start_page=1, max_pages=args.max_pages)
    save_followings_snapshot(client, new_items)
    new_mids = {str(x.get("mid")) for x in new_items}
    removed = old_mids - new_mids
    added = [x for x in new_items if str(x.get("mid")) not in old_mids]

    for mid in removed:
        analysis.pop(mid, None)

    for item in new_items:
        mid = str(item.get("mid"))
        if mid in analysis and isinstance(analysis[mid], dict):
            analysis[mid]["attribute"] = item.get("attribute")
            analysis[mid]["special"] = item.get("special")
    save_json(client.account_file("analysis.json"), analysis)

    print(f"关注列表：{len(new_items)} 人；新增 {len(added)}；移除 {len(removed)}")

    added_ids = {str(item["mid"]) for item in added}
    repair_ids = {str(item["mid"]) for item in new_items if str(item["mid"]) not in added_ids
                  and not (isinstance(analysis.get(str(item["mid"])), dict)
                           and analysis[str(item["mid"])].get("done")
                           and analysis[str(item["mid"])].get("status") == "ok"
                           and has_enough_videos(analysis[str(item["mid"])], args.top_n))}
    dynamic_ids = {str(item["mid"]) for item in new_items
                   if str(item["mid"]) not in added_ids | repair_ids
                   and isinstance(analysis.get(str(item["mid"])), dict)
                   and analysis[str(item["mid"])].get("status") == "ok"} if not args.no_dynamic_update else set()
    counts = start_task_counts(client, len(added_ids) + len(repair_ids) + len(dynamic_ids), stage="incremental-sync")

    # 新增账号完整分析
    risk_paused = False
    reanalyzed_mids = set()
    added_mids = {str(x.get("mid")) for x in added}
    for idx, item in enumerate(added, 1):
        client._check_cancelled()
        rec = analyze_and_commit(client, item, analysis, no_dynamic=False, top_n=args.top_n)
        print(f"新增分析 [{idx}/{len(added)}] {rec.get('uname') or rec.get('mid')}：{rec.get('category')}")
        if record_requires_stop(client, rec):
            print("新增分析遇到风险/挑战信号，已暂停后续请求。")
            risk_paused = True
            break

    # Repair missing or failed legacy records. Successful records are not
    # re-fetched just because the cache format gained activity-state fields.
    if not risk_paused:
        for idx, item in enumerate(new_items, 1):
            client._check_cancelled()
            mid = str(item.get("mid"))
            if mid in added_mids:
                continue
            prev = analysis.get(mid)
            if isinstance(prev, dict) and prev.get("done") and prev.get("status") == "ok":
                if has_enough_videos(prev, args.top_n):
                    continue
            print(f"补齐未完成分析 [{idx}/{len(new_items)}] {item.get('uname') or mid}")
            rec = analyze_and_commit(client, item, analysis, no_dynamic=False, top_n=args.top_n)
            reanalyzed_mids.add(mid)
            if record_requires_stop(client, rec):
                print("补齐分析遇到风险/挑战信号，已暂停后续请求。")
                risk_paused = True
                break

    total_existing = len(new_items) - len(added)
    updated_count = 0
    if args.no_dynamic_update or risk_paused:
        print("已选择不更新现有账号的最新动态时间。" if args.no_dynamic_update
              else "风险暂停期间跳过现有账号动态更新。")
    else:
        print(f"开始为现有 {total_existing} 个账号更新最新动态时间……")
        risk_streak = 0
        for idx, item in enumerate(new_items, 1):
            client._check_cancelled()
            mid = str(item.get("mid"))
            if mid in added_mids or mid in reanalyzed_mids:
                continue
            rec = analysis.get(mid)
            if not rec or rec.get("status") != "ok":
                continue
            # Dynamic-only refresh cannot certify that the cached latest video
            # is still current. Such evidence remains review-only when old.
            rec.setdefault("activity_state", {})["video"] = "stale"
            dyn_ts = None
            dyn_type = None
            dyn_text = ""
            counts["attempted"] += 1
            for attempt in range(args.max_risk_retries + 1):
                try:
                    dyn_ts, dyn_type, dyn_text = client.get_latest_dynamic(mid)
                except BaseException:
                    counts["failed"] += 1
                    raise
                if dyn_ts is not None or dyn_type not in STOP_CODES:
                    break
                print("  检测到风控或挑战响应，立即暂停动态更新；不自动重试。")
                risk_paused = True
                break
            if dyn_ts:
                rec["latest_dynamic_ts"] = to_int(dyn_ts)
                rec["latest_dynamic_type"] = dyn_type
                rec["latest_dynamic_text"] = dyn_text
                rec.setdefault("activity_state", {})["dynamic"] = "ok"
                risk_streak = 0
            else:
                if dyn_type in STOP_CODES:
                    risk_streak += 1
                    print("动态接口返回风险/异常信号，已暂停本轮；不会自动导出取关计划。")
                    risk_paused = True
                    rec["activity_state"]["dynamic"] = "error"
                    rec["status"], rec["done"] = "error", False
                    rec["api_error_code"] = dyn_type
                    save_json(client.account_file("analysis.json"), analysis)
                    counts["failed"] += 1
                    progress_after_commit(client)
                    record_requires_stop(client, rec)
                    break
                else:
                    risk_streak = 0
                    rec.setdefault("activity_state", {})["dynamic"] = "empty" if dyn_type == 0 else "error"
                    if dyn_type == 0:
                        rec["latest_dynamic_ts"] = None
                        rec["latest_dynamic_type"] = None
                        rec["latest_dynamic_text"] = ""
                    else:
                        rec["status"], rec["done"] = "error", False
            candidates = [rec.get("latest_dynamic_ts"), rec.get("latest_video_ts")]
            rec["latest_post_ts"] = max([ts for ts in candidates if ts], default=None)
            rec["updated"] = now_ts()
            analysis[mid] = rec
            updated_count += 1
            try:
                save_json(client.account_file("analysis.json"), analysis)
            except BaseException:
                counts["failed"] += 1
                raise
            counts["succeeded" if dyn_ts or dyn_type == 0 else "failed"] += 1
            progress_after_commit(client)
            if record_requires_stop(client, rec):
                risk_paused = True
                break
            if updated_count % 50 == 0:
                save_json(client.account_file("analysis.json"), analysis)
                print(f"  更新动态进度：{updated_count}/{total_existing}")
            lo, hi = delay_low, delay_high
            measured_sleep(lo + random.random() * max(0.0, hi - lo), "incremental_spacing")

    save_json(client.account_file("analysis.json"), analysis)
    print(f"快速更新完成：新增 {len(added)}，移除 {len(removed)}，更新动态 {updated_count}")
    result = task_result_for("incremental-sync", client=client)
    if args.export and result.status == TaskStatus.COMPLETED:
        cmd_export(client, args)
    return result


def cmd_run(client, args):
    validate_paging_delay(args.delay)
    validate_task_delays("run", args.delay_min, args.delay_max)
    uid = ensure_login(client)
    items = client.fetch_followings(uid, delay=args.delay, start_page=1, max_pages=args.max_pages)
    save_followings_snapshot(client, items)
    path = client.account_file("followings.json")
    print(f"已保存关注列表：{len(items)} 人 → {path}")
    analyzed = cmd_analyze(client, args)
    result = task_result_for("run", raw=analyzed, client=client)
    if result.status != TaskStatus.COMPLETED:
        print(f"分析阶段 {result.status.value}；本次跳过自动报告/取关计划刷新。")
        return result
    cmd_export(client, args)
    return result


def build_parser():
    p = argparse.ArgumentParser(description="B站关注列表清理与分析工具")
    p.add_argument("--version", action="version", version=f"BiliFollowManager {VERSION}")
    p.add_argument("--data-dir", help="数据根目录；测试/迁移时使用隔离目录")
    p.add_argument("--coordination-dir", help="共享联网锁/暂停目录；自动化测试应注入临时目录")
    p.add_argument("--read-only", action="store_true", default=None, help="只读验证：仅允许读取接口，禁止全部 POST/取关")
    p.add_argument("--max-requests", type=int, help="本进程请求预算；用完立即停止，不改变原等待间隔")
    sub = p.add_subparsers(dest="cmd", required=True)

    sub.add_parser("login", help="扫码登录并保存凭证")
    sub.add_parser("logout", help="退出当前账号选择；保留本地凭证和数据")
    clear = sub.add_parser("clear-credentials", help="离线清除指定账号在当前数据目录中的本地凭证")
    clear.add_argument("--account-uid", required=True, help="要清除凭证的账号 UID")
    clear.add_argument("--confirm", action="store_true", help="确认删除当前数据目录中明确属于该 UID 的凭证")

    f = sub.add_parser("fetch", help="拉取完整关注列表")
    f.add_argument("--delay", type=float, default=0.8)
    f.add_argument("--start", type=int, default=1)
    f.add_argument("--max-pages", type=int, default=None)

    a = sub.add_parser("analyze", help="逐个分析关注账号")
    a.add_argument("--start", type=int, default=0)
    a.add_argument("--limit", type=int, default=None)
    a.add_argument("--only-new", action="store_true", help="跳过已完成的分析")
    a.add_argument('--uids', help='只详细分析逗号分隔的当前关注 UID；不填沿用全量分析')
    a.add_argument('--use-activity-cache', action='store_true', help='复用同账号 24 小时内活动来源；实际取关复核不使用此缓存')
    a.add_argument("--no-dynamic", action="store_true", help="不请求最新动态，只按最新视频判断")
    a.add_argument("--top-n", type=int, default=10, help="分析热度最高的视频数量")
    a.add_argument("--delay-min", type=float, default=1.2)
    a.add_argument("--delay-max", type=float, default=2.5)
    a.add_argument("--cooldown", type=float, default=300, help="遇到风控后的冷却秒数")
    a.add_argument("--max-risk-retries", type=int, default=0, help="兼容旧命令；风险信号现在会立即暂停且不重试")

    light = sub.add_parser('activity', help='轻量活跃筛选；不查用户卡片或热门作品')
    light.add_argument('--days', type=int, default=180)
    light.add_argument('--uids')
    light.add_argument('--only-new', action='store_true')
    light.add_argument('--exact-times', action='store_true', help='始终检查两个活动来源，不使用近期投稿短路')
    light.add_argument('--delay-min', type=float, default=1.2)
    light.add_argument('--delay-max', type=float, default=2.5)
    light_export = sub.add_parser('activity-export', help='离线生成活跃筛选报告，不生成执行选择')
    light_export.add_argument('--days', type=int, default=180)

    e = sub.add_parser("export", help="生成 Excel 报告和取关计划表")
    e.add_argument("--days", type=int, default=180, help="多少天未更新即建议取关")
    e.add_argument("--refresh-plan", action="store_true", help="覆盖并重新生成取关计划表")

    u = sub.add_parser("unfollow", help="预览取关计划；如需执行必须明确指定 --execute")
    u.add_argument("--read-only", action="store_true", default=argparse.SUPPRESS,
                   help="只读预览；也可在子命令前指定此全局参数")
    u.add_argument("--delay-min", type=float, default=2.0)
    u.add_argument("--delay-max", type=float, default=4.0)
    u.add_argument("--days", type=int, default=180)
    u.add_argument("--from-selected", action="store_true", help="取关“取关管理”里保存的选择")
    u.add_argument("--execute", action="store_true", help="先刷新关注关系并在再次确认后执行")
    u.add_argument("--yes", action="store_true", help="历史兼容参数；不能替代最终名单确认")

    uc = sub.add_parser("unfollow-cancelled", help="复核历史注销标记；如需执行必须明确指定 --execute")
    uc.add_argument("--read-only", action="store_true", default=argparse.SUPPRESS,
                    help="只读预览；也可在子命令前指定此全局参数")
    uc.add_argument("--yes", action="store_true", help="历史兼容参数；不能替代最终名单确认")
    uc.add_argument("--execute", action="store_true", help="先刷新关注关系并在再次确认后执行")
    uc.add_argument("--days", type=int, default=180)
    uc.add_argument("--delay-min", type=float, default=2.0)
    uc.add_argument("--delay-max", type=float, default=4.0)

    w = sub.add_parser("whitelist", help="离线管理当前指定账号的用户白名单")
    wa = w.add_subparsers(dest="whitelist_action", required=True)
    wl = wa.add_parser("list", help="查看白名单")
    wl.add_argument("--account-uid", required=True)
    for action in ("add", "remove"):
        cmd = wa.add_parser(action, help="添加或删除白名单用户")
        cmd.add_argument("--account-uid", required=True)
        cmd.add_argument("uid")
        if action == "add":
            cmd.add_argument("--name", default="")
            cmd.add_argument("--note", default="")

    resume = sub.add_parser("resume-risk", help="离线确认后清除账号风险暂停标记")
    resume.add_argument("--account-uid", help="指定账号时同时恢复该账号；不指定只恢复未登录阶段的暂停")

    sub.add_parser("status", help="查看进度")

    q = sub.add_parser("incremental-sync", help="增量同步：移除已取关、新增账号完整分析、现有账号更新最新动态")
    q.add_argument("--delay", type=float, default=0.8)
    q.add_argument("--max-pages", type=int, default=None)
    q.add_argument("--top-n", type=int, default=10)
    q.add_argument("--delay-min", type=float, default=0.8)
    q.add_argument("--delay-max", type=float, default=1.8)
    q.add_argument("--cooldown", type=float, default=300)
    q.add_argument("--max-risk-retries", type=int, default=0, help="兼容旧命令；风险信号现在会立即暂停且不重试")
    q.add_argument("--days", type=int, default=180)
    q.add_argument("--export", action="store_true", help="完成后自动重新生成表格")
    q.add_argument("--no-dynamic-update", action="store_true", help="不更新现有账号的最新动态时间")

    r = sub.add_parser("run", help="依次执行 fetch + analyze + export")
    r.add_argument("--delay", type=float, default=0.8)
    r.add_argument("--start", type=int, default=0)
    r.add_argument("--limit", type=int, default=None)
    r.add_argument("--only-new", action="store_true")
    r.add_argument("--no-dynamic", action="store_true")
    r.add_argument("--top-n", type=int, default=10)
    r.add_argument("--delay-min", type=float, default=1.2)
    r.add_argument("--delay-max", type=float, default=2.5)
    r.add_argument("--cooldown", type=float, default=300)
    r.add_argument("--max-risk-retries", type=int, default=0, help="兼容旧命令；风险信号现在会立即暂停且不重试")
    r.add_argument("--days", type=int, default=180)
    r.add_argument("--max-pages", type=int, default=None)
    return p


def validate_args(args):
    if getattr(args, "cmd", None) == "clear-credentials":
        canonical_uid(args.account_uid)
    if getattr(args, "max_requests", None) is not None and args.max_requests <= 0:
        raise ValueError("参数 --max-requests 必须大于 0")
    nonnegative = {
        "delay", "delay_min", "delay_max", "days", "start", "cooldown",
    }
    for name in nonnegative:
        value = getattr(args, name, None)
        if value is not None:
            if isinstance(value, float) and not math.isfinite(value):
                raise ValueError(f"参数 --{name.replace('_', '-')} 必须是有限数值")
            if value < 0:
                raise ValueError(f"参数 --{name.replace('_', '-')} 不能为负数")
    if getattr(args, "max_pages", None) is not None and args.max_pages <= 0:
        raise ValueError("参数 --max-pages 必须大于 0")
    if getattr(args, "top_n", None) is not None and args.top_n <= 0:
        raise ValueError("参数 --top-n 必须大于 0")
    if getattr(args, "max_risk_retries", None) is not None and args.max_risk_retries < 0:
        raise ValueError("参数 --max-risk-retries 不能为负数")
    if getattr(args, "limit", None) is not None and args.limit <= 0:
        raise ValueError("参数 --limit 必须大于 0")
    if getattr(args, "delay_min", None) is not None and getattr(args, "delay_max", None) is not None:
        if args.delay_max < args.delay_min:
            raise ValueError("参数 --delay-max 不能小于 --delay-min")
    if getattr(args, "cmd", None) == "fetch" and args.start != 1:
        raise ValueError("为保护完整缓存，fetch 只能从第一页开始")
    if args.cmd in ("fetch", "run", "incremental-sync"):
        validate_paging_delay(args.delay)
    if args.cmd in ("analyze", "activity", "run", "incremental-sync", "unfollow", "unfollow-cancelled"):
        validate_task_delays('analyze' if args.cmd == 'activity' else args.cmd, args.delay_min, args.delay_max)
    if getattr(args, 'uids', None) is not None:
        if not args.uids.strip():
            raise ValueError('选择 UID 不能为空；未启动全量查询')
        for token in args.uids.split(','):
            canonical_uid(token.strip())
    return args


def dispatch_command(client, args):
    if args.cmd == "login":
        return cmd_login(client, args)
    elif args.cmd == "logout":
        return cmd_logout(client, args)
    elif args.cmd == "clear-credentials":
        return cmd_clear_credentials(client, args)
    elif args.cmd == "fetch":
        return cmd_fetch(client, args)
    elif args.cmd == "analyze":
        return cmd_analyze(client, args)
    elif args.cmd == 'activity':
        return activity_analysis.run_activity(sys.modules[__name__], client, args)
    elif args.cmd == 'activity-export':
        return activity_analysis.export_activity(sys.modules[__name__], client, args)
    elif args.cmd == "export":
        return cmd_export(client, args)
    elif args.cmd == "unfollow":
        return cmd_unfollow(client, args)
    elif args.cmd == "unfollow-cancelled":
        return cmd_unfollow_cancelled(client, args)
    elif args.cmd == "status":
        return cmd_status(client, args)
    elif args.cmd == "incremental-sync":
        return cmd_incremental_sync(client, args)
    elif args.cmd == "run":
        return cmd_run(client, args)


def task_result_for(command, raw=None, client=None, exc=None, *, task_id=None):
    if isinstance(raw, TaskResult) and exc is None:
        metrics = tuple(getattr(getattr(client, "metrics", None), "snapshot", lambda: raw.metrics)())
        return replace(raw, command=command, task_id=task_id or raw.task_id, metrics=metrics)
    counts = dict(getattr(client, "_last_task_counts", {}) or {})
    fields = {key: int(counts.get(key, 0) or 0) for key in
              ("total", "attempted", "succeeded", "failed", "skipped")}
    fields["skipped"] = max(fields["skipped"], fields["total"] - fields["attempted"])
    kind = getattr(client, "last_error_kind", None)
    override = getattr(client, "_task_status_override", None)
    message = str(exc)[:300] if exc is not None else "任务完成"
    if isinstance(exc, TaskInterruption):
        status, reason = exc.status, exc.reason_code
    elif override in (TaskStatus.PAUSED_RISK.value, TaskStatus.PAUSED_SCHEMA.value, TaskStatus.FAILED.value):
        status, reason = TaskStatus(override), kind or "task_paused"
        if status == TaskStatus.FAILED and fields["succeeded"] and fields["failed"]:
            status = TaskStatus.PARTIAL
        message = {TaskStatus.PAUSED_RISK: "任务因认证或风险信号暂停",
                   TaskStatus.PAUSED_SCHEMA: "响应结构异常，任务已暂停",
                   TaskStatus.PARTIAL: "任务部分完成；请求失败后已停止",
                   TaskStatus.FAILED: "请求失败；任务已停止"}[status]
    elif kind in (ErrorKind.RISK.value, ErrorKind.AUTH.value):
        status, reason, message = TaskStatus.PAUSED_RISK, kind, "任务因认证或风险信号暂停"
    elif override == TaskStatus.CANCELLED.value or (getattr(client, "cancel_event", None) is not None
                                                  and client.cancel_event.is_set()):
        status, reason, message = TaskStatus.CANCELLED, "cancelled", "用户取消任务或最终名单确认"
    elif raw is True and command in ("analyze", "activity", "run", "incremental-sync"):
        status, reason, message = TaskStatus.PAUSED_RISK, "risk_pause", "任务因认证或风险信号暂停"
    elif exc is not None and kind == ErrorKind.SCHEMA.value:
        status, reason = TaskStatus.PAUSED_SCHEMA, "schema_invalid"
    elif fields["failed"]:
        status = TaskStatus.PARTIAL if fields["succeeded"] else TaskStatus.FAILED
        reason = "item_failures"
        if exc is None:
            message = "任务存在失败项目；请检查本轮成功/失败计数"
    elif exc is not None:
        status, reason = TaskStatus.FAILED, type(exc).__name__
    elif kind == ErrorKind.SCHEMA.value:
        status, reason, message = TaskStatus.PAUSED_SCHEMA, "schema_invalid", "任务因响应结构异常暂停"
    elif kind in (ErrorKind.TRANSPORT.value, ErrorKind.HTTP_ERROR.value, ErrorKind.API_ERROR.value):
        status, reason, message = TaskStatus.FAILED, kind, "请求失败；任务未完成"
    else:
        status, reason = TaskStatus.COMPLETED, ""
    if getattr(client, "_task_reason_override", None) == "unknown_result":
        reason, message = "unknown_result", "修改结果未知；已保留审计并阻止自动重发，请人工核验"
    metrics = tuple(getattr(getattr(client, "metrics", None), "snapshot", lambda: ())())
    return TaskResult.create(command, status, task_id=task_id, reason_code=reason,
                             safe_message=message, metrics=metrics, **fields)


def format_task_metrics(metrics):
    values = dict(metrics or ())
    if not values:
        return "本轮没有可用的计时数据"
    wait_ms = sum(value for key, value in values.items()
                  if key.startswith("wait_requested_ms."))
    wait_actual = sum(value for key, value in values.items()
                      if key.startswith("stage_seconds.wait_actual_seconds."))
    stages = ["paging", "card", "hot_videos", "latest_post", "dynamics", "report", "storage_read", "storage_write"]
    stage_text = "，".join(f"{name} {values.get('stage_seconds.' + name, 0):.3f}s" for name in stages
                          if values.get("stage_seconds." + name, 0))
    transport = (f"HTTP {values.get('http_attempts', 0)} 次（GET {values.get('http_get_attempts', 0)}，"
                 f"POST {values.get('http_post_attempts', 0)}，重试 {values.get('http_retries', 0)}）")
    endpoint_values = [f"{key.removeprefix('http_endpoint.')} {values[key]}"
                       for key in sorted(values) if key.startswith("http_endpoint.")]
    endpoints = "，接口：" + ", ".join(endpoint_values) if endpoint_values else ""
    wait_text = f"，原定等待 {wait_ms / 1000:.3f}s/实耗 {wait_actual:.3f}s" if wait_ms else ""
    return f"{transport}{endpoints}{wait_text}" + (f"；阶段计时：{stage_text}" if stage_text else "")


def run_cli(argv=None):
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        validate_args(args)
    except ValueError as exc:
        parser.error(str(exc))
    if (args.cmd in ("unfollow", "unfollow-cancelled") and getattr(args, "execute", False)
            and not (callable(getattr(sys.stdin, "isatty", None)) and sys.stdin.isatty())):
        result = TaskResult.create(args.cmd, TaskStatus.FAILED, reason_code="interactive_confirmation_required",
                                   safe_message="非交互环境禁止执行取关；请在交互终端完成最终名单确认")
        print(result.safe_message, file=sys.stderr)
        return result.exit_code
    configure_data_dir(getattr(args, "data_dir", None), getattr(args, "coordination_dir", None))
    if args.cmd == "whitelist":
        try:
            cmd_whitelist(args)
            return 0
        except SystemExit as exc:
            return int(exc.code) if isinstance(exc.code, int) else 7
    if args.cmd == "resume-risk":
        try:
            cmd_resume_risk(args)
            return 0
        except SystemExit as exc:
            return int(exc.code) if isinstance(exc.code, int) else 7
    task_id = new_task_id()
    client = None
    try:
        with task_context(DATA_DIR, COORDINATION_DIR, network=command_requires_network(args)):
            client = client_for_command(args, task_id=task_id)
            with activate_metrics(client.metrics, client.cancel_event):
                raw = dispatch_command(client, args)
                if args.cmd == "login" and raw is not True:
                    result = TaskResult.create(args.cmd, TaskStatus.FAILED, task_id=task_id,
                                               reason_code="login_failed", safe_message="登录校验失败",
                                               metrics=client.metrics.snapshot())
                else:
                    result = task_result_for(args.cmd, raw=raw, client=client, task_id=task_id)
    except TaskLockError as exc:
        print(str(exc), file=sys.stderr)
        result = TaskResult.create(args.cmd, TaskStatus.BUSY, task_id=task_id,
                                   reason_code="task_lock_busy", safe_message="已有任务正在运行")
    except SystemExit as exc:
        message = "任务提前结束" if not exc.code else f"任务未完成（内部退出码 {exc.code}）"
        print(message, file=sys.stderr)
        result = TaskResult.create(args.cmd, TaskStatus.FAILED, task_id=task_id,
                                   reason_code="command_aborted", safe_message=message)
    except Exception as exc:
        print(f"任务失败：{exc}", file=sys.stderr)
        result = task_result_for(args.cmd, client=client, exc=exc, task_id=task_id)
    print(f"任务状态：{result.status.value}；{result.safe_message}", file=sys.stderr)
    if result.total:
        print(f"本轮：尝试 {result.attempted}，成功 {result.succeeded}，失败 {result.failed}，跳过/未执行 {result.skipped}", file=sys.stderr)
    if result.metrics:
        print(format_task_metrics(result.metrics), file=sys.stderr)
    return result.exit_code


def main():
    raise SystemExit(run_cli())


if __name__ == "__main__":
    main()
