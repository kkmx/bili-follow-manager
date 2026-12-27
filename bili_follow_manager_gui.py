#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""B站关注列表清理与分析工具（图形界面）"""

import json
import os
import queue
import re
import subprocess
import sys
import threading
import time
import tkinter as tk
import unicodedata
from tkinter import messagebox, scrolledtext, simpledialog, ttk
from openpyxl import load_workbook

import bili_follow_manager as bm
from follow_policy import PolicyError, assess_user, canonical_uid, protection_reason, uid_from_space_url
from storage import DataFileError, load_whitelist, save_whitelist
from runtime_models import TaskEvent, TaskResult, TaskStatus, new_task_id
from version import VERSION
from ai_advice import AI_HINT, AI_PROMPT

READ_ONLY_MODE = os.environ.get("BILI_FOLLOW_READ_ONLY") == "1"

if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SCRIPT = os.path.join(BASE_DIR, "bili_follow_manager.py")
DATA_DIR = bm.DATA_DIR
COOKIE_FILE = os.path.join(DATA_DIR, "cookies.json")
FOLLOW_FILE = os.path.join(DATA_DIR, "followings.json")
ANALYSIS_FILE = os.path.join(DATA_DIR, "analysis.json")
PLAN_FILE = os.path.join(BASE_DIR, "unfollow_plan.xlsx")
REPORT_FILE = os.path.join(BASE_DIR, "bili_follow_report.xlsx")

CREATE_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)
SELECTED_FILE = os.path.join(DATA_DIR, "selected_unfollow.json")
QR_FILE = os.path.join(DATA_DIR, "login_qr.png")
CURRENT_ACCOUNT_FILE = bm.CURRENT_ACCOUNT_FILE
GUIDE_FLAG = os.path.join(DATA_DIR, "guide_shown.flag")


def load_json(path, default):
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return default


def current_uid():
    return bm.current_uid()


def days_since(ts):
    try:
        return max(0, (int(time.time()) - int(ts)) // 86400)
    except (TypeError, ValueError):
        return None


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


def suggest_reason(rec, threshold):
    reason, action = bm.make_reason(rec, threshold)
    return reason, action


class _LogWriter:
    def __init__(self, app):
        self.app = app
        self.buf = ""

    def write(self, text):
        self.buf += text
        while "\n" in self.buf:
            line, self.buf = self.buf.split("\n", 1)
            self.app.log_queue.put(line)

    def flush(self):
        if self.buf:
            self.app.log_queue.put(self.buf)
            self.buf = ""


class App:
    def __init__(self, root):
        self.root = root
        self.proc = None
        self.log_queue = queue.Queue()
        self.qr_win = None
        self.last_shown_mid = None
        self.last_shown_updated = 0
        self.seen_mids = set()
        self.batch_start_time = None
        self.batch_total = 0
        self.batch_progress = 0
        self.worker_running = False
        self.worker_thread = None
        self.closing = False
        self.task_id = ""
        self.task_command = ""
        self.last_task_result = None
        self._last_progress_sequence = 0
        self._progress_stage = ""
        self._stage_started = None
        self.execution_review_win = None
        self.pending_review = None
        self.cancel_event = threading.Event()
        self.task_generation = 0
        self._follows_mtime = None
        self._analysis_mtime = None
        self._follows_cache = []
        self._analysis_cache = {}
        self._last_state_refresh = 0.0
        self._cache_uid = None
        root.title(f"B站关注清理与分析 {VERSION}" + (" — 只读验证，禁止取关" if READ_ONLY_MODE else ""))
        screen_w = root.winfo_screenwidth()
        screen_h = root.winfo_screenheight()
        init_w = min(860, max(640, screen_w - 80))
        init_h = min(620, max(460, screen_h - 140))
        root.geometry(f"{init_w}x{init_h}")
        root.minsize(640, 460)

        self.status_var = tk.StringVar(value="状态：准备就绪")
        self.login_var = tk.StringVar(value="登录：未登录")
        self.login_btn_text = tk.StringVar(value="扫码登录")
        self.count_var = tk.StringVar(value="关注总数：0")
        self.done_var = tk.StringVar(value="已分析：0")
        self.cancel_var = tk.StringVar(value="历史注销标记：0（需复核）")
        self.error_var = tk.StringVar(value="错误：0")
        self.backfill_var = tk.StringVar(value="待回填：0")
        self.now_var = tk.StringVar(value="最近分析：—")
        self.video_var = tk.StringVar(value="最新视频：—")
        self.dyn_text_var = tk.StringVar(value="最新动态：—")
        self.eta_var = tk.StringVar(value="剩余完成时间：—")
        self.overview_var = tk.StringVar(value="流程：登录 → 关注列表 → 活跃筛选 → 按需详细分析 → 复核/预览")
        self.allow_actual_unfollow_var = tk.BooleanVar(value=False)
        self.mode_var = tk.StringVar(value="")

        top = ttk.Frame(root, padding=(10, 6))
        top.pack(fill="x")
        top_items = [
            (self.status_var, ""),
            (self.login_var, ""),
            (self.count_var, ""),
            (self.done_var, ""),
            (self.cancel_var, ""),
            (self.error_var, ""),
            (self.backfill_var, ""),
        ]
        for i, (var, text) in enumerate(top_items):
            if i < 3:
                ttk.Label(top, textvariable=var).grid(row=0, column=i, sticky="w", padx=(0, 20), pady=1)
            else:
                ttk.Label(top, textvariable=var).grid(row=1, column=i - 3, sticky="w", padx=(0, 20), pady=1)
        top.columnconfigure(3, weight=1)
        tk.Button(
            top,
            textvariable=self.login_btn_text,
            command=self.login_logout,
            bg="#FB7299",
            fg="white",
            activebackground="#E05E80",
            activeforeground="white",
            font=("Microsoft YaHei UI", 10, "bold"),
            padx=18,
            pady=4,
            relief="flat",
            cursor="hand2",
        ).grid(row=0, column=3, sticky="e")

        self.progress = ttk.Progressbar(root, maximum=1, length=820)
        self.progress.pack(fill="x", padx=10, pady=6)
        ttk.Label(root, textvariable=self.overview_var, anchor="w").pack(fill="x", padx=12, pady=(0, 6))

        now_frame = ttk.LabelFrame(root, text="最近分析", padding=6)
        now_frame.pack(fill="x", padx=10, pady=(0, 6))
        self.now_label = ttk.Label(now_frame, textvariable=self.now_var)
        self.now_label.pack(anchor="w", fill="x")
        self.video_label = ttk.Label(now_frame, textvariable=self.video_var)
        self.video_label.pack(anchor="w", fill="x")
        self.dyn_label = ttk.Label(now_frame, textvariable=self.dyn_text_var)
        self.dyn_label.pack(anchor="w", fill="x")
        self.eta_label = ttk.Label(now_frame, textvariable=self.eta_var)
        self.eta_label.pack(anchor="w", fill="x")

        opts = ttk.LabelFrame(root, text="选项", padding=(10, 6))
        opts.pack(fill="x", padx=10)

        ttk.Label(opts, text="未更新天数").grid(row=0, column=0, sticky="w")
        self.days_var = tk.StringVar(value="180")
        ttk.Entry(opts, textvariable=self.days_var, width=6).grid(row=0, column=1, sticky="w", padx=(4, 12))

        self.advanced_visible = False
        self.advanced_button = ttk.Button(opts, text="显示高级参数", command=self._toggle_advanced)
        self.advanced_button.grid(row=0, column=2, sticky="w", padx=(8, 0))
        self.advanced_frame = ttk.Frame(opts)
        self.advanced_frame.grid(row=2, column=0, columnspan=7, sticky="ew", pady=(6, 0))
        ttk.Label(self.advanced_frame, text="热度视频数").grid(row=0, column=0, sticky="w")
        self.top_n_var = tk.StringVar(value="10")
        ttk.Entry(self.advanced_frame, textvariable=self.top_n_var, width=6).grid(row=0, column=1, sticky="w", padx=(4, 12))

        self.dynamic_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(self.advanced_frame, text="检查最新动态", variable=self.dynamic_var).grid(row=0, column=2, sticky="w", padx=(0, 12))

        self.refresh_plan_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(self.advanced_frame, text="生成报告时刷新取关计划", variable=self.refresh_plan_var).grid(row=0, column=3, sticky="w")

        self.hint_label = ttk.Label(
            opts,
            text="提示：\n"
                 "· 含最新动态：勾选后检查每个UP主的最新动态；不勾选表示动态未检查，相关对象会待复核，不会仅凭视频进入取关建议。\n"
                 "· 生成报告时刷新取关计划：勾选后生成报告会重置可编辑取关计划，覆盖手动勾选；不勾选则保留。\n"
                 "· 修改热度视频数后点“开始分析”会自动补齐；改阈值会重新计算建议取关名单。\n"
                 "· 阈值设 0 天会纳入所有已完整分析的候选；互关、特别关注和白名单仍保留。\n"
                 "· 未知/失败数据只待复核；请求遇到风控信号会暂停，确认账号后再手动恢复。",
            foreground="#B00020",
            justify="left",
            font=("Microsoft YaHei UI", 8),
        )
        self.hint_label.grid(row=1, column=0, columnspan=6, sticky="w", pady=(6, 0))
        ttk.Button(self.advanced_frame, text="操作指引", command=self.open_guide).grid(row=1, column=6, sticky="e", pady=(6, 0))
        self.advanced_frame.grid_remove()

        mode_row = ttk.Frame(opts)
        mode_row.grid(row=3, column=0, columnspan=7, sticky="ew", pady=(7, 0))
        ttk.Label(mode_row, textvariable=self.mode_var, foreground="#8A3B00").pack(side="left")
        self.write_toggle = ttk.Checkbutton(
            mode_row, text="本次允许实际取关（仍须逐份最终名单确认）",
            variable=self.allow_actual_unfollow_var, command=self._refresh_mode_label)
        self.write_toggle.pack(side="right")
        ttk.Button(mode_row, text="关于/版本", command=self.show_about).pack(side="right", padx=(0, 10))
        if READ_ONLY_MODE:
            self.write_toggle.state(["disabled"])
        self._refresh_mode_label()

        btns = ttk.Frame(root, padding=10)
        btns.pack(fill="x")
        buttons = [
            ("拉取关注列表", lambda: self.run(["fetch"])),
            ("活跃筛选（推荐先做）", self.run_activity),
            ("浏览列表 / 选择详细分析", self.open_activity_manager),
            ("完整详细分析（续传）", self.run_analyze),
            ("生成报告", self.run_export),
            ("增量同步", self.run_incremental_sync),
            ("打开报告", lambda: self.open_account_file("bili_follow_report.xlsx")),
            ("导出活跃筛选", lambda: self.run(['activity-export', '--days', self.days_var.get() or '180'])),
            ("AI辅助取关建议", self.show_ai_advice),
            ("打开取关计划", lambda: self.open_account_file("unfollow_plan.xlsx")),
            ("取关管理", self.open_unfollow_manager),
            ("用户白名单", self.manage_whitelist),
            ("清除本地凭证", self.clear_local_credentials),
            ("恢复风险暂停", self.resume_risk_pause),
            ("批量取关（按计划）", self.run_unfollow),
            ("复核历史注销标记", self.run_unfollow_cancelled),
            ("停止当前任务", self.stop),
        ]
        for i, (text, cmd) in enumerate(buttons):
            ttk.Button(btns, text=text, command=cmd).grid(row=i // 5, column=i % 5, padx=4, pady=4, sticky="ew")
        for c in range(5):
            btns.columnconfigure(c, weight=1)

        ttk.Label(root, text="可将完整详细分析表格发给 AI，结合个人兴趣辅助给出取关建议；详见“AI辅助取关建议”。",
                  wraplength=900, foreground="#555555").pack(fill='x', padx=12, pady=(0, 4))

        log = ttk.LabelFrame(root, text="运行日志", padding=6)
        log.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        self.log = scrolledtext.ScrolledText(log, wrap="word", height=14, state="disabled")
        self.log.pack(fill="both", expand=True)

        self._update_wrap()
        self.root.bind("<Configure>", self._update_wrap)
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        self.refresh_state()
        self.root.after(1200, self.poll)
        if not os.path.exists(GUIDE_FLAG):
            self.root.after(800, self._show_first_guide)

    def open_file(self, path):
        def _open():
            if os.path.exists(path):
                self._open_with_default(path)
            else:
                messagebox.showinfo("提示", "文件还没生成，请先运行对应步骤。")
        return _open

    def _open_with_default(self, path):
        try:
            if os.name == "nt":
                os.startfile(path)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", path])
            else:
                subprocess.Popen(["xdg-open", path])
        except Exception:
            messagebox.showinfo("提示", f"请手动打开：\n{path}")

    def account_file(self, name):
        uid = current_uid()
        if uid:
            return bm.account_file(uid, name)
        return os.path.join(bm.DATA_DIR, name)

    def open_account_file(self, name):
        path = self.account_file(name)
        if name in ("bili_follow_report.xlsx", "unfollow_plan.xlsx"):
            outputs = load_json(self.account_file("last_outputs.json"), {})
            key = "report" if name == "bili_follow_report.xlsx" else "plan"
            actual = outputs.get(key) if isinstance(outputs, dict) else None
            if isinstance(actual, str) and os.path.basename(actual) == actual:
                path = os.path.join(os.path.dirname(path), actual)
        if os.path.exists(path):
            self._open_with_default(path)
        else:
            messagebox.showinfo("提示", "文件还没生成，请先运行对应步骤。")

    def login_logout(self):
        if current_uid():
            if messagebox.askyesno(
                    "退出当前账号",
                    "这只会清除本数据目录中的当前账号选择；本地凭证、分析、报告、白名单和暂停记录会保留。\n\n"
                    "不会调用B站注销接口，也不会让B站端会话立即失效。继续吗？"):
                self.run(["logout"])
        else:
            self.run(["login"])

    def clear_local_credentials(self):
        uid = current_uid()
        if not uid:
            messagebox.showinfo("清除本地凭证", "当前没有本地选择的账号。请先选择账号，再按 UID 明确清除其本地凭证。")
            return
        if not messagebox.askyesno(
                "清除本地凭证",
                f"将离线删除当前数据目录中明确属于 UID {uid} 的本地凭证文件。\n\n"
                "分析、报告、白名单、执行审计和风险暂停会保留；其它数据目录中的副本不受影响。\n"
                "此操作不会调用B站注销接口，也不会使B站端会话立即失效。继续吗？"):
            return
        self.run(["clear-credentials", "--account-uid", uid, "--confirm"])

    def _refresh_mode_label(self):
        if READ_ONLY_MODE or os.environ.get("BILI_FOLLOW_READ_ONLY") == "1":
            self.mode_var.set("运行模式：强制只读（环境限制生效，界面不能解除）")
            self.allow_actual_unfollow_var.set(False)
            if hasattr(self, "write_toggle"):
                self.write_toggle.state(["disabled"])
        elif self.allow_actual_unfollow_var.get():
            self.mode_var.set("运行模式：本次已允许进入实际取关流程；最终名单仍需单独确认")
        else:
            self.mode_var.set("运行模式：只读预览（实际取关默认关闭）")

    def _toggle_advanced(self):
        self.advanced_visible = not self.advanced_visible
        if self.advanced_visible:
            self.advanced_frame.grid()
            self.advanced_button.configure(text="隐藏高级参数")
        else:
            self.advanced_frame.grid_remove()
            self.advanced_button.configure(text="显示高级参数")

    def show_about(self):
        messagebox.showinfo("关于 BiliFollowManager", f"BiliFollowManager {VERSION}\n\n本地关注分析与整理工具")

    def open_guide(self):
        guide = (
            "B站关注清理与分析 · 操作指引\n"
            "推荐顺序：拉取关注列表 → 活跃筛选 → 浏览列表选择详细分析 → 生成报告。\n"
            "活跃筛选独立于完整详细分析；近期投稿确认后可能不查动态，不能据此称为准确最后活动时间。\n"
            "\n"
            "一、登录\n"
            "点击顶部“扫码登录”，用手机 B站 App 扫码并确认。界面显示的是本地已选择账号；只有成功完成在线操作后才代表该次会话通过验证。\n"
            "退出当前账号只清除本地选择，保留该目录的凭证和数据；“清除本地凭证”会离线删除当前数据目录内明确属于该 UID 的凭证。两者都不会调用B站注销接口。\n"
            "默认运行在只读模式，允许普通 GET 和本地分析/导出，不允许取关。勾选“本次允许实际取关”后仍需对在线复核生成的最终名单单独确认；外部强制只读不能解除。\n"
            "\n"
            "二、首次使用\n"
            "1. 点“拉取关注列表”，把当前关注的全部账号抓下来。\n"
            "2. 点“开始分析（续传）”，逐个分析每个账号的粉丝、分类、热度视频、关注时长和最新动态。\n"
            "3. 分析完成后点“生成报告”，得到 Excel 表格和取关建议。\n"
            "\n"
            "三、日常维护\n"
            "取关或关注了新账号后，点“增量同步”：\n"
            "它会删除已取关的账号，完整分析新增账号，并按你的选择更新现有账号的最新动态时间。\n"
            "\n"
            "四、确认取关对象\n"
            "点“取关管理”打开候选名单，可以：\n"
            "· 点击“选择”列勾选或取消；\n"
            "· 用“全选 / 全不选 / 反选”批量处理；\n"
            "· 输入“距今天数 ≥ N”后点“按天数批量选择”；\n"
            "· 点“保存选择”，再点“开始取关”。默认仅预览；明确启用实际取关后，仍会先在线复核，再展示最终名单和跳过原因供你确认。\n"
            "互关、特别关注、白名单、未知关系和未完成活动检查均受保护。历史注销标记只作复核线索，不代表已可靠确认注销。\n"
            "\n"
            "五、查看结果\n"
            "· 点“打开报告”查看完整分析表；\n"
            "· 点“打开取关计划”查看可编辑的候选名单。\n"
            "\n"
            "六、常见问题\n"
            "· 遇到 412/429/-352 或挑战页面：本轮停止并暂停账号后续请求；确认状态后再手动恢复。\n"
            "· 未检查动态不代表没有动态；未完整检查的视频/动态资料会待复核，不会仅凭视频活动作取关判断。\n"
            "· 阈值设 0 天不会绕过互关、特别关注、白名单或未知数据保护。\n"
            "· 报告/计划打开失败：先点“生成报告”生成对应文件。\n"
        )
        win = tk.Toplevel(self.root)
        win.title("操作指引")
        win.geometry("760x560")
        txt = scrolledtext.ScrolledText(win, wrap="word", font=("Microsoft YaHei UI", 10))
        txt.pack(fill="both", expand=True, padx=10, pady=10)
        txt.insert("1.0", guide)
        txt.configure(state="disabled")

    def _show_first_guide(self):
        self.open_guide()
        try:
            os.makedirs(DATA_DIR, exist_ok=True)
            with open(GUIDE_FLAG, "w", encoding="utf-8") as f:
                f.write("shown")
        except OSError:
            pass

    def open_unfollow_manager(self):
        source_uid = current_uid()
        try:
            follows, analysis = bm.load_analysis_inputs(self)
            whitelist = load_whitelist(self.account_file("whitelist.json"))
            relations = bm.relationship_map(follows)
        except (DataFileError, OSError) as exc:
            messagebox.showerror("无法生成名单", f"本地关注/分析/白名单数据无效，已停止：\n{exc}")
            return
        if not isinstance(analysis, dict):
            messagebox.showerror("无法生成名单", "分析记录格式无效，已停止。")
            return
        try:
            threshold = int(self.days_var.get() or 180)
        except ValueError:
            threshold = 180
        if threshold < 0:
            messagebox.showerror("阈值无效", "未更新天数不能为负数。")
            return

        candidates = []
        for mid, rec in analysis.items():
            if not isinstance(rec, dict):
                continue
            relation = relations.get(str(mid))
            merged = bm.record_with_relationship(rec, relation)
            reason, action = bm.make_reason(merged, threshold, relation, whitelist)
            if action != "建议取关":
                continue
            days = days_since(rec.get("latest_post_ts"))
            top = rec.get("top_videos") or []
            tops = []
            for v in top[:3]:
                title = (v.get("title") or "（无标题）")[:42]
                tops.append(f"{title}（播放{v.get('play') or 0}）")
            while len(tops) < 3:
                tops.append("")
            name = "".join(ch for ch in str(rec.get("uname") or "") if unicodedata.category(ch)[0] != "C").strip()
            name = name or "（无显示昵称）"
            candidates.append({
                "account_uid": source_uid,
                "mid": mid,
                "name": name,
                "fans": rec.get("fans") or 0,
                "days": days,
                "time": human_days(days),
                "reason": reason,
                "category": rec.get("category") or "",
                "tops": tops,
                "selected": False,
            })
        candidates.sort(key=lambda c: c["days"] if c["days"] is not None else 10**9, reverse=True)

        win = tk.Toplevel(self.root)
        win.title("取关管理")
        win.geometry("1200x600")

        toolbar = ttk.Frame(win, padding=6)
        toolbar.pack(fill="x")
        ttk.Button(toolbar, text="全选", command=lambda: self._set_all(candidates, tree, True, update_count)).pack(side="left", padx=3)
        ttk.Button(toolbar, text="全不选", command=lambda: self._set_all(candidates, tree, False, update_count)).pack(side="left", padx=3)
        ttk.Button(toolbar, text="反选", command=lambda: self._invert(candidates, tree, update_count)).pack(side="left", padx=3)
        ttk.Label(toolbar, text="距今天数 ≥").pack(side="left", padx=(12, 3))
        day_entry = ttk.Entry(toolbar, width=6)
        day_entry.insert(0, "365")
        day_entry.pack(side="left")
        ttk.Label(toolbar, text="天").pack(side="left")
        ttk.Button(toolbar, text="按天数批量选择", command=lambda: self._select_by_days(candidates, tree, day_entry.get(), update_count)).pack(side="left", padx=3)
        ttk.Button(toolbar, text="保存选择", command=lambda: self._save_selection(candidates)).pack(side="left", padx=12)
        ttk.Button(toolbar, text="开始取关", command=lambda: self._start_selected(candidates, win)).pack(side="left", padx=3)
        count_var = tk.StringVar(value="已选择：0")
        ttk.Label(toolbar, textvariable=count_var).pack(side="left", padx=12)

        def update_count():
            count_var.set(f"已选择：{sum(1 for c in candidates if c['selected'])}")

        tree_area = ttk.Frame(win, padding=6)
        tree_area.pack(fill="both", expand=True)

        cols = ["选择", "UID", "名字", "粉丝数", "距今天数(天)", "未更新时长", "建议理由", "主要分类", "热门视频Top1", "热门视频Top2", "热门视频Top3"]
        tree = ttk.Treeview(tree_area, columns=cols, show="headings", height=20)
        widths = {"选择": 45, "UID": 90, "名字": 140, "粉丝数": 80, "距今天数(天)": 90, "未更新时长": 100, "建议理由": 180, "主要分类": 70, "热门视频Top1": 220, "热门视频Top2": 220, "热门视频Top3": 220}
        for c in cols:
            tree.heading(c, text=c)
            tree.column(c, width=widths.get(c, 120), anchor="w")
        tree.column("选择", anchor="center")

        vsb = ttk.Scrollbar(tree_area, orient="vertical", command=tree.yview)
        hsb = ttk.Scrollbar(tree_area, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        tree_area.grid_rowconfigure(0, weight=1)
        tree_area.grid_columnconfigure(0, weight=1)
        tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

        for c in candidates:
            iid = tree.insert("", "end", values=["☐", c["mid"], c["name"], c["fans"],
                                                 c["days"] if c["days"] is not None else "无",
                                                 c["time"], c["reason"], c["category"],
                                                 c["tops"][0], c["tops"][1], c["tops"][2]])
            c["iid"] = iid

        def toggle(event):
            region = tree.identify("region", event.x, event.y)
            column = tree.identify_column(event.x)
            if region != "cell" or column != "#1":
                return
            iid = tree.identify_row(event.y)
            if not iid:
                return
            c = next((x for x in candidates if x["iid"] == iid), None)
            if not c:
                return
            c["selected"] = not c["selected"]
            tree.set(iid, "选择", "☑" if c["selected"] else "☐")
            update_count()

        tree.bind("<Button-1>", toggle, add="+")

    def _set_all(self, candidates, tree, value, on_change=None):
        for c in candidates:
            c["selected"] = value
            tree.set(c["iid"], "选择", "☑" if value else "☐")
        if on_change:
            on_change()

    def _invert(self, candidates, tree, on_change=None):
        for c in candidates:
            c["selected"] = not c["selected"]
            tree.set(c["iid"], "选择", "☑" if c["selected"] else "☐")
        if on_change:
            on_change()

    def _select_by_days(self, candidates, tree, text, on_change=None):
        raw = str(text).strip()
        if not re.fullmatch(r"[0-9]+", raw):
            messagebox.showinfo("提示", "请输入正确的天数。")
            return
        n = int(raw)
        for c in candidates:
            c["selected"] = False
            tree.set(c["iid"], "选择", "☐")
        for c in candidates:
            if c["days"] is None or c["days"] >= n:
                c["selected"] = True
                tree.set(c["iid"], "选择", "☑")
        if on_change:
            on_change()

    def _save_selection(self, candidates):
        if any(candidate.get("account_uid") != current_uid() for candidate in candidates):
            messagebox.showerror("账号已变化", "此名单属于之前的账号，请关闭后重新打开。")
            return False
        selected = [c["mid"] for c in candidates if c["selected"]]
        path = self.account_file("selected_unfollow.json")
        os.makedirs(os.path.dirname(path), exist_ok=True)
        bm.save_json(path, selected)
        messagebox.showinfo("已保存", f"已选择 {len(selected)} 个取关对象。")
        return True

    def _start_selected(self, candidates, win):
        if not self._save_selection(candidates):
            return
        win.destroy()
        flags = ["--execute"] if (not READ_ONLY_MODE and self.allow_actual_unfollow_var.get()) else ["--read-only"]
        self.run(["unfollow", "--from-selected"] + flags)

    def manage_whitelist(self):
        uid = current_uid()
        if not uid:
            messagebox.showinfo("用户白名单", "请先选择/登录一个账号，再管理该账号的白名单。")
            return
        path = self.account_file("whitelist.json")
        try:
            users = load_whitelist(path)
        except DataFileError as exc:
            messagebox.showerror("用户白名单", str(exc))
            return
        win = tk.Toplevel(self.root)
        win.title(f"用户白名单（账号 {uid}）")
        win.geometry("520x360")
        listing = tk.Listbox(win, selectmode="browse", height=12)
        listing.pack(fill="both", expand=True, padx=10, pady=10)

        def refresh():
            listing.delete(0, "end")
            for target, info in sorted(users.items(), key=lambda pair: int(pair[0])):
                label = f"{target}  {info.get('name', '')}  {info.get('note', '')}"
                listing.insert("end", label)

        def add_user():
            if current_uid() != uid:
                messagebox.showerror("账号已变化", "请关闭并重新打开白名单窗口。", parent=win)
                return
            raw = simpledialog.askstring("添加白名单", "输入 UID 或 B站个人空间链接：", parent=win)
            if not raw:
                return
            try:
                target = uid_from_space_url(raw) if "://" in raw else canonical_uid(raw)
            except PolicyError as exc:
                messagebox.showerror("UID 无效", str(exc), parent=win)
                return
            name = simpledialog.askstring("添加白名单", "昵称（可留空）：", parent=win) or ""
            note = simpledialog.askstring("添加白名单", "备注（可留空）：", parent=win) or ""
            updated = dict(users)
            updated[target] = {"name": name, "note": note, "added_at": bm.now_ts()}
            try:
                with bm.task_lock(bm.DATA_DIR):
                    latest = load_whitelist(path)
                    latest[target] = updated[target]
                    updated = save_whitelist(path, latest)
            except (DataFileError, OSError, bm.TaskLockError) as exc:
                messagebox.showerror("保存失败", str(exc), parent=win)
                return
            users.clear()
            users.update(updated)
            refresh()

        def remove_user():
            if current_uid() != uid:
                messagebox.showerror("账号已变化", "请关闭并重新打开白名单窗口。", parent=win)
                return
            selection = listing.curselection()
            if not selection:
                return
            target = sorted(users, key=int)[selection[0]]
            updated = dict(users)
            updated.pop(target, None)
            try:
                with bm.task_lock(bm.DATA_DIR):
                    latest = load_whitelist(path)
                    latest.pop(target, None)
                    updated = save_whitelist(path, latest)
            except (DataFileError, OSError, bm.TaskLockError) as exc:
                messagebox.showerror("保存失败", str(exc), parent=win)
                return
            users.clear()
            users.update(updated)
            refresh()

        controls = ttk.Frame(win)
        controls.pack(fill="x", padx=10, pady=(0, 10))
        ttk.Button(controls, text="添加", command=add_user).pack(side="left", padx=4)
        ttk.Button(controls, text="删除所选", command=remove_user).pack(side="left", padx=4)
        refresh()

    def resume_risk_pause(self):
        uid = current_uid()
        paths = [os.path.join(bm.DATA_DIR, "risk_pause.json"),
                 os.path.join(bm.COORDINATION_DIR, "risks", "unbound.json")]
        if uid:
            paths.append(self.account_file("risk_pause.json"))
            paths.append(os.path.join(bm.COORDINATION_DIR, "risks", f"{uid}.json"))
        if not any(os.path.exists(path) for path in paths):
            messagebox.showinfo("恢复风险暂停", "当前账号没有风险暂停标记。")
            return
        if not messagebox.askyesno(
            "恢复风险暂停",
            "只有在你已确认账号状态、准备按原有节奏继续后才恢复。将清除此数据目录及共享协调目录中的相关标记。是否继续？",
        ):
            return
        try:
            with bm.task_lock(bm.DATA_DIR):
                for path in paths:
                    if os.path.exists(path):
                        os.remove(path)
        except (OSError, bm.TaskLockError) as exc:
            messagebox.showerror("恢复失败", str(exc))
            return
        messagebox.showinfo("恢复风险暂停", "已清除暂停标记；请求频率不会因此提高。")

    def run(self, args):
        if getattr(self, "closing", False):
            return
        if self.worker_running:
            messagebox.showwarning("提示", "已有任务在运行，请先等待或停止。")
            return
        try:
            prepared = bm.build_parser().parse_args(args)
            is_write = (prepared.cmd in ("unfollow", "unfollow-cancelled")
                        and getattr(prepared, "execute", False)
                        and self.allow_actual_unfollow_var.get())
            prepared.read_only = bool(prepared.read_only or READ_ONLY_MODE or not is_write)
            bm.validate_args(prepared)
        except (SystemExit, ValueError) as exc:
            messagebox.showerror("参数无效", str(exc))
            return
        if args and args[0] == "login":
            try:
                os.remove(QR_FILE)
            except OSError:
                pass
        self.batch_start_time = time.time()
        self.batch_total = 0
        self.batch_progress = 0
        self._last_progress_sequence = 0
        self._progress_stage = ""
        self._stage_started = None
        self.eta_var.set("剩余完成时间：—")
        self.worker_running = True
        self.cancel_event.clear()
        self.task_generation += 1
        generation = self.task_generation
        self.task_id = new_task_id()
        self.task_command = args[0] if args else "task"
        try:
            context = bm.make_task_context(prepared, task_id=self.task_id, cancel_event=self.cancel_event)
        except (ValueError, DataFileError, OSError) as exc:
            self.worker_running = False
            messagebox.showerror("无法启动任务", str(exc))
            return
        self.last_task_result = None
        self.status_var.set("状态：运行中")
        self.worker_thread = threading.Thread(target=self._run_worker,
                                              args=(tuple(args), self.task_id, generation, prepared, context), daemon=False)
        self.worker_thread.start()
        if args and args[0] == "login":
            threading.Thread(target=self._wait_for_qr, args=(generation,), daemon=True).start()

    def _run_worker(self, args, task_id=None, generation=None, prepared=None, context=None):
        task_id = task_id or self.task_id or new_task_id()
        command = args[0] if args else "task"
        writer = _LogWriter(self)
        old_out, old_err = sys.stdout, sys.stderr
        sys.stdout = writer
        sys.stderr = writer
        client = None
        task_result = None
        try:
            ns = prepared or bm.build_parser().parse_args(args)
            if prepared is None:
                ns.read_only = True
            bm.validate_args(ns)
            context = context or bm.make_task_context(ns, task_id=task_id, cancel_event=self.cancel_event)
            with bm.task_context(context.data_root, context.coordination_dir,
                                 network=bm.command_requires_network(ns)):
                command = ns.cmd
                client = bm.client_for_command(ns, task_id=task_id, cancel_event=self.cancel_event, context=context)
                if ns.cmd in ("unfollow", "unfollow-cancelled") and getattr(ns, "execute", False):
                    client.confirm_execution = lambda review: self._await_execution_confirmation(
                        review, task_id, command, generation)
                with bm.activate_metrics(client.metrics, client.cancel_event), bm.activate_task_events(
                        self.log_queue.put, task_id, command, context.account_uid):
                    result = bm.dispatch_command(client, ns)
                    if ns.cmd == "login":
                        self.log_queue.put(("login_finished", generation or self.task_generation, result is True))
                    if ns.cmd == "login" and result is not True:
                        task_result = TaskResult.create(command, TaskStatus.FAILED, task_id=task_id,
                                                        reason_code="login_failed", safe_message="登录校验失败",
                                                        metrics=client.metrics.snapshot())
                    else:
                        task_result = bm.task_result_for(command, raw=result, client=client, task_id=task_id)
        except bm.TaskLockError:
            task_result = TaskResult.create(command, TaskStatus.BUSY, task_id=task_id,
                                            reason_code="task_lock_busy", safe_message="已有任务正在运行")
        except SystemExit as exc:
            task_result = bm.task_result_for(command, client=client,
                                             exc=RuntimeError(str(exc) or "任务提前结束"), task_id=task_id)
        except Exception as e:
            self.log_queue.put(f"[错误] {e}")
            task_result = bm.task_result_for(command, client=client, exc=e, task_id=task_id)
        finally:
            sys.stdout = old_out
            sys.stderr = old_err
            writer.flush()
            if task_result is None:
                task_result = TaskResult.create(command, TaskStatus.FAILED, task_id=task_id,
                                                reason_code="missing_result", safe_message="任务未返回结果")
            self.log_queue.put(task_result)
            self.log_queue.put("[任务结束]")
            self.worker_running = False

    def _wait_for_qr(self, generation):
        for _ in range(120):
            if generation != self.task_generation or self.cancel_event.is_set():
                return
            if os.path.exists(QR_FILE):
                self.log_queue.put(("qr_ready", generation, True))
                return
            time.sleep(0.5)

    def _show_qr(self):
        if not os.path.exists(QR_FILE):
            messagebox.showinfo("提示", "二维码生成失败，请查看运行日志里的链接。")
            return
        win = tk.Toplevel(self.root)
        self.qr_win = win
        win.title("扫码登录")
        try:
            img = tk.PhotoImage(file=QR_FILE)
        except Exception:
            messagebox.showinfo("提示", "无法显示二维码图片，请查看运行日志里的链接。")
            win.destroy()
            return
        label = ttk.Label(win, image=img)
        label.image = img
        label.pack(padx=12, pady=12)
        ttk.Label(win, text="请用手机 B站 App 扫码登录，并在手机上确认").pack(pady=(0, 12))

    def _on_login_finished(self, success):
        if self.qr_win is not None and self.qr_win.winfo_exists():
            self.qr_win.destroy()
        self.qr_win = None
        if success:
            messagebox.showinfo("登录成功", "扫码账号已通过登录校验并保存。")

    def show_ai_advice(self):
        messagebox.showinfo('AI辅助取关建议', AI_HINT + '\n\n可复制给 AI 的提示词：\n' + AI_PROMPT)

    def run_activity(self):
        self.run(['activity', '--only-new', '--days', self.days_var.get() or '180'])

    def open_activity_manager(self):
        source_uid = current_uid()
        if not source_uid:
            messagebox.showinfo('关注列表', '请先选择或登录账号。')
            return
        try:
            local = bm.LocalDataContext(bm.DATA_DIR)
            follows, _ = bm.load_analysis_inputs(local)
            activity = bm.activity_analysis.load_activity(local)
            whitelist = load_whitelist(local.account_file('whitelist.json'))
            days = int(self.days_var.get() or 180)
            if days < 0:
                raise ValueError('未更新天数不能为负数')
        except (ValueError, OSError) as exc:
            messagebox.showerror('无法浏览关注', str(exc))
            return
        win = tk.Toplevel(self.root)
        win.title('关注列表与活跃筛选 · 选中后详细分析')
        win.geometry('1100x650')
        ttk.Label(win, text='可直接浏览完整关注列表。活跃筛选未请求热门作品；按住 Ctrl/Shift 可多选后进行详细分析。',
                  wraplength=1000).pack(anchor='w', padx=8, pady=8)
        search = tk.StringVar()
        search_row = ttk.Frame(win)
        search_row.pack(fill='x', padx=8, pady=(0, 6))
        ttk.Label(search_row, text='搜索 UID / 昵称').pack(side='left')
        ttk.Entry(search_row, textvariable=search).pack(side='left', fill='x', expand=True)
        table = ttk.Treeview(win, columns=('uid', 'name', 'protection', 'activity', 'scope', 'reason'),
                             show='headings', selectmode='extended')
        for key, label, width in (('uid','UID',120), ('name','昵称',200), ('protection','保护',110),
                                  ('activity','最近已知公开活动',160), ('scope','检查范围',150), ('reason','筛选判断',220)):
            table.heading(key, text=label)
            table.column(key, width=width)
        table.pack(fill='both', expand=True, padx=8)
        scroll = ttk.Scrollbar(win, orient='vertical', command=table.yview)
        scroll.pack(side='right', fill='y')
        table.configure(yscrollcommand=scroll.set)
        for item in follows:
            uid = canonical_uid(item['mid'])
            rec = activity.get(uid) or {}
            decision = assess_user(uid, item, rec, whitelist, days)
            _, protection = protection_reason(uid, item, whitelist)
            scope = rec.get('activity_scope')
            label = {'recent_proven':'近期投稿已确认，动态未查','both_sources':'视频与动态已查'}.get(scope, '尚未检查')
            table.insert('', 'end', iid=uid, values=(uid, item.get('uname'), protection or '',
                         bm.fmt_ts(rec.get('latest_post_ts')), label, decision['reason']))
        all_uids = [canonical_uid(item['mid']) for item in follows]
        def filter_rows(*_args):
            term = search.get().strip().casefold()
            for uid in all_uids:
                values = table.item(uid, 'values')
                if not term or term in str(values[0]).casefold() or term in str(values[1]).casefold():
                    table.reattach(uid, '', 'end')
                else:
                    table.selection_remove(uid)
                    table.detach(uid)
        search.trace_add('write', filter_rows)
        def analyze_selection():
            selected = table.selection()
            if not selected:
                messagebox.showinfo('选择详细分析', '请先选中需要详细分析的账号。', parent=win)
                return
            if source_uid != current_uid():
                messagebox.showerror('账号已变化', '请关闭并重新打开关注列表。', parent=win)
                return
            self.run(['analyze', '--only-new', '--uids', ','.join(selected), '--use-activity-cache',
                      '--top-n', self.top_n_var.get() or '10'])
            win.destroy()
        ttk.Button(win, text='详细分析所选账号（不会取关）', command=analyze_selection).pack(pady=8)

    def run_analyze(self):
        args = ["analyze", "--only-new"]
        if not self.dynamic_var.get():
            args.append("--no-dynamic")
        args += ["--top-n", self.top_n_var.get() or "10"]
        self.run(args)

    def run_export(self):
        args = ["export", "--days", self.days_var.get() or "180"]
        if self.refresh_plan_var.get():
            args.append("--refresh-plan")
        self.run(args)

    def run_incremental_sync(self):
        update_dynamic = messagebox.askyesno(
            "增量同步",
            "是否同时更新每个账号的最新动态时间？\n\n"
            "选择“是”：新增账号完整分析，现有账号也会逐个刷新最新动态，耗时较长。\n"
            "选择“否”：只处理新增和已取关账号，速度更快。",
        )
        args = ["incremental-sync", "--days", self.days_var.get() or "180", "--export"]
        if not update_dynamic:
            args.append("--no-dynamic-update")
        self.run(args)

    def run_unfollow(self):
        flags = ["--execute"] if (not READ_ONLY_MODE and self.allow_actual_unfollow_var.get()) else ["--read-only"]
        self.run(["unfollow"] + flags)

    def run_unfollow_cancelled(self):
        flags = ["--execute"] if (not READ_ONLY_MODE and self.allow_actual_unfollow_var.get()) else ["--read-only"]
        self.run(["unfollow-cancelled"] + flags)

    def _await_execution_confirmation(self, review, task_id, command, generation):
        response = queue.Queue(maxsize=1)
        answered = threading.Event()
        payload = (review, answered, response)
        self.log_queue.put(TaskEvent(task_id, command, "final_review", event_type="execution_review",
                                     message="等待最终名单确认", payload=payload))
        deadline = time.monotonic() + 300
        while time.monotonic() < deadline:
            if self.cancel_event.is_set() or generation != self.task_generation:
                answered.set()
                return False
            if answered.wait(0.2):
                return bool(response.get_nowait())
        answered.set()
        return False

    def _finish_execution_review(self, approved):
        pending = self.pending_review
        self.pending_review = None
        if pending is None:
            return
        _, answered, response = pending
        if not answered.is_set():
            try:
                response.put_nowait(bool(approved))
            except queue.Full:
                pass
            answered.set()
        win = self.execution_review_win
        self.execution_review_win = None
        if win is not None:
            try:
                if win.winfo_exists():
                    win.destroy()
            except tk.TclError:
                pass

    def _show_execution_review(self, event):
        review, answered, response = event.payload
        if answered.is_set():
            return
        if event.task_id != self.task_id or self.cancel_event.is_set():
            if not answered.is_set():
                response.put_nowait(False)
                answered.set()
            return
        self._finish_execution_review(False)
        win = tk.Toplevel(self.root)
        self.execution_review_win = win
        self.pending_review = (review, answered, response)
        win.title("取关最终名单确认")
        win.geometry("700x560")
        win.minsize(560, 420)
        ttk.Label(win, text=(f"账号 UID：{review.account_uid}    最终取关：{len(review.approved_uids)} 人    "
                            f"保护/资料不足跳过：{len(review.skipped)} 人\n"
                            f"阈值：{review.days_threshold} 天    名单摘要：{review.digest[:12]}\n"
                            "仅确认下面这份名单；窗口关闭或 5 分钟未确认都会取消。"),
                  justify="left", wraplength=660).pack(fill="x", padx=12, pady=10)
        frame = ttk.Frame(win)
        frame.pack(fill="both", expand=True, padx=12, pady=6)
        view = tk.Text(frame, wrap="none", state="normal", height=20)
        scroll = ttk.Scrollbar(frame, orient="vertical", command=view.yview)
        view.configure(yscrollcommand=scroll.set)
        view.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        view.insert("end", "最终允许取关名单（UID / 昵称）\n")
        for uid, name in review.display_items:
            view.insert("end", f"{uid}\t{name}\n")
        view.insert("end", "\n保护或资料不足而跳过\n")
        for uid, reason in review.skipped:
            view.insert("end", f"{uid}\t{reason}\n")
        view.configure(state="disabled")
        buttons = ttk.Frame(win)
        buttons.pack(fill="x", padx=12, pady=10)
        ttk.Button(buttons, text="取消", command=lambda: self._finish_execution_review(False)).pack(side="right", padx=5)
        ttk.Button(buttons, text="确认执行这份名单",
                   command=lambda: self._finish_execution_review(True)).pack(side="right", padx=5)
        win.protocol("WM_DELETE_WINDOW", lambda: self._finish_execution_review(False))
        win.after(300000, lambda: self._finish_execution_review(False)
                  if self.pending_review is not None and self.pending_review[0] is review else None)

    def stop(self):
        if self.worker_running:
            self.cancel_event.set()
            self.status_var.set("状态：停止中；当前请求结束后保存并退出")
            self._finish_execution_review(False)
            self.log_queue.put("[已请求停止；当前请求结束后退出，完成中的状态会先保存]")
        else:
            messagebox.showinfo("提示", "当前没有运行中的任务。")

    def on_close(self):
        if self.closing:
            return
        self.closing = True
        self.cancel_event.set()
        self._finish_execution_review(False)
        self.status_var.set("状态：正在关闭；等待当前请求和保存结束")
        self._wait_for_shutdown()

    def _wait_for_shutdown(self):
        worker = self.worker_thread
        if self.worker_running or (worker is not None and worker.is_alive()):
            self.root.after(100, self._wait_for_shutdown)
            return
        self.root.destroy()

    def _reader(self):
        try:
            for line in self.proc.stdout:
                text = line.rstrip("\n")
                self.log_queue.put(text)
                self._parse_progress(text)
        except Exception as e:
            self.log_queue.put(f"[读取日志出错] {e}")
        self.log_queue.put("[任务结束]")
        self.proc = None

    def _progress_event(self, text):
        patterns = [
            (r"已拉取\s+(\d+)/(\d+)", "fetch"),
            (r"更新动态进度：(\d+)/(\d+)", "dynamic_update"),
            (r"已写入\s+(\d+)/(\d+)", "export"),
            (r"已处理\s+(\d+)/(\d+)", "process"),
            (r"\[(\d+)/(\d+)\]\s*分析", "analyze"),
            (r"\[(\d+)/(\d+)\]\s*取关", "unfollow"),
        ]
        for pat, stage in patterns:
            m = re.search(pat, text)
            if m:
                return TaskEvent(task_id=self.task_id, command=self.task_command, stage=stage,
                                 processed=int(m.group(1)), total=int(m.group(2)), message="进度")
        return None

    def append_log(self, line):
        self.log.configure(state="normal")
        self.log.insert("end", line + "\n")
        try:
            lines = int(self.log.index("end-1c").split(".")[0])
            if lines > 8000:
                self.log.delete("1.0", "2000.0")
        except Exception:
            pass
        self.log.see("end")
        self.log.configure(state="disabled")

    def _update_wrap(self, event=None):
        width = max(300, self.root.winfo_width() - 40)
        for label in (self.hint_label, self.now_label, self.video_label, self.dyn_label):
            label.configure(wraplength=width)

    def refresh_state(self):
        uid = current_uid()
        if uid != self._cache_uid:
            self._cache_uid = uid
            self._follows_mtime = None
            self._analysis_mtime = None
            self._follows_cache = []
            self._analysis_cache = {}
            self.seen_mids.clear()
            self.last_shown_updated = 0
        self.login_var.set(f"本地账号：UID {uid}（线上会话未验证）" if uid else "本地账号：未选择")
        self.login_btn_text.set("退出当前账号" if uid else "扫码登录")
        now = time.time()
        follows = self._follows_cache
        analysis = self._analysis_cache
        if now - self._last_state_refresh >= 2.0:
            path_f = self.account_file("followings.json")
            path_a = self.account_file("analysis.json")
            try:
                fm = os.path.getmtime(path_f)
            except OSError:
                fm = 0
            try:
                am = os.path.getmtime(path_a)
            except OSError:
                am = 0
            if fm != self._follows_mtime:
                self._follows_cache = load_json(path_f, [])
                self._follows_mtime = fm
            if am != self._analysis_mtime:
                self._analysis_cache = load_json(path_a, {})
                self._analysis_mtime = am
            follows = self._follows_cache
            analysis = self._analysis_cache
            self._last_state_refresh = now
        total = len(follows)
        done = sum(1 for r in analysis.values() if r.get("done"))
        cancelled = sum(1 for r in analysis.values() if r.get("status") == "cancelled")
        errors = sum(1 for r in analysis.values() if r.get("status") == "error")
        self.count_var.set(f"关注总数：{total}")
        try:
            activity_count = len(bm.activity_analysis.load_activity(bm.LocalDataContext(bm.DATA_DIR)))
        except (ValueError, OSError):
            activity_count = '读取失败'
        self.done_var.set(f"详细已分析：{done}；活跃检查记录：{activity_count}")
        self.cancel_var.set(f"历史注销标记：{cancelled}（需复核）")
        self.error_var.set(f"错误：{errors}")
        if not self.worker_running and self.last_task_result is None:
            self.progress.configure(maximum=max(1, total), value=done)
        try:
            whitelist = load_whitelist(self.account_file("whitelist.json"))
            days = max(0, int(self.days_var.get() or 180))
            relations = bm.relationship_map(follows)
            protected = sum(1 for mid, relation in relations.items()
                            if protection_reason(mid, relation, whitelist)[0])
            review = sum(1 for mid, relation in relations.items()
                         if assess_user(mid, relation, analysis.get(mid), whitelist, days)["action"] == "review")
            snapshot = load_json(self.account_file("followings_meta.json"), {})
            fetched_at = snapshot.get("fetched_at") if isinstance(snapshot, dict) else None
            if isinstance(fetched_at, int) and fetched_at > 0:
                snapshot_label = time.strftime("%Y-%m-%d %H:%M", time.localtime(fetched_at))
            else:
                snapshot_label = "无完整快照"
            self.overview_var.set(
                f"流程：登录 → 关注列表 → 活跃筛选 → 按需详细分析 → 复核/预览    "
                f"待复核：{review}    受保护：{protected}    关注快照：{snapshot_label}"
            )
        except (DataFileError, PolicyError, ValueError, TypeError):
            self.overview_var.set("流程：登录 → 关注列表 → 活跃筛选 → 按需详细分析 → 复核/预览    保护/复核统计不可用，请检查本地数据")

        try:
            top_n = max(1, int(self.top_n_var.get() or 10))
        except ValueError:
            top_n = 10
        need_backfill = 0
        for r in analysis.values():
            if not (r.get("done") and r.get("status") == "ok"):
                continue
            have = len(r.get("top_videos") or [])
            total = r.get("video_total")
            if total is None:
                need_backfill += have < top_n
            else:
                need_backfill += have < min(top_n, int(total))
        self.backfill_var.set(f"待回填：{need_backfill}")

        if analysis:
            latest = max(analysis.values(), key=lambda r: r.get("updated") or 0)
            updated = latest.get("updated") or 0
            name = latest.get("uname") or latest.get("mid") or "—"
            kind = "回填" if latest.get("mid") in self.seen_mids else "分析"
            self.now_var.set(f"最近{kind}：{name}｜分类 {latest.get('category') or '-'}｜粉丝 {latest.get('fans') or 0}")
            self.video_var.set(f"最新视频：{latest.get('latest_video_title') or '—'}")
            activity = latest.get("activity_state") if isinstance(latest.get("activity_state"), dict) else {}
            dynamic_state = activity.get("dynamic")
            if dynamic_state == "not_requested":
                dyn = "未检查（待复核）"
            elif dynamic_state == "empty":
                dyn = "已检查：未发现公开动态"
            elif dynamic_state == "error":
                dyn = "检查失败（待复核）"
            else:
                dyn = latest.get("latest_dynamic_text") or latest.get("latest_dynamic_type") or "已检查，时间未知"
            self.dyn_text_var.set(f"最新动态：{dyn}")
            if updated != self.last_shown_updated:
                self.last_shown_updated = updated
                title = latest.get("latest_video_title") or "—"
                self.append_log(
                    f"[最近{kind}] {name}｜分类 {latest.get('category') or '-'}｜粉丝 {latest.get('fans') or 0}｜"
                    f"最新视频：{title}｜最新动态：{dyn}"
                )
            self.seen_mids.add(latest.get("mid"))

    def _accept_progress(self, event):
        if event.task_id != self.task_id or event.sequence <= self._last_progress_sequence:
            return False
        self._last_progress_sequence = event.sequence
        if event.stage != self._progress_stage:
            self._progress_stage = event.stage
            self._stage_started = event.monotonic_seconds
        self.batch_progress = event.processed
        self.batch_total = event.total
        self.progress.configure(maximum=max(1, event.total), value=event.processed)
        elapsed = max(0, event.monotonic_seconds - self._stage_started)
        if event.total and event.processed >= event.total:
            self.eta_var.set("剩余完成时间：本阶段已完成")
        elif event.processed < 2 or elapsed < 0.5:
            self.eta_var.set(f"剩余完成时间：估算中（本阶段待处理 {event.total}）")
        else:
            eta = elapsed * (event.total - event.processed) / event.processed
            self.eta_var.set(f"剩余完成时间：约 {int(eta // 60)}分{int(eta % 60)}秒（当前阶段）")
        return True

    def poll(self):
        while True:
            try:
                line = self.log_queue.get_nowait()
            except queue.Empty:
                break
            if isinstance(line, TaskEvent):
                if line.task_id == self.task_id:
                    if line.event_type == "execution_review":
                        self.status_var.set("状态：等待最终名单确认")
                        self._show_execution_review(line)
                    else:
                        self._accept_progress(line)
                elif line.event_type == "execution_review" and line.payload:
                    _, answered, response = line.payload
                    if not answered.is_set():
                        response.put_nowait(False)
                        answered.set()
            elif isinstance(line, TaskResult):
                if line.task_id == self.task_id:
                    self._finish_execution_review(False)
                    self.last_task_result = line
                    if line.metrics:
                        self.append_log("[本轮观测] " + bm.format_task_metrics(line.metrics))
                    status_text = {
                        TaskStatus.COMPLETED: "已完成",
                        TaskStatus.PARTIAL: "部分完成",
                        TaskStatus.CANCELLED: "已取消",
                        TaskStatus.PAUSED_RISK: "风险/认证暂停",
                        TaskStatus.PAUSED_SCHEMA: "数据结构暂停",
                        TaskStatus.FAILED: "失败",
                        TaskStatus.BUSY: "已有任务运行",
                    }.get(line.status, line.status.value)
                    self.status_var.set(f"状态：{status_text} — {line.safe_message}")
                    if line.total:
                        self.append_log(f"[本轮计数] 尝试 {line.attempted}，成功 {line.succeeded}，失败 {line.failed}，跳过/未执行 {line.skipped}")
            elif isinstance(line, tuple):
                event, generation, success = line
                if generation != self.task_generation or self.cancel_event.is_set():
                    continue
                if event == "qr_ready":
                    self._show_qr()
                elif event == "login_finished":
                    self._on_login_finished(success)
            else:
                self.append_log(line)
        self.refresh_state()
        if self.worker_running:
            if self.closing:
                self.status_var.set("状态：正在关闭；等待当前请求和保存结束")
            elif self.cancel_event.is_set():
                self.status_var.set("状态：停止中；等待当前请求和保存结束")
            elif self.pending_review is not None:
                self.status_var.set("状态：等待最终名单确认")
            elif self.last_task_result is None:
                self.status_var.set("状态：运行中")
        elif self.last_task_result is None:
            self.status_var.set("状态：准备就绪")
        self.root.after(1200, self.poll)


def main():
    if "--offline-self-test" in sys.argv:
        import argparse
        import json
        from offline_self_test import run_offline_self_test

        parser = argparse.ArgumentParser(add_help=False)
        parser.add_argument("--offline-self-test", action="store_true")
        parser.add_argument("--self-test-report", required=True)
        args = parser.parse_args(sys.argv[1:])
        report_path = os.path.abspath(args.self_test_report)
        try:
            if os.path.commonpath([BASE_DIR, report_path]) != os.path.abspath(BASE_DIR):
                raise ValueError("自检报告必须写入程序目录")
            result = run_offline_self_test()
            with open(report_path, "w", encoding="utf-8") as handle:
                json.dump(result, handle, ensure_ascii=False, indent=2)
                handle.write("\n")
            return 0 if result.get("passed") else 1
        except Exception as exc:
            failure = {"version": VERSION, "passed": False, "error_type": type(exc).__name__,
                       "real_http": 0, "real_unfollow": 0}
            try:
                with open(report_path, "w", encoding="utf-8") as handle:
                    json.dump(failure, handle, ensure_ascii=False, indent=2)
                    handle.write("\n")
            except OSError:
                pass
            return 1
    root = tk.Tk()
    App(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
