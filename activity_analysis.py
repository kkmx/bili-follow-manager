"""Lightweight screening; independent of full detail data and execution approval."""
import json
import random
import time
from collections import Counter
from pathlib import Path

from follow_policy import assess_user, canonical_uid, protection_reason
from request_control import validate_task_delays
from runtime_models import TaskStatus, TaskCancelled
from storage import DataFileError, atomic_write_json, read_json
from task_metrics import measured_sleep

CACHE_SECONDS = 86400
KNOWN = ('ok', 'empty')


def selected_followings(follows, uids=None):
    if uids is None:
        return list(follows)
    tokens = uids.split(',') if isinstance(uids, str) else uids
    requested = {canonical_uid(token.strip() if isinstance(token, str) else token) for token in tokens}
    current = {canonical_uid(item['mid']) for item in follows}
    if not requested.issubset(current):
        raise DataFileError('选择包含不在当前关注列表中的 UID，未查询')
    return [item for item in follows if canonical_uid(item['mid']) in requested]


def load_activity(client):
    raw = read_json(client.account_file('activity.json'), default=None, strict=True)
    if raw is None:
        return {}
    if (not isinstance(raw, dict) or raw.get('schema_version') != 1
            or raw.get('account_uid') != str(client.uid) or not isinstance(raw.get('records'), dict)):
        raise DataFileError('轻量活动缓存格式或账号归属无效；原文件保留')
    records = {}
    for key, value in raw['records'].items():
        uid = canonical_uid(key)
        if uid in records or not isinstance(value, dict) or value.get('mid') != uid:
            raise DataFileError('轻量活动缓存包含无效或重复记录')
        if not isinstance(value.get('activity_state'), dict):
            raise DataFileError('轻量活动来源状态无效')
        # Unknown and error sources never supply affirmative inactivity evidence.
        if value.get('status') == 'ok':
            state = value['activity_state']
            stamps = []
            for source, field in (('video', 'latest_video_ts'), ('dynamic', 'latest_dynamic_ts')):
                timestamp = value.get(field)
                if state.get(source) == 'ok':
                    if type(timestamp) is not int or not 0 < timestamp <= int(time.time()):
                        raise DataFileError('轻量活动时间无效')
                    stamps.append(timestamp)
                elif state.get(source) == 'empty' and timestamp is not None:
                    raise DataFileError('空活动来源包含矛盾时间')
            if value.get('latest_post_ts') != max(stamps, default=None):
                raise DataFileError('轻量活动汇总时间与来源不一致')
        records[uid] = value
    return records


def save_activity(client, records):
    atomic_write_json(client.account_file('activity.json'),
                      {'schema_version': 1, 'account_uid': str(client.uid), 'records': records})


def reusable_record(record, now=None):
    now = int(time.time() if now is None else now)
    if (not isinstance(record, dict) or record.get('status') != 'ok' or record.get('done') is not True
            or record.get('activity_schema') != 2):
        return None
    checked = record.get('activity_checked_at')
    if type(checked) is not int or not 0 <= now - checked <= CACHE_SECONDS:
        return None
    state = record.get('activity_state')
    if not isinstance(state, dict):
        return None
    stamps = []
    for source, field in (('video', 'latest_video_ts'), ('dynamic', 'latest_dynamic_ts')):
        timestamp = record.get(field)
        if state.get(source) == 'ok':
            if type(timestamp) is not int or not 0 < timestamp <= now:
                return None
            stamps.append(timestamp)
        elif state.get(source) == 'empty' and timestamp is not None:
            return None
    if record.get('latest_post_ts') != max(stamps, default=None):
        return None
    return record


def screening_cached(record, days, exact=False):
    record = reusable_record(record)
    if record is None:
        return False
    state = record['activity_state']
    if all(state.get(source) in KNOWN for source in ('video', 'dynamic')):
        return True
    ts = record.get('latest_post_ts')
    return not exact and type(ts) is int and 0 <= time.time() - ts < days * 86400


def check_one(client, item, days=180, exact=False):
    uid = canonical_uid(item['mid'])
    record = {key: item.get(key) for key in ('uname', 'sign', 'mtime', 'attribute', 'special')}
    record.update(mid=uid, status='ok', done=False, activity_schema=2,
                  analysis_scope='activity', activity_state={'video': 'not_requested', 'dynamic': 'not_requested'},
                  latest_video_ts=None, latest_dynamic_ts=None, latest_post_ts=None,
                  latest_video_title='', latest_dynamic_type=None, latest_dynamic_text='')
    def wait():
        measured_sleep(0.6 + random.random() * 0.7, 'api_spacing')
    def fail(source, code, message):
        record['activity_state'][source] = 'error'
        record.update(status='error', done=False, api_error_code=code,
                      error_kind=getattr(client, 'last_error_kind', None), error=str(message)[:200])
        if record['error_kind'] in ('transport', 'http_error'):
            client._task_status_override = TaskStatus.FAILED.value
        return record
    latest, code, message, _ = client.get_videos(uid, 'pubdate', 1)
    wait()
    if code != 0:
        return fail('video', code, message)
    if latest:
        ts = latest[0].get('created')
        if type(ts) is not int or not 0 < ts <= int(time.time()):
            client.last_error_kind = 'schema'
            client._note_schema_failure(uid, 'activity', 'source_time')
            return fail('video', -996, '投稿时间无效')
        record.update(latest_video_ts=ts, latest_video_title=latest[0].get('title') or '', latest_post_ts=ts)
        record['activity_state']['video'] = 'ok'
    else:
        record['activity_state']['video'] = 'empty'
    if (not exact and record['latest_video_ts'] is not None
            and int(time.time()) - record['latest_video_ts'] < days * 86400):
        record.update(done=True, activity_scope='recent_proven', activity_checked_at=int(time.time()))
        return record
    timestamp, kind, text = client.get_latest_dynamic(uid)
    wait()
    if timestamp is not None:
        if type(timestamp) is not int or not 0 < timestamp <= int(time.time()):
            client.last_error_kind = 'schema'
            client._note_schema_failure(uid, 'activity', 'source_time')
            return fail('dynamic', -996, '动态时间无效')
        record.update(latest_dynamic_ts=timestamp, latest_dynamic_type=kind, latest_dynamic_text=text or '')
        record['activity_state']['dynamic'] = 'ok'
    elif kind == 0:
        record['activity_state']['dynamic'] = 'empty'
    else:
        return fail('dynamic', kind, text)
    record['latest_post_ts'] = max((value for value in (record['latest_video_ts'], record['latest_dynamic_ts'])
                                   if value is not None), default=None)
    record.update(done=True, activity_scope='both_sources', activity_checked_at=int(time.time()))
    return record


def run_activity(bm, client, args):
    low, high = validate_task_delays('analyze', args.delay_min, args.delay_max)
    follows, _ = bm.load_analysis_inputs(client)
    bm.validate_followings_snapshot(client, follows)
    from storage import load_whitelist
    whitelist = load_whitelist(client.account_file('whitelist.json'))
    records = load_activity(client)
    segment = selected_followings(follows, args.uids)
    todo = [item for item in segment
            if not protection_reason(item['mid'], item, whitelist)[0]
            and not (args.only_new and screening_cached(records.get(str(item['mid'])), args.days, args.exact_times))]
    counts = bm.start_task_counts(client, len(segment), skipped=len(segment)-len(todo), stage='activity')
    for index, item in enumerate(todo, 1):
        client._check_cancelled()
        print(f"[{index}/{len(todo)}] 活跃检查 {item.get('uname') or item['mid']}")
        counts['attempted'] += 1
        try:
            record = check_one(client, item, args.days, args.exact_times)
            record['updated'] = int(time.time())
            records[str(item['mid'])] = record
            save_activity(client, records)
        except BaseException:
            counts['failed'] += 1
            raise
        counts['failed' if record['status'] == 'error' else 'succeeded'] += 1
        bm.progress_after_commit(client)
        if bm.record_requires_stop(client, record):
            break
        measured_sleep(low + random.random() * (high-low), 'analysis_spacing')
    save_activity(client, records)
    return bm.task_result_for('activity', client=client)


def export_activity(bm, client, args):
    from openpyxl import Workbook
    from ai_advice import AI_HINT
    follows, _ = bm.load_analysis_inputs(client)
    bm.validate_followings_snapshot(client, follows)
    from storage import load_whitelist
    whitelist = load_whitelist(client.account_file('whitelist.json'))
    records = load_activity(client)
    rows, counts, reasons = [], Counter(), Counter()
    wb = Workbook()
    ws = wb.active
    ws.title = '活跃筛选（非详细分析）'
    bm.append_text_row(ws, ['UID', '昵称', '保护原因', '判断', '理由', '最新投稿', '最新动态',
                            '最近已知公开活动', '检查范围', '视频状态', '动态状态', '采集时间', '详情分析'])
    now = int(time.time())
    for index, item in enumerate(follows, 1):
        if client.cancel_event.is_set():
            raise TaskCancelled()
        uid = canonical_uid(item['mid'])
        record = records.get(uid)
        decision = assess_user(uid, item, record, whitelist, args.days, now)
        protected, protection = protection_reason(uid, item, whitelist)
        counts[decision['action']] += 1
        reasons[decision['reason']] += 1
        value = record or {}
        state = value.get('activity_state') or {}
        row = dict(uid=uid, name=item.get('uname') or '', **decision,
                   latest_post_ts=value.get('latest_post_ts'), observed_at=value.get('activity_checked_at'),
                   scope=value.get('activity_scope') or ('protected_not_checked' if protected else 'not_checked'))
        rows.append(row)
        bm.append_text_row(ws, [uid, item.get('uname'), protection or '', decision['action'], decision['reason'],
                                bm.fmt_ts(value.get('latest_video_ts')), bm.fmt_ts(value.get('latest_dynamic_ts')),
                                bm.fmt_ts(value.get('latest_post_ts')), row['scope'], state.get('video'), state.get('dynamic'),
                                bm.fmt_ts(value.get('activity_checked_at')), '此表未查询热门作品/粉丝/分类'])
    bm.style_header(ws, 13)
    bm.autofit(ws, {1:16, 2:22, 3:18, 4:12, 5:35, 6:22, 7:22, 8:22, 9:24, 10:18, 11:18, 12:22, 13:36})
    info = wb.create_sheet('说明')
    for text in ('本表仅为活跃筛选，不是完整详细分析。',
                 'recent_proven 仅证明近期有投稿，动态未查，不能称为准确最后活动时间。',
                 'both_sources 表示两个来源均明确检查；protected_not_checked 表示受保护，默认未查。',
                 '无公开内容只作人工复核；长期未更新也不代表历史作品无价值。', AI_HINT):
        bm.append_text_row(info, [text])
    saved = bm.save_workbook(wb, client.account_file('activity_report.xlsx'))
    payload = {'generated_at_utc': __import__('datetime').datetime.now(__import__('datetime').timezone.utc).isoformat(),
               'following_count':len(follows), 'scope':'activity_only', 'actions':dict(counts),
               'reasons':dict(reasons), 'rows':rows, 'actual_unfollow':0, 'selection_written':False}
    atomic_write_json(client.account_file('activity_recommendations.json'), payload)
    print(f'活跃筛选建议已生成：{saved}；{dict(counts)}；未勾选或执行取关。')
    return payload
