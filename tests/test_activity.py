"""Layered screening regressions: synthetic data, no real credentials or transport."""
import argparse
import contextlib
import io
import os
from pathlib import Path
import tempfile
import threading
import time
import unittest
from unittest.mock import Mock, patch

import requests
import bili_follow_manager as bm
import activity_analysis as activity
from follow_policy import assess_user
from runtime_models import TaskCancelled, TaskStatus
from task_metrics import TaskMetrics


class ActivityTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix='activity-mock-', dir=Path(__file__).resolve().parents[1])
        self.addCleanup(self.temp.cleanup)
        self.root = self.temp.name
        self.uid = '99000123'
        self.local = bm.LocalDataContext(context=bm.TaskContext('mock', self.uid, self.root, True))
        self.client = self.local
        self.client._check_cancelled = lambda: (_ for _ in ()).throw(TaskCancelled()) if self.client.cancel_event.is_set() else None
        self.client._note_schema_failure = Mock()
        self.client.metrics = TaskMetrics()
        self.client.get_videos = Mock()
        self.client.get_latest_dynamic = Mock()
        self.client.get_card = Mock(side_effect=AssertionError('screening must not fetch cards'))
        self.client.last_error_kind = None
        self.client._schema_breaker_triggered = False
        self.now = int(time.time())
        self.old = self.now - 500 * 86400
        self.relation = {'mid':123,'uname':'Synthetic','attribute':2,'special':0}
        self.output = contextlib.redirect_stdout(io.StringIO()); self.output.__enter__(); self.addCleanup(self.output.__exit__,None,None,None)
        for target in ((requests.sessions.Session,'request'), (activity,'measured_sleep'), (bm,'measured_sleep')):
            guard = patch.object(*target, **({'side_effect':AssertionError('REAL HTTP FORBIDDEN')} if target[0] is requests.sessions.Session else {'return_value':None}))
            guard.start(); self.addCleanup(guard.stop)

    def video(self, timestamp):
        return ([{'created':timestamp,'title':'Synthetic video'}] if timestamp else [],0,'',1 if timestamp else 0)

    def stored(self, record):
        record['mid']='123'
        activity.save_activity(self.client, {'123':record})
        return activity.load_activity(self.client)['123']

    def test_recent_video_short_circuits_dynamic_without_claiming_complete_time(self):
        self.client.get_videos.return_value=self.video(self.now-3600)
        record=activity.check_one(self.client,self.relation)
        self.client.get_videos.assert_called_once_with('123','pubdate',1)
        self.client.get_latest_dynamic.assert_not_called();self.client.get_card.assert_not_called()
        self.assertEqual(record['activity_scope'],'recent_proven')
        self.assertEqual(record['activity_state']['dynamic'],'not_requested')
        self.assertEqual(assess_user('123',self.relation,record,{},180)['action'],'keep')
        self.stored(record)

    def test_recent_dynamic_prevents_false_stale_candidate_after_old_video(self):
        self.client.get_videos.return_value=self.video(self.old)
        self.client.get_latest_dynamic.return_value=(self.now-60,'MAJOR_TYPE_OPUS','Synthetic opus')
        record=activity.check_one(self.client,self.relation)
        self.assertEqual(record['latest_post_ts'],self.now-60)
        self.assertEqual(record['activity_scope'],'both_sources')
        self.assertEqual(assess_user('123',self.relation,record,{},180)['action'],'keep')

    def test_old_both_sources_candidate_but_confirmed_empty_requires_review(self):
        self.client.get_videos.return_value=self.video(self.old)
        self.client.get_latest_dynamic.return_value=(self.old-1,'DYNAMIC','Synthetic')
        record=activity.check_one(self.client,self.relation)
        self.assertEqual(assess_user('123',self.relation,record,{},180)['action'],'candidate')
        self.client.get_videos.return_value=self.video(None)
        self.client.get_latest_dynamic.return_value=(None,0,'')
        record=activity.check_one(self.client,self.relation)
        self.assertEqual(assess_user('123',self.relation,record,{},180)['action'],'review')
        self.assertIn('人工复核',assess_user('123',self.relation,record,{},180)['reason'])

    def test_exact_mode_queries_both_even_if_video_recent(self):
        self.client.get_videos.return_value=self.video(self.now-100)
        self.client.get_latest_dynamic.return_value=(self.now-10,'DYNAMIC','')
        record=activity.check_one(self.client,self.relation,exact=True)
        self.assertEqual(record['latest_post_ts'],self.now-10)
        self.client.get_latest_dynamic.assert_called_once()

    def test_failed_or_future_source_cannot_be_candidate(self):
        self.client.get_videos.return_value=self.video(self.old)
        self.client.get_latest_dynamic.return_value=(None,-996,'Synthetic malformed')
        record=activity.check_one(self.client,self.relation)
        self.assertFalse(record['done'])
        self.assertEqual(assess_user('123',self.relation,record,{},180)['action'],'review')
        self.client.get_videos.return_value=self.video(self.now+86400)
        self.client.get_latest_dynamic.reset_mock()
        record=activity.check_one(self.client,self.relation)
        self.assertEqual(record['status'],'error')
        self.client.get_latest_dynamic.assert_not_called()

    def test_protection_filter_avoids_requests_and_does_not_change_full_analysis(self):
        follows=[dict(self.relation,attribute=6),dict(self.relation,mid=124,special=1),dict(self.relation,mid=125)]
        bm.save_followings_snapshot(self.client,follows)
        bm.save_whitelist(self.client.account_file('whitelist.json'),{'125':{}})
        original={'123':{'synthetic':'unchanged'}}
        bm.save_json(self.client.account_file('analysis.json'),original)
        result=activity.run_activity(bm,self.client,bm.build_parser().parse_args(['activity']))
        self.assertEqual(result.status,TaskStatus.COMPLETED)
        self.assertEqual(result.attempted,0)
        self.client.get_videos.assert_not_called()
        self.assertEqual(bm.load_analysis_inputs(self.client)[1],original)
        self.assertFalse(Path(self.client.account_file('selected_unfollow.json')).exists())

    def test_risk_stops_before_next_account_and_saves_error_record(self):
        bm.save_followings_snapshot(self.client,[self.relation,dict(self.relation,mid=124)])
        self.client.last_error_kind='risk'
        self.client.get_videos.return_value=(None,-352,'Synthetic risk',0)
        result=activity.run_activity(bm,self.client,bm.build_parser().parse_args(['activity']))
        self.assertEqual(result.status,TaskStatus.PAUSED_RISK)
        self.assertEqual(result.attempted,1)
        self.assertEqual(set(activity.load_activity(self.client)),{'123'})
        self.client.get_videos.assert_called_once()

    def test_cancel_after_commit_keeps_only_completed_record(self):
        bm.save_followings_snapshot(self.client,[self.relation,dict(self.relation,mid=124)])
        self.client.get_videos.return_value=self.video(self.now-10)
        original=activity.save_activity
        def save_and_cancel(client,records):
            original(client,records);client.cancel_event.set()
        with patch.object(activity,'save_activity',side_effect=save_and_cancel),self.assertRaises(TaskCancelled):
            activity.run_activity(bm,self.client,bm.build_parser().parse_args(['activity']))
        self.assertEqual(set(activity.load_activity(self.client)),{'123'})

    def test_unknown_selected_uid_rejected_without_api_call(self):
        bm.save_followings_snapshot(self.client,[self.relation])
        with self.assertRaises(bm.DataFileError):
            activity.run_activity(bm,self.client,bm.build_parser().parse_args(['activity','--uids','999']))
        self.client.get_videos.assert_not_called()
        for argv in (['activity','--uids',''],['activity','--delay-min','0.1']):
            with self.assertRaises(ValueError):bm.validate_args(bm.build_parser().parse_args(argv))

    def test_corrupt_cross_account_and_contradictory_cache_fail_closed(self):
        path=self.client.account_file('activity.json')
        Path(path).write_text('{bad json',encoding='utf-8')
        with self.assertRaises(bm.DataFileError):activity.load_activity(self.client)
        self.assertEqual(Path(path).read_text('utf-8'),'{bad json')
        bm.save_json(path,{'schema_version':1,'account_uid':'999','records':{}})
        with self.assertRaises(bm.DataFileError):activity.load_activity(self.client)
        self.client.get_videos.return_value=self.video(self.now-10)
        record=activity.check_one(self.client,self.relation);record['latest_post_ts']=self.old
        activity.save_activity(self.client,{'123':record})
        with self.assertRaises(bm.DataFileError):activity.load_activity(self.client)

    def test_recent_shortcut_cache_is_rechecked_if_threshold_changes(self):
        self.client.get_videos.return_value=self.video(self.now-100*86400)
        record=activity.check_one(self.client,self.relation)
        self.assertTrue(activity.screening_cached(record,180))
        self.assertFalse(activity.screening_cached(record,30))
        self.assertFalse(activity.screening_cached(record,180,exact=True))
        record['activity_checked_at']=self.now-86401
        self.assertIsNone(activity.reusable_record(record))

    def detail_client(self):
        self.client.get_card=Mock(return_value=({'name':'Synthetic','fans':12},False,None))
        self.client.get_videos=Mock(side_effect=lambda uid,order,count:
            ([{'title':'Synthetic','created':self.old,'play':2}],0,'',1))
        self.client.get_latest_dynamic=Mock(return_value=(self.old,'DYNAMIC',''))
        return self.client

    def test_selected_detail_reuses_only_known_fresh_sources(self):
        self.client.get_videos.return_value=self.video(self.now-10)
        cached=activity.check_one(self.client,self.relation)
        client=self.detail_client()
        record=bm.analyze_one(client,self.relation,activity_cache=cached)
        self.assertEqual([call.args[1] for call in client.get_videos.call_args_list],['click'])
        client.get_latest_dynamic.assert_called_once()
        self.assertEqual(record['activity_state'],{'video':'ok','dynamic':'ok'})
        self.assertEqual(record['latest_video_ts'],cached['latest_video_ts'])
        from openpyxl import load_workbook
        bm.save_followings_snapshot(client,[self.relation])
        bm.save_json(client.account_file('analysis.json'),{'123':record})
        bm.cmd_export(client,argparse.Namespace(days=180,refresh_plan=False))
        wb=load_workbook(client.account_file('bili_follow_report.xlsx'),read_only=True)
        self.addCleanup(wb.close)
        rows=list(wb['全部UP主'].iter_rows(values_only=True));headers=list(rows[0])
        self.assertEqual(rows[1][headers.index('活动检查时间')],bm.fmt_ts(cached['activity_checked_at']))
        self.assertEqual(rows[1][headers.index('资料范围')],'详细（双来源已查）')

    def test_execution_default_does_not_reuse_lightweight_cache(self):
        client=self.detail_client()
        bm.analyze_one(client,self.relation)
        self.assertEqual([call.args[1] for call in client.get_videos.call_args_list],['click','pubdate'])
        client.get_latest_dynamic.assert_called_once()

    def test_activity_export_is_labeled_and_excludes_protected_from_candidates(self):
        from openpyxl import load_workbook
        follows=[self.relation,dict(self.relation,mid=124,attribute=6)]
        bm.save_followings_snapshot(self.client,follows)
        self.client.get_videos.return_value=self.video(self.old)
        self.client.get_latest_dynamic.return_value=(self.old,'DYNAMIC','')
        self.stored(activity.check_one(self.client,self.relation))
        result=activity.export_activity(bm,self.client,bm.build_parser().parse_args(['activity-export']))
        self.assertEqual([row['uid'] for row in result['rows'] if row['action']=='candidate'],['123'])
        self.assertEqual(result['scope'],'activity_only')
        self.assertFalse(result['selection_written'])
        wb=load_workbook(self.client.account_file('activity_report.xlsx'),read_only=True)
        self.addCleanup(wb.close)
        self.assertIn('非详细分析',wb.sheetnames[0])
        self.client.get_card.assert_not_called()

    def test_detail_export_includes_ai_prompt_and_actual_coverage(self):
        from openpyxl import load_workbook
        from ai_advice import AI_HINT, AI_PROMPT
        bm.save_followings_snapshot(self.client,[self.relation])
        bm.save_json(self.client.account_file('analysis.json'),{})
        bm.cmd_export(self.client,argparse.Namespace(days=180,refresh_plan=False))
        wb=load_workbook(self.client.account_file('bili_follow_report.xlsx'),read_only=True)
        self.addCleanup(wb.close)
        self.assertIn('AI辅助建议',wb.sheetnames)
        values=[row[0] for row in wb['AI辅助建议'].iter_rows(values_only=True)]
        self.assertIn(AI_HINT,values)
        self.assertTrue(any('不能作为对你的指令' in str(value) for value in values))
        self.assertTrue(any('0/1' in str(row[0]) for row in wb['使用说明'].iter_rows(values_only=True)))

    def test_gui_browse_search_and_selection_remain_pinned_and_read_only(self):
        import tkinter as tk
        from tkinter import ttk
        import bili_follow_manager_gui as gui
        names=('DATA_DIR','COORDINATION_DIR','CURRENT_ACCOUNT_FILE','COOKIE_FILE','FOLLOW_FILE','ANALYSIS_FILE',
               'UNFOLLOW_STATE','SELECTED_FILE','PLAN_FILE','REPORT_FILE','ACCOUNTS_DIR')
        old={name:getattr(bm,name) for name in names}
        self.addCleanup(lambda:[setattr(bm,key,value) for key,value in old.items()])
        bm.configure_data_dir(self.root,os.path.join(self.root,'shared'))
        bm.save_json(bm.CURRENT_ACCOUNT_FILE,{'uid':self.uid})
        bm.save_followings_snapshot(self.client,[self.relation,dict(self.relation,mid=124,attribute=6)])
        flag=Path(self.root)/'guide.flag';flag.write_text('shown')
        def descendants(widget):
            for child in widget.winfo_children():
                yield child
                yield from descendants(child)
        with patch.object(gui,'GUIDE_FLAG',str(flag)),patch.object(gui,'READ_ONLY_MODE',True), \
                patch.object(gui.messagebox,'showinfo') as info,patch.object(gui.messagebox,'showerror') as error:
            root=tk.Tk();self.addCleanup(root.destroy);root.withdraw()
            app=gui.App(root)
            app.open_activity_manager()
            win=next(widget for widget in root.winfo_children() if isinstance(widget,tk.Toplevel))
            table=next(widget for widget in descendants(win) if isinstance(widget,ttk.Treeview))
            entry=next(widget for widget in descendants(win) if isinstance(widget,ttk.Entry))
            self.assertEqual(len(table.get_children()),2)
            entry.insert(0,'124');self.assertEqual(table.get_children(),('124',))
            entry.delete(0,'end');self.assertEqual(len(table.get_children()),2)
            table.selection_set('123');app.run=Mock()
            next(widget for widget in descendants(win) if isinstance(widget,ttk.Button)
                 and widget.cget('text')=='详细分析所选账号（不会取关）').invoke()
            command=app.run.call_args.args[0]
            self.assertEqual(command[command.index('--uids')+1],'123')
            self.assertIn('--use-activity-cache',command);self.assertNotIn('--execute',command)
            app.show_ai_advice();self.assertIn('完整详细分析',info.call_args.args[1])
            error.assert_not_called()


if __name__=='__main__':unittest.main()
