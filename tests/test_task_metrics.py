import os
import tempfile
import unittest
from unittest.mock import patch

import bili_follow_manager as bm
from task_metrics import TaskMetrics, activate_metrics, measured_sleep


class TaskMetricsTests(unittest.TestCase):
    def test_wait_and_stage_measurements_use_monotonic_clock(self):
        class Clock:
            value = 10.0

            def __call__(self):
                return self.value

        clock = Clock()
        metrics = TaskMetrics(clock=clock)

        def fake_sleep(seconds):
            clock.value += seconds

        metrics.wait(1.25, "paging", sleeper=fake_sleep)
        with metrics.measure("report"):
            clock.value += 0.5
        values = dict(metrics.snapshot())
        self.assertEqual(values["wait_calls.paging"], 1)
        self.assertEqual(values["wait_requested_ms.paging"], 1250)
        self.assertEqual(values["stage_seconds.wait_actual_seconds.paging"], 1.25)
        self.assertEqual(values["stage_seconds.report"], 0.5)
        self.assertEqual(values["elapsed_seconds"], 1.75)

    def test_wait_instrumentation_preserves_sleep_value_and_safe_summary(self):
        metrics = TaskMetrics()
        waits = []
        with activate_metrics(metrics), patch("task_metrics.time.sleep", side_effect=waits.append):
            measured_sleep(0.8, "paging")
        self.assertEqual(waits, [0.8])
        summary = bm.format_task_metrics(metrics.snapshot())
        self.assertIn("原定等待 0.800s", summary)
        self.assertNotIn("SESSDATA", summary)
        self.assertNotIn("https://", summary)

    def test_offline_task_result_reports_zero_transport(self):
        with tempfile.TemporaryDirectory(prefix="metrics-offline-", dir=os.path.dirname(os.path.dirname(__file__))) as root:
            client = bm.LocalDataContext(root)
            result = bm.task_result_for("status", client=client, raw=None)
            values = dict(result.metrics)
            self.assertEqual(values.get("http_attempts", 0), 0)
            self.assertIn("HTTP 0 次", bm.format_task_metrics(result.metrics))
            self.assertNotIn("接口：", bm.format_task_metrics(result.metrics))


if __name__ == "__main__":
    unittest.main()
