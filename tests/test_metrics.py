import json
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest

import spr_metrics


class MetricsSmokeTest(unittest.TestCase):
    def test_timestamp_preserves_offset_and_subseconds(self):
        stamp = spr_metrics.P("2026-01-02T23:59:59.500+03:00")
        self.assertEqual(stamp.isoformat(), "2026-01-02T23:59:59.500000+03:00")

    def test_statuses_at_cutoff(self):
        before = "2026-01-01T12:00:00+03:00"
        after = "2026-01-03T12:00:00+03:00"
        cutoff = "2026-01-02T23:59:59+03:00"
        lesson_id = spr_metrics.SURVEY_LESSON
        course = {
            "title": "СПР",
            "modules": [{"title": "Опрос", "lessons": [
                {"id": lesson_id, "title": "Опрос", "type": "text"}
            ]}],
        }
        assignments = [
            {"id": 1, "user_id": 1, "status": "completed",
             "completed_at": before, "exam_score_percent": 80},
            {"id": 2, "user_id": 2, "status": "completed", "completed_at": after},
            {"id": 3, "user_id": 3, "status": "new"},
            {"id": 4, "user_id": 4, "status": "canceled"},
            {"id": 5, "user_id": 5, "status": "new", "created_at": after},
        ]
        lesson = {"lesson_id": lesson_id, "status": "completed",
                  "created_at": before, "updated_at": before}
        old_ai = {**lesson, "lesson_id": "retired-ai", "ai_exercise_histories": {
            "prompt": [{"role": "user", "content": "Тестовая реплика"}],
        }}
        engagement = {
            "organization": {"name": "Тестовая организация"},
            "users": [],
            "assignments": [
                {"id": 1, "lessons": [lesson, old_ai]},
                {"id": 2, "lessons": [lesson]},
                {"id": 3, "lessons": [{**lesson, "created_at": after, "updated_at": after}]},
            ],
        }

        with TemporaryDirectory() as directory:
            work = Path(directory)
            for name, content in {
                "assign": {"assignments": assignments},
                "course": course,
                "engagement": engagement,
            }.items():
                (work / f"{name}.json").write_text(json.dumps(content), encoding="utf-8")
            output = work / "metrics.json"
            subprocess.run(
                [sys.executable, spr_metrics.__file__, directory,
                 "--snap", cutoff, "--out", str(output)],
                check=True, capture_output=True, text=True,
            )
            metrics = json.loads(output.read_text(encoding="utf-8"))
            subprocess.run(
                [sys.executable, spr_metrics.__file__, directory,
                 "--snap", cutoff, "--out", str(output), "--historical"],
                check=True, capture_output=True, text=True,
            )
            historical = json.loads(output.read_text(encoding="utf-8"))
            self.assertIsNone(historical["test_avg"])
            self.assertEqual(historical["done"], 1)

        self.assertEqual((metrics["N"], metrics["started"], metrics["done"]), (3, 2, 1))
        self.assertEqual(metrics["test_avg"], 80)
        self.assertEqual(metrics["qa"]["unknown_ai_lesson_progress_counts"], {"retired-ai": 1})
        self.assertEqual(metrics["ai_opens"], 0)
