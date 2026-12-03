from io import BytesIO
import json
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from pptx import Presentation
from pptx.util import Cm

import spr_metrics
from spr_fill import Report


class HistoricalReportTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        before = "2026-01-01T10:00:00+03:00"
        after = "2026-01-03T10:00:00+03:00"
        cutoff = "2026-01-02T23:59:59+03:00"
        survey = spr_metrics.SURVEY_LESSON
        course = {"title": "СПР", "modules": [
            {"title": spr_metrics.TOOLS[0], "lessons": [
                {"id": "ai", "title": "ИИ-тест", "type": "article"},
            ]},
            {"title": "Опрос", "lessons": [
                {"id": survey, "title": "Опрос", "type": "article"},
            ]},
        ]}
        lesson = {
            "lesson_id": "ai", "created_at": before, "updated_at": after,
            "status": "completed",
            "ai_exercise_histories": {
                "mixed": [
                    {"role": "assistant", "sent_at": before, "content": "Вопрос"},
                    {"role": "user", "sent_at": after, "content": "Поздний ответ"},
                ],
                "undated": [{"role": "user", "content": "Ответ без даты"}],
            },
        }
        survey_progress = {
            "lesson_id": survey, "created_at": before, "updated_at": after,
            "status": "completed",
            "answers": {
                spr_metrics.SURV_Q[0]: {"selected_indexes": [0], "answered_at": None},
                spr_metrics.SURV_Q[1]: {"selected_indexes": [0]},
                spr_metrics.SURV_Q[2]: {"selected_indexes": [1], "answered_at": before},
                spr_metrics.SURV_Q[3]: {"selected_indexes": [0], "answered_at": after},
                spr_metrics.OPEN_Q[22]: {"text": "Ответ без даты"},
            },
        }
        assignments = [
            {"id": 1, "user_id": 1, "status": "completed", "completed_at": before,
             "exam_score_percent": 80},
        ]
        engagement = {
            "organization": {"name": "Тестовая организация"},
            "users": [],
            "assignments": [{"id": 1, "lessons": [lesson, survey_progress]}],
        }
        with TemporaryDirectory() as path:
            root = Path(path)
            for filename, data in {
                "course": course, "assign": {"assignments": assignments},
                "engagement": engagement,
            }.items():
                (root / f"{filename}.json").write_text(json.dumps(data), encoding="utf-8")
            subprocess.run([
                sys.executable, spr_metrics.__file__, path, "--snap", cutoff, "--historical",
                "--out", str(root / "metrics.json"), "--dialogs", str(root / "dialogs.json"),
            ], check=True, capture_output=True)
            cls.metrics = json.loads((root / "metrics.json").read_text(encoding="utf-8"))
            cls.dialogs = json.loads((root / "dialogs.json").read_text(encoding="utf-8"))

    def test_course_progress_and_dialogs_respect_cutoff(self):
        self.assertEqual(self.metrics["funnel"][0], 0)
        self.assertEqual(self.metrics["ai_opens"], 1)
        self.assertEqual(self.metrics["ai_answered"], 0)
        self.assertEqual(self.metrics["time_total"], [0.0])
        self.assertEqual(self.metrics["qa"]["lessons_updated_after_cutoff"], 2)
        self.assertEqual([dialog["msgs"] for dialog in self.dialogs],
                         [[["assistant", "Вопрос"]]])

    def test_historical_survey_uses_only_dated_answers_at_cutoff(self):
        self.assertAlmostEqual(self.metrics["self_avg"], 200 / 3)
        self.assertEqual(self.metrics["people"][0]["open"], {})
        self.assertEqual(self.metrics["qa"]["undated_survey_answers_excluded"], 3)

    def test_saved_funnel_marks_only_uncertain_steps(self):
        deck = Presentation()
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        slide._element.cSld.set("name", "funnel")
        slots = ["sub", "so_what", "foot", "A04_value", "A04_label", "B03_value", "B03_label"]
        slots += [f"step{i:02d}_{part}" for i in range(1, 13)
                  for part in ("name", "value", "bar", "track")]
        for name in slots:
            shape = slide.shapes.add_textbox(Cm(1), Cm(2), Cm(8), Cm(1))
            shape.name = name
            shape.text = "Текст шаблона"
        with patch("spr_fill.shape_text_height", return_value=0.5):
            Report(deck, self.metrics, {}, {}).funnel()
        output = BytesIO()
        deck.save(output)
        output.seek(0)
        rendered = {shape.name: " ".join(shape.text.split())
                    for shape in Presentation(output).slides[0].shapes}
        self.assertEqual(rendered["step01_value"], "≥0 из 1")
        self.assertEqual(rendered["step02_value"], "0 из 1")
        self.assertEqual(rendered["step11_value"], "≥0 из 1")
        self.assertEqual(rendered["step12_value"], "1 из 1")
        self.assertIn("подтвержденный минимум", rendered["foot"])

    def test_saved_status_slide_displays_unknown_exam_count(self):
        self.assertEqual(self.metrics["done"], 1)
        self.assertIsNone(self.metrics["test_completed_n"])
        deck = Presentation()
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        slide._element.cSld.set("name", "status")
        slots = [
            "title", "base_line", "so_what", "so_what_box", "item_line",
            "block_A01_value", "block_none_label", "block_done", "block_done_value",
            "block_done_label",
        ] + [f"item{i}_{part}" for i in range(1, 6) for part in ("dot", "value", "label")]
        for name in slots:
            shape = slide.shapes.add_textbox(Cm(1), Cm(2), Cm(8), Cm(1))
            shape.name = name
            shape.text = "Текст шаблона"

        with patch("spr_fill.shape_text_height", return_value=0.5):
            Report(deck, self.metrics, {}, {}).status()
        output = BytesIO()
        deck.save(output)
        output.seek(0)
        rendered = {shape.name: shape.text for shape in Presentation(output).slides[0].shapes}
        self.assertEqual(" ".join(rendered["item3_value"].split()), "Нет данных")
        self.assertIn("на дату среза", " ".join(rendered["item3_label"].split()))
