from io import BytesIO
import unittest

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Cm

from spr_fill import Report, normalize_presentation_text


class SummarySlideTest(unittest.TestCase):
    def test_saved_slide_uses_admix_sections_and_current_metrics(self):
        deck = Presentation()
        deck.slides.add_slide(deck.slide_layouts[6])
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        slide._element.cSld.set("name", "main")
        slots = ["title", "sub", "foot", "A04_value", "A04_base"]
        slots.extend(f"{metric}_{part}" for metric in ("F03", "I02", "G02")
                     for part in ("value", "label", "base"))
        slots.extend(f"finding{i}_{part}" for i in range(1, 4) for part in ("section", "text"))
        slots.extend(f"action{i}" for i in range(1, 4))
        for slot in slots:
            shape = slide.shapes.add_textbox(Cm(1), Cm(2), Cm(8), Cm(1))
            shape.name = slot
            shape.text = "Текст эталона"
            if slot.startswith(("finding", "action")):
                shape.text_frame.add_paragraph().text = "Вторая строка эталона"
        metrics = {
            "snap_txt": "02.12.2026", "people": [], "tools": [],
            "N": 100, "done": 35, "started": 70,
            "test_avg": 76.6, "test_n": 34, "self_avg": None,
            "self_n": 0, "nps": None,
        }
        texts = {"slides": {"main": {"findings": [
            {"head": "Курс завершили 35 участников", "text": "70 человек приступили"},
            {"head": "Итоговый тест", "text": "Средний балл — 76,6%"},
            {"head": "Освоение модулей", "text": "37 человек прошли десять модулей"},
        ], "actions": [{"text": "Напомнить о сроке", "ref": "см. слайд 4"}]}}}
        Report(deck, metrics, texts, {}).main()
        output = BytesIO()
        deck.save(output)
        output.seek(0)
        rendered = {s.name: " ".join(s.text.split()) for s in Presentation(output).slides[1].shapes}
        self.assertEqual(rendered["title"], "Итоги обучения")
        self.assertEqual(rendered["A04_value"], "35 из 100")
        self.assertEqual(rendered["F03_value"], "77%")
        self.assertEqual(rendered["I02_value"], "35 из 70")
        self.assertEqual(rendered["G02_value"], "30 из 100")
        self.assertTrue(rendered["finding1_section"].startswith("Прохождение"))
        self.assertTrue(rendered["finding2_section"].startswith("Результаты"))
        self.assertEqual(rendered["finding3_section"], "Самооценка и практика")
        self.assertEqual(rendered["action1"], "Напомнить о сроке см. слайд 4")
        self.assertEqual(rendered["action2"], "")
        self.assertEqual(rendered["action3"], "")
        metrics.update(N=3, started=3, done=1, test_avg=80, test_n=1, funnel=[2])
        Report(deck, metrics, {}, {}).main()
        current = {shape.name: " ".join(shape.text.split()) for shape in slide.shapes}
        self.assertEqual(current["F03_value"], "3 из 3")
        self.assertEqual(current["F03_label"], "приступили к курсу")
        self.assertEqual(current["I02_value"], "2 из 3")
        self.assertEqual(current["G02_value"], "0 из 3")

        recs = deck.slides.add_slide(deck.slide_layouts[6])
        recs._element.cSld.set("name", "recs")
        report = Report(deck, metrics, {"report_kind": "interim"}, {})
        report.main()
        report.recs()
        self.assertFalse(report.slides("recs"))
        by_name = {shape.name: shape.text for shape in slide.shapes}
        self.assertTrue(all(by_name[f"finding{i}_text"].strip() for i in range(1, 4)))

    def test_anonymous_reports_drop_all_participant_lists(self):
        deck = Presentation()
        for key in ("main", "people", "results", "matrix"):
            slide = deck.slides.add_slide(deck.slide_layouts[6])
            slide._element.cSld.set("name", key)
        report = Report(deck, {"snap_txt": "", "people": [{"anonymous": True}], "tools": []}, {}, {})
        report.people_slide()
        report.results()
        report.matrix()
        self.assertEqual(len(deck.slides), 1)

    def test_normalizes_inherited_text_without_replacing_runs(self):
        deck = Presentation()
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        box = slide.shapes.add_textbox(Cm(1), Cm(2), Cm(8), Cm(1))
        run = box.text_frame.paragraphs[0].add_run()
        run.text = "Ёлка и отчёт"
        run.font.color.rgb = RGBColor(0, 0, 128)
        table = slide.shapes.add_table(1, 1, Cm(1), Cm(4), Cm(8), Cm(1)).table
        table.cell(0, 0).text = "Всё еще"
        slide.notes_slide.notes_text_frame.text = "Ещё одна заметка"
        deck.core_properties.title = "Отчёт"

        normalize_presentation_text(deck)
        output = BytesIO()
        deck.save(output)
        output.seek(0)
        reopened = Presentation(output)
        slide = reopened.slides[0]
        self.assertEqual(slide.shapes[0].text, "Елка и отчет")
        self.assertEqual(str(slide.shapes[0].text_frame.paragraphs[0].runs[0].font.color.rgb), "000080")
        self.assertEqual(slide.shapes[1].table.cell(0, 0).text, "Все еще")
        self.assertEqual(slide.notes_slide.notes_text_frame.text, "Еще одна заметка")
        self.assertEqual(reopened.core_properties.title, "Отчет")
