import unittest

from pptx import Presentation
from pptx.util import Cm

from spr_common import NS

from spr_fill import Report


class ReportLinksTest(unittest.TestCase):
    def test_resolves_ranges_after_removing_optional_slides(self):
        deck = Presentation()
        slides = {}
        for key in ("main", "status", "test", "test_tools", "nps"):
            slide = deck.slides.add_slide(deck.slide_layouts[6])
            slide._element.cSld.set("name", key)
            slides[key] = slide
        shapes = slides["main"].shapes
        for value in ("Слайды {s:test}–{e:test_tools}", "NPS · слайд {s:nps}",
                      "см. слайды {s:status}, {s:nps}", "Слайды {s:nps}–{e:status}"):
            shapes.add_textbox(Cm(1), Cm(1), Cm(4), Cm(1)).text = value
        shapes[1].click_action.target_slide = slides["nps"]
        shapes[2].click_action.target_slide = slides["status"]
        report = Report(deck, {"snap_txt": "", "people": [], "tools": []}, {}, {})
        report.drop("test")
        report.drop("test_tools")
        report.drop("nps")
        report.resolve_refs()

        self.assertEqual([shape.text for shape in shapes],
                         ["", "NPS", "см. слайд 2", "Слайд 2"])
        self.assertIsNone(shapes[1].click_action.target_slide)
        self.assertEqual(shapes[2].click_action.target_slide, slides["status"])

    def test_links_only_reference_with_matching_inline_style(self):
        deck = Presentation()
        source = deck.slides.add_slide(deck.slide_layouts[6])
        target = deck.slides.add_slide(deck.slide_layouts[6])
        source._element.cSld.set("name", "main")
        target._element.cSld.set("name", "status")
        shape = source.shapes.add_textbox(Cm(1), Cm(1), Cm(6), Cm(2))
        shape.text = "Динамика · см. слайд {s:status}"
        Report(deck, {"snap_txt": "", "people": [], "tools": []}, {}, {}).resolve_refs()

        body, reference = shape.text_frame.paragraphs[0].runs
        self.assertEqual(body.text, "Динамика · ")
        self.assertEqual(reference.text, "см. слайд 2")
        self.assertEqual(body.font.color.rgb, reference.font.color.rgb)
        self.assertEqual(body.font.size, reference.font.size)
        self.assertFalse(reference.font.underline)
        self.assertIsNone(body._r.find("a:rPr/a:hlinkClick", NS))
        link = reference._r.find("a:rPr/a:hlinkClick", NS)
        self.assertIs(source.part.related_part(link.get(f'{{{NS["r"]}}}id')), target.part)
