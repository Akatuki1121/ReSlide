import json
import unittest
from pathlib import Path

from pptx import Presentation
from pptx.util import Pt
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls

import reslide

ROOT = Path(__file__).resolve().parents[1]
CFG = json.loads((ROOT / "reslide_config.json").read_text(encoding="utf-8"))


def add_text_elem(prs, slide, name, x, y, w=10, h=12, text="検証用の本文テキストです。これは十分に長い文章です。"):
    shape = slide.shapes.add_textbox(int(x * reslide.EMU_PER_MM), int(y * reslide.EMU_PER_MM),
                                     int(w * reslide.EMU_PER_MM), int(h * reslide.EMU_PER_MM))
    shape._element.xpath(".//p:cNvPr")[0].set("name", name)
    shape.text_frame.text = text
    for run in shape.text_frame.paragraphs[0].runs:
        run.font.size = Pt(12)
    unit = reslide.read_text_unit(reslide.Resolver(prs), shape, shape._element.find("p:txBody", reslide.NS),
                                  "", shape.width, shape.height)
    elem = reslide.Elem(1, "テキスト枠", name, shape.left, shape.top, shape.width, shape.height)
    elem.shape, elem.tf, elem.units = shape, reslide.Tf(), [unit]
    return elem


def add_line_spacing(elem, value):
    ppr = elem.shape.text_frame.paragraphs[0]._p.get_or_add_pPr()
    ln = parse_xml("<a:lnSpc %s><a:spcPct val='%d'/></a:lnSpc>" % (nsdecls("a"), value))
    ppr.append(ln)


class StyleFeatureTests(unittest.TestCase):
    def make_presentation(self):
        prs = Presentation()
        return prs, prs.slides.add_slide(prs.slide_layouts[6])

    def test_1_gap_mode_and_collision_guard(self):
        prs, slide = self.make_presentation()
        elems = [add_text_elem(prs, slide, n, x, 10) for n, x in
                 (("A", 10), ("B", 24), ("C", 38), ("D", 57))]
        changes = []
        reslide._style_apply_gaps(elems, 1, "横", CFG, 100 * reslide.EMU_PER_MM, 100 * reslide.EMU_PER_MM,
                                  lambda *args: changes.append(args))
        self.assertAlmostEqual(reslide.mm(elems[3].x), 52.0, places=1)
        self.assertTrue(any(c[1] == "間隔" for c in changes))

        prs2, slide2 = self.make_presentation()
        blocked = [add_text_elem(prs2, slide2, n, x, 10) for n, x in
                   (("A", 10), ("B", 24), ("C", 38), ("D", 57))]
        obstacle_shape = slide2.shapes.add_shape(1, int(52 * reslide.EMU_PER_MM), int(10 * reslide.EMU_PER_MM),
                                                  int(4 * reslide.EMU_PER_MM), int(12 * reslide.EMU_PER_MM))
        obstacle = reslide.Elem(1, "図形", "障害物", obstacle_shape.left, obstacle_shape.top,
                                obstacle_shape.width, obstacle_shape.height)
        obstacle.shape, obstacle.tf = obstacle_shape, reslide.Tf()
        blocked.append(obstacle)
        unresolved = []
        reslide._style_apply_gaps(blocked, 1, "横", CFG, 100 * reslide.EMU_PER_MM, 100 * reslide.EMU_PER_MM,
                                  lambda *args: unresolved.append(args))
        self.assertAlmostEqual(reslide.mm(blocked[3].x), 57.0, places=1)
        self.assertTrue(any(c[1] == "未解消" for c in unresolved))

    def test_2_line_spacing_90_to_115(self):
        prs, slide = self.make_presentation()
        elems = [add_text_elem(prs, slide, "L%d" % i, 10 + i * 20, 10) for i in range(3)]
        for elem, value in zip(elems, (90000, 115000, 115000)):
            add_line_spacing(elem, value)
        changes = []
        reslide._style_apply_line_spacing([elems], lambda *args: changes.append(args))
        val = elems[0].shape._element.find(".//a:lnSpc/a:spcPct", reslide.NS).get("val")
        self.assertEqual(val, "115000")
        self.assertTrue(any(c[1] == "行間" for c in changes))

    def test_3_gradient_start_color_and_unresolved_theme(self):
        prs, slide = self.make_presentation()
        elem = add_text_elem(prs, slide, "gradient", 10, 10)
        sppr = elem.shape._element.find("p:spPr", reslide.NS)
        sppr.append(parse_xml("<a:gradFill %s><a:gsLst><a:gs pos='0'><a:srgbClr val='336699'/></a:gs><a:gs pos='100000'><a:srgbClr val='FFFFFF'/></a:gs></a:gsLst></a:gradFill>" % nsdecls("a")))
        changes = []
        reslide._style_apply_shape_effects(elem, 1, lambda *args: changes.append(args))
        self.assertEqual(sppr.find("a:solidFill/a:srgbClr", reslide.NS).get("val"), "336699")

        theme_elem = add_text_elem(prs, slide, "theme-gradient", 30, 10)
        theme_sppr = theme_elem.shape._element.find("p:spPr", reslide.NS)
        theme_sppr.append(parse_xml("<a:gradFill %s><a:gsLst><a:gs pos='0'><a:schemeClr val='accent1'/></a:gs></a:gsLst></a:gradFill>" % nsdecls("a")))
        unresolved = []
        reslide._style_apply_shape_effects(theme_elem, 1, lambda *args: unresolved.append(args))
        self.assertIsNotNone(theme_sppr.find("a:gradFill", reslide.NS))
        self.assertTrue(any(c[1] == "未解消" for c in unresolved))

    def test_4_remove_shadow_glow_and_transparency(self):
        prs, slide = self.make_presentation()
        elem = add_text_elem(prs, slide, "effects", 10, 10)
        sppr = elem.shape._element.find("p:spPr", reslide.NS)
        sppr.append(parse_xml("<a:effectLst %s><a:outerShdw blurRad='1000'/><a:glow rad='1000'/></a:effectLst>" % nsdecls("a")))
        sppr.append(parse_xml("<a:solidFill %s><a:srgbClr val='AABBCC'><a:alpha val='50000'/></a:srgbClr></a:solidFill>" % nsdecls("a")))
        changes = []
        reslide._style_apply_shape_effects(elem, 1, lambda *args: changes.append(args))
        self.assertIsNone(sppr.find("a:effectLst", reslide.NS))
        self.assertIsNone(sppr.find("a:solidFill/a:srgbClr/a:alpha", reslide.NS))
        self.assertTrue(any(c[1] == "見た目" for c in changes))

    def test_5_bold_ratio_uses_defRPr_and_threshold(self):
        prs, slide = self.make_presentation()
        elem = add_text_elem(prs, slide, "bold", 10, 10, text="ABCDEFGHIJ")
        ppr = elem.shape.text_frame.paragraphs[0]._p.get_or_add_pPr()
        ppr.append(parse_xml("<a:defRPr %s b='1'/>" % nsdecls("a")))
        findings = reslide.judge_style([[elem]], CFG, reslide.Resolver(prs))
        self.assertTrue(any(f["type"] == "太字の割合" for f in findings))

        prs2, slide2 = self.make_presentation()
        low = add_text_elem(prs2, slide2, "low", 10, 10, text="ABCDEFGHIJ")
        para = low.shape.text_frame.paragraphs[0]
        para.clear()
        first = para.add_run()
        first.text, first.font.bold = "A", True
        rest = para.add_run()
        rest.text = "BCDEFGHIJ"
        findings_low = reslide.judge_style([[low]], CFG, reslide.Resolver(prs2))
        self.assertFalse(any(f["type"] == "太字の割合" for f in findings_low))

    def test_6_existing_small_text_detection_and_fix_remain(self):
        prs, slide = self.make_presentation()
        for i, y in enumerate((10, 90), 1):
            elem = add_text_elem(prs, slide, "body%d" % i, 10, y, 120, 70,
                                 "これは既存の小さい本文検出を維持するための十分に長い日本語テキストです。")
            for run in elem.shape.text_frame.paragraphs[0].runs:
                run.font.size = Pt(10)
        slides = reslide.read_presentation(prs, reslide.Resolver(prs))
        findings, _stats = reslide.judge(slides, CFG, prs.slide_width, prs.slide_height,
                                         reslide.slide_backgrounds(prs))
        self.assertTrue(any(f["type"] == "小さい文字" for fs in findings.values() for f in fs))
        reslide.apply_fixes(slides, CFG, prs.slide_width, prs.slide_height)
        sizes = [int(run_el.find("a:rPr", reslide.NS).get("sz")) / 100
                 for e in slides[0] for u in e.units for p in u.paragraphs
                 for run_el, _text in p["run_els"]]
        self.assertTrue(sizes and all(size > 10 for size in sizes))


if __name__ == "__main__":
    unittest.main()
