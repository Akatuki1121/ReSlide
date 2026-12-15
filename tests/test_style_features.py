import json
import unittest
from pathlib import Path

from pptx import Presentation
from pptx.util import Pt
from pptx.dml.color import RGBColor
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
        self.assertTrue(any(c[1] == "塗り" for c in changes))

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
        sppr.append(parse_xml("<a:effectLst %s><a:outerShdw blurRad='1000'/><a:innerShdw blurRad='500'/><a:glow rad='1000'/></a:effectLst>" % nsdecls("a")))
        sppr.append(parse_xml("<a:solidFill %s><a:srgbClr val='AABBCC'><a:alpha val='50000'/></a:srgbClr></a:solidFill>" % nsdecls("a")))
        changes = reslide.apply_fixes([[elem]], CFG, prs.slide_width, prs.slide_height)
        self.assertIsNone(sppr.find("a:effectLst", reslide.NS))
        self.assertIsNone(sppr.find("a:solidFill/a:srgbClr/a:alpha", reslide.NS))
        self.assertTrue(any(c["type"] == "効果" for c in changes))
        self.assertFalse(any(c["type"] == "見た目" for c in changes))
        self.assertFalse(any(c["type"] == "塗り" for c in changes))
        self.assertIsNone(sppr.find(".//a:innerShdw", reslide.NS))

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

    def test_7_bold_ratio_is_aggregated_across_slides(self):
        prs = Presentation()
        slides = []
        title_slide = prs.slides.add_slide(prs.slide_layouts[6])
        title = add_text_elem(prs, title_slide, "title", 10, 10, text="ABCDE")
        title.shape.text_frame.paragraphs[0].runs[0].font.bold = True
        slides.append([title])
        body_slide = prs.slides.add_slide(prs.slide_layouts[6])
        body = add_text_elem(prs, body_slide, "body", 10, 10, text="N" * 100)
        slides.append([body])
        findings = reslide.judge_style(slides, CFG, reslide.Resolver(prs))
        self.assertFalse(any(f["type"] == "太字の割合" for f in findings))

        prs2 = Presentation()
        slides2 = []
        bold_slide = prs2.slides.add_slide(prs2.slide_layouts[6])
        bold = add_text_elem(prs2, bold_slide, "bold", 10, 10, text="B" * 30)
        bold.shape.text_frame.paragraphs[0].runs[0].font.bold = True
        slides2.append([bold])
        normal_slide = prs2.slides.add_slide(prs2.slide_layouts[6])
        normal = add_text_elem(prs2, normal_slide, "normal", 10, 10, text="N" * 70)
        slides2.append([normal])
        findings2 = reslide.judge_style(slides2, CFG, reslide.Resolver(prs2))
        bold_findings = [f for f in findings2 if f["type"] == "太字の割合"]
        self.assertEqual(len(bold_findings), 1)
        self.assertIsNone(bold_findings[0]["slide"])

    def test_8_fill_colors_are_aggregated_across_slides(self):
        prs = Presentation()
        slides = []
        for i in range(11):
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            elem = add_text_elem(prs, slide, "color%d" % i, 10, 10, text="色")
            elem.shape.fill.solid()
            elem.shape.fill.fore_color.rgb = RGBColor(i * 20, 0, 0)
            slides.append([elem])
        findings = reslide.judge_style(slides, CFG, reslide.Resolver(prs))
        color_findings = [f for f in findings if f["type"] == "塗り色の数"]
        self.assertEqual(len(color_findings), 1)
        self.assertIsNone(color_findings[0]["slide"])

    def test_9_changes_report_separates_fill_and_effect(self):
        prs, slide = self.make_presentation()
        elem = add_text_elem(prs, slide, "gradient-and-effect", 10, 10)
        sppr = elem.shape._element.find("p:spPr", reslide.NS)
        sppr.append(parse_xml("<a:gradFill %s><a:gsLst><a:gs pos='0'><a:srgbClr val='336699'/></a:gs></a:gsLst></a:gradFill>" % nsdecls("a")))
        sppr.append(parse_xml("<a:effectLst %s><a:innerShdw blurRad='500'/></a:effectLst>" % nsdecls("a")))
        changes = []
        reslide._style_apply_shape_effects(elem, 1, lambda *args: changes.append({
            "slide": args[0], "type": args[1], "elem": args[2].kind,
            "label": args[3], "head": args[2].name, "detail": args[4]
        }))
        report = reslide.build_changes_report("sample.pptx", "sample_reslide.pptx", changes)
        self.assertIn("[塗り]", report)
        self.assertIn("[効果]", report)
        self.assertIn("塗り 1件", report)
        self.assertIn("効果 1件", report)


    def test_10_heading_punctuation_and_twenty_character_limit(self):
        prs, slide = self.make_presentation()
        exact = add_text_elem(prs, slide, "heading20", 10, 10, text="あ" * 20)
        exact.ph_type = "TITLE"
        exact_run = exact.shape.text_frame.paragraphs[0].runs[0]._r
        exact_run.find("a:rPr", reslide.NS).attrib.pop("sz", None)
        exact_run.getparent().append(parse_xml("<a:endParaRPr %s sz='2600'/>" % nsdecls("a")))
        self.assertEqual(reslide._style_effective_size(reslide.Resolver(prs), exact.shape, exact_run), 26)
        punctuation = add_text_elem(prs, slide, "heading-punctuation", 10, 30, text="見出しです！")
        punctuation.ph_type = "TITLE"
        findings = reslide.judge_style([[exact, punctuation]], CFG, reslide.Resolver(prs))
        self.assertFalse(any(f["type"] == "見出しの長さ" for f in findings))
        self.assertTrue(any(f["type"] == "見出しの句読点" for f in findings))
        long_heading = add_text_elem(prs, slide, "heading21", 10, 50, text="あ" * 21)
        long_heading.ph_type = "TITLE"
        findings = reslide.judge_style([[long_heading]], CFG, reslide.Resolver(prs))
        self.assertTrue(any(f["type"] == "見出しの長さ" for f in findings))

    def test_11_arrow_glyph_excludes_right_arrow(self):
        prs, slide = self.make_presentation()
        ordinary = add_text_elem(prs, slide, "ordinary-arrow", 10, 10, text="手順A → 手順B")
        diagonal = add_text_elem(prs, slide, "diagonal-arrow", 10, 30, text="結果 ↗")
        findings = reslide.judge_style([[ordinary, diagonal]], CFG, reslide.Resolver(prs))
        arrow_findings = [f for f in findings if f["type"] == "矢印の文字記号代用"]
        self.assertEqual(len(arrow_findings), 1)
        self.assertIn("↗", arrow_findings[0]["detail"])

    def test_12_font_families_are_separated_by_heading_and_body(self):
        prs, slide = self.make_presentation()
        heading = add_text_elem(prs, slide, "heading-font", 10, 10, text="見出し")
        heading.ph_type = "TITLE"
        heading.shape.text_frame.paragraphs[0].runs[0]._r.get_or_add_rPr().append(
            parse_xml("<a:latin %s typeface='見出し書体A'/>" % nsdecls("a")))
        body = add_text_elem(prs, slide, "body-font", 10, 30, text="本文")
        body.shape.text_frame.paragraphs[0].runs[0]._r.get_or_add_rPr().append(
            parse_xml("<a:latin %s typeface='本文書体A'/>" % nsdecls("a")))
        body2 = add_text_elem(prs, slide, "body-font2", 10, 50, text="本文2")
        body2.shape.text_frame.paragraphs[0].runs[0]._r.get_or_add_rPr().append(
            parse_xml("<a:latin %s typeface='本文書体B'/>" % nsdecls("a")))
        findings = reslide.judge_style([[heading, body, body2]], CFG, reslide.Resolver(prs))
        font_findings = [f for f in findings if f["type"] == "フォントの種類数と役割分け"]
        self.assertEqual(len(font_findings), 1)
        self.assertIn("本文側", font_findings[0]["detail"])
        default_run = body.shape.text_frame.paragraphs[0].runs[0]._r
        self.assertTrue(reslide._style_effective_font(reslide.Resolver(prs), body.shape, default_run, "本文"))

    def test_13_highlight_contrast_requires_highlight_and_low_ratio(self):
        prs, slide = self.make_presentation()
        highlighted = add_text_elem(prs, slide, "highlighted", 10, 10, text="強調")
        run = highlighted.shape.text_frame.paragraphs[0].runs[0]._r
        rpr = run.get_or_add_rPr()
        rpr.append(parse_xml("<a:highlight %s><a:srgbClr val='FFFF00'/></a:highlight>" % nsdecls("a")))
        rpr.append(parse_xml("<a:solidFill %s><a:srgbClr val='FFFFFF'/></a:solidFill>" % nsdecls("a")))
        plain = add_text_elem(prs, slide, "plain", 10, 30, text="通常")
        findings = reslide.judge_style([[highlighted, plain]], CFG, reslide.Resolver(prs))
        self.assertEqual(sum(f["type"] == "マーカー強調のコントラスト" for f in findings), 1)
        self.assertIsNone(reslide._style_highlight_rgb(plain.shape.text_frame.paragraphs[0].runs[0]._r))

    def test_14_table_repeated_units_are_reported_per_column(self):
        prs, slide = self.make_presentation()
        shape = slide.shapes.add_table(2, 1, 0, 0, 1000000, 1000000)
        shape.table.cell(0, 0).text = "100円"
        shape.table.cell(1, 0).text = "200円"
        resolver = reslide.Resolver(prs)
        elem = reslide.Elem(1, "表", "単位表", shape.left, shape.top, shape.width, shape.height)
        elem.shape = shape
        for ri, row in enumerate(shape.table.rows):
            cell = row.cells[0]
            unit = reslide.read_text_unit(resolver, shape, cell._tc.find("a:txBody", reslide.NS),
                                          "セル(%d行1列)" % (ri + 1))
            elem.units.append(unit)
        findings = reslide.judge_style([[elem]], CFG, resolver)
        repeated = [f for f in findings if f["type"] == "表の単位の繰り返し"]
        self.assertEqual(len(repeated), 1)
        self.assertIn("表頭に1回だけ", repeated[0]["detail"])

    def test_15_heading_twenty_characters_is_not_flagged(self):
        prs, slide = self.make_presentation()
        elem = add_text_elem(prs, slide, "exact-heading", 10, 10, text="見" * 20)
        elem.ph_type = "TITLE"
        findings = reslide.judge_style([[elem]], CFG, reslide.Resolver(prs))
        self.assertFalse(any(f["type"] == "見出しの長さ" for f in findings))


    def test_16_heading_checks_only_the_heading_paragraph_in_a_shared_textbox(self):
        prs, slide = self.make_presentation()
        elem = add_text_elem(prs, slide, "mixed-heading-body", 10, 10, text="小見出し")
        heading_run = elem.shape.text_frame.paragraphs[0].runs[0]
        heading_run.font.size = Pt(24)
        heading_run._r.get_or_add_rPr().append(
            parse_xml("<a:ea %s typeface='見出し書体'/>" % nsdecls("a")))
        body_paragraph = elem.shape.text_frame.add_paragraph()
        body_paragraph.text = "本文の長い説明文です。句読点も含み、二十字を大きく超えています。"
        for run in body_paragraph.runs:
            run.font.size = Pt(12)
            run._r.get_or_add_rPr().append(
                parse_xml("<a:ea %s typeface='本文書体A'/>" % nsdecls("a")))
        elem.units = [reslide.read_text_unit(
            reslide.Resolver(prs), elem.shape,
            elem.shape._element.find("p:txBody", reslide.NS),
            "", elem.shape.width, elem.shape.height
        )]
        body2 = add_text_elem(prs, slide, "body-font-extra", 10, 40, text="本文")
        body2.shape.text_frame.paragraphs[0].runs[0]._r.get_or_add_rPr().append(
            parse_xml("<a:ea %s typeface='本文書体B'/>" % nsdecls("a")))
        body2.units = [reslide.read_text_unit(
            reslide.Resolver(prs), body2.shape,
            body2.shape._element.find("p:txBody", reslide.NS),
            "", body2.shape.width, body2.shape.height
        )]
        findings = reslide.judge_style([[elem, body2]], CFG, reslide.Resolver(prs))
        self.assertFalse(any(f["type"] in ("見出しの句読点", "見出しの長さ")
                             for f in findings))
        font_findings = [f for f in findings if f["type"] == "フォントの種類数と役割分け"]
        self.assertEqual(len(font_findings), 1)
        self.assertIn("本文側", font_findings[0]["detail"])
        self.assertNotIn("見出し側", font_findings[0]["detail"])

    def test_18_multiple_title_placeholders_are_all_heading_fonts(self):
        prs, slide = self.make_presentation()
        first = add_text_elem(prs, slide, "title-one", 10, 10, text="一つ目")
        first.ph_type = "TITLE"
        first.shape.text_frame.paragraphs[0].runs[0]._r.get_or_add_rPr().append(
            parse_xml("<a:latin %s typeface='見出し書体A'/>" % nsdecls("a")))
        second = add_text_elem(prs, slide, "title-two", 10, 30, text="二つ目")
        second.ph_type = "TITLE"
        second.shape.text_frame.paragraphs[0].runs[0]._r.get_or_add_rPr().append(
            parse_xml("<a:latin %s typeface='見出し書体B'/>" % nsdecls("a")))
        findings = reslide.judge_style([[first, second]], CFG, reslide.Resolver(prs))
        font_findings = [f for f in findings if f["type"] == "フォントの種類数と役割分け"]
        self.assertEqual(len(font_findings), 1)
        self.assertIn("見出し側", font_findings[0]["detail"])
        self.assertNotIn("本文側", font_findings[0]["detail"])

    def test_17_bullet_paragraph_is_not_selected_as_a_heading(self):
        prs, slide = self.make_presentation()
        bullet = add_text_elem(prs, slide, "bullet", 10, 10, text="・上限： 5,000円")
        bullet.shape.text_frame.paragraphs[0].runs[0].font.size = Pt(24)
        bullet.units = [reslide.read_text_unit(
            reslide.Resolver(prs), bullet.shape,
            bullet.shape._element.find("p:txBody", reslide.NS),
            "", bullet.shape.width, bullet.shape.height
        )]
        findings = reslide.judge_style([[bullet]], CFG, reslide.Resolver(prs))
        self.assertFalse(any(f["type"] in ("見出しの句読点", "見出しの長さ")
                             for f in findings))



if __name__ == "__main__":
    unittest.main()
