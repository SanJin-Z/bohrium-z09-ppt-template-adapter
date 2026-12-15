#!/usr/bin/env python3
"""Comprehensive self-contained regression suite for academic-ppt-template-adapter."""
from __future__ import annotations

import copy
import json
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from lxml import etree
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt
import yaml

SKILL_ROOT = Path(__file__).resolve().parents[1]
SCRIPTS_DIR = SKILL_ROOT / "scripts"
sys.path.insert(0, str(SCRIPTS_DIR))

from contract_manager import audit_contract, finalize_result, init_contract, write_failure_result  # noqa: E402
from deck_adapter import build_deck, scaffold_migration_plan  # noqa: E402
from layout_engine import plan_slide_geometry, solve_typography_ladder  # noqa: E402
from ooxml_utils import (  # noqa: E402
    NS_A,
    NS_P,
    NS_R,
    detect_background_rgb,
    parse_theme_xml,
    safe_resolve_path,
    wcag_contrast_ratio,
)
from render_and_audit import audit_deck, inspect_pdf_render  # noqa: E402
from source_inspector import (  # noqa: E402
    crop_pdf_figure,
    inspect_pdf,
    inspect_starting_deck,
    inspect_template,
    inventory_workspace,
)


def _import_fitz():
    try:
        import pymupdf as fitz  # type: ignore
        return fitz
    except ImportError:
        import fitz  # type: ignore
        return fitz


def _make_multi_master_template(path: Path) -> Path:
    """Create a 16:9 PPTX template with 2 distinct masters, custom theme, and fixed logo decoration."""
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    from pptx.opc.packuri import PackURI
    from pptx.parts.slide import SlideLayoutPart, SlideMasterPart

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    # Create fixed decorative shapes via a temporary slide and append their XML to Master 0 spTree
    m0 = prs.slide_masters[0]
    tmp_slide = prs.slides.add_slide(m0.slide_layouts[6])
    logo = tmp_slide.shapes.add_shape(1, Inches(11.6), Inches(0.18), Inches(1.4), Inches(0.45))
    logo.name = "TemplateTopRightLogo"
    logo.fill.solid()
    logo.fill.fore_color.rgb = RGBColor(31, 78, 121)

    bar = tmp_slide.shapes.add_shape(1, Inches(0.0), Inches(7.38), Inches(13.333), Inches(0.12))
    bar.name = "TemplateBottomBar"
    bar.fill.solid()
    bar.fill.fore_color.rgb = RGBColor(31, 78, 121)

    m0_spTree = m0._element.find(f"{{{NS_P}}}cSld").find(f"{{{NS_P}}}spTree")
    m0_spTree.append(copy.deepcopy(logo._element))
    m0_spTree.append(copy.deepcopy(bar._element))

    # Remove temporary slide cleanly
    for sid in list(prs.slides._sldIdLst):
        prs.part.drop_rel(sid.rId)
        prs.slides._sldIdLst.remove(sid)

    # Build Master 1 (Dark Closing Master)
    m0_part = m0.part
    pkg = prs.part.package
    m1_el = copy.deepcopy(m0._element)
    sld_lay_lst = m1_el.find(f"{{{NS_P}}}sldLayoutIdLst")
    if sld_lay_lst is not None:
        for ch in list(sld_lay_lst):
            sld_lay_lst.remove(ch)

    cSld = m1_el.find(f"{{{NS_P}}}cSld")
    bg_el = cSld.find(f"{{{NS_P}}}bg")
    if bg_el is not None:
        cSld.remove(bg_el)
    bg_new = etree.Element(f"{{{NS_P}}}bg")
    bgPr = etree.SubElement(bg_new, f"{{{NS_P}}}bgPr")
    solid = etree.SubElement(bgPr, f"{{{NS_A}}}solidFill")
    etree.SubElement(solid, f"{{{NS_A}}}srgbClr", val="102038")
    cSld.insert(0, bg_new)

    m1_part = SlideMasterPart(
        PackURI("/ppt/slideMasters/slideMaster2.xml"),
        m0_part.content_type,
        pkg,
        m1_el,
    )
    for rel in m0_part.rels.values():
        if "theme" in str(rel.reltype).lower():
            m1_part.relate_to(rel.target_part, rel.reltype)

    l0 = m0.slide_layouts[1]
    l1_part = SlideLayoutPart(
        PackURI("/ppt/slideLayouts/slideLayout99.xml"),
        l0.part.content_type,
        pkg,
        copy.deepcopy(l0._element),
    )
    l1_part._element.find(f"{{{NS_P}}}cSld").set("name", "Dark Closing Layout")
    l1_part.relate_to(m1_part, RT.SLIDE_MASTER)
    r_id = m1_part.relate_to(l1_part, RT.SLIDE_LAYOUT)
    if sld_lay_lst is None:
        sld_lay_lst = etree.SubElement(m1_el, f"{{{NS_P}}}sldLayoutIdLst")
    etree.SubElement(sld_lay_lst, f"{{{NS_P}}}sldLayoutId", id="2147483999", **{f"{{{NS_R}}}id": r_id})

    pres_r_id = prs.part.relate_to(m1_part, RT.SLIDE_MASTER)
    m_id_lst = prs._element.find(f"{{{NS_P}}}sldMasterIdLst")
    etree.SubElement(m_id_lst, f"{{{NS_P}}}sldMasterId", id="2147483998", **{f"{{{NS_R}}}id": pres_r_id})

    # Add 1 sample slide in template (to confirm create/migrate clears sample slides while keeping masters)
    s0 = prs.slides.add_slide(m0.slide_layouts[0])
    if s0.shapes.title:
        s0.shapes.title.text = "Template Sample Cover"

    prs.save(str(path))
    return path


def _make_png(path: Path, size=(640, 360), color=(45, 110, 175)) -> Path:
    im = Image.new("RGB", size, color)
    draw = ImageDraw.Draw(im)
    draw.rectangle([20, 20, size[0] - 20, size[1] - 20], outline=(255, 255, 255), width=6)
    draw.line([40, size[1] - 40, size[0] - 40, 40], fill=(240, 190, 60), width=5)
    im.save(str(path), format="PNG")
    return path


def _make_sample_pdf(path: Path, png_path: Path, pages: int = 2) -> Path:
    fitz = _import_fitz()
    doc = fitz.open()
    for i in range(pages):
        p = doc.new_page(width=595, height=842)
        p.insert_text((72, 80), f"Synthetic Research Paper Page {i + 1}", fontsize=16)
        p.insert_text((72, 115), f"Figure {i + 1}: Experimental performance improves by 12.{i + 3}%.", fontsize=11)
        if i == 0:
            p.insert_image(fitz.Rect(72, 160, 450, 380), filename=str(png_path))
    doc.save(str(path))
    return path


class Z09TemplateAdapterTests(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.base = Path(self._tmp.name)

    def tearDown(self):
        self._tmp.cleanup()

    def test_01_multi_master_template_inspection(self):
        tpl = _make_multi_master_template(self.base / "tpl.pptx")
        rep = inspect_template(tpl)
        self.assertEqual(rep["master_count"], 2)
        self.assertEqual(rep["aspect_ratio"], "16:9")
        self.assertGreater(rep["total_layout_count"], 5)
        self.assertTrue(any(lay["master_index"] == 1 for lay in rep["layouts"]))
        self.assertTrue(rep["masters"][0]["theme"]["theme_xml_sha256"])
        self.assertEqual(rep["masters"][1]["background_hex"], "#102038")
        self.assertIn("cover", rep["recommended_role_map"])
        self.assertIn("content", rep["recommended_role_map"])
        self.assertTrue(len(rep["layouts"][0]["fixed_decorations"]) >= 2)

    def test_02_multi_master_addressing_and_theme_preservation(self):
        tpl = _make_multi_master_template(self.base / "tpl.pptx")
        plan = {
            "case_id": "test-02",
            "mode": "create",
            "goal": "Multi-master preservation test",
            "duration_minutes": 5,
            "slide_count": 3,
            "slides": [
                {"role": "cover", "layout": {"master": 0, "layout": 0}, "title": "Cover Slide", "subtitle": "Sub", "time_seconds": 30, "notes": {"delivery": "Open."}},
                {"role": "content", "layout": {"master": 0, "layout": 1}, "title": "Main Claim", "bullets": ["Point A", "Point B"], "evidence": [{"file": "tpl.pptx", "locator": "p.1"}], "time_seconds": 60, "notes": {"delivery": "Explain."}},
                {"role": "conclusion", "layout": "1:0", "title": "Dark Master Closing", "bullets": ["Key takeaway"], "evidence": [{"file": "tpl.pptx", "locator": "p.2"}], "time_seconds": 45, "notes": {"delivery": "Close."}},
            ],
        }
        out_dir = self.base / "out02"
        build_deck(plan, tpl, out_dir, source_root=self.base)
        prs = Presentation(str(out_dir / "deck.pptx"))
        self.assertEqual(len(prs.slides), 3)
        # Slide 3 must be on Master 1
        self.assertEqual(prs.slides[2].slide_layout.slide_master, prs.slide_masters[1])
        self.assertEqual(parse_theme_xml(prs.slide_masters[0])["theme_xml_sha256"], parse_theme_xml(Presentation(str(tpl)).slide_masters[0])["theme_xml_sha256"])
        aud = audit_deck(plan, tpl, out_dir / "deck.pptx", source_root=self.base)
        self.assertEqual(aud["errors"], [])

    def test_03_cjk_latin_dual_font_and_markdown_clean(self):
        tpl = _make_multi_master_template(self.base / "tpl.pptx")
        plan = {
            "case_id": "test-03",
            "mode": "create",
            "goal": "Bilingual CJK+Latin dual-font test",
            "duration_minutes": 4,
            "slide_count": 2,
            "cjk_font_family": "Noto Sans CJK SC",
            "slides": [
                {"role": "cover", "layout": "0:0", "title": "科研汇报模板适配 Bilingual", "subtitle": "报告人：测试", "time_seconds": 30, "notes": {"delivery": "开场。"}},
                {
                    "role": "content", "layout": "0:1",
                    "title": "实验结论：**准确率**提升至 96.4%",
                    "bullets": [
                        "- **核心发现**：温度 T = 300 K 时迁移率提升（μm²/V·s）。",
                        {"text": "次级说明：误差 ≤ ±0.05。", "level": 1},
                    ],
                    "evidence": [{"file": "tpl.pptx", "locator": "Section 3"}],
                    "time_seconds": 60,
                    "notes": {"delivery": "重点说明双语与科学符号。"},
                },
            ],
        }
        out_dir = self.base / "out03"
        build_deck(plan, tpl, out_dir, source_root=self.base)
        prs = Presentation(str(out_dir / "deck.pptx"))
        slide2 = prs.slides[1]
        found_ea = False
        found_bold = False
        for sh in slide2.shapes:
            if getattr(sh, "has_text_frame", False):
                self.assertNotIn("**", sh.text)
                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        if r.font.bold:
                            found_bold = True
                        rPr = r._r.find(qn("a:rPr"))
                        if rPr is not None and rPr.find(qn("a:ea")) is not None:
                            found_ea = True
        self.assertTrue(found_ea, "Expected <a:ea> XML element on CJK runs")
        self.assertTrue(found_bold, "Expected **bold** parsed into native bold run")

    def test_04_native_styled_table_and_contrast(self):
        tpl = _make_multi_master_template(self.base / "tpl.pptx")
        plan = {
            "case_id": "test-04",
            "mode": "create",
            "goal": "Native table styling",
            "duration_minutes": 4,
            "slide_count": 2,
            "slides": [
                {"role": "cover", "layout": "0:0", "title": "Table Demo", "time_seconds": 20, "notes": {"delivery": "Intro."}},
                {
                    "role": "table", "layout": "0:1",
                    "title": "Ablation Results Table",
                    "bullets": ["Baseline vs Proposed across 3 splits."],
                    "table": {
                        "headers": ["Model", "Accuracy", "Latency (ms)"],
                        "rows": [["Baseline", "81.2%", "14.5"], ["Ours", "92.8%", "11.2"]],
                        "highlight_rows": [1],
                        "caption": "Table 1: Benchmark comparison.",
                    },
                    "evidence": [{"file": "tpl.pptx", "locator": "Table 1"}],
                    "time_seconds": 60,
                    "notes": {"emphasis": "Ours improves +11.6% while reducing latency."},
                },
            ],
        }
        out_dir = self.base / "out04"
        build_deck(plan, tpl, out_dir, source_root=self.base)
        prs = Presentation(str(out_dir / "deck.pptx"))
        tbl_shapes = [s for s in prs.slides[1].shapes if getattr(s, "has_table", False)]
        self.assertEqual(len(tbl_shapes), 1)
        self.assertEqual(len(tbl_shapes[0].table.rows), 3)
        aud = audit_deck(plan, tpl, out_dir / "deck.pptx", source_root=self.base)
        self.assertEqual(aud["errors"], [])

    def test_05_multi_figure_grid_and_aspect_ratio(self):
        tpl = _make_multi_master_template(self.base / "tpl.pptx")
        f1 = _make_png(self.base / "f1.png", (800, 400))
        f2 = _make_png(self.base / "f2.png", (400, 700), (160, 60, 60))
        f3 = _make_png(self.base / "f3.png", (500, 500), (60, 140, 80))
        plan = {
            "case_id": "test-05",
            "mode": "create",
            "goal": "Multi-figure aspect protection",
            "duration_minutes": 4,
            "slide_count": 2,
            "slides": [
                {"role": "cover", "layout": "0:0", "title": "Multi Figure", "time_seconds": 20, "notes": {"delivery": "Open."}},
                {
                    "role": "figure_right", "layout": "0:1",
                    "title": "Three Figures Preserve True Aspect Ratios",
                    "bullets": ["Panel A: wide chart.", "Panel B: tall plot.", "Panel C: square map."],
                    "figures": [
                        {"path": "f1.png", "source_ref": "Fig 1A", "caption": "Fig 1A"},
                        {"path": "f2.png", "source_ref": "Fig 1B", "caption": "Fig 1B"},
                        {"path": "f3.png", "source_ref": "Fig 1C", "caption": "Fig 1C"},
                    ],
                    "evidence": [{"file": "f1.png", "locator": "Fig 1A-C"}],
                    "time_seconds": 90,
                    "notes": {"delivery": "Compare all three panels."},
                },
            ],
        }
        out_dir = self.base / "out05"
        build_deck(plan, tpl, out_dir, source_root=self.base)
        aud = audit_deck(plan, tpl, out_dir / "deck.pptx", source_root=self.base)
        self.assertEqual(aud["errors"], [], f"Unexpected audit errors: {aud['errors']}")

    def test_06_cover_crop_allowed_preserves_zero_distortion(self):
        tpl = _make_multi_master_template(self.base / "tpl.pptx")
        _make_png(self.base / "wide.png", (1200, 400))
        plan = {
            "case_id": "test-06",
            "mode": "create",
            "goal": "Cover crop test",
            "duration_minutes": 3,
            "slide_count": 1,
            "slides": [
                {
                    "role": "figure_right", "layout": "0:1",
                    "title": "Explicit Cover Crop",
                    "bullets": ["Cropped cleanly without stretching."],
                    "figures": [{"path": "wide.png", "source_ref": "Fig 1", "fit_mode": "cover", "crop_allowed": True, "box": {"x": 7.5, "y": 1.6, "w": 4.5, "h": 4.5}}],
                    "evidence": [{"file": "wide.png", "locator": "Fig 1"}],
                    "time_seconds": 60,
                    "notes": {"delivery": "Square crop."},
                }
            ],
        }
        out_dir = self.base / "out06"
        build_deck(plan, tpl, out_dir, source_root=self.base)
        aud = audit_deck(plan, tpl, out_dir / "deck.pptx", source_root=self.base)
        self.assertEqual(aud["errors"], [])

    def test_07_typography_ladder_floor_protection(self):
        dense = [f"Point {i}: Detailed empirical measurement with numerical uncertainty bounds and method constraints across multiple replicates." for i in range(12)]
        res = solve_typography_ladder(dense, 5.2, 4.0, base_pt=20.0, min_pt=13.0, base_space_pt=8.0)
        self.assertGreaterEqual(res["font_pt"], 13.0)
        self.assertTrue(res["overflow_detected"])

    def test_08_logo_collision_avoidance(self):
        from ooxml_utils import boxes_intersect
        tpl = _make_multi_master_template(self.base / "tpl.pptx")
        rep = inspect_template(tpl)
        prs = Presentation(str(tpl))
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        # Simulate a wide title_box that would hit the top-right logo if not avoided
        geom = plan_slide_geometry(
            {"role": "content", "title": "Check Logo Clearance", "bullets": ["A"]},
            slide, prs, rep["layouts"][1],
        )
        logo_box = next(d["bbox"] for d in rep["layouts"][1]["fixed_decorations"] if d["name"] == "TemplateTopRightLogo")
        self.assertFalse(boxes_intersect(geom["title_box"], logo_box))
        # Also test a layout without title placeholder where title_box spans full safe_zone width
        blank_slide = prs.slides.add_slide(prs.slide_layouts[6])
        geom2 = plan_slide_geometry(
            {"role": "content", "title": "Full Width Title", "bullets": ["B"]},
            blank_slide, prs, rep["layouts"][6],
        )
        self.assertFalse(boxes_intersect(geom2["title_box"], logo_box))
        self.assertGreaterEqual(geom2["title_box"]["y"], logo_box["y"] + logo_box["h"] - 0.01)

    def test_09_migrate_4_3_to_16_9(self):
        # Build a 4:3 starting deck with stretched image, table, bullets, notes
        src = Presentation()
        src.slide_width = Inches(10.0)
        src.slide_height = Inches(7.5)
        s0 = src.slides.add_slide(src.slide_layouts[0])
        s0.shapes.title.text = "Legacy 4:3 Deck"
        s0.placeholders[1].text = "Old Lab Meeting"
        s1 = src.slides.add_slide(src.slide_layouts[1])
        s1.shapes.title.text = "Results on 4:3"
        s1.placeholders[1].text = "Finding 1\nFinding 2"
        img = _make_png(self.base / "legacy_img.png", (600, 300))
        s1.shapes.add_picture(str(img), Inches(5.5), Inches(2.0), Inches(3.0), Inches(3.0))  # stretched 1:1 on 2:1 image
        s1.notes_slide.notes_text_frame.text = "Original speaker notes preserved."
        src_path = self.base / "legacy_4_3.pptx"
        src.save(str(src_path))

        tpl = _make_multi_master_template(self.base / "tpl_16_9.pptx")
        src_rep = inspect_starting_deck(src_path, self.base / "extracted_media")
        tpl_rep = inspect_template(tpl)
        plan = scaffold_migration_plan(src_rep, tpl_rep, case_info={"case_id": "mig-09"})
        out_dir = self.base / "out09"
        build_deck(plan, tpl, out_dir)
        prs_out = Presentation(str(out_dir / "deck.pptx"))
        self.assertAlmostEqual(prs_out.slide_width / 914400.0, 13.333, places=2)
        aud = audit_deck(plan, tpl, out_dir / "deck.pptx")
        self.assertEqual(aud["errors"], [], f"Migration errors: {aud['errors']}")

    def test_10_edit_mode_and_batch_repairs(self):
        tpl = _make_multi_master_template(self.base / "dirty.pptx")
        prs = Presentation(str(tpl))
        # Slide 0 is cover; add slide 1 with out-of-bounds textbox & stretched picture
        s1 = prs.slides.add_slide(prs.slide_layouts[1])
        s1.shapes.title.text = "Dirty Slide"
        oob = s1.shapes.add_textbox(Inches(11.5), Inches(1.5), Inches(3.0), Inches(1.0))
        oob.text = "Overflowing right edge"
        img = _make_png(self.base / "pic.png", (800, 400))
        s1.shapes.add_picture(str(img), Inches(1.0), Inches(2.0), Inches(3.0), Inches(3.0))  # stretched
        dirty_path = self.base / "dirty_deck.pptx"
        prs.save(str(dirty_path))

        plan = {
            "case_id": "edit-10",
            "mode": "edit",
            "slide_count": 2,
            "batch_rules": {
                "unify_footer": "Batch Unified Footer",
                "unify_slide_numbers": True,
                "fix_out_of_bounds": True,
                "fix_stretched_pictures": True,
            },
            "slides": [
                {"index": 0, "role": "cover", "title": "Updated Cover", "notes": {"delivery": "Cover."}},
                {"index": 1, "role": "content", "title": "Repaired Slide", "bullets": ["Cleaned bullet"], "evidence": [{"file": "dirty_deck.pptx", "locator": "slide 2"}], "notes": {"delivery": "Explained."}},
            ],
        }
        out_dir = self.base / "out10"
        build_deck(plan, dirty_path, out_dir)
        aud = audit_deck(plan, dirty_path, out_dir / "deck.pptx")
        self.assertEqual(aud["errors"], [], f"Batch repair errors remain: {aud['errors']}")
        self.assertEqual(aud["gates"]["batch_consistency"]["footer_coverage"], "1/1")

    def test_11_audit_detects_leaks_tiny_fonts_stretch_and_overlap(self):
        tpl = _make_multi_master_template(self.base / "tpl.pptx")
        prs = Presentation(str(tpl))
        s = prs.slides.add_slide(prs.slide_layouts[1])
        s.shapes.title.text = "Bad Slide **leak**"
        t1 = s.shapes.add_textbox(Inches(1.0), Inches(2.0), Inches(4.0), Inches(2.0))
        t1.text_frame.text = "TODO replace me"
        t1.text_frame.paragraphs[0].runs[0].font.size = Pt(8)
        t2 = s.shapes.add_textbox(Inches(1.5), Inches(2.2), Inches(4.0), Inches(2.0))
        t2.text_frame.text = "Overlapping box"
        img = _make_png(self.base / "p.png", (600, 300))
        s.shapes.add_picture(str(img), Inches(6.0), Inches(2.0), Inches(2.0), Inches(4.0))  # stretched
        bad_path = self.base / "bad.pptx"
        prs.save(str(bad_path))

        plan = {"case_id": "bad-11", "mode": "edit", "slides": [{"index": 1, "role": "content", "evidence": []}]}
        aud = audit_deck(plan, tpl, bad_path)
        joined = "\n".join(aud["errors"])
        self.assertIn("raw Markdown", joined)
        self.assertIn("unresolved placeholder", joined)
        self.assertIn("< 10pt", joined)
        self.assertIn("stretched/distorted", joined)
        self.assertIn("overlap", joined)
        self.assertIn("missing page-level evidence", joined)

    def test_12_batch_consistency_jitter_detection(self):
        tpl = _make_multi_master_template(self.base / "tpl.pptx")
        prs = Presentation(str(tpl))
        # Remove sample slide, add 2 content slides with different title positions
        for sid in list(prs.slides._sldIdLst):
            prs.part.drop_rel(sid.rId)
            prs.slides._sldIdLst.remove(sid)
        s1 = prs.slides.add_slide(prs.slide_layouts[1])
        s1.shapes.title.text = "Slide A"
        s1.shapes.title.top = Inches(0.4)
        s1.notes_slide.notes_text_frame.text = "Note A"
        s2 = prs.slides.add_slide(prs.slide_layouts[1])
        s2.shapes.title.text = "Slide B"
        s2.shapes.title.top = Inches(1.2)
        s2.notes_slide.notes_text_frame.text = "Note B"
        p = self.base / "jitter.pptx"
        prs.save(str(p))
        plan = {
            "case_id": "jit-12", "mode": "edit",
            "slides": [
                {"index": 0, "role": "content", "evidence": [{"file": "jitter.pptx", "locator": "s1"}]},
                {"index": 1, "role": "content", "evidence": [{"file": "jitter.pptx", "locator": "s2"}]},
            ],
        }
        aud = audit_deck(plan, tpl, p)
        self.assertTrue(aud["gates"]["batch_consistency"]["title_position_jitter"])

    def test_13_pdf_extraction_and_crop_pdf_figure(self):
        png = _make_png(self.base / "fig_src.png", (500, 300))
        pdf = _make_sample_pdf(self.base / "paper.pdf", png, pages=2)
        rep = inspect_pdf(pdf, self.base / "work13")
        self.assertEqual(rep["page_count"], 2)
        self.assertEqual(len(rep["pages"]), 2)
        self.assertTrue(len(rep["figure_mentions"]) >= 2)
        self.assertTrue(len(rep["extracted_images"]) >= 1)
        crop = crop_pdf_figure(pdf, 1, (0.1, 0.15, 0.85, 0.50), self.base / "cropped.png", dpi=200)
        self.assertTrue(Path(crop["out_path"]).is_file())
        self.assertGreater(crop["px_width"], 100)

    def test_14_pdf_parity_and_contact_sheet(self):
        tpl = _make_multi_master_template(self.base / "tpl.pptx")
        plan = {
            "case_id": "pdf-14",
            "mode": "create",
            "goal": "PDF parity test",
            "slide_count": 2,
            "slides": [
                {"role": "cover", "layout": "0:0", "title": "Slide 1", "time_seconds": 30, "notes": {"delivery": "One"}},
                {"role": "content", "layout": "0:1", "title": "Slide 2", "bullets": ["Fact"], "evidence": [{"file": "tpl.pptx", "locator": "p1"}], "time_seconds": 60, "notes": {"delivery": "Two"}},
            ],
        }
        out_dir = self.base / "out14"
        build_deck(plan, tpl, out_dir)
        # Create matching 2-page PDF
        fitz = _import_fitz()
        doc = fitz.open()
        for t in ("Slide 1", "Slide 2"):
            page = doc.new_page(width=960, height=540)
            page.insert_text((72, 100), t, fontsize=24)
        ren_dir = out_dir / "rendered"
        ren_dir.mkdir(parents=True, exist_ok=True)
        pdf_path = ren_dir / "deck.pdf"
        doc.save(str(pdf_path))

        aud = audit_deck(plan, tpl, out_dir / "deck.pptx", rendered_dir=ren_dir)
        self.assertEqual(aud["errors"], [])
        self.assertTrue(aud["gates"]["export_parity"]["pdf_checked"])
        self.assertTrue((ren_dir / "review_contact_sheet.png").is_file())

        # Now test mismatched page count
        doc2 = fitz.open()
        doc2.new_page(width=960, height=540).insert_text((72, 100), "Only 1 page", fontsize=24)
        doc2.save(str(pdf_path))
        aud_bad = audit_deck(plan, tpl, out_dir / "deck.pptx", rendered_dir=ren_dir)
        self.assertTrue(any("PDF page count" in e for e in aud_bad["errors"]))

    def test_15_harbor_contract_lifecycle_and_validation(self):
        case_file = self.base / "case.json"
        case_file.write_text(json.dumps({
            "case_id": "harbor-z09-case",
            "output_contract": {
                "type": "object",
                "required": ["case_id", "status", "editable_deck", "evidence_map", "slides", "uncertainties"],
                "properties": {
                    "case_id": {"type": "string"},
                    "status": {"type": "string", "enum": ["completed", "completed_with_warnings", "partial", "failed"]},
                    "editable_deck": {"type": "file"},
                    "evidence_map": {"type": "file"},
                    "slides": {"type": "array"},
                    "uncertainties": {"type": "array"},
                },
            },
        }), encoding="utf-8")
        work_dir = self.base / "work15"
        out_dir = self.base / "out15"
        init_contract(case_file, work_dir, out_dir)
        self.assertEqual(json.loads((out_dir / "result.json").read_text())["status"], "partial")

        tpl = _make_multi_master_template(self.base / "tpl.pptx")
        plan = {
            "case_id": "harbor-z09-case",
            "mode": "create",
            "slide_count": 1,
            "slides": [{"role": "cover", "layout": "0:0", "title": "Contract OK", "notes": {"delivery": "Go"}}],
        }
        build_deck(plan, tpl, out_dir)
        audit_deck(plan, tpl, out_dir / "deck.pptx", out_path=out_dir / "audit-report.json")
        fin = finalize_result(case_file, work_dir, out_dir)
        self.assertEqual(fin["contract_audit"]["errors"], [])

        # Inject placeholder and verify audit_contract rejects it
        bad_res = json.loads((out_dir / "result.json").read_text())
        bad_res["editable_deck"] = "TODO"
        bad_path = self.base / "bad_result.json"
        bad_path.write_text(json.dumps(bad_res), encoding="utf-8")
        bad_aud = audit_contract(case_file, bad_path, out_dir)
        self.assertTrue(len(bad_aud["errors"]) >= 1)

    def test_16_path_traversal_and_package_hygiene(self):
        with self.assertRaises(ValueError):
            safe_resolve_path(self.base, "../../etc/passwd")

        all_files = [p for p in SKILL_ROOT.rglob("*") if p.is_file() or p.is_symlink()]
        self.assertLessEqual(len(all_files), 50)
        total_bytes = 0
        for p in all_files:
            self.assertFalse(p.is_symlink(), f"Symlink forbidden: {p}")
            self.assertNotIn("__pycache__", p.parts)
            self.assertNotEqual(p.name, ".DS_Store")
            self.assertNotIn(p.suffix.lower(), {".pdf", ".pptx", ".docx", ".png", ".jpg", ".zip", ".pyc"})
            raw = p.read_bytes()
            self.assertNotIn(b"\x00", raw, f"Binary NUL byte in {p}")
            txt = raw.decode("utf-8")
            self.assertLess(len(raw), 500 * 1024)
            total_bytes += len(raw)
        self.assertLess(total_bytes, 2 * 1024 * 1024)

        skill_md = (SKILL_ROOT / "SKILL.md").read_text(encoding="utf-8")
        parts = skill_md.split("---", 2)
        self.assertGreaterEqual(len(parts), 3)
        fm = yaml.safe_load(parts[1])
        self.assertEqual(fm["name"], "academic-ppt-template-adapter")
        self.assertTrue(fm["description"])

        sub_md = (SKILL_ROOT / "SUBMISSION.md").read_text(encoding="utf-8")
        for req in ("好任务", "好作品", "好效果"):
            self.assertIn(req, sub_md)


if __name__ == "__main__":
    suite = unittest.defaultTestLoader.loadTestsFromTestCase(Z09TemplateAdapterTests)
    runner = unittest.TextTestRunner(verbosity=2)
    res = runner.run(suite)
    sys.exit(0 if res.wasSuccessful() else 1)
