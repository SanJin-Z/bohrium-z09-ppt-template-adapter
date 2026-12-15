#!/usr/bin/env python3
"""Template-faithful academic PPTX builder, migrator, and batch unifier."""
from __future__ import annotations

import io
import json
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from layout_engine import (
    plan_slide_geometry,
    prepare_image_asset,
    resolve_layout,
    solve_typography_ladder,
)
from ooxml_utils import (
    add_formatted_paragraph_runs,
    boxes_intersect,
    contains_cjk,
    detect_background_rgb,
    detect_system_fonts,
    emu_to_in,
    find_master_and_layout_indices,
    hex_to_rgb,
    in_to_emu,
    now_iso,
    parse_theme_xml,
    pick_contrast_color,
    resolve_font_fallback,
    rgb_to_hex,
    safe_resolve_path,
    save_json,
    set_run_dual_font,
    sha256_file,
    shape_bbox_in,
    strip_markdown_markers,
)
from source_inspector import inspect_template


def _remove_all_slides(prs) -> None:
    for slide_id in list(prs.slides._sldIdLst):
        rel_id = slide_id.rId
        prs.part.drop_rel(rel_id)
        prs.slides._sldIdLst.remove(slide_id)


def _remove_shape(shape) -> None:
    el = shape._element
    parent = el.getparent()
    if parent is not None:
        parent.remove(el)


def _set_shape_bbox(shape, box: Dict[str, float]) -> None:
    shape.left = in_to_emu(box["x"])
    shape.top = in_to_emu(box["y"])
    shape.width = in_to_emu(box["w"])
    shape.height = in_to_emu(box["h"])


def _tint_rgb(rgb: Tuple[int, int, int], factor: float = 0.88) -> Tuple[int, int, int]:
    return tuple(int(round(c + (255 - c) * factor)) for c in rgb)


def _shade_rgb(rgb: Tuple[int, int, int], factor: float = 0.20) -> Tuple[int, int, int]:
    return tuple(int(round(c * (1.0 - factor))) for c in rgb)


def _resolve_plan_fonts(
    plan: Dict[str, Any],
    theme_info: Dict[str, Any],
    sys_fonts: Dict[str, Any],
    sample_texts: List[str],
) -> Dict[str, Any]:
    """Determine Latin and CJK font pairing, applying fallback only when needed."""
    has_cjk = any(contains_cjk(t) for t in sample_texts)
    t_fonts = theme_info.get("fonts", {})
    req_title_latin = plan.get("title_font_family") or plan.get("font_family") or t_fonts.get("major_latin")
    req_body_latin = plan.get("font_family") or t_fonts.get("minor_latin")
    req_title_ea = plan.get("title_cjk_font") or plan.get("cjk_font_family") or t_fonts.get("major_ea")
    req_body_ea = plan.get("cjk_font_family") or t_fonts.get("minor_ea")

    title_latin_res = resolve_font_fallback(req_title_latin, sys_fonts, is_cjk=False)
    body_latin_res = resolve_font_fallback(req_body_latin, sys_fonts, is_cjk=False)
    title_ea_res = resolve_font_fallback(req_title_ea, sys_fonts, is_cjk=True) if has_cjk else {"resolved": req_title_ea, "fallback_applied": False}
    body_ea_res = resolve_font_fallback(req_body_ea, sys_fonts, is_cjk=True) if has_cjk else {"resolved": req_body_ea, "fallback_applied": False}

    # Only force explicit Latin font on runs if user requested one OR theme font is missing locally
    explicit_title_latin = plan.get("title_font_family") or plan.get("font_family") or (
        title_latin_res["resolved"] if title_latin_res.get("fallback_applied") else None
    )
    explicit_body_latin = plan.get("font_family") or (
        body_latin_res["resolved"] if body_latin_res.get("fallback_applied") else None
    )

    return {
        "has_cjk": has_cjk,
        "title_latin": explicit_title_latin,
        "body_latin": explicit_body_latin,
        "title_ea": title_ea_res["resolved"] if has_cjk else None,
        "body_ea": body_ea_res["resolved"] if has_cjk else None,
        "audit": {
            "title_latin": title_latin_res,
            "body_latin": body_latin_res,
            "title_ea": title_ea_res,
            "body_ea": body_ea_res,
        },
    }


def _populate_text_frame(
    shape,
    paragraphs: List[Any],
    *,
    font_pt: Optional[float],
    space_after_pt: float,
    line_spacing: float,
    latin_font: Optional[str],
    ea_font: Optional[str],
    color_rgb: Optional[Tuple[int, int, int]] = None,
    base_bold: bool = False,
    alignment: Optional[PP_ALIGN] = None,
    strip_bullet_prefix: bool = True,
) -> None:
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    items = paragraphs or []
    for idx, item in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        if isinstance(item, dict):
            txt = str(item.get("text", ""))
            lvl = int(item.get("level", 0) or 0)
        else:
            txt = str(item)
            lvl = 0
        p.level = max(0, min(lvl, 4))
        p.space_after = Pt(float(space_after_pt))
        p.line_spacing = float(line_spacing)
        if alignment is not None:
            p.alignment = alignment
        add_formatted_paragraph_runs(
            p,
            txt,
            font_size_pt=font_pt,
            latin_font=latin_font,
            ea_font=ea_font,
            color_rgb=color_rgb,
            base_bold=base_bold,
            strip_bullet_prefix=strip_bullet_prefix,
        )


def _add_native_table(
    slide,
    table_spec: Dict[str, Any],
    box: Dict[str, float],
    theme_colors: Dict[str, str],
    bg_rgb: Tuple[int, int, int],
    latin_font: Optional[str],
    ea_font: Optional[str],
    base_pt: float,
) -> Dict[str, Any]:
    headers = [strip_markdown_markers(str(h), strip_bullet_prefix=False) for h in (table_spec.get("headers") or [])]
    rows = [
        [strip_markdown_markers(str(c), strip_bullet_prefix=False) for c in row]
        for row in (table_spec.get("rows") or [])
    ]
    n_cols = max([len(headers)] + [len(r) for r in rows] + [1])
    total_rows = (1 if headers else 0) + len(rows)
    if total_rows == 0:
        return {"added": False}

    caption = table_spec.get("caption")
    tbl_h = box["h"] - (0.35 if caption else 0.0)
    tbl_h = max(0.8, tbl_h)

    # Fit table font size gently while respecting >= 10.5pt floor
    max_row_chars = max([sum(len(str(c)) for c in headers)] + [sum(len(str(c)) for c in r) for r in rows] + [10])
    font_pt = max(10.5, min(float(table_spec.get("font_size", base_pt)), 15.0))
    if max_row_chars > 90 or total_rows > 7:
        font_pt = max(10.5, min(font_pt, 11.5))

    shape = slide.shapes.add_table(
        total_rows, n_cols,
        in_to_emu(box["x"]), in_to_emu(box["y"]),
        in_to_emu(box["w"]), in_to_emu(tbl_h),
    )
    table = shape.table
    col_widths = table_spec.get("col_widths")
    if isinstance(col_widths, list) and len(col_widths) == n_cols:
        total_w = sum(float(w) for w in col_widths) or 1.0
        for c_idx, w_val in enumerate(col_widths):
            table.columns[c_idx].width = in_to_emu(box["w"] * float(w_val) / total_w)

    accent_hex = theme_colors.get("accent1") or theme_colors.get("dk2") or "#1F4E79"
    try:
        header_bg = hex_to_rgb(accent_hex)
    except Exception:
        header_bg = (31, 78, 121)
    header_fg = pick_contrast_color(header_bg, theme_colors)

    is_dark_slide = sum(bg_rgb) / 3.0 < 120
    if is_dark_slide:
        even_bg = _shade_rgb(bg_rgb, -0.18) if sum(bg_rgb) > 30 else (38, 46, 62)
        odd_bg = _shade_rgb(bg_rgb, -0.08) if sum(bg_rgb) > 30 else (28, 34, 48)
    else:
        even_bg = _tint_rgb(header_bg, 0.90)
        odd_bg = (255, 255, 255)

    highlight_rows = set(int(r) for r in (table_spec.get("highlight_rows") or []))
    hi_bg = _tint_rgb(header_bg, 0.72) if not is_dark_slide else _shade_rgb(header_bg, 0.35)

    row_cursor = 0
    if headers:
        for c_idx in range(n_cols):
            cell = table.cell(0, c_idx)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(*header_bg)
            txt = headers[c_idx] if c_idx < len(headers) else ""
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if c_idx == 0 else PP_ALIGN.CENTER
            add_formatted_paragraph_runs(
                p, txt, font_size_pt=font_pt, latin_font=latin_font,
                ea_font=ea_font, color_rgb=header_fg, base_bold=True, strip_bullet_prefix=False,
            )
        row_cursor = 1

    for r_idx, row_vals in enumerate(rows):
        is_hi = r_idx in highlight_rows
        r_bg = hi_bg if is_hi else (even_bg if r_idx % 2 == 0 else odd_bg)
        r_fg = pick_contrast_color(r_bg, theme_colors)
        for c_idx in range(n_cols):
            cell = table.cell(row_cursor + r_idx, c_idx)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(*r_bg)
            txt = row_vals[c_idx] if c_idx < len(row_vals) else ""
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if c_idx == 0 else PP_ALIGN.CENTER
            add_formatted_paragraph_runs(
                p, txt, font_size_pt=font_pt, latin_font=latin_font,
                ea_font=ea_font, color_rgb=r_fg, base_bold=is_hi, strip_bullet_prefix=False,
            )

    if caption:
        cap_y = box["y"] + tbl_h + 0.04
        cap_shape = slide.shapes.add_textbox(
            in_to_emu(box["x"]), in_to_emu(cap_y), in_to_emu(box["w"]), in_to_emu(0.30)
        )
        p = cap_shape.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        cap_color = pick_contrast_color(bg_rgb, theme_colors)
        add_formatted_paragraph_runs(
            p, str(caption), font_size_pt=10.5, latin_font=latin_font,
            ea_font=ea_font, color_rgb=cap_color, base_italic=True, strip_bullet_prefix=False,
        )

    return {"added": True, "rows": total_rows, "cols": n_cols, "font_pt": font_pt, "box": box}


def _add_speaker_notes(slide, slide_spec: Dict[str, Any]) -> Dict[str, Any]:
    notes = slide_spec.get("notes", "")
    sections: List[str] = []
    if isinstance(notes, dict):
        labels = (
            ("claim", "Claim"),
            ("delivery", "Spoken delivery"),
            ("emphasis", "Key emphasis"),
            ("transition", "Transition"),
            ("backup_answer", "Backup Q&A"),
            ("text", "Notes"),
        )
        for key, label in labels:
            val = notes.get(key)
            if val:
                sections.append(f"{label}: {val}")
    elif isinstance(notes, str) and notes.strip():
        sections.append(notes.strip())

    evidence = slide_spec.get("evidence") or []
    if evidence:
        ev_lines = []
        for item in evidence:
            parts = [str(item.get("file", "")).strip(), str(item.get("locator", "")).strip()]
            if item.get("figure_or_table"):
                parts.append(str(item["figure_or_table"]).strip())
            if item.get("quote_or_fact"):
                parts.append(str(item["quote_or_fact"]).strip())
            ev_lines.append("- " + " | ".join(p for p in parts if p))
        sections.append("Evidence map:\n" + "\n".join(ev_lines))

    uncertainties = slide_spec.get("uncertainties") or []
    if uncertainties:
        sections.append("Uncertainties:\n" + "\n".join(f"- {u}" for u in uncertainties))

    combined = "\n".join(sections).strip()
    if not combined:
        return {"status": "missing", "characters": 0}
    try:
        frame = slide.notes_slide.notes_text_frame
        frame.text = combined
        return {"status": "written", "characters": len(combined)}
    except Exception as exc:
        return {"status": "failed", "detail": str(exc), "characters": 0}


def _apply_footer_and_number(
    slide,
    prs,
    footer_text: Optional[str],
    slide_num_label: Optional[str],
    theme_colors: Dict[str, str],
    bg_rgb: Tuple[int, int, int],
    latin_font: Optional[str],
    ea_font: Optional[str],
) -> None:
    slide_w = emu_to_in(prs.slide_width)
    slide_h = emu_to_in(prs.slide_height)
    ink = pick_contrast_color(bg_rgb, theme_colors)

    # Check if layout already has footer/slide_number placeholders in bottom band
    footer_ph = None
    num_ph = None
    for ph in slide.placeholders:
        pt = str(ph.placeholder_format.type)
        if "FOOTER" in pt:
            footer_ph = ph
        elif "SLIDE_NUMBER" in pt:
            num_ph = ph

    if footer_text:
        if footer_ph is not None:
            p = footer_ph.text_frame.paragraphs[0]
            add_formatted_paragraph_runs(
                p, footer_text, font_size_pt=10.0, latin_font=latin_font,
                ea_font=ea_font, color_rgb=ink, strip_bullet_prefix=False,
            )
        else:
            tb = slide.shapes.add_textbox(
                in_to_emu(0.50), in_to_emu(slide_h - 0.36),
                in_to_emu(slide_w * 0.72), in_to_emu(0.28),
            )
            tb.name = "BatchFooterText"
            p = tb.text_frame.paragraphs[0]
            add_formatted_paragraph_runs(
                p, footer_text, font_size_pt=10.0, latin_font=latin_font,
                ea_font=ea_font, color_rgb=ink, strip_bullet_prefix=False,
            )

    if slide_num_label:
        if num_ph is not None:
            p = num_ph.text_frame.paragraphs[0]
            add_formatted_paragraph_runs(
                p, slide_num_label, font_size_pt=10.0, latin_font=latin_font,
                ea_font=ea_font, color_rgb=ink, strip_bullet_prefix=False,
            )
        else:
            tb = slide.shapes.add_textbox(
                in_to_emu(slide_w - 1.35), in_to_emu(slide_h - 0.36),
                in_to_emu(0.90), in_to_emu(0.28),
            )
            tb.name = "BatchSlideNumber"
            p = tb.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.RIGHT
            add_formatted_paragraph_runs(
                p, slide_num_label, font_size_pt=10.0, latin_font=latin_font,
                ea_font=ea_font, color_rgb=ink, strip_bullet_prefix=False,
            )


def _apply_batch_fixes_in_edit_mode(
    prs,
    plan: Dict[str, Any],
    template_report: Dict[str, Any],
    sys_fonts: Dict[str, Any],
    change_records: List[Dict[str, Any]],
) -> None:
    """Apply deck-wide consistency repairs in edit mode (bounds, stretched images, footers, fonts)."""
    rules = plan.get("batch_rules") or {}
    slide_w = emu_to_in(prs.slide_width)
    slide_h = emu_to_in(prs.slide_height)
    total = len(prs.slides)

    for s_idx, slide in enumerate(prs.slides):
        g_idx, m_idx, _ = find_master_and_layout_indices(prs, slide.slide_layout)
        m_idx_safe = m_idx if m_idx is not None and m_idx < len(template_report["masters"]) else 0
        theme = template_report["masters"][m_idx_safe]["theme"]
        t_colors = theme.get("colors", {})
        bg_rgb = detect_background_rgb(slide, master=slide.slide_layout.slide_master, theme_colors=t_colors)
        fonts = _resolve_plan_fonts(plan, theme, sys_fonts, [slide.shapes.title.text if slide.shapes.title else ""])
        slide_fixes: List[str] = []

        if rules.get("fix_out_of_bounds", True):
            margin = 0.20
            for sh in slide.shapes:
                if getattr(sh, "is_placeholder", False):
                    continue
                b = shape_bbox_in(sh)
                changed = False
                nx, ny, nw, nh = b["x"], b["y"], b["w"], b["h"]
                if nx < 0:
                    nx = margin
                    changed = True
                if ny < 0:
                    ny = margin
                    changed = True
                if nx + nw > slide_w:
                    if nw > slide_w - 2 * margin:
                        nx = margin
                        nw = slide_w - 2 * margin
                    else:
                        nx = max(margin, slide_w - nw - margin)
                    changed = True
                if ny + nh > slide_h:
                    if nh > slide_h - 2 * margin:
                        ny = margin
                        nh = slide_h - 2 * margin
                    else:
                        ny = max(margin, slide_h - nh - margin)
                    changed = True
                if changed:
                    _set_shape_bbox(sh, {"x": nx, "y": ny, "w": nw, "h": nh})
                    slide_fixes.append(f"clamped out-of-bounds shape '{sh.name}'")

        if rules.get("fix_stretched_pictures", True):
            for sh in slide.shapes:
                if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                    try:
                        with Image.open(io.BytesIO(sh.image.blob)) as im:
                            img_ratio = im.width / max(im.height, 1)
                        b = shape_bbox_in(sh)
                        sh_ratio = b["w"] / max(b["h"], 1e-6)
                        if abs(sh_ratio / img_ratio - 1.0) > 0.03:
                            if img_ratio > sh_ratio:
                                new_w = b["w"]
                                new_h = b["w"] / img_ratio
                            else:
                                new_h = b["h"]
                                new_w = b["h"] * img_ratio
                            new_x = b["x"] + (b["w"] - new_w) / 2.0
                            new_y = b["y"] + (b["h"] - new_h) / 2.0
                            _set_shape_bbox(sh, {"x": new_x, "y": new_y, "w": new_w, "h": new_h})
                            slide_fixes.append(f"restored true aspect ratio on '{sh.name}'")
                    except Exception:
                        pass

        if rules.get("unify_footer") or rules.get("unify_slide_numbers"):
            is_cover = s_idx == 0 and not rules.get("include_cover_footer", False)
            if not is_cover:
                f_txt = rules.get("unify_footer")
                n_txt = f"{s_idx + 1} / {total}" if rules.get("unify_slide_numbers") else None
                # Remove old batch footers before adding clean unified ones
                for sh in list(slide.shapes):
                    if sh.name in ("BatchFooterText", "BatchSlideNumber"):
                        _remove_shape(sh)
                _apply_footer_and_number(
                    slide, prs, f_txt, n_txt, t_colors, bg_rgb,
                    fonts["body_latin"], fonts["body_ea"],
                )
                slide_fixes.append("applied unified footer/slide number")

        if slide_fixes:
            change_records.append({
                "slide_index": s_idx,
                "layout": slide.slide_layout.name,
                "batch_fixes": slide_fixes,
            })


def _populate_slide(
    slide,
    prs,
    slide_spec: Dict[str, Any],
    plan: Dict[str, Any],
    template_report: Dict[str, Any],
    sys_fonts: Dict[str, Any],
    source_root: Optional[Path],
    work_media_dir: Path,
    change_records: List[Dict[str, Any]],
    slide_index: int,
    total_slides: int,
    is_edit_mode: bool = False,
) -> None:
    g_idx, m_idx, l_idx = find_master_and_layout_indices(prs, slide.slide_layout)
    layout_info = next(
        (lay for lay in template_report["layouts"] if lay["global_index"] == g_idx),
        template_report["layouts"][0],
    )
    m_idx_safe = m_idx if m_idx is not None and m_idx < len(template_report["masters"]) else 0
    theme = template_report["masters"][m_idx_safe]["theme"]
    t_colors = theme.get("colors", {})
    bg_rgb = detect_background_rgb(slide, master=slide.slide_layout.slide_master, theme_colors=t_colors)
    ink_rgb = pick_contrast_color(bg_rgb, t_colors)

    role = slide_spec.get("role", "content")
    slide_w = emu_to_in(prs.slide_width)
    is_widescreen = slide_w >= 11.0
    body_floor = float(plan.get("min_body_font_size", 13.0 if is_widescreen else 12.0))
    base_body_pt = float(slide_spec.get("font_size", plan.get("body_font_size", 18.0 if is_widescreen else 16.0)))
    base_title_pt = float(slide_spec.get("title_size", plan.get("title_font_size", 26.0 if role != "cover" else 36.0)))

    # Collect text samples to know whether CJK dual-font support is needed
    text_samples = [str(slide_spec.get("title", "")), str(slide_spec.get("subtitle", ""))]
    for b in slide_spec.get("bullets") or []:
        text_samples.append(b["text"] if isinstance(b, dict) else str(b))
    for col in slide_spec.get("columns") or []:
        text_samples.append(str(col.get("heading", "")))
        for cb in col.get("bullets") or []:
            text_samples.append(cb["text"] if isinstance(cb, dict) else str(cb))
    tbl = slide_spec.get("table")
    if tbl:
        text_samples.extend(str(h) for h in (tbl.get("headers") or []))
        for r in tbl.get("rows") or []:
            text_samples.extend(str(c) for c in r)

    fonts = _resolve_plan_fonts(plan, theme, sys_fonts, text_samples)
    geom = plan_slide_geometry(slide_spec, slide, prs, layout_info)

    # 1. Remove unused colliding placeholders in create/migrate mode
    if not is_edit_mode or slide_spec.get("remove_unused_placeholders", False):
        for unused in geom["unused_placeholders"]:
            _remove_shape(unused["shape"])

    # 2. Title
    title_text = strip_markdown_markers(str(slide_spec.get("title", "")), strip_bullet_prefix=False)
    title_shape = geom["title_ph"]
    title_box = geom["title_box"]
    title_ladder = solve_typography_ladder(
        [title_text], title_box["w"], title_box["h"],
        base_pt=base_title_pt, min_pt=max(18.0, body_floor + 3.0), base_space_pt=2.0,
    ) if title_text else {"font_pt": base_title_pt, "space_after_pt": 2.0, "line_spacing": 1.1, "overflow_detected": False}

    # Only override title color explicitly if background/ink contrast would fail or user explicitly requests it
    explicit_title_pt = title_ladder["font_pt"] if (title_shape is None or title_ladder["font_pt"] < base_title_pt or slide_spec.get("title_size") or plan.get("title_font_size")) else None
    title_color_override = None
    if title_shape is None:
        title_color_override = ink_rgb

    if title_shape is not None:
        _set_shape_bbox(title_shape, title_box)
        if title_text:
            _populate_text_frame(
                title_shape, [title_text],
                font_pt=explicit_title_pt,
                space_after_pt=2.0,
                line_spacing=1.1,
                latin_font=fonts["title_latin"],
                ea_font=fonts["title_ea"],
                color_rgb=title_color_override,
                base_bold=(title_shape is None),
                strip_bullet_prefix=False,
            )
    elif title_text:
        t_box_sh = slide.shapes.add_textbox(
            in_to_emu(title_box["x"]), in_to_emu(title_box["y"]),
            in_to_emu(title_box["w"]), in_to_emu(title_box["h"]),
        )
        t_box_sh.name = "AdaptedTitle"
        _populate_text_frame(
            t_box_sh, [title_text],
            font_pt=title_ladder["font_pt"],
            space_after_pt=2.0,
            line_spacing=1.1,
            latin_font=fonts["title_latin"],
            ea_font=fonts["title_ea"],
            color_rgb=ink_rgb,
            base_bold=True,
            strip_bullet_prefix=False,
        )

    slide_adaptations: List[str] = []
    if title_ladder.get("overflow_detected"):
        slide_adaptations.append(f"title_overflow_at_floor({title_ladder['font_pt']}pt)")

    # 3. Columns (Two-column / Comparison)
    columns = slide_spec.get("columns") or []
    if columns and geom["column_boxes"]:
        for c_idx, col_spec in enumerate(columns[:2]):
            c_info = geom["column_boxes"][c_idx]
            c_box = c_info["box"]
            c_ph = c_info["ph"]
            col_paras: List[Any] = []
            if col_spec.get("heading"):
                col_paras.append({"text": f"**{col_spec['heading']}**", "level": 0})
            col_paras.extend(col_spec.get("bullets") or [])
            ladder = solve_typography_ladder(
                col_paras, c_box["w"], c_box["h"],
                base_pt=base_body_pt, min_pt=body_floor,
                base_space_pt=float(slide_spec.get("bullet_spacing_pt", 7.0)),
            )
            if c_ph is not None:
                _set_shape_bbox(c_ph, c_box)
                target_sh = c_ph
                c_color = None
            else:
                target_sh = slide.shapes.add_textbox(
                    in_to_emu(c_box["x"]), in_to_emu(c_box["y"]),
                    in_to_emu(c_box["w"]), in_to_emu(c_box["h"]),
                )
                target_sh.name = f"AdaptedColumn{c_idx + 1}"
                c_color = ink_rgb
            _populate_text_frame(
                target_sh, col_paras,
                font_pt=ladder["font_pt"],
                space_after_pt=ladder["space_after_pt"],
                line_spacing=ladder["line_spacing"],
                latin_font=fonts["body_latin"],
                ea_font=fonts["body_ea"],
                color_rgb=c_color,
            )
            if ladder["overflow_detected"]:
                slide_adaptations.append(f"col{c_idx + 1}_overflow_at_floor({ladder['font_pt']}pt)")

    # 4. Standard body / subtitle bullets
    bullets = list(slide_spec.get("bullets") or [])
    if slide_spec.get("subtitle") and not bullets:
        bullets = [{"text": str(slide_spec["subtitle"]), "level": 0}]
    body_ladder = None
    if bullets and geom["body_box"] and not columns:
        b_box = geom["body_box"]
        body_ladder = solve_typography_ladder(
            bullets, b_box["w"], b_box["h"],
            base_pt=base_body_pt, min_pt=body_floor,
            base_space_pt=float(slide_spec.get("bullet_spacing_pt", 8.0)),
        )
        body_sh = geom["body_ph"]
        if body_sh is not None:
            _set_shape_bbox(body_sh, b_box)
            target_sh = body_sh
            b_color = None
        else:
            target_sh = slide.shapes.add_textbox(
                in_to_emu(b_box["x"]), in_to_emu(b_box["y"]),
                in_to_emu(b_box["w"]), in_to_emu(b_box["h"]),
            )
            target_sh.name = "AdaptedBody"
            b_color = ink_rgb
        _populate_text_frame(
            target_sh, bullets,
            font_pt=body_ladder["font_pt"],
            space_after_pt=body_ladder["space_after_pt"],
            line_spacing=body_ladder["line_spacing"],
            latin_font=fonts["body_latin"],
            ea_font=fonts["body_ea"],
            color_rgb=b_color,
            strip_bullet_prefix=(role != "cover"),
        )
        if body_ladder["step_note"] != "unchanged":
            slide_adaptations.append(f"body_typography:{body_ladder['step_note']}")

    # 5. Native styled table
    if tbl and geom["table_box"]:
        tbl_info = _add_native_table(
            slide, tbl, geom["table_box"], t_colors, bg_rgb,
            fonts["body_latin"], fonts["body_ea"], base_pt=min(base_body_pt, 14.0),
        )
        if tbl_info.get("added"):
            slide_adaptations.append(f"native_table:{tbl_info['rows']}x{tbl_info['cols']}@{tbl_info['font_pt']}pt")

    # 6. Figures with strict aspect-ratio preservation
    figures = slide_spec.get("figures") or []
    for f_idx, fig in enumerate(figures):
        raw_path = fig["path"]
        img_path = safe_resolve_path(source_root, raw_path) if source_root else Path(raw_path)
        if not img_path.is_file():
            raise FileNotFoundError(f"Slide {slide_index + 1}, figure {f_idx + 1} missing: {img_path}")
        t_box = geom["figure_boxes"][f_idx] if f_idx < len(geom["figure_boxes"]) else {"x": 6.6, "y": 1.5, "w": 5.8, "h": 4.5}
        prep = prepare_image_asset(
            img_path, work_media_dir,
            target_box=t_box,
            fit_mode=fig.get("fit_mode", "contain"),
            crop_allowed=bool(fig.get("crop_allowed", False)),
        )
        pb = prep["placement_box"]
        pic_sh = slide.shapes.add_picture(
            prep["image_path"],
            in_to_emu(pb["x"]), in_to_emu(pb["y"]),
            in_to_emu(pb["w"]), in_to_emu(pb["h"]),
        )
        pic_sh.name = f"Figure_{f_idx + 1}"
        if prep["effective_dpi"] < 100.0:
            slide_adaptations.append(f"figure_{f_idx + 1}_low_dpi({prep['effective_dpi']})")
        if prep.get("converted_note"):
            slide_adaptations.append(f"figure_{f_idx + 1}:{prep['converted_note']}")

        cap = fig.get("caption") or fig.get("source_ref")
        if cap:
            cap_y = min(geom["safe_zone"]["y"] + geom["safe_zone"]["h"] - 0.30, pb["y"] + pb["h"] + 0.03)
            cap_sh = slide.shapes.add_textbox(
                in_to_emu(t_box["x"]), in_to_emu(cap_y),
                in_to_emu(t_box["w"]), in_to_emu(0.30),
            )
            cap_sh.name = f"FigureCaption_{f_idx + 1}"
            p = cap_sh.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            add_formatted_paragraph_runs(
                p, str(cap), font_size_pt=10.5, latin_font=fonts["body_latin"],
                ea_font=fonts["body_ea"], color_rgb=ink_rgb, base_italic=True, strip_bullet_prefix=False,
            )

    # 7. Batch footer / slide number in create/migrate mode
    if not is_edit_mode:
        rules = plan.get("batch_rules") or {}
        is_cover = role == "cover" and not rules.get("include_cover_footer", False)
        if not is_cover and (rules.get("unify_footer") or rules.get("unify_slide_numbers")):
            _apply_footer_and_number(
                slide, prs,
                rules.get("unify_footer"),
                f"{slide_index + 1} / {total_slides}" if rules.get("unify_slide_numbers") else None,
                t_colors, bg_rgb, fonts["body_latin"], fonts["body_ea"],
            )

    # 8. Speaker notes + page-level evidence map
    notes_res = _add_speaker_notes(slide, slide_spec)
    change_records.append({
        "slide_index": slide_index,
        "role": role,
        "title": title_text,
        "layout_name": slide.slide_layout.name,
        "master_index": m_idx,
        "local_layout_index": l_idx,
        "global_layout_index": g_idx,
        "adaptations": slide_adaptations,
        "notes": notes_res,
        "changes": slide_spec.get("changes", ["adapted to template layout with preserved master inheritance"]),
    })


def scaffold_migration_plan(
    source_report: Dict[str, Any],
    template_report: Dict[str, Any],
    *,
    case_info: Optional[Dict[str, Any]] = None,
    mode: str = "migrate",
) -> Dict[str, Any]:
    """Generate a draft adaptation-plan.json mapping an existing starting deck to target template."""
    role_map = template_report.get("recommended_role_map") or {}
    c_info = case_info or {}
    slides_plan: List[Dict[str, Any]] = []
    source_file = Path(source_report["file"]).name

    for s in source_report.get("slides", []):
        role = s.get("inferred_role", "content")
        rec = role_map.get(role) or role_map.get("content") or {"master_index": 0, "local_layout_index": 0, "layout_name": ""}
        figures = []
        for idx, img in enumerate(s.get("images", [])):
            if img.get("extracted_path"):
                figures.append({
                    "path": img["extracted_path"],
                    "source_ref": f"{source_file} slide {s['index'] + 1} image {idx + 1}",
                    "caption": "",
                    "crop_allowed": False,
                })
        tables = s.get("tables") or []
        slide_entry: Dict[str, Any] = {
            "source_slide_index": s["index"],
            "role": role,
            "layout": {"master": rec["master_index"], "layout": rec["local_layout_index"]},
            "title": s.get("title") or f"Slide {s['index'] + 1}",
            "claim": s.get("title") or "",
            "subtitle": s.get("subtitle") or "",
            "bullets": s.get("bullets") or [],
            "figures": figures,
            "evidence": [
                {
                    "file": source_file,
                    "locator": f"slide {s['index'] + 1} ({s.get('layout_name', '')})",
                    "figure_or_table": f"{len(figures)} figure(s), {len(tables)} table(s)",
                }
            ],
            "time_seconds": 45 if role == "cover" else 60,
            "notes": {"delivery": s.get("notes") or f"Present key claim for slide {s['index'] + 1}."},
            "uncertainties": [],
        }
        if tables:
            slide_entry["table"] = {
                "headers": tables[0].get("headers", []),
                "rows": tables[0].get("rows", []),
            }
        slides_plan.append(slide_entry)

    return {
        "case_id": c_info.get("case_id", c_info.get("id", "migration-case")),
        "mode": mode,
        "goal": c_info.get("goal", "Adapt starting presentation cleanly to target academic template"),
        "audience": c_info.get("audience", "Academic researchers"),
        "duration_minutes": c_info.get("duration_minutes", max(5, len(slides_plan))),
        "slide_count": len(slides_plan),
        "batch_rules": {
            "unify_footer": None,
            "unify_slide_numbers": True,
            "fix_out_of_bounds": True,
            "fix_stretched_pictures": True,
        },
        "slides": slides_plan,
        "uncertainties": [
            "Auto-scaffolded from starting deck; verify slide claims, evidence locators against primary paper, and visual fit after rendering."
        ],
        "change_log": [{"version": "1", "change": f"Auto-scaffolded {mode} plan from {source_file}"}],
    }


def _write_reproduce_script(out_dir: Path, template_path: Path, source_root: Optional[Path]) -> None:
    script = f'''#!/usr/bin/env python3
"""Self-contained deck reproduction script referencing adaptation-plan.json."""
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
print("To reproduce deck.pptx from adaptation-plan.json, invoke ppt_adapter.py build with:")
print("  --plan", HERE / "adaptation-plan.json")
print("  --template", {repr(str(template_path))})
print("  --source-root", {repr(str(source_root) if source_root else "")})
print("  --out", HERE)
'''
    (out_dir / "reproduce_deck.py").write_text(script, encoding="utf-8")


def build_deck(
    plan: Dict[str, Any],
    template_path: str | Path,
    out_dir: str | Path,
    *,
    source_root: Optional[str | Path] = None,
    work_dir: Optional[str | Path] = None,
) -> Dict[str, Any]:
    """Build or edit deck.pptx from adaptation-plan.json while preserving template masters & themes."""
    tpath = Path(template_path)
    odir = Path(out_dir)
    odir.mkdir(parents=True, exist_ok=True)
    wdir = Path(work_dir) if work_dir else odir / "_work"
    work_media_dir = wdir / "prepared_media"
    s_root = Path(source_root) if source_root else None

    template_report = inspect_template(tpath)
    sys_fonts = detect_system_fonts()
    prs = Presentation(str(tpath))
    mode = plan.get("mode", "create")
    role_map = template_report.get("recommended_role_map") or {}
    planned_slides = plan.get("slides") or []
    change_records: List[Dict[str, Any]] = []
    layout_mapping: List[Dict[str, Any]] = []

    if mode != "edit":
        _remove_all_slides(prs)
        total = len(planned_slides)
        for idx, slide_spec in enumerate(planned_slides):
            lay, g_idx, m_idx, l_idx, res_note = resolve_layout(
                prs,
                slide_spec.get("layout"),
                role=slide_spec.get("role"),
                role_map=role_map,
            )
            slide = prs.slides.add_slide(lay)
            _populate_slide(
                slide, prs, slide_spec, plan, template_report, sys_fonts,
                s_root, work_media_dir, change_records, idx, total, is_edit_mode=False,
            )
            layout_mapping.append({
                "slide_index": idx,
                "role": slide_spec.get("role"),
                "requested_layout": slide_spec.get("layout"),
                "resolved_layout_name": lay.name,
                "master_index": m_idx,
                "local_layout_index": l_idx,
                "global_layout_index": g_idx,
                "resolution_note": res_note,
            })
    else:
        # Run geometry/aspect batch repairs before populating so updated boxes see clamped shapes
        _apply_batch_fixes_in_edit_mode(
            prs,
            {**plan, "batch_rules": {**(plan.get("batch_rules") or {}), "unify_footer": None, "unify_slide_numbers": False}},
            template_report, sys_fonts, change_records,
        )
        total = len(prs.slides)
        for p_idx, slide_spec in enumerate(planned_slides):
            idx = int(slide_spec.get("index", p_idx))
            if idx < 0 or idx >= total:
                raise IndexError(f"Edit slide index {idx} out of range 0..{total - 1}")
            slide = prs.slides[idx]
            _populate_slide(
                slide, prs, slide_spec, plan, template_report, sys_fonts,
                s_root, work_media_dir, change_records, idx, total, is_edit_mode=True,
            )
            g_idx, m_idx, l_idx = find_master_and_layout_indices(prs, slide.slide_layout)
            layout_mapping.append({
                "slide_index": idx,
                "role": slide_spec.get("role"),
                "resolved_layout_name": slide.slide_layout.name,
                "master_index": m_idx,
                "local_layout_index": l_idx,
                "global_layout_index": g_idx,
                "resolution_note": "retained existing slide layout in edit mode",
            })
        # Apply footer/slide-number unification after slide population
        _apply_batch_fixes_in_edit_mode(
            prs,
            {**plan, "batch_rules": {**(plan.get("batch_rules") or {}), "fix_out_of_bounds": False, "fix_stretched_pictures": False}},
            template_report, sys_fonts, change_records,
        )

    deck_path = odir / "deck.pptx"
    prs.save(str(deck_path))

    # Build traceability artifacts
    ev_slides = []
    for idx, s in enumerate(planned_slides):
        ev_slides.append({
            "slide_index": idx if mode != "edit" else int(s.get("index", idx)),
            "title": s.get("title", ""),
            "claim": s.get("claim", s.get("title", "")),
            "narrative_role": s.get("role"),
            "time_seconds": s.get("time_seconds"),
            "evidence": s.get("evidence", []),
            "figures": [
                {"path": f.get("path"), "source_ref": f.get("source_ref"), "caption": f.get("caption")}
                for f in (s.get("figures") or [])
            ],
            "uncertainties": s.get("uncertainties", []),
        })

    evidence_map = {
        "case_id": plan.get("case_id"),
        "mode": mode,
        "audience": plan.get("audience"),
        "goal": plan.get("goal"),
        "duration_minutes": plan.get("duration_minutes"),
        "template": {
            "path": str(tpath),
            "sha256": sha256_file(tpath),
            "master_count": template_report["master_count"],
            "aspect_ratio": template_report["aspect_ratio"],
        },
        "slides": ev_slides,
        "uncertainties": plan.get("uncertainties", []),
        "generated_at": now_iso(),
    }

    save_json(odir / "adaptation-plan.json", plan)
    save_json(odir / "template-mapping.json", {"template": str(tpath), "mapping": layout_mapping, "generated_at": now_iso()})
    save_json(odir / "evidence-map.json", evidence_map)
    save_json(odir / "change-log.json", {
        "case_id": plan.get("case_id"),
        "mode": mode,
        "template_sha256": sha256_file(tpath),
        "deck_sha256": sha256_file(deck_path),
        "slide_records": change_records,
        "user_change_log": plan.get("change_log", []),
        "generated_at": now_iso(),
    })
    _write_reproduce_script(odir, tpath, s_root)

    manifest = {
        "case_id": plan.get("case_id"),
        "mode": mode,
        "deck_path": str(deck_path),
        "deck_sha256": sha256_file(deck_path),
        "slide_count": len(prs.slides),
        "template_sha256": sha256_file(tpath),
        "template_mapping": "template-mapping.json",
        "evidence_map": "evidence-map.json",
        "change_log": "change-log.json",
        "generated_at": now_iso(),
    }
    save_json(odir / "adaptation-manifest.json", manifest)
    return manifest
