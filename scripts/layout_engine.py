#!/usr/bin/env python3
"""Deterministic layout solver, typography ladder, safe-zone placer, and image adapter."""
from __future__ import annotations

import hashlib
import math
import shutil
import subprocess
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from PIL import Image

from ooxml_utils import (
    boxes_intersect,
    contains_cjk,
    emu_to_in,
    iter_all_layouts,
    shape_bbox_in,
    strip_markdown_markers,
)


def resolve_layout(
    prs,
    layout_ref: Any = None,
    *,
    role: Optional[str] = None,
    role_map: Optional[Dict[str, Dict[str, Any]]] = None,
) -> Tuple[Any, int, int, int, str]:
    """Resolve layout across ALL masters by dict, 'm:l', global index, name, or role."""
    all_entries = list(iter_all_layouts(prs))
    if not all_entries:
        raise ValueError("Presentation has no slide layouts across any master")

    # 1. Explicit dict: {"master": m, "layout": l} or {"master_index": m, "local_index": l}
    if isinstance(layout_ref, dict):
        m_req = layout_ref.get("master", layout_ref.get("master_index"))
        l_req = layout_ref.get("layout", layout_ref.get("local_index", layout_ref.get("local_layout_index")))
        if m_req is not None and l_req is not None:
            for g_idx, m_idx, l_idx, _, lay in all_entries:
                if m_idx == int(m_req) and (l_idx == l_req or (isinstance(l_req, int) and l_idx == l_req) or (isinstance(l_req, str) and l_req.isdigit() and l_idx == int(l_req)) or lay.name == l_req):
                    return lay, g_idx, m_idx, l_idx, f"matched explicit master={m_req}, layout={l_req}"
        if "global_index" in layout_ref:
            layout_ref = int(layout_ref["global_index"])

    # 2. String "m:l"
    if isinstance(layout_ref, str) and ":" in layout_ref:
        parts = layout_ref.split(":", 1)
        if parts[0].strip().isdigit():
            m_req = int(parts[0].strip())
            l_part = parts[1].strip()
            for g_idx, m_idx, l_idx, _, lay in all_entries:
                if m_idx == m_req and ((l_part.isdigit() and l_idx == int(l_part)) or lay.name == l_part):
                    return lay, g_idx, m_idx, l_idx, f"matched '{layout_ref}'"

    # 3. Integer or numeric string global index
    if isinstance(layout_ref, int) or (isinstance(layout_ref, str) and layout_ref.strip().isdigit()):
        idx = int(layout_ref)
        if 0 <= idx < len(all_entries):
            g_idx, m_idx, l_idx, _, lay = all_entries[idx]
            return lay, g_idx, m_idx, l_idx, f"matched global index {idx}"

    # 4. Exact / case-insensitive layout name
    if isinstance(layout_ref, str) and layout_ref.strip():
        target = layout_ref.strip()
        for g_idx, m_idx, l_idx, _, lay in all_entries:
            if lay.name == target:
                return lay, g_idx, m_idx, l_idx, f"matched layout name '{target}'"
        for g_idx, m_idx, l_idx, _, lay in all_entries:
            if lay.name.lower() == target.lower():
                return lay, g_idx, m_idx, l_idx, f"matched layout name (ci) '{target}'"

    # 5. Role-based lookup from recommended_role_map
    if role and role_map and role in role_map:
        rec = role_map[role]
        g_req = rec.get("global_index")
        if g_req is not None and 0 <= int(g_req) < len(all_entries):
            g_idx, m_idx, l_idx, _, lay = all_entries[int(g_req)]
            return lay, g_idx, m_idx, l_idx, f"role '{role}' mapped via role_map to '{lay.name}' (master {m_idx})"

    # 6. Fallback heuristic across all masters
    for g_idx, m_idx, l_idx, _, lay in all_entries:
        if any("BODY" in str(ph.placeholder_format.type) or "OBJECT" in str(ph.placeholder_format.type) for ph in lay.placeholders):
            return lay, g_idx, m_idx, l_idx, f"fallback body layout '{lay.name}' (master {m_idx})"

    g_idx, m_idx, l_idx, _, lay = all_entries[min(1, len(all_entries) - 1)]
    return lay, g_idx, m_idx, l_idx, f"default fallback layout '{lay.name}'"


def _normalize_paragraphs(paragraphs: List[Any]) -> List[Dict[str, Any]]:
    norm: List[Dict[str, Any]] = []
    for item in paragraphs or []:
        if isinstance(item, dict):
            txt = strip_markdown_markers(str(item.get("text", "")), strip_bullet_prefix=True)
            lvl = int(item.get("level", 0) or 0)
        else:
            txt = strip_markdown_markers(str(item), strip_bullet_prefix=True)
            lvl = 0
        if txt:
            norm.append({"text": txt, "level": max(0, min(lvl, 4))})
    return norm


def _text_visual_em_units(text: str) -> float:
    units = 0.0
    for ch in text:
        if contains_cjk(ch):
            units += 1.03
        elif ch.isupper():
            units += 0.66
        elif ch in "mwMW@#%":
            units += 0.78
        elif ch in "ijlI1.,:;|! ":
            units += 0.34
        else:
            units += 0.56
    return units


def estimate_text_fit(
    paragraphs: List[Any],
    box_w_in: float,
    box_h_in: float,
    font_pt: float,
    space_after_pt: float,
    line_spacing: float = 1.2,
) -> Dict[str, Any]:
    """Estimate wrapped line count and vertical height consumption inside a text box."""
    norm = _normalize_paragraphs(paragraphs)
    if not norm:
        return {"fits": True, "estimated_lines": 0, "required_h_in": 0.0, "available_h_in": box_h_in, "utilization": 0.0}

    # Account for PPTX internal text-frame margins (~0.10 in L/R, 0.06 in T/B)
    inner_w_pt = max(24.0, (box_w_in - 0.20) * 72.0)
    inner_h_pt = max(16.0, (box_h_in - 0.12) * 72.0)

    total_lines = 0
    total_h_pt = 0.0
    for idx, p in enumerate(norm):
        indent_pt = 16.0 + p["level"] * 18.0
        usable_w_pt = max(24.0, inner_w_pt - indent_pt)
        em_per_line = max(4.0, usable_w_pt / max(font_pt, 6.0))
        em_needed = _text_visual_em_units(p["text"])
        lines = max(1, int(math.ceil(em_needed / em_per_line)))
        total_lines += lines
        total_h_pt += lines * font_pt * line_spacing
        if idx < len(norm) - 1:
            total_h_pt += space_after_pt

    req_in = round(total_h_pt / 72.0 + 0.12, 3)
    util = round(total_h_pt / inner_h_pt, 3)
    return {
        "fits": total_h_pt <= inner_h_pt * 1.02,
        "estimated_lines": total_lines,
        "required_h_in": req_in,
        "available_h_in": round(box_h_in, 3),
        "utilization": util,
    }


def solve_typography_ladder(
    paragraphs: List[Any],
    box_w_in: float,
    box_h_in: float,
    *,
    base_pt: float = 20.0,
    min_pt: float = 13.0,
    base_space_pt: float = 8.0,
) -> Dict[str, Any]:
    """Step down spacing then font size deterministically while honoring hard readability floor."""
    norm = _normalize_paragraphs(paragraphs)
    if not norm:
        return {
            "font_pt": base_pt,
            "space_after_pt": base_space_pt,
            "line_spacing": 1.2,
            "estimated_lines": 0,
            "overflow_detected": False,
            "utilization": 0.0,
            "step_note": "empty text",
        }

    candidates: List[Tuple[float, float, float]] = [
        (base_pt, base_space_pt, 1.20),
        (base_pt, max(4.0, base_space_pt - 3.0), 1.15),
    ]
    cur = base_pt - 1.5
    while cur >= min_pt - 1e-6:
        pt_val = round(max(cur, min_pt), 1)
        candidates.append((pt_val, max(3.5, base_space_pt * 0.6), 1.15))
        if pt_val <= min_pt + 0.1:
            candidates.append((min_pt, 2.5, 1.10))
            break
        cur -= 1.5

    last_fit = None
    for f_pt, sp_pt, ls in candidates:
        est = estimate_text_fit(norm, box_w_in, box_h_in, f_pt, sp_pt, ls)
        last_fit = (f_pt, sp_pt, ls, est)
        if est["fits"]:
            return {
                "font_pt": f_pt,
                "space_after_pt": sp_pt,
                "line_spacing": ls,
                "estimated_lines": est["estimated_lines"],
                "overflow_detected": False,
                "utilization": est["utilization"],
                "step_note": "unchanged" if f_pt == base_pt and sp_pt == base_space_pt else f"stepped down to {f_pt}pt",
            }

    f_pt, sp_pt, ls, est = last_fit
    return {
        "font_pt": f_pt,
        "space_after_pt": sp_pt,
        "line_spacing": ls,
        "estimated_lines": est["estimated_lines"],
        "overflow_detected": True,
        "utilization": est["utilization"],
        "step_note": f"reached readable floor {f_pt}pt with estimated utilization {est['utilization']}; consider splitting or condensing",
    }


def _usable_placeholders(slide, layout_info: Optional[Dict[str, Any]] = None) -> Dict[str, List[Dict[str, Any]]]:
    by_kind: Dict[str, List[Dict[str, Any]]] = {"title": [], "subtitle": [], "body": [], "picture": [], "meta": []}
    for shape in slide.placeholders:
        ph_type = str(shape.placeholder_format.type)
        bbox = shape_bbox_in(shape)
        entry = {"shape": shape, "idx": shape.placeholder_format.idx, "type": ph_type, "bbox": bbox}
        if any(k in ph_type for k in ("FOOTER", "DATE", "SLIDE_NUMBER", "HEADER")):
            by_kind["meta"].append(entry)
        elif "SUBTITLE" in ph_type:
            by_kind["subtitle"].append(entry)
        elif "TITLE" in ph_type:
            by_kind["title"].append(entry)
        elif "PICTURE" in ph_type:
            by_kind["picture"].append(entry)
        elif any(k in ph_type for k in ("BODY", "OBJECT", "TABLE", "CHART")):
            by_kind["body"].append(entry)
    for k in by_kind:
        by_kind[k].sort(key=lambda e: (e["bbox"]["x"], e["bbox"]["y"]))
    return by_kind


def _clamp_box_to_zone(box: Dict[str, float], safe_zone: Dict[str, float]) -> Dict[str, float]:
    x = max(safe_zone["x"], float(box["x"]))
    y = max(safe_zone["y"], float(box["y"]))
    max_r = safe_zone["x"] + safe_zone["w"]
    max_b = safe_zone["y"] + safe_zone["h"]
    w = min(float(box["w"]), max_r - x)
    h = min(float(box["h"]), max_b - y)
    return {"x": round(x, 4), "y": round(y, 4), "w": round(max(0.4, w), 4), "h": round(max(0.3, h), 4)}


def _avoid_decorations(
    box: Dict[str, float],
    decorations: List[Dict[str, Any]],
) -> Dict[str, float]:
    """Nudge a content box slightly away from fixed decorative graphics/logos if intersecting."""
    cur = dict(box)
    for dec in decorations or []:
        if not dec.get("blocks_content", True):
            continue
        db = dec["bbox"]
        if not boxes_intersect(cur, db, pad=0.04):
            continue
        zone = dec.get("zone", "")
        if "top" in zone and db["y"] + db["h"] < cur["y"] + cur["h"] * 0.5:
            new_y = db["y"] + db["h"] + 0.08
            delta = new_y - cur["y"]
            if cur["h"] - delta >= 0.45:
                cur["y"] = round(new_y, 4)
                cur["h"] = round(cur["h"] - delta, 4)
        elif "bottom" in zone and db["y"] > cur["y"] + cur["h"] * 0.5:
            new_h = db["y"] - 0.08 - cur["y"]
            if new_h >= 0.45:
                cur["h"] = round(new_h, 4)
        elif "right" in zone and db["x"] > cur["x"] + cur["w"] * 0.4:
            new_w = db["x"] - 0.08 - cur["x"]
            if new_w >= 1.2:
                cur["w"] = round(new_w, 4)
        elif "left" in zone and db["x"] + db["w"] < cur["x"] + cur["w"] * 0.6:
            new_x = db["x"] + db["w"] + 0.08
            delta = new_x - cur["x"]
            if cur["w"] - delta >= 1.2:
                cur["x"] = round(new_x, 4)
                cur["w"] = round(cur["w"] - delta, 4)
    return cur


def _auto_figure_grid(zone_box: Dict[str, float], count: int, has_captions: bool) -> List[Dict[str, float]]:
    if count <= 0:
        return []
    gap_x, gap_y = 0.20, 0.22
    cap_h = 0.34 if has_captions else 0.04
    if count == 1:
        return [{
            "x": zone_box["x"],
            "y": zone_box["y"],
            "w": zone_box["w"],
            "h": round(max(0.6, zone_box["h"] - cap_h), 4),
        }]
    cols = 2
    rows = int(math.ceil(count / 2.0))
    cell_w = round((zone_box["w"] - gap_x * (cols - 1)) / cols, 4)
    cell_h = round((zone_box["h"] - gap_y * (rows - 1)) / rows - cap_h, 4)
    cell_h = max(0.55, cell_h)
    boxes = []
    for idx in range(count):
        r = idx // cols
        c = idx % cols
        boxes.append({
            "x": round(zone_box["x"] + c * (cell_w + gap_x), 4),
            "y": round(zone_box["y"] + r * (cell_h + cap_h + gap_y), 4),
            "w": cell_w,
            "h": cell_h,
        })
    return boxes


def plan_slide_geometry(
    slide_spec: Dict[str, Any],
    slide,
    prs,
    layout_info: Dict[str, Any],
) -> Dict[str, Any]:
    """Compute exact, collision-free geometry for title, body/columns, figures, and table."""
    slide_w = emu_to_in(prs.slide_width)
    slide_h = emu_to_in(prs.slide_height)
    safe_zone = dict(layout_info.get("safe_zone") or {"x": 0.55, "y": 0.40, "w": slide_w - 1.1, "h": slide_h - 0.9})
    decorations = layout_info.get("fixed_decorations") or []
    phs = _usable_placeholders(slide, layout_info)

    role = slide_spec.get("role", "content")
    figures = slide_spec.get("figures") or []
    columns = slide_spec.get("columns") or []
    table_spec = slide_spec.get("table")
    bullets = slide_spec.get("bullets") or []
    has_text = bool(bullets or slide_spec.get("subtitle"))

    # Title box
    title_ph = phs["title"][0]["shape"] if phs["title"] else None
    if title_ph is not None:
        title_box = _avoid_decorations(shape_bbox_in(title_ph), decorations)
    else:
        title_box = _avoid_decorations(
            slide_spec.get("title_box") or {"x": safe_zone["x"], "y": safe_zone["y"], "w": safe_zone["w"], "h": 0.80},
            decorations,
        )

    # Determine content area below title (for non-cover/non-divider)
    if role in ("cover", "divider"):
        content_top = round(title_box["y"] + title_box["h"] + 0.18, 4)
    else:
        content_top = round(max(safe_zone["y"] + 0.95, title_box["y"] + title_box["h"] + 0.16), 4)
    content_bottom = round(safe_zone["y"] + safe_zone["h"], 4)
    content_zone = {
        "x": safe_zone["x"],
        "y": content_top,
        "w": safe_zone["w"],
        "h": round(max(1.2, content_bottom - content_top), 4),
    }

    body_ph = phs["body"][0]["shape"] if phs["body"] else None
    second_ph = phs["body"][1]["shape"] if len(phs["body"]) >= 2 else (phs["picture"][0]["shape"] if phs["picture"] else None)
    subtitle_ph = phs["subtitle"][0]["shape"] if phs["subtitle"] else None

    result: Dict[str, Any] = {
        "safe_zone": safe_zone,
        "title_ph": title_ph,
        "title_box": title_box,
        "subtitle_ph": subtitle_ph,
        "body_ph": body_ph,
        "second_ph": second_ph,
        "column_boxes": [],
        "body_box": None,
        "figure_boxes": [],
        "table_box": None,
        "unused_placeholders": list(phs["body"] + phs["picture"]),
    }

    # Explicit columns (two-column / comparison)
    if columns:
        if len(phs["body"]) >= 2:
            c0 = _avoid_decorations(shape_bbox_in(phs["body"][0]["shape"]), decorations)
            c1 = _avoid_decorations(shape_bbox_in(phs["body"][1]["shape"]), decorations)
            result["column_boxes"] = [
                {"ph": phs["body"][0]["shape"], "box": c0},
                {"ph": phs["body"][1]["shape"], "box": c1},
            ]
            result["unused_placeholders"] = [e for e in result["unused_placeholders"] if e["shape"] not in (phs["body"][0]["shape"], phs["body"][1]["shape"])]
        else:
            gap = 0.30
            cw = round((content_zone["w"] - gap) / 2.0, 4)
            c0 = _avoid_decorations({"x": content_zone["x"], "y": content_zone["y"], "w": cw, "h": content_zone["h"]}, decorations)
            c1 = _avoid_decorations({"x": round(content_zone["x"] + cw + gap, 4), "y": content_zone["y"], "w": cw, "h": content_zone["h"]}, decorations)
            result["column_boxes"] = [
                {"ph": phs["body"][0]["shape"] if phs["body"] else None, "box": c0},
                {"ph": None, "box": c1},
            ]
            if phs["body"]:
                result["unused_placeholders"] = [e for e in result["unused_placeholders"] if e["shape"] != phs["body"][0]["shape"]]
        return result

    # Table + optional bullets/figures
    if table_spec:
        if has_text:
            left_w = round(content_zone["w"] * 0.38, 4)
            gap = 0.25
            b_box = _avoid_decorations({"x": content_zone["x"], "y": content_zone["y"], "w": left_w, "h": content_zone["h"]}, decorations)
            t_box = _avoid_decorations({"x": round(content_zone["x"] + left_w + gap, 4), "y": content_zone["y"], "w": round(content_zone["w"] - left_w - gap, 4), "h": content_zone["h"]}, decorations)
            result["body_box"] = b_box
            result["table_box"] = t_box
        else:
            result["table_box"] = _avoid_decorations(dict(content_zone), decorations)
        if body_ph is not None and not has_text:
            # Keep table cleanly without colliding empty body placeholder
            result["body_ph"] = None
        elif body_ph is not None:
            result["unused_placeholders"] = [e for e in result["unused_placeholders"] if e["shape"] != body_ph]
        return result

    # Figures present
    if figures:
        has_caps = any(bool(f.get("caption") or f.get("source_ref")) for f in figures)
        explicit_boxes = [f.get("box") for f in figures]
        if all(b is not None for b in explicit_boxes):
            result["figure_boxes"] = [_avoid_decorations(_clamp_box_to_zone(b, safe_zone), decorations) for b in explicit_boxes]
            if has_text:
                first_fx = result["figure_boxes"][0]["x"]
                if first_fx >= content_zone["x"] + content_zone["w"] * 0.42:
                    bw = round(max(2.0, first_fx - content_zone["x"] - 0.22), 4)
                    result["body_box"] = _avoid_decorations({"x": content_zone["x"], "y": content_zone["y"], "w": bw, "h": content_zone["h"]}, decorations)
                else:
                    bx = round(result["figure_boxes"][0]["x"] + result["figure_boxes"][0]["w"] + 0.22, 4)
                    bw = round(max(2.0, content_zone["x"] + content_zone["w"] - bx), 4)
                    result["body_box"] = _avoid_decorations({"x": bx, "y": content_zone["y"], "w": bw, "h": content_zone["h"]}, decorations)
        elif has_text:
            fig_side = slide_spec.get("figure_side") or ("left" if role == "figure_left" else "right")
            split_gap = 0.28
            if fig_side == "left":
                fig_w = round(content_zone["w"] * 0.48, 4)
                txt_w = round(content_zone["w"] - fig_w - split_gap, 4)
                fig_zone = {"x": content_zone["x"], "y": content_zone["y"], "w": fig_w, "h": content_zone["h"]}
                txt_zone = {"x": round(content_zone["x"] + fig_w + split_gap, 4), "y": content_zone["y"], "w": txt_w, "h": content_zone["h"]}
            else:
                txt_w = round(content_zone["w"] * 0.45, 4)
                fig_w = round(content_zone["w"] - txt_w - split_gap, 4)
                txt_zone = {"x": content_zone["x"], "y": content_zone["y"], "w": txt_w, "h": content_zone["h"]}
                fig_zone = {"x": round(content_zone["x"] + txt_w + split_gap, 4), "y": content_zone["y"], "h": content_zone["h"], "w": fig_w}
            result["body_box"] = _avoid_decorations(txt_zone, decorations)
            result["figure_boxes"] = [_avoid_decorations(b, decorations) for b in _auto_figure_grid(fig_zone, len(figures), has_caps)]
        else:
            # Figure-only slide
            result["figure_boxes"] = [_avoid_decorations(b, decorations) for b in _auto_figure_grid(content_zone, len(figures), has_caps)]

        if body_ph is not None and has_text:
            result["unused_placeholders"] = [e for e in result["unused_placeholders"] if e["shape"] != body_ph]
        return result

    # Text-only / Cover / Divider
    if role == "cover" and subtitle_ph is not None:
        result["body_ph"] = subtitle_ph
        result["body_box"] = _avoid_decorations(shape_bbox_in(subtitle_ph), decorations)
        result["unused_placeholders"] = [e for e in result["unused_placeholders"] if e["shape"] != subtitle_ph]
    elif body_ph is not None:
        raw_box = slide_spec.get("body_box") or shape_bbox_in(body_ph)
        candidate = _avoid_decorations(_clamp_box_to_zone(raw_box, safe_zone), decorations)
        # In edit mode, avoid colliding with existing pictures/tables/textboxes already on the slide
        from pptx.enum.shapes import MSO_SHAPE_TYPE as _MST
        existing_obstacles = [
            shape_bbox_in(sh) for sh in slide.shapes
            if not getattr(sh, "is_placeholder", False)
            and sh.name not in ("BatchFooterText", "BatchSlideNumber")
            and (
                sh.shape_type == _MST.PICTURE
                or getattr(sh, "has_table", False)
                or (getattr(sh, "has_text_frame", False) and (sh.text or "").strip())
            )
        ]
        for _ in range(2):
            for ob in existing_obstacles:
                if boxes_intersect(candidate, ob, pad=0.05):
                    ob_cx = ob["x"] + ob["w"] / 2.0
                    slide_cx = slide_w / 2.0
                    if ob_cx <= slide_cx and ob["w"] < slide_w * 0.55:
                        nx = round(max(candidate["x"], ob["x"] + ob["w"] + 0.25), 4)
                        cur_right = candidate["x"] + candidate["w"]
                        nw = round(min(safe_zone["x"] + safe_zone["w"], cur_right) - nx, 4)
                        if nw < 2.0:
                            nw = round(safe_zone["x"] + safe_zone["w"] - nx, 4)
                        if nw >= 2.0:
                            candidate["x"], candidate["w"] = nx, nw
                    elif ob["w"] < slide_w * 0.55:
                        nw = round(ob["x"] - 0.25 - candidate["x"], 4)
                        if nw >= 2.0:
                            candidate["w"] = nw
                        elif ob["y"] + ob["h"] < candidate["y"] + candidate["h"] * 0.5:
                            ny = round(ob["y"] + ob["h"] + 0.20, 4)
                            nh = round(candidate["y"] + candidate["h"] - ny, 4)
                            if nh >= 1.2:
                                candidate["y"], candidate["h"] = ny, nh
        result["body_box"] = candidate
        result["unused_placeholders"] = [e for e in result["unused_placeholders"] if e["shape"] != body_ph]
    else:
        raw_box = slide_spec.get("body_box") or content_zone
        result["body_box"] = _avoid_decorations(_clamp_box_to_zone(raw_box, safe_zone), decorations)
    return result


def prepare_image_asset(
    src_path: Path,
    work_media_dir: Path,
    *,
    target_box: Dict[str, float],
    fit_mode: str = "contain",
    crop_allowed: bool = False,
) -> Dict[str, Any]:
    """Normalize image format (SVG->PNG, CMYK->RGB) and compute aspect-safe placement box."""
    work_media_dir.mkdir(parents=True, exist_ok=True)
    resolved = src_path
    converted_note = None

    if src_path.suffix.lower() == ".svg":
        digest = hashlib.sha256(src_path.read_bytes()).hexdigest()[:10]
        out_png = work_media_dir / f"{src_path.stem}_{digest}.png"
        if not out_png.is_file():
            rsvg = shutil.which("rsvg-convert")
            if rsvg:
                subprocess.run([rsvg, "-d", "300", "-p", "300", "-o", str(out_png), str(src_path)], check=True, timeout=60)
                converted_note = "converted SVG to 300-DPI PNG via rsvg-convert"
            else:
                try:
                    import cairosvg
                    cairosvg.svg2png(url=str(src_path), write_to=str(out_png), dpi=300)
                    converted_note = "converted SVG to 300-DPI PNG via cairosvg"
                except Exception as exc:
                    raise RuntimeError(f"Cannot rasterize SVG '{src_path}': neither rsvg-convert nor cairosvg available ({exc})") from exc
        resolved = out_png

    with Image.open(resolved) as im:
        px_w, px_h = im.size
        mode = im.mode
        # Normalize exotic color modes (CMYK/P/LA/I;16) to clean RGB/RGBA PNG
        if mode not in ("RGB", "RGBA"):
            digest = hashlib.sha256(resolved.read_bytes()).hexdigest()[:10]
            norm_png = work_media_dir / f"{resolved.stem}_{digest}_rgb.png"
            conv = im.convert("RGBA" if "A" in mode else "RGB")
            conv.save(str(norm_png), format="PNG")
            resolved = norm_png
            converted_note = f"normalized {mode} -> {conv.mode} PNG"

    bx, by, bw, bh = float(target_box["x"]), float(target_box["y"]), float(target_box["w"]), float(target_box["h"])
    img_ratio = px_w / max(px_h, 1)
    box_ratio = bw / max(bh, 1e-6)

    if crop_allowed and fit_mode == "cover":
        # Center-crop to match target box aspect ratio without stretching
        with Image.open(resolved) as im:
            if img_ratio > box_ratio:
                new_w = int(round(im.height * box_ratio))
                left = max(0, (im.width - new_w) // 2)
                cropped = im.crop((left, 0, left + new_w, im.height))
            else:
                new_h = int(round(im.width / box_ratio))
                top = max(0, (im.height - new_h) // 2)
                cropped = im.crop((0, top, im.width, top + new_h))
            digest = hashlib.sha256(f"{resolved}:{bw}:{bh}".encode()).hexdigest()[:10]
            crop_png = work_media_dir / f"{resolved.stem}_{digest}_cover.png"
            cropped.save(str(crop_png), format="PNG")
            resolved = crop_png
            px_w, px_h = cropped.size
        actual_x, actual_y, actual_w, actual_h = bx, by, bw, bh
    else:
        # Contain fit preserving exact aspect ratio
        if img_ratio > box_ratio:
            actual_w = bw
            actual_h = bw / img_ratio
        else:
            actual_h = bh
            actual_w = bh * img_ratio
        actual_x = bx + (bw - actual_w) / 2.0
        actual_y = by + (bh - actual_h) / 2.0

    eff_dpi_x = px_w / max(actual_w, 1e-4)
    eff_dpi_y = px_h / max(actual_h, 1e-4)
    return {
        "image_path": str(resolved),
        "px_width": px_w,
        "px_height": px_h,
        "placement_box": {
            "x": round(actual_x, 4),
            "y": round(actual_y, 4),
            "w": round(actual_w, 4),
            "h": round(actual_h, 4),
        },
        "effective_dpi": round(min(eff_dpi_x, eff_dpi_y), 1),
        "converted_note": converted_note,
    }
