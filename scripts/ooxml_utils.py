#!/usr/bin/env python3
"""Deep OOXML and python-pptx utilities for multi-master template adaptation.

Provides:
- Multi-master layout enumeration (`iter_all_layouts`)
- Theme XML color/font parsing and fingerprinting (`parse_theme_xml`)
- Background color resolution and WCAG 2.1 contrast calculation
- Fixed decorative/logo bounding box extraction and collision-free safe zones
- Dual CJK/Latin font XML manipulation (`a:latin`, `a:ea`, `a:cs`)
- Inline Markdown (`**bold**`, `*italic*`) to native PPTX run parser
- System font discovery (`fc-list`) and fallback resolution
- Path-traversal guard and SHA-256 helpers
"""
from __future__ import annotations

import hashlib
import json
import re
import shutil
import subprocess
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple

from lxml import etree
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

EMU_PER_INCH = 914400.0
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

THEME_COLOR_KEYS = (
    "dk1", "lt1", "dk2", "lt2",
    "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hlink", "folHlink",
)

CJK_RE = re.compile(r"[\u4e00-\u9fff\u3400-\u4dbf\u3000-\u303f\uff00-\uffef]")
LEADING_BULLET_RE = re.compile(r"^\s*(?:[-*•▪▫◦●○‣⁃]|\d+[.)、])\s+")
INLINE_MD_RE = re.compile(r"(\*\*[^*]+?\*\*|\*[^*]+?\*)")
RAW_MD_LEAK_RE = re.compile(r"(\*\*[^*\n]{1,80}\*\*|^\s{0,3}#{1,6}\s+)", re.MULTILINE)
PLACEHOLDER_LEAK_RE = re.compile(
    r"(<REQUIRED:[^>]+>|\bTODO\b|\bTBD\b|\bPENDING\b|<PLACEHOLDER>|\bPLACEHOLDER\b)",
    re.IGNORECASE,
)

DEFAULT_LATIN_FALLBACKS = [
    "Calibri", "Arial", "Liberation Sans", "DejaVu Sans",
    "Noto Sans", "Helvetica", "Times New Roman", "Liberation Serif",
]
DEFAULT_CJK_FALLBACKS = [
    "Noto Sans CJK SC", "Noto Sans SC", "Source Han Sans SC", "Source Han Sans CN",
    "PingFang SC", "Microsoft YaHei", "SimHei", "WenQuanYi Zen Hei",
    "WenQuanYi Micro Hei", "Hiragino Sans GB", "Noto Serif CJK SC", "SimSun",
]


def now_iso() -> str:
    return datetime.now(timezone.utc).isoformat()


def load_json(path: str | Path) -> Any:
    with Path(path).open("r", encoding="utf-8") as f:
        return json.load(f)


def save_json(path: str | Path, value: Any) -> None:
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    with p.open("w", encoding="utf-8") as f:
        json.dump(value, f, ensure_ascii=False, indent=2)
        f.write("\n")


def sha256_file(path: str | Path) -> str:
    digest = hashlib.sha256()
    with Path(path).open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def safe_resolve_path(base_dir: str | Path, rel_path: str | Path) -> Path:
    """Resolve `rel_path` strictly inside `base_dir` to prevent path traversal."""
    base = Path(base_dir).resolve()
    raw = Path(rel_path)
    target = raw.resolve() if raw.is_absolute() else (base / raw).resolve()
    try:
        target.relative_to(base)
    except ValueError as exc:
        raise ValueError(f"Path escapes source/output root '{base}': {rel_path}") from exc
    return target


def emu_to_in(emu: Optional[int | float]) -> float:
    if emu is None:
        return 0.0
    return round(float(emu) / EMU_PER_INCH, 4)


def in_to_emu(inches: float) -> int:
    return int(round(float(inches) * EMU_PER_INCH))


def contains_cjk(text: str) -> bool:
    return bool(CJK_RE.search(text or ""))


def iter_all_layouts(prs) -> Iterable[Tuple[int, int, int, Any, Any]]:
    """Yield (global_idx, master_idx, local_layout_idx, master, layout) across all masters."""
    global_idx = 0
    for master_idx, master in enumerate(prs.slide_masters):
        for local_idx, layout in enumerate(master.slide_layouts):
            yield global_idx, master_idx, local_idx, master, layout
            global_idx += 1


def find_master_and_layout_indices(prs, layout_obj) -> Tuple[Optional[int], Optional[int], Optional[int]]:
    """Return (global_idx, master_idx, local_layout_idx) for a SlideLayout object."""
    target_part = getattr(layout_obj, "part", None)
    for global_idx, master_idx, local_idx, _, layout in iter_all_layouts(prs):
        if layout == layout_obj or (target_part is not None and getattr(layout, "part", None) == target_part):
            return global_idx, master_idx, local_idx
    return None, None, None


def _parse_color_node(node) -> Optional[str]:
    if node is None:
        return None
    srgb = node.find(f"{{{NS_A}}}srgbClr")
    if srgb is not None and srgb.get("val"):
        return srgb.get("val").upper()
    sys_clr = node.find(f"{{{NS_A}}}sysClr")
    if sys_clr is not None:
        last = sys_clr.get("lastClr")
        if last:
            return last.upper()
        val = (sys_clr.get("val") or "").lower()
        if "windowtext" in val:
            return "000000"
        if "window" in val:
            return "FFFFFF"
    return None


def _get_theme_part_from_master(master):
    try:
        for rel in master.part.rels.values():
            if "theme" in str(rel.reltype).lower():
                return rel.target_part
    except Exception:
        pass
    return None


def parse_theme_xml(master) -> Dict[str, Any]:
    """Parse theme color scheme, font scheme, and XML SHA-256 from a SlideMaster."""
    result: Dict[str, Any] = {
        "theme_name": None,
        "colors": {},
        "fonts": {
            "major_latin": None,
            "major_ea": None,
            "major_cs": None,
            "minor_latin": None,
            "minor_ea": None,
            "minor_cs": None,
        },
        "theme_xml_sha256": None,
    }
    theme_part = _get_theme_part_from_master(master)
    if theme_part is None:
        return result
    blob = getattr(theme_part, "blob", b"") or b""
    if not blob:
        return result
    result["theme_xml_sha256"] = hashlib.sha256(blob).hexdigest()
    try:
        root = etree.fromstring(blob)
    except Exception:
        return result
    result["theme_name"] = root.get("name")
    theme_elems = root.find(f"{{{NS_A}}}themeElements")
    if theme_elems is None:
        return result

    clr_scheme = theme_elems.find(f"{{{NS_A}}}clrScheme")
    if clr_scheme is not None:
        result["color_scheme_name"] = clr_scheme.get("name")
        for key in THEME_COLOR_KEYS:
            node = clr_scheme.find(f"{{{NS_A}}}{key}")
            hex_val = _parse_color_node(node)
            if hex_val:
                result["colors"][key] = f"#{hex_val}"

    font_scheme = theme_elems.find(f"{{{NS_A}}}fontScheme")
    if font_scheme is not None:
        result["font_scheme_name"] = font_scheme.get("name")
        for bucket, prefix in (("majorFont", "major"), ("minorFont", "minor")):
            b_node = font_scheme.find(f"{{{NS_A}}}{bucket}")
            if b_node is not None:
                for script in ("latin", "ea", "cs"):
                    s_node = b_node.find(f"{{{NS_A}}}{script}")
                    if s_node is not None:
                        face = (s_node.get("typeface") or "").strip()
                        if face:
                            result["fonts"][f"{prefix}_{script}"] = face
    return result


def hex_to_rgb(hex_color: str) -> Tuple[int, int, int]:
    cleaned = hex_color.strip().lstrip("#")
    if len(cleaned) != 6:
        raise ValueError(f"Invalid hex color: {hex_color}")
    return int(cleaned[0:2], 16), int(cleaned[2:4], 16), int(cleaned[4:6], 16)


def rgb_to_hex(rgb: Tuple[int, int, int]) -> str:
    return f"#{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}"


def _resolve_scheme_color(scheme_val: str, theme_colors: Dict[str, str]) -> Optional[Tuple[int, int, int]]:
    alias = {"tx1": "dk1", "tx2": "dk2", "bg1": "lt1", "bg2": "lt2"}.get(scheme_val, scheme_val)
    hex_str = theme_colors.get(alias)
    if hex_str:
        try:
            return hex_to_rgb(hex_str)
        except Exception:
            return None
    return None


def _extract_solid_fill_rgb_from_xml(bg_elem, theme_colors: Dict[str, str]) -> Optional[Tuple[int, int, int]]:
    if bg_elem is None:
        return None
    bg_pr = bg_elem.find(f"{{{NS_P}}}bgPr")
    if bg_pr is not None:
        solid = bg_pr.find(f"{{{NS_A}}}solidFill")
        if solid is not None:
            srgb = solid.find(f"{{{NS_A}}}srgbClr")
            if srgb is not None and srgb.get("val"):
                return hex_to_rgb(srgb.get("val"))
            scheme = solid.find(f"{{{NS_A}}}schemeClr")
            if scheme is not None and scheme.get("val"):
                return _resolve_scheme_color(scheme.get("val"), theme_colors)
        grad = bg_pr.find(f"{{{NS_A}}}gradFill")
        if grad is not None:
            gs = grad.find(f".//{{{NS_A}}}gs")
            if gs is not None:
                srgb = gs.find(f"{{{NS_A}}}srgbClr")
                if srgb is not None and srgb.get("val"):
                    return hex_to_rgb(srgb.get("val"))
                scheme = gs.find(f"{{{NS_A}}}schemeClr")
                if scheme is not None and scheme.get("val"):
                    return _resolve_scheme_color(scheme.get("val"), theme_colors)
    bg_ref = bg_elem.find(f"{{{NS_P}}}bgRef")
    if bg_ref is not None:
        srgb = bg_ref.find(f"{{{NS_A}}}srgbClr")
        if srgb is not None and srgb.get("val"):
            return hex_to_rgb(srgb.get("val"))
        scheme = bg_ref.find(f"{{{NS_A}}}schemeClr")
        if scheme is not None and scheme.get("val"):
            return _resolve_scheme_color(scheme.get("val"), theme_colors)
    return None


def detect_background_rgb(
    slide_or_layout,
    master=None,
    theme_colors: Optional[Dict[str, str]] = None,
) -> Tuple[int, int, int]:
    """Resolve effective background RGB by checking slide -> layout -> master -> theme lt1."""
    t_colors = theme_colors or {}
    if master is not None and not t_colors:
        t_colors = parse_theme_xml(master).get("colors", {})

    candidates = [slide_or_layout]
    layout = getattr(slide_or_layout, "slide_layout", None)
    if layout is not None:
        candidates.append(layout)
        if master is None:
            master = getattr(layout, "slide_master", None)
    elif master is None:
        master = getattr(slide_or_layout, "slide_master", None)
    if master is not None:
        candidates.append(master)

    for obj in candidates:
        if obj is None:
            continue
        el = getattr(obj, "_element", None)
        if el is None:
            continue
        c_sld = el.find(f"{{{NS_P}}}cSld")
        if c_sld is not None:
            bg = c_sld.find(f"{{{NS_P}}}bg")
            rgb = _extract_solid_fill_rgb_from_xml(bg, t_colors)
            if rgb is not None:
                return rgb

    lt1 = t_colors.get("lt1")
    if lt1:
        try:
            return hex_to_rgb(lt1)
        except Exception:
            pass
    return (255, 255, 255)


def relative_luminance(rgb: Tuple[int, int, int]) -> float:
    def _chan(c: int) -> float:
        v = c / 255.0
        return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4

    r, g, b = rgb
    return 0.2126 * _chan(r) + 0.7152 * _chan(g) + 0.0722 * _chan(b)


def wcag_contrast_ratio(rgb1: Tuple[int, int, int], rgb2: Tuple[int, int, int]) -> float:
    l1 = relative_luminance(rgb1)
    l2 = relative_luminance(rgb2)
    lighter, darker = max(l1, l2), min(l1, l2)
    return round((lighter + 0.05) / (darker + 0.05), 3)


def pick_contrast_color(
    bg_rgb: Tuple[int, int, int],
    theme_colors: Optional[Dict[str, str]] = None,
) -> Tuple[int, int, int]:
    """Choose high-contrast dark/light ink preferring theme dk1/lt1 when >= 4.5:1."""
    t_colors = theme_colors or {}
    candidates: List[Tuple[int, int, int]] = []
    for key in ("dk1", "lt1", "dk2", "lt2"):
        if key in t_colors:
            try:
                candidates.append(hex_to_rgb(t_colors[key]))
            except Exception:
                pass
    candidates.extend([(20, 24, 31), (255, 255, 255), (0, 0, 0)])
    best = max(candidates, key=lambda c: wcag_contrast_ratio(bg_rgb, c))
    return best


def shape_bbox_in(shape) -> Dict[str, float]:
    return {
        "x": emu_to_in(getattr(shape, "left", 0)),
        "y": emu_to_in(getattr(shape, "top", 0)),
        "w": emu_to_in(getattr(shape, "width", 0)),
        "h": emu_to_in(getattr(shape, "height", 0)),
    }


def boxes_intersect(a: Dict[str, float], b: Dict[str, float], pad: float = 0.0) -> bool:
    ax0, ay0, ax1, ay1 = a["x"] - pad, a["y"] - pad, a["x"] + a["w"] + pad, a["y"] + a["h"] + pad
    bx0, by0, bx1, by1 = b["x"], b["y"], b["x"] + b["w"], b["y"] + b["h"]
    return not (ax1 <= bx0 or bx1 <= ax0 or ay1 <= by0 or by1 <= ay0)


def intersection_area(a: Dict[str, float], b: Dict[str, float]) -> float:
    x0 = max(a["x"], b["x"])
    y0 = max(a["y"], b["y"])
    x1 = min(a["x"] + a["w"], b["x"] + b["w"])
    y1 = min(a["y"] + a["h"], b["y"] + b["h"])
    if x1 <= x0 or y1 <= y0:
        return 0.0
    return round((x1 - x0) * (y1 - y0), 4)


def _classify_decoration_zone(bbox: Dict[str, float], slide_w: float, slide_h: float) -> str:
    cx = bbox["x"] + bbox["w"] / 2.0
    cy = bbox["y"] + bbox["h"] / 2.0
    area_ratio = (bbox["w"] * bbox["h"]) / max(slide_w * slide_h, 1e-6)
    if area_ratio > 0.75:
        return "full_bleed_backdrop"
    if bbox["y"] + bbox["h"] <= slide_h * 0.20:
        return "top_band_or_logo"
    if bbox["y"] >= slide_h * 0.84:
        return "bottom_band_or_footer"
    if bbox["x"] + bbox["w"] <= slide_w * 0.16:
        return "left_margin_bar"
    if bbox["x"] >= slide_w * 0.84:
        return "right_margin_bar"
    if cx < slide_w * 0.28 and cy < slide_h * 0.25:
        return "top_left_corner"
    if cx > slide_w * 0.72 and cy < slide_h * 0.25:
        return "top_right_corner"
    return "interior_graphic"


def extract_fixed_decorations(master, layout, slide_w_in: float, slide_h_in: float) -> List[Dict[str, Any]]:
    """Identify non-placeholder fixed shapes (logos, header/footer bars, borders) on master and layout."""
    decorations: List[Dict[str, Any]] = []
    for source_name, container in (("master", master), ("layout", layout)):
        if container is None:
            continue
        for shape in container.shapes:
            if getattr(shape, "is_placeholder", False):
                continue
            bbox = shape_bbox_in(shape)
            if bbox["w"] <= 0.01 or bbox["h"] <= 0.01:
                continue
            zone = _classify_decoration_zone(bbox, slide_w_in, slide_h_in)
            decorations.append({
                "source": source_name,
                "name": getattr(shape, "name", ""),
                "shape_type": str(getattr(shape, "shape_type", "")),
                "zone": zone,
                "bbox": bbox,
                "blocks_content": zone != "full_bleed_backdrop",
            })
    return decorations


def compute_safe_zone(
    slide_w_in: float,
    slide_h_in: float,
    decorations: List[Dict[str, Any]],
    placeholders: Optional[List[Dict[str, Any]]] = None,
) -> Dict[str, float]:
    """Compute conservative collision-free content safe zone in inches."""
    left = round(max(0.45, slide_w_in * 0.045), 3)
    right = round(slide_w_in - max(0.45, slide_w_in * 0.045), 3)
    top = round(max(0.35, slide_h_in * 0.05), 3)
    bottom = round(slide_h_in - max(0.42, slide_h_in * 0.065), 3)

    for dec in decorations:
        if not dec.get("blocks_content", True):
            continue
        b = dec["bbox"]
        zone = dec["zone"]
        if zone == "top_band_or_logo" and b["y"] + b["h"] < slide_h_in * 0.30:
            top = max(top, round(b["y"] + b["h"] + 0.12, 3))
        elif zone == "bottom_band_or_footer" and b["y"] > slide_h_in * 0.72:
            bottom = min(bottom, round(b["y"] - 0.10, 3))
        elif zone == "left_margin_bar" and b["x"] + b["w"] < slide_w_in * 0.25:
            left = max(left, round(b["x"] + b["w"] + 0.15, 3))
        elif zone == "right_margin_bar" and b["x"] > slide_w_in * 0.75:
            right = min(right, round(b["x"] - 0.15, 3))

    if placeholders:
        for ph in placeholders:
            ph_type = str(ph.get("type", ""))
            if any(k in ph_type for k in ("FOOTER", "DATE", "SLIDE_NUMBER")):
                py = float(ph.get("y", slide_h_in))
                if py > slide_h_in * 0.78:
                    bottom = min(bottom, round(py - 0.08, 3))

    # Guarantee valid positive dimensions even on unusual masters
    if right - left < slide_w_in * 0.45:
        left = round(slide_w_in * 0.06, 3)
        right = round(slide_w_in * 0.94, 3)
    if bottom - top < slide_h_in * 0.40:
        top = round(slide_h_in * 0.10, 3)
        bottom = round(slide_h_in * 0.90, 3)

    return {
        "x": left,
        "y": top,
        "w": round(right - left, 3),
        "h": round(bottom - top, 3),
        "right": right,
        "bottom": bottom,
    }


def set_run_dual_font(
    run,
    latin_font: Optional[str] = None,
    ea_font: Optional[str] = None,
    cs_font: Optional[str] = None,
) -> None:
    """Explicitly configure a:latin, a:ea, and a:cs on a run's <a:rPr> without disturbing inheritance."""
    if latin_font is None and ea_font is None and cs_font is None:
        return
    rPr = run._r.get_or_add_rPr()
    if latin_font:
        run.font.name = latin_font
        latin_el = rPr.find(qn("a:latin"))
        if latin_el is None:
            latin_el = etree.SubElement(rPr, qn("a:latin"))
        latin_el.set("typeface", latin_font)
    if ea_font:
        ea_el = rPr.find(qn("a:ea"))
        if ea_el is None:
            ea_el = etree.SubElement(rPr, qn("a:ea"))
        ea_el.set("typeface", ea_font)
    if cs_font:
        cs_el = rPr.find(qn("a:cs"))
        if cs_el is None:
            cs_el = etree.SubElement(rPr, qn("a:cs"))
        cs_el.set("typeface", cs_font)


def strip_markdown_markers(text: str, strip_bullet_prefix: bool = True) -> str:
    """Clean leading bullet markers and raw markdown tokens into plain readable text."""
    s = str(text or "").strip()
    if strip_bullet_prefix:
        s = LEADING_BULLET_RE.sub("", s)
    s = re.sub(r"^\s{0,3}#{1,6}\s+", "", s)
    return s


def add_formatted_paragraph_runs(
    paragraph,
    text: str,
    *,
    font_size_pt: Optional[float] = None,
    latin_font: Optional[str] = None,
    ea_font: Optional[str] = None,
    color_rgb: Optional[Tuple[int, int, int]] = None,
    base_bold: bool = False,
    base_italic: bool = False,
    strip_bullet_prefix: bool = True,
) -> None:
    """Parse **bold** and *italic* inline spans into native pptx runs with dual-font support."""
    cleaned = strip_markdown_markers(text, strip_bullet_prefix=strip_bullet_prefix)
    paragraph.text = ""
    tokens = INLINE_MD_RE.split(cleaned) if cleaned else [""]
    for token in tokens:
        if not token:
            continue
        is_bold = base_bold
        is_italic = base_italic
        content = token
        if token.startswith("**") and token.endswith("**") and len(token) > 4:
            content = token[2:-2]
            is_bold = True
        elif token.startswith("*") and token.endswith("*") and len(token) > 2:
            content = token[1:-1]
            is_italic = True
        run = paragraph.add_run()
        run.text = content
        if is_bold:
            run.font.bold = True
        if is_italic:
            run.font.italic = True
        if font_size_pt is not None:
            run.font.size = Pt(float(font_size_pt))
        if color_rgb is not None:
            run.font.color.rgb = RGBColor(*color_rgb)
        set_run_dual_font(run, latin_font=latin_font, ea_font=ea_font)


def detect_system_fonts() -> Dict[str, Any]:
    """Inspect locally installed font families using fc-list when available."""
    fc = shutil.which("fc-list")
    if not fc:
        return {"available": False, "families": [], "cjk_families": []}
    try:
        proc = subprocess.run(
            [fc, ":", "family"],
            capture_output=True,
            text=True,
            timeout=15,
        )
        families_set = set()
        for line in proc.stdout.splitlines():
            for part in line.split(","):
                name = part.strip()
                if name:
                    families_set.add(name)
        families = sorted(families_set, key=lambda s: s.lower())
        cjk_keywords = ("cjk", "han", "pingfang", "yahei", "simhei", "simsun", "heiti", "song", "kai", "noto sans sc", "noto serif sc", "wenquanyi", "hiragino")
        cjk_families = [f for f in families if any(k in f.lower() for k in cjk_keywords)]
        return {"available": True, "families": families, "cjk_families": cjk_families}
    except Exception as exc:
        return {"available": False, "error": str(exc), "families": [], "cjk_families": []}


def resolve_font_fallback(
    requested_font: Optional[str],
    system_fonts: Dict[str, Any],
    is_cjk: bool = False,
) -> Dict[str, Any]:
    """Check if requested font is installed and pick a deterministic fallback if missing."""
    families = system_fonts.get("families", [])
    lower_map = {f.lower(): f for f in families}
    if not system_fonts.get("available"):
        return {
            "requested": requested_font,
            "installed": None,
            "resolved": requested_font or ("Noto Sans CJK SC" if is_cjk else "Calibri"),
            "fallback_applied": False,
            "reason": "fc-list unavailable; preserving requested font name",
        }

    if requested_font and requested_font.lower() in lower_map:
        return {
            "requested": requested_font,
            "installed": True,
            "resolved": lower_map[requested_font.lower()],
            "fallback_applied": False,
            "reason": "exact match installed",
        }

    candidates = DEFAULT_CJK_FALLBACKS if is_cjk else DEFAULT_LATIN_FALLBACKS
    for cand in candidates:
        if cand.lower() in lower_map:
            return {
                "requested": requested_font,
                "installed": False if requested_font else None,
                "resolved": lower_map[cand.lower()],
                "fallback_applied": bool(requested_font),
                "reason": f"fallback to installed font '{lower_map[cand.lower()]}'",
            }

    if is_cjk and system_fonts.get("cjk_families"):
        chosen = system_fonts["cjk_families"][0]
        return {
            "requested": requested_font,
            "installed": False if requested_font else None,
            "resolved": chosen,
            "fallback_applied": bool(requested_font),
            "reason": f"fallback to available CJK font '{chosen}'",
        }

    return {
        "requested": requested_font,
        "installed": False if requested_font else None,
        "resolved": requested_font or ("Noto Sans CJK SC" if is_cjk else "Liberation Sans"),
        "fallback_applied": False,
        "reason": "no matching fallback found on host",
    }
