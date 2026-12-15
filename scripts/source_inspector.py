#!/usr/bin/env python3
"""Input, multi-master PPTX template, starting deck, and PDF source inspector."""
from __future__ import annotations

import io
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from PIL import Image, ImageChops
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER

from ooxml_utils import (
    compute_safe_zone,
    detect_background_rgb,
    detect_system_fonts,
    emu_to_in,
    extract_fixed_decorations,
    find_master_and_layout_indices,
    iter_all_layouts,
    load_json,
    now_iso,
    parse_theme_xml,
    resolve_font_fallback,
    rgb_to_hex,
    save_json,
    sha256_file,
    shape_bbox_in,
)

ROLE_NAME_KEYWORDS: Dict[str, Tuple[str, ...]] = {
    "cover": ("title slide", "cover", "封面", "首页", "opening", "front"),
    "divider": ("section", "divider", "chapter", "过渡", "章节", "part"),
    "agenda": ("agenda", "outline", "toc", "contents", "目录", "提纲", "导航"),
    "two_column": ("two content", "two column", "2 content", "dual", "双栏", "两栏"),
    "comparison": ("comparison", "compare", "contrast", "对比", "比较"),
    "figure_right": ("picture with caption", "content with caption", "figure", "图", "图文"),
    "figure_left": ("picture", "image", "左图", "图左"),
    "table": ("table", "data", "表格", "数据"),
    "conclusion": ("conclusion", "summary", "closing", "thanks", "thank you", "总结", "致谢", "结论", "q&a"),
    "references": ("reference", "citation", "文献", "参考"),
    "blank": ("blank", "空白"),
    "content": ("title and content", "title & content", "content", "正文", "内容", "bullets"),
}


def _aspect_label(w_in: float, h_in: float) -> str:
    ratio = w_in / max(h_in, 1e-6)
    if abs(ratio - 16.0 / 9.0) < 0.08:
        return "16:9"
    if abs(ratio - 16.0 / 10.0) < 0.08:
        return "16:10"
    if abs(ratio - 4.0 / 3.0) < 0.08:
        return "4:3"
    return f"{ratio:.2f}:1"


def _slide_title_text(slide) -> str:
    if slide.shapes.title is not None:
        return (slide.shapes.title.text or "").strip()
    for shape in slide.shapes:
        if getattr(shape, "has_text_frame", False):
            txt = (shape.text or "").strip()
            if txt:
                return txt.splitlines()[0].strip()
    return ""


def _placeholder_type_name(ph) -> str:
    try:
        return str(ph.placeholder_format.type)
    except Exception:
        return "UNKNOWN"


def _score_layout_for_role(role: str, layout_entry: Dict[str, Any]) -> float:
    name_l = (layout_entry.get("name") or "").lower()
    phs = layout_entry.get("placeholders", [])
    ph_types = [str(p.get("type", "")) for p in phs]
    non_meta_phs = [
        p for p in phs
        if not any(m in str(p.get("type", "")) for m in ("FOOTER", "DATE", "SLIDE_NUMBER", "HEADER"))
    ]
    has_title = any("TITLE" in t or "CENTER_TITLE" in t for t in ph_types)
    body_count = sum(1 for t in ph_types if any(k in t for k in ("BODY", "OBJECT", "PICTURE", "TABLE", "CHART")))
    pic_count = sum(1 for t in ph_types if "PICTURE" in t)
    sub_count = sum(1 for t in ph_types if "SUBTITLE" in t)

    score = 0.0
    for kw in ROLE_NAME_KEYWORDS.get(role, ()):
        if kw in name_l:
            score += 4.0

    if role == "cover":
        if any("CENTER_TITLE" in t for t in ph_types):
            score += 3.5
        if sub_count >= 1:
            score += 3.0
        if has_title and body_count == 0:
            score += 1.5
    elif role == "divider":
        if any("TITLE" in t for t in ph_types) and body_count <= 1 and len(non_meta_phs) <= 2:
            score += 2.5
    elif role == "blank":
        if len(non_meta_phs) == 0:
            score += 6.0
        else:
            score -= len(non_meta_phs) * 1.5
    elif role in ("two_column", "comparison"):
        if body_count >= 2:
            score += 4.5
        elif body_count == 1:
            score += 0.5
        if role == "comparison" and len(non_meta_phs) >= 4:
            score += 2.0
    elif role in ("figure_right", "figure_left", "table"):
        if pic_count >= 1 and role != "table":
            score += 3.5
        if body_count >= 2:
            score += 2.0
        elif body_count == 1 and has_title:
            score += 1.5
    elif role in ("content", "agenda", "conclusion", "references"):
        if has_title and body_count == 1:
            score += 3.5
        elif has_title and body_count >= 1:
            score += 2.5
        if role == "conclusion" and sub_count >= 1 and body_count == 0:
            score += 1.0

    # Prefer master 0 gently on tie so default master is stable unless another master matches specifically
    if layout_entry.get("master_index", 0) == 0:
        score += 0.15
    return round(score, 3)


def recommend_role_map(layouts: List[Dict[str, Any]]) -> Dict[str, Dict[str, Any]]:
    """Recommend best (master_index, local_layout_idx, global_index) for every academic role."""
    roles = (
        "cover", "divider", "agenda", "content", "two_column",
        "figure_right", "figure_left", "table", "comparison",
        "conclusion", "references", "blank",
    )
    mapping: Dict[str, Dict[str, Any]] = {}
    if not layouts:
        return mapping
    for role in roles:
        ranked = sorted(
            layouts,
            key=lambda lay: (_score_layout_for_role(role, lay), -lay["global_index"]),
            reverse=True,
        )
        best = ranked[0]
        mapping[role] = {
            "global_index": best["global_index"],
            "master_index": best["master_index"],
            "local_layout_index": best["local_index"],
            "layout_name": best["name"],
            "score": _score_layout_for_role(role, best),
        }
    return mapping


def inspect_template(template_path: str | Path) -> Dict[str, Any]:
    """Deeply inspect a PPTX template across ALL masters, themes, layouts, placeholders, and fonts."""
    tpath = Path(template_path)
    prs = Presentation(str(tpath))
    slide_w = emu_to_in(prs.slide_width)
    slide_h = emu_to_in(prs.slide_height)
    sys_fonts = detect_system_fonts()

    masters_info: List[Dict[str, Any]] = []
    layouts_info: List[Dict[str, Any]] = []
    referenced_fonts: List[str] = []

    for m_idx, master in enumerate(prs.slide_masters):
        theme = parse_theme_xml(master)
        for fk, fv in theme.get("fonts", {}).items():
            if fv and fv not in referenced_fonts:
                referenced_fonts.append(fv)
        master_bg = rgb_to_hex(detect_background_rgb(master, master=master, theme_colors=theme.get("colors")))
        master_decor = extract_fixed_decorations(master, None, slide_w, slide_h)
        masters_info.append({
            "master_index": m_idx,
            "name": getattr(master, "name", f"Master {m_idx}"),
            "layout_count": len(master.slide_layouts),
            "background_hex": master_bg,
            "theme": theme,
            "fixed_decorations": master_decor,
        })

    for g_idx, m_idx, l_idx, master, layout in iter_all_layouts(prs):
        theme = masters_info[m_idx]["theme"]
        t_colors = theme.get("colors", {})
        layout_bg = rgb_to_hex(detect_background_rgb(layout, master=master, theme_colors=t_colors))
        placeholders: List[Dict[str, Any]] = []
        for shape in layout.placeholders:
            bbox = shape_bbox_in(shape)
            ph_type = _placeholder_type_name(shape)
            placeholders.append({
                "idx": shape.placeholder_format.idx,
                "type": ph_type,
                "name": shape.name,
                **bbox,
            })
        decorations = extract_fixed_decorations(master, layout, slide_w, slide_h)
        safe_zone = compute_safe_zone(slide_w, slide_h, decorations, placeholders)
        layouts_info.append({
            "global_index": g_idx,
            "master_index": m_idx,
            "local_index": l_idx,
            "name": layout.name,
            "background_hex": layout_bg,
            "placeholders": placeholders,
            "fixed_decorations": decorations,
            "safe_zone": safe_zone,
        })

    font_audit: Dict[str, Any] = {}
    for fname in referenced_fonts:
        is_cjk = any(k in fname.lower() for k in ("cjk", "han", "pingfang", "yahei", "sim", "song", "hei", "kai", "sc", "tc"))
        font_audit[fname] = resolve_font_fallback(fname, sys_fonts, is_cjk=is_cjk)

    existing_slides: List[Dict[str, Any]] = []
    for s_idx, slide in enumerate(prs.slides):
        g_idx, m_idx, l_idx = find_master_and_layout_indices(prs, slide.slide_layout)
        existing_slides.append({
            "index": s_idx,
            "title": _slide_title_text(slide),
            "layout_name": slide.slide_layout.name,
            "global_layout_index": g_idx,
            "master_index": m_idx,
            "local_layout_index": l_idx,
            "shape_count": len(slide.shapes),
        })

    return {
        "file": str(tpath),
        "sha256": sha256_file(tpath),
        "slide_width_inches": slide_w,
        "slide_height_inches": slide_h,
        "aspect_ratio": _aspect_label(slide_w, slide_h),
        "master_count": len(prs.slide_masters),
        "total_layout_count": len(layouts_info),
        "masters": masters_info,
        "layouts": layouts_info,
        "recommended_role_map": recommend_role_map(layouts_info),
        "system_fonts": {
            "fc_list_available": sys_fonts.get("available", False),
            "installed_cjk_count": len(sys_fonts.get("cjk_families", [])),
            "sample_cjk_fonts": sys_fonts.get("cjk_families", [])[:12],
            "theme_font_audit": font_audit,
        },
        "existing_slide_count": len(prs.slides),
        "existing_slides": existing_slides,
        "inspected_at": now_iso(),
    }


def _infer_slide_role(index: int, total: int, title: str, bullets: List[Dict[str, Any]], images: List[Dict[str, Any]], tables: List[Dict[str, Any]], layout_name: str) -> str:
    lname = (layout_name or "").lower()
    t_low = (title or "").lower()
    if index == 0 or "title slide" in lname or "cover" in lname or "封面" in lname:
        return "cover"
    if any(k in t_low for k in ("thank", "conclusion", "summary", "takeaway", "展望", "总结", "致谢", "结论")) and index >= max(1, total - 2):
        return "conclusion"
    if any(k in t_low for k in ("reference", "参考文献", "citation")):
        return "references"
    if any(k in t_low for k in ("agenda", "outline", "目录", "提纲")):
        return "agenda"
    if "section" in lname or "divider" in lname or (not bullets and not images and not tables and title):
        return "divider"
    if tables:
        return "table"
    if images and bullets:
        return "figure_right"
    if images and not bullets:
        return "figure_right"
    if "two" in lname or "comparison" in lname:
        return "two_column"
    return "content"


def inspect_starting_deck(
    deck_path: str | Path,
    media_out_dir: Optional[str | Path] = None,
) -> Dict[str, Any]:
    """Extract all content, tables, embedded images, speaker notes, and structure from an existing PPTX."""
    dpath = Path(deck_path)
    prs = Presentation(str(dpath))
    slide_w = emu_to_in(prs.slide_width)
    slide_h = emu_to_in(prs.slide_height)

    media_dir = Path(media_out_dir) if media_out_dir else None
    if media_dir is not None:
        media_dir.mkdir(parents=True, exist_ok=True)

    slides_data: List[Dict[str, Any]] = []
    explicit_fonts: set[str] = set()
    total = len(prs.slides)

    for s_idx, slide in enumerate(prs.slides):
        g_idx, m_idx, l_idx = find_master_and_layout_indices(prs, slide.slide_layout)
        title = _slide_title_text(slide)
        subtitle = ""
        bullets: List[Dict[str, Any]] = []
        tables: List[Dict[str, Any]] = []
        images: List[Dict[str, Any]] = []
        other_texts: List[Dict[str, Any]] = []

        title_shape = slide.shapes.title
        for sh_idx, shape in enumerate(slide.shapes):
            bbox = shape_bbox_in(shape)
            is_ph = getattr(shape, "is_placeholder", False)
            ph_type = _placeholder_type_name(shape) if is_ph else None

            if shape == title_shape:
                if getattr(shape, "has_text_frame", False):
                    for p in shape.text_frame.paragraphs:
                        for r in p.runs:
                            if r.font.name:
                                explicit_fonts.add(r.font.name)
                continue

            if getattr(shape, "has_table", False):
                tbl = shape.table
                rows_txt = [[(cell.text or "").strip() for cell in row.cells] for row in tbl.rows]
                headers = rows_txt[0] if rows_txt else []
                body_rows = rows_txt[1:] if len(rows_txt) > 1 else []
                tables.append({
                    "shape_name": shape.name,
                    "bbox": bbox,
                    "headers": headers,
                    "rows": body_rows,
                })
                continue

            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                img_ext = getattr(shape.image, "ext", "png") or "png"
                img_blob = shape.image.blob
                px_w, px_h = 0, 0
                try:
                    with Image.open(io.BytesIO(img_blob)) as im:
                        px_w, px_h = im.size
                except Exception:
                    pass
                saved_path = None
                if media_dir is not None:
                    fname = f"slide-{s_idx + 1:02d}-img-{len(images) + 1:02d}.{img_ext}"
                    out_file = media_dir / fname
                    out_file.write_bytes(img_blob)
                    saved_path = str(out_file)
                images.append({
                    "shape_name": shape.name,
                    "bbox": bbox,
                    "px_width": px_w,
                    "px_height": px_h,
                    "aspect_ratio": round(px_w / max(px_h, 1), 4) if px_h else None,
                    "extracted_path": saved_path,
                })
                continue

            if getattr(shape, "has_text_frame", False):
                paras = []
                for p in shape.text_frame.paragraphs:
                    txt = (p.text or "").strip()
                    for r in p.runs:
                        if r.font.name:
                            explicit_fonts.add(r.font.name)
                    if txt:
                        paras.append({"text": txt, "level": int(getattr(p, "level", 0) or 0)})
                if not paras:
                    continue
                if ph_type and "SUBTITLE" in ph_type and not subtitle:
                    subtitle = "\n".join(p["text"] for p in paras)
                elif ph_type and any(k in ph_type for k in ("SLIDE_NUMBER", "FOOTER", "DATE")):
                    continue
                elif len(paras) == 1 and len(paras[0]["text"]) <= 12 and paras[0]["text"].isdigit() and bbox["y"] > slide_h * 0.82:
                    continue
                elif not bullets and not (ph_type is None and bbox["y"] > slide_h * 0.86):
                    bullets.extend(paras)
                else:
                    other_texts.append({"shape_name": shape.name, "bbox": bbox, "paragraphs": paras})

        notes_text = ""
        try:
            if slide.has_notes_slide:
                notes_text = (slide.notes_slide.notes_text_frame.text or "").strip()
        except Exception:
            pass

        inferred_role = _infer_slide_role(
            s_idx, total, title, bullets, images, tables, slide.slide_layout.name
        )
        slides_data.append({
            "index": s_idx,
            "inferred_role": inferred_role,
            "layout_name": slide.slide_layout.name,
            "global_layout_index": g_idx,
            "master_index": m_idx,
            "local_layout_index": l_idx,
            "title": title,
            "subtitle": subtitle,
            "bullets": bullets,
            "other_texts": other_texts,
            "tables": tables,
            "images": images,
            "notes": notes_text,
            "shape_count": len(slide.shapes),
        })

    return {
        "file": str(dpath),
        "sha256": sha256_file(dpath),
        "slide_width_inches": slide_w,
        "slide_height_inches": slide_h,
        "aspect_ratio": _aspect_label(slide_w, slide_h),
        "slide_count": total,
        "master_count": len(prs.slide_masters),
        "explicit_fonts": sorted(explicit_fonts),
        "slides": slides_data,
        "inspected_at": now_iso(),
    }


def _auto_trim_image(im: Image.Image, pad_px: int = 12) -> Image.Image:
    """Trim uniform border whitespace around cropped PDF figure."""
    rgb = im.convert("RGB")
    bg = Image.new("RGB", rgb.size, rgb.getpixel((0, 0)))
    diff = ImageChops.difference(rgb, bg)
    bbox = diff.getbbox()
    if not bbox:
        return im
    x0 = max(0, bbox[0] - pad_px)
    y0 = max(0, bbox[1] - pad_px)
    x1 = min(im.width, bbox[2] + pad_px)
    y1 = min(im.height, bbox[3] + pad_px)
    return im.crop((x0, y0, x1, y1))


def inspect_pdf(
    pdf_path: str | Path,
    work_dir: str | Path,
    *,
    render_pages: bool = True,
    extract_images: bool = True,
    max_render_pages: int = 15,
    render_dpi: int = 150,
) -> Dict[str, Any]:
    """Extract per-page text, page PNG previews, and embedded raster figures from a PDF."""
    ppath = Path(pdf_path)
    wdir = Path(work_dir)
    text_dir = wdir / "source_text"
    pages_dir = wdir / "source_pages"
    img_dir = wdir / "source_images"
    text_dir.mkdir(parents=True, exist_ok=True)
    if render_pages:
        pages_dir.mkdir(parents=True, exist_ok=True)
    if extract_images:
        img_dir.mkdir(parents=True, exist_ok=True)

    stem = re.sub(r"[^A-Za-z0-9_.-]+", "_", ppath.stem)
    report: Dict[str, Any] = {
        "file": str(ppath),
        "sha256": sha256_file(ppath),
        "page_count": 0,
        "pages": [],
        "extracted_images": [],
        "figure_mentions": [],
        "table_mentions": [],
        "extractor": None,
    }

    try:
        try:
            import pymupdf as fitz  # type: ignore
        except ImportError:
            import fitz  # type: ignore

        doc = fitz.open(str(ppath))
        report["extractor"] = "pymupdf"
        report["page_count"] = len(doc)
        seen_xrefs = set()

        for p_idx, page in enumerate(doc):
            p_num = p_idx + 1
            text = page.get_text("text") or ""
            txt_file = text_dir / f"{stem}_p{p_num:02d}.txt"
            txt_file.write_text(text, encoding="utf-8")

            for m in re.finditer(r"(?:Figure|Fig\.?|图)\s*\d+[^\n]{0,120}", text, re.IGNORECASE):
                report["figure_mentions"].append({"page": p_num, "snippet": m.group(0).strip()})
            for m in re.finditer(r"(?:Table|表)\s*\d+[^\n]{0,120}", text, re.IGNORECASE):
                report["table_mentions"].append({"page": p_num, "snippet": m.group(0).strip()})

            page_png = None
            if render_pages and p_num <= max_render_pages:
                zoom = render_dpi / 72.0
                pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
                out_png = pages_dir / f"{stem}_p{p_num:02d}.png"
                pix.save(str(out_png))
                page_png = str(out_png)

            if extract_images:
                for img_idx, img_info in enumerate(page.get_images(full=True)):
                    xref = img_info[0]
                    if xref in seen_xrefs:
                        continue
                    seen_xrefs.add(xref)
                    try:
                        base_img = doc.extract_image(xref)
                        w, h = int(base_img.get("width", 0)), int(base_img.get("height", 0))
                        if w < 64 or h < 64:
                            continue
                        ext = base_img.get("ext", "png")
                        out_img = img_dir / f"{stem}_p{p_num:02d}_xref{xref}.{ext}"
                        out_img.write_bytes(base_img["image"])
                        report["extracted_images"].append({
                            "page": p_num,
                            "xref": xref,
                            "path": str(out_img),
                            "px_width": w,
                            "px_height": h,
                            "aspect_ratio": round(w / max(h, 1), 4),
                        })
                    except Exception:
                        continue

            report["pages"].append({
                "page": p_num,
                "width_pt": round(page.rect.width, 2),
                "height_pt": round(page.rect.height, 2),
                "char_count": len(text),
                "text_path": str(txt_file),
                "page_png": page_png,
            })
        return report
    except ImportError:
        pass

    # Fallback: pypdf text-only
    from pypdf import PdfReader

    reader = PdfReader(str(ppath))
    report["extractor"] = "pypdf_text_only"
    report["page_count"] = len(reader.pages)
    for p_idx, page in enumerate(reader.pages):
        p_num = p_idx + 1
        text = page.extract_text() or ""
        txt_file = text_dir / f"{stem}_p{p_num:02d}.txt"
        txt_file.write_text(text, encoding="utf-8")
        report["pages"].append({
            "page": p_num,
            "char_count": len(text),
            "text_path": str(txt_file),
            "page_png": None,
        })
    return report


def crop_pdf_figure(
    pdf_path: str | Path,
    page_1based: int,
    bbox: Tuple[float, float, float, float],
    out_path: str | Path,
    *,
    normalized: bool = True,
    dpi: int = 250,
    auto_trim: bool = True,
) -> Dict[str, Any]:
    """Render a vector/raster figure region from a PDF page to a crisp PNG."""
    try:
        import pymupdf as fitz  # type: ignore
    except ImportError:
        import fitz  # type: ignore

    doc = fitz.open(str(pdf_path))
    if page_1based < 1 or page_1based > len(doc):
        raise IndexError(f"Page {page_1based} out of range 1..{len(doc)}")
    page = doc[page_1based - 1]
    pr = page.rect
    x0, y0, x1, y1 = map(float, bbox)
    if normalized:
        clip = fitz.Rect(pr.width * x0, pr.height * y0, pr.width * x1, pr.height * y1)
    else:
        clip = fitz.Rect(x0, y0, x1, y1)
    zoom = dpi / 72.0
    pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), clip=clip, alpha=False)
    im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
    if auto_trim:
        im = _auto_trim_image(im)
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    im.save(str(out), format="PNG")
    return {
        "pdf": str(pdf_path),
        "page": page_1based,
        "bbox": list(bbox),
        "normalized": normalized,
        "out_path": str(out),
        "px_width": im.width,
        "px_height": im.height,
        "aspect_ratio": round(im.width / max(im.height, 1), 4),
    }


def _classify_pptx_role(pptx_path: Path, report: Dict[str, Any]) -> str:
    name_l = pptx_path.name.lower()
    if any(k in name_l for k in ("template", "master", "theme", "模板", "母版")):
        return "candidate_template"
    if any(k in name_l for k in ("source", "draft", "deck", "start", "input", "slides", "原稿", "汇报")):
        return "candidate_starting_deck"
    # Heuristic: templates typically have <= 3 sample slides and >= 4 layouts
    if report.get("existing_slide_count", 0) <= 3 and report.get("total_layout_count", 0) >= 4:
        return "candidate_template"
    return "candidate_starting_deck"


def inventory_workspace(input_dir: str | Path, work_dir: str | Path) -> Dict[str, Any]:
    """Scan /input for case.json, task.md, PPTX templates/decks, PDFs, images, and tables."""
    idir = Path(input_dir)
    wdir = Path(work_dir)
    wdir.mkdir(parents=True, exist_ok=True)

    inv: Dict[str, Any] = {
        "input_dir": str(idir),
        "case_json": None,
        "case_id": None,
        "task_md": None,
        "resources_yaml": None,
        "pptx_files": [],
        "pdf_files": [],
        "image_files": [],
        "data_files": [],
        "other_files": [],
        "inventoried_at": now_iso(),
    }

    case_path = idir / "case.json"
    if case_path.is_file():
        case_data = load_json(case_path)
        inv["case_json"] = str(case_path)
        inv["case_id"] = case_data.get("case_id", case_data.get("id"))
        inv["case_keys"] = sorted(case_data.keys())

    task_path = idir / "task.md"
    if task_path.is_file():
        inv["task_md"] = str(task_path)

    res_yaml = idir / "environment" / "resources.yaml"
    if res_yaml.is_file():
        inv["resources_yaml"] = str(res_yaml)

    pptx_inspect_dir = wdir / "inspected_pptx"
    media_extract_dir = wdir / "extracted_deck_media"

    for p in sorted(idir.rglob("*")):
        if not p.is_file():
            continue
        rel = str(p.relative_to(idir))
        if rel in {"case.json", "task.md", "environment/resources.yaml"}:
            continue
        ext = p.suffix.lower()
        if ext in {".pptx", ".potx"}:
            tpl_report = inspect_template(p)
            role_guess = _classify_pptx_role(p, tpl_report)
            stem = re.sub(r"[^A-Za-z0-9_.-]+", "_", p.stem)
            tpl_out = pptx_inspect_dir / f"{stem}_template.json"
            save_json(tpl_out, tpl_report)
            entry: Dict[str, Any] = {
                "path": str(p),
                "relative_path": rel,
                "role_guess": role_guess,
                "master_count": tpl_report["master_count"],
                "total_layout_count": tpl_report["total_layout_count"],
                "existing_slide_count": tpl_report["existing_slide_count"],
                "aspect_ratio": tpl_report["aspect_ratio"],
                "template_report": str(tpl_out),
            }
            if tpl_report["existing_slide_count"] > 0:
                deck_rep = inspect_starting_deck(p, media_extract_dir / stem)
                deck_out = pptx_inspect_dir / f"{stem}_deck.json"
                save_json(deck_out, deck_rep)
                entry["deck_report"] = str(deck_out)
            inv["pptx_files"].append(entry)
        elif ext == ".pdf":
            pdf_rep = inspect_pdf(p, wdir, render_pages=True, extract_images=True)
            stem = re.sub(r"[^A-Za-z0-9_.-]+", "_", p.stem)
            pdf_out = wdir / "inspected_pdf" / f"{stem}_pdf.json"
            save_json(pdf_out, pdf_rep)
            inv["pdf_files"].append({
                "path": str(p),
                "relative_path": rel,
                "page_count": pdf_rep["page_count"],
                "extracted_image_count": len(pdf_rep["extracted_images"]),
                "pdf_report": str(pdf_out),
            })
        elif ext in {".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp", ".svg"}:
            meta: Dict[str, Any] = {"path": str(p), "relative_path": rel, "ext": ext}
            if ext != ".svg":
                try:
                    with Image.open(p) as im:
                        meta["px_width"] = im.width
                        meta["px_height"] = im.height
                        meta["aspect_ratio"] = round(im.width / max(im.height, 1), 4)
                except Exception:
                    pass
            inv["image_files"].append(meta)
        elif ext in {".csv", ".tsv", ".json", ".xlsx", ".md", ".txt"}:
            inv["data_files"].append({"path": str(p), "relative_path": rel, "bytes": p.stat().st_size})
        else:
            inv["other_files"].append({"path": str(p), "relative_path": rel, "bytes": p.stat().st_size})

    save_json(wdir / "input-inventory.json", inv)
    return inv
