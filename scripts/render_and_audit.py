#!/usr/bin/env python3
"""Sandboxed LibreOffice PDF/PNG renderer, contact-sheet generator, and 6-gate verifier."""
from __future__ import annotations

import io
import math
import os
import re
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from layout_engine import estimate_text_fit
from ooxml_utils import (
    PLACEHOLDER_LEAK_RE,
    RAW_MD_LEAK_RE,
    boxes_intersect,
    detect_background_rgb,
    emu_to_in,
    extract_fixed_decorations,
    find_master_and_layout_indices,
    intersection_area,
    now_iso,
    parse_theme_xml,
    safe_resolve_path,
    save_json,
    shape_bbox_in,
    wcag_contrast_ratio,
)

# Shapes ignored in pairwise overlap checks (decorative backdrops or tiny metadata)
IGNORE_OVERLAP_NAMES = {"BatchFooterText", "BatchSlideNumber"}


def _import_fitz():
    try:
        import pymupdf as fitz  # type: ignore
        return fitz
    except ImportError:
        try:
            import fitz  # type: ignore
            return fitz
        except ImportError:
            return None


def _build_contact_sheet(
    png_entries: List[Dict[str, Any]],
    slide_labels: List[str],
    out_path: Path,
) -> Optional[str]:
    if not png_entries:
        return None
    cols = 3 if len(png_entries) > 2 else max(1, len(png_entries))
    rows = int(math.ceil(len(png_entries) / cols))
    thumb_w, thumb_h = 480, 270
    label_h = 28
    pad = 16
    sheet_w = cols * thumb_w + (cols + 1) * pad
    sheet_h = rows * (thumb_h + label_h) + (rows + 1) * pad
    canvas = Image.new("RGB", (sheet_w, sheet_h), (244, 246, 250))
    draw = ImageDraw.Draw(canvas)

    for idx, entry in enumerate(png_entries):
        r = idx // cols
        c = idx % cols
        x0 = pad + c * (thumb_w + pad)
        y0 = pad + r * (thumb_h + label_h + pad)
        label = slide_labels[idx] if idx < len(slide_labels) else f"Slide {idx + 1}"
        draw.text((x0 + 2, y0 + 4), label[:58], fill=(30, 38, 52))
        try:
            with Image.open(entry["path"]) as im:
                im_rgb = im.convert("RGB")
                im_rgb.thumbnail((thumb_w, thumb_h), Image.Resampling.LANCZOS)
                paste_x = x0 + (thumb_w - im_rgb.width) // 2
                paste_y = y0 + label_h + (thumb_h - im_rgb.height) // 2
                draw.rectangle(
                    [x0 - 1, y0 + label_h - 1, x0 + thumb_w + 1, y0 + label_h + thumb_h + 1],
                    outline=(200, 208, 220), width=1,
                )
                canvas.paste(im_rgb, (paste_x, paste_y))
        except Exception:
            draw.rectangle([x0, y0 + label_h, x0 + thumb_w, y0 + label_h + thumb_h], outline=(200, 60, 60))

    out_path.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(str(out_path), format="PNG")
    return str(out_path)


def inspect_pdf_render(
    pdf_path: Path,
    deck_path: Path,
    rendered_dir: Path,
) -> Dict[str, Any]:
    """Render PDF pages to PNG, build contact sheet, and check page count & font embedding."""
    rendered_dir.mkdir(parents=True, exist_ok=True)
    prs = Presentation(str(deck_path))
    slide_count = len(prs.slides)
    slide_labels = [f"#{i + 1} [{s.slide_layout.name}]" for i, s in enumerate(prs.slides)]

    report: Dict[str, Any] = {
        "status": "completed",
        "pdf": {"path": str(pdf_path), "bytes": pdf_path.stat().st_size},
        "pptx_slide_count": slide_count,
        "pdf_page_count": 0,
        "page_texts": [],
        "embedded_fonts": [],
        "png_previews": [],
        "contact_sheet": None,
        "errors": [],
        "warnings": [],
    }

    fitz = _import_fitz()
    if fitz is not None:
        doc = fitz.open(str(pdf_path))
        report["pdf_page_count"] = len(doc)
        fonts_set: Set[str] = set()
        for idx, page in enumerate(doc):
            txt = (page.get_text("text") or "").strip()
            report["page_texts"].append({"page": idx + 1, "char_count": len(txt), "text_preview": txt[:120]})
            for f_tuple in page.get_fonts(full=True):
                if len(f_tuple) >= 4 and f_tuple[3]:
                    fname = str(f_tuple[3])
                    # Strip subset prefix like ABCDEF+FontName
                    if "+" in fname:
                        fname = fname.split("+", 1)[1]
                    fonts_set.add(fname)
            target_png = rendered_dir / f"slide-{idx + 1:02d}.png"
            pix = page.get_pixmap(matrix=fitz.Matrix(1.5, 1.5), alpha=False)
            pix.save(str(target_png))
            # Check non-blank rendering
            im = Image.open(target_png).convert("RGB")
            extrema = im.getextrema()
            is_flat = all(lo == hi for lo, hi in extrema)
            if is_flat:
                report["warnings"].append(f"rendered slide-{idx + 1:02d}.png appears completely blank/solid")
            report["png_previews"].append({
                "slide": idx + 1,
                "path": str(target_png),
                "bytes": target_png.stat().st_size,
                "blank_uniform": is_flat,
            })
        report["embedded_fonts"] = sorted(fonts_set)
    else:
        pdftoppm = shutil.which("pdftoppm")
        if pdftoppm:
            prefix = rendered_dir / "slide"
            subprocess.run(
                [pdftoppm, "-png", "-r", "150", str(pdf_path), str(prefix)],
                check=True, timeout=120,
            )
            pngs = sorted(rendered_dir.glob("slide-*.png"))
            report["pdf_page_count"] = len(pngs)
            for idx, p in enumerate(pngs):
                report["png_previews"].append({"slide": idx + 1, "path": str(p), "bytes": p.stat().st_size})
        else:
            report["status"] = "partial"
            report["errors"].append("Neither PyMuPDF (fitz) nor pdftoppm available to render PDF previews")

    if report["pdf_page_count"] and report["pdf_page_count"] != slide_count:
        report["status"] = "partial"
        report["errors"].append(
            f"PDF page count ({report['pdf_page_count']}) != PPTX slide count ({slide_count})"
        )

    if report["png_previews"]:
        cs = _build_contact_sheet(
            report["png_previews"], slide_labels, rendered_dir / "review_contact_sheet.png"
        )
        report["contact_sheet"] = cs

    return report


def render_deck(deck_path: str | Path, out_dir: str | Path) -> Dict[str, Any]:
    """Export deck.pptx -> deck.pdf via isolated LibreOffice profile, then render PNG previews."""
    dpath = Path(deck_path)
    odir = Path(out_dir)
    odir.mkdir(parents=True, exist_ok=True)
    report: Dict[str, Any] = {
        "status": "completed",
        "deck_path": str(dpath),
        "errors": [],
        "warnings": [],
        "commands": [],
        "exports": {},
        "checked_at": now_iso(),
    }

    office = shutil.which("libreoffice") or shutil.which("soffice")
    if not office:
        report["status"] = "partial"
        report["errors"].append(
            "libreoffice/soffice not found on PATH; editable PPTX retained without real PDF/PNG conversion"
        )
        save_json(odir / "render-report.json", report)
        return report

    with tempfile.TemporaryDirectory(prefix=f"lo_prof_{os.getpid()}_") as tmp_prof:
        env = dict(os.environ)
        env["HOME"] = tmp_prof
        cmd = [
            office,
            "--headless",
            "--nologo",
            "--norestore",
            f"-env:UserInstallation=file://{tmp_prof}",
            "--convert-to", "pdf",
            "--outdir", str(odir),
            str(dpath),
        ]
        try:
            proc = subprocess.run(cmd, capture_output=True, text=True, timeout=180, env=env)
            report["commands"].append({
                "command": cmd,
                "returncode": proc.returncode,
                "stdout": proc.stdout[-1500:],
                "stderr": proc.stderr[-1500:],
            })
        except Exception as exc:
            report["status"] = "partial"
            report["errors"].append(f"LibreOffice execution failed: {exc}")
            save_json(odir / "render-report.json", report)
            return report

    pdf_path = odir / f"{dpath.stem}.pdf"
    if not pdf_path.is_file() or pdf_path.stat().st_size == 0:
        report["status"] = "partial"
        report["errors"].append("PPTX to PDF conversion produced no output PDF")
        save_json(odir / "render-report.json", report)
        return report

    pdf_info = inspect_pdf_render(pdf_path, dpath, odir)
    report["exports"] = {
        "pdf": pdf_info["pdf"],
        "png": pdf_info["png_previews"],
        "contact_sheet": pdf_info["contact_sheet"],
    }
    report["pptx_slide_count"] = pdf_info["pptx_slide_count"]
    report["pdf_page_count"] = pdf_info["pdf_page_count"]
    report["embedded_fonts"] = pdf_info["embedded_fonts"]
    report["page_texts"] = pdf_info["page_texts"]
    report["errors"].extend(pdf_info["errors"])
    report["warnings"].extend(pdf_info["warnings"])
    if pdf_info["status"] != "completed":
        report["status"] = pdf_info["status"]

    save_json(odir / "render-report.json", report)
    return report


def _iter_shape_runs(shape):
    if getattr(shape, "has_text_frame", False):
        for p in shape.text_frame.paragraphs:
            for r in p.runs:
                yield p, r
    elif getattr(shape, "has_table", False):
        for row in shape.table.rows:
            for cell in row.cells:
                for p in cell.text_frame.paragraphs:
                    for r in p.runs:
                        yield p, r


def _extract_run_color_rgb(run) -> Optional[Tuple[int, int, int]]:
    try:
        rgb = run.font.color.rgb
        if rgb is not None:
            return (rgb[0], rgb[1], rgb[2])
    except Exception:
        pass
    return None


def _slide_visible_text(slide) -> str:
    chunks = []
    for sh in slide.shapes:
        if getattr(sh, "has_text_frame", False):
            t = (sh.text or "").strip()
            if t:
                chunks.append(t)
        elif getattr(sh, "has_table", False):
            for row in sh.table.rows:
                chunks.append(" ".join((c.text or "").strip() for c in row.cells))
    return "\n".join(chunks).strip()


def audit_deck(
    plan: Dict[str, Any],
    template_path: str | Path,
    deck_path: str | Path,
    *,
    source_root: Optional[str | Path] = None,
    rendered_dir: Optional[str | Path] = None,
    out_path: Optional[str | Path] = None,
) -> Dict[str, Any]:
    """Independently reopen template.pptx, deck.pptx, and rendered PDF/PNGs for 6-gate QA."""
    tpl_prs = Presentation(str(template_path))
    deck_prs = Presentation(str(deck_path))
    s_root = Path(source_root) if source_root else None

    errors: List[str] = []
    warnings: List[str] = []
    gate_details: Dict[str, Any] = {
        "template_inheritance": {},
        "layout_geometry": {},
        "batch_consistency": {},
        "evidence_and_notes": {},
        "export_parity": {},
        "six_element_coverage": {},
    }

    # --- Gate 1: Template inheritance & theme parity ---
    tpl_w, tpl_h = emu_to_in(tpl_prs.slide_width), emu_to_in(tpl_prs.slide_height)
    deck_w, deck_h = emu_to_in(deck_prs.slide_width), emu_to_in(deck_prs.slide_height)
    if abs(tpl_w - deck_w) > 0.02 or abs(tpl_h - deck_h) > 0.02:
        errors.append(f"slide dimension mismatch: deck ({deck_w}x{deck_h}) != template ({tpl_w}x{tpl_h})")

    tpl_themes = [parse_theme_xml(m).get("theme_xml_sha256") for m in tpl_prs.slide_masters]
    deck_themes = [parse_theme_xml(m).get("theme_xml_sha256") for m in deck_prs.slide_masters]
    theme_match = tpl_themes == deck_themes
    if not theme_match:
        errors.append("master theme XML fingerprint differs between deck.pptx and template.pptx")

    tpl_layout_keys = {
        (m_idx, lay.name) for _, m_idx, _, _, lay in
        ((g, m, l, ma, la) for m, ma in enumerate(tpl_prs.slide_masters) for g, (l, la) in enumerate(enumerate(ma.slide_layouts)))
    }
    inherited_layout_ok = 0
    for s_idx, slide in enumerate(deck_prs.slides):
        _, m_idx, l_idx = find_master_and_layout_indices(deck_prs, slide.slide_layout)
        if m_idx is not None and (m_idx, slide.slide_layout.name) in tpl_layout_keys:
            inherited_layout_ok += 1
        else:
            errors.append(f"slide {s_idx + 1}: layout '{slide.slide_layout.name}' does not match template master layouts")

    gate_details["template_inheritance"] = {
        "template_dimensions_in": [tpl_w, tpl_h],
        "deck_dimensions_in": [deck_w, deck_h],
        "master_count": len(deck_prs.slide_masters),
        "theme_xml_match": theme_match,
        "slides_with_valid_template_layout": inherited_layout_ok,
        "total_slides": len(deck_prs.slides),
    }

    # --- Gate 2, 3, 4: Geometry, Batch Consistency, Evidence & Notes ---
    expected_count = plan.get("slide_count")
    if expected_count is not None and len(deck_prs.slides) != int(expected_count):
        errors.append(f"slide count {len(deck_prs.slides)} != required {expected_count}")
    if plan.get("slides") and plan.get("mode") != "edit" and len(deck_prs.slides) != len(plan["slides"]):
        errors.append(f"deck slide count ({len(deck_prs.slides)}) != plan slides ({len(plan['slides'])})")

    title_positions: List[Tuple[float, float]] = []
    title_fonts_seen: Set[str] = set()
    body_fonts_seen: Set[str] = set()
    all_pptx_fonts: Set[str] = set()
    non_cover_count = 0
    footer_present_count = 0
    slide_num_present_count = 0
    total_seconds = 0.0
    slide_reports: List[Dict[str, Any]] = []

    planned_slides = plan.get("slides") or []
    for s_idx, slide in enumerate(deck_prs.slides):
        if plan.get("mode") != "edit" and s_idx < len(planned_slides):
            s_spec = planned_slides[s_idx]
        else:
            s_spec = next((s for s in planned_slides if int(s.get("index", -1)) == s_idx), {})
        role = s_spec.get("role", "cover" if s_idx == 0 else "content")
        _, m_idx, l_idx = find_master_and_layout_indices(deck_prs, slide.slide_layout)
        m_idx_safe = m_idx if m_idx is not None else 0
        master_obj = deck_prs.slide_masters[m_idx_safe]
        theme = parse_theme_xml(master_obj)
        bg_rgb = detect_background_rgb(slide, master=master_obj, theme_colors=theme.get("colors", {}))
        decorations = extract_fixed_decorations(master_obj, slide.slide_layout, deck_w, deck_h)

        # Slide title & position tracking
        title_sh = slide.shapes.title
        title_txt = (title_sh.text or "").strip() if title_sh is not None else ""
        if not title_txt:
            for sh in slide.shapes:
                if sh.name == "AdaptedTitle" and getattr(sh, "has_text_frame", False):
                    title_sh = sh
                    title_txt = (sh.text or "").strip()
                    break
        if title_sh is not None and role not in ("cover", "divider"):
            tb = shape_bbox_in(title_sh)
            title_positions.append((round(tb["x"], 2), round(tb["y"], 2)))

        if not title_txt and role not in ("divider", "blank"):
            warnings.append(f"slide {s_idx + 1}: empty title")

        # Evidence & notes check
        evidence = s_spec.get("evidence") or []
        if role not in ("cover", "divider", "references", "appendix", "blank") and not evidence:
            errors.append(f"slide {s_idx + 1}: missing page-level evidence mapping")
        if s_root is not None:
            for ev in evidence:
                ev_file = ev.get("file")
                if ev_file:
                    try:
                        p = safe_resolve_path(s_root, ev_file)
                        if not p.is_file():
                            warnings.append(f"slide {s_idx + 1}: cited evidence file not found under source_root: {ev_file}")
                    except ValueError as exc:
                        errors.append(f"slide {s_idx + 1}: invalid evidence path: {exc}")

        notes_text = ""
        try:
            if slide.has_notes_slide:
                notes_text = (slide.notes_slide.notes_text_frame.text or "").strip()
        except Exception:
            pass
        if not notes_text and role not in ("cover", "divider", "references", "blank"):
            errors.append(f"slide {s_idx + 1}: speaker notes missing")

        vis_text = _slide_visible_text(slide)
        if notes_text and vis_text and notes_text == vis_text:
            warnings.append(f"slide {s_idx + 1}: speaker notes merely duplicate visible slide text")

        if s_spec.get("time_seconds"):
            total_seconds += float(s_spec["time_seconds"])

        # Shape bounds, overlaps, contrast, font floor, markdown/placeholder leaks, images
        content_bboxes: List[Tuple[str, Dict[str, float]]] = []
        min_font_pt: Optional[float] = None
        max_title_pt: Optional[float] = None
        min_body_pt: Optional[float] = None
        has_footer_here = False
        has_num_here = False

        for sh in slide.shapes:
            b = shape_bbox_in(sh)
            if b["x"] < -0.02 or b["y"] < -0.02 or b["x"] + b["w"] > deck_w + 0.03 or b["y"] + b["h"] > deck_h + 0.03:
                errors.append(f"slide {s_idx + 1}: shape '{sh.name}' exceeds slide bounds ({b})")

            if sh.name == "BatchFooterText" or ("Footer" in sh.name and getattr(sh, "has_text_frame", False) and (sh.text or "").strip()):
                has_footer_here = True
            if sh.name == "BatchSlideNumber" or ("Slide Number" in sh.name and getattr(sh, "has_text_frame", False) and (sh.text or "").strip()):
                has_num_here = True

            # Check decoration collisions for non-meta, non-background shapes
            if sh.name not in IGNORE_OVERLAP_NAMES and not (b["w"] * b["h"] > deck_w * deck_h * 0.70):
                for dec in decorations:
                    if not dec.get("blocks_content", True):
                        continue
                    if intersection_area(b, dec["bbox"]) > 0.08:
                        warnings.append(
                            f"slide {s_idx + 1}: shape '{sh.name}' overlaps template fixed decoration '{dec['name']}' ({dec['zone']})"
                        )
                if b["w"] > 0.15 and b["h"] > 0.15 and not sh.name.startswith("FigureCaption_"):
                    content_bboxes.append((sh.name, b))

            # Picture aspect ratio & effective DPI
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                try:
                    with Image.open(io.BytesIO(sh.image.blob)) as im:
                        px_w, px_h = im.size
                    img_ratio = px_w / max(px_h, 1)
                    sh_ratio = b["w"] / max(b["h"], 1e-6)
                    if abs(sh_ratio / img_ratio - 1.0) > 0.025:
                        errors.append(
                            f"slide {s_idx + 1}: picture '{sh.name}' is stretched/distorted (image ratio {img_ratio:.3f} vs shape {sh_ratio:.3f})"
                        )
                    eff_dpi = min(px_w / max(b["w"], 1e-4), px_h / max(b["h"], 1e-4))
                    if eff_dpi < 100.0:
                        warnings.append(f"slide {s_idx + 1}: picture '{sh.name}' has low effective DPI ({eff_dpi:.0f})")
                except Exception as exc:
                    warnings.append(f"slide {s_idx + 1}: could not inspect picture '{sh.name}': {exc}")

            # Text runs audit
            if getattr(sh, "has_text_frame", False):
                txt_all = (sh.text or "").strip()
                if RAW_MD_LEAK_RE.search(txt_all):
                    errors.append(f"slide {s_idx + 1}: raw Markdown syntax leaked into '{sh.name}'")
                if PLACEHOLDER_LEAK_RE.search(txt_all):
                    errors.append(f"slide {s_idx + 1}: unresolved placeholder text leaked into '{sh.name}'")

                # Estimate overflow on body/column boxes
                if sh.name not in IGNORE_OVERLAP_NAMES and not sh.name.startswith("FigureCaption_") and sh != title_sh and txt_all:
                    paras = [p.text for p in sh.text_frame.paragraphs if p.text.strip()]
                    run_pts = [r.font.size.pt for _, r in _iter_shape_runs(sh) if r.font.size]
                    est_pt = min(run_pts) if run_pts else 18.0
                    fit = estimate_text_fit(paras, b["w"], b["h"], est_pt, 6.0, 1.15)
                    if fit["utilization"] > 1.12:
                        warnings.append(
                            f"slide {s_idx + 1}: text box '{sh.name}' estimated utilization {fit['utilization']:.2f} may overflow at {est_pt}pt"
                        )

            for _, run in _iter_shape_runs(sh):
                if run.font.name:
                    all_pptx_fonts.add(run.font.name)
                    if sh == title_sh:
                        title_fonts_seen.add(run.font.name)
                    elif sh.name not in IGNORE_OVERLAP_NAMES and not sh.name.startswith("FigureCaption_"):
                        body_fonts_seen.add(run.font.name)
                if run.font.size:
                    pt = run.font.size.pt
                    min_font_pt = pt if min_font_pt is None else min(min_font_pt, pt)
                    if sh == title_sh:
                        max_title_pt = pt if max_title_pt is None else max(max_title_pt, pt)
                    elif not getattr(sh, "has_table", False) and sh.name not in IGNORE_OVERLAP_NAMES and not sh.name.startswith("FigureCaption_"):
                        min_body_pt = pt if min_body_pt is None else min(min_body_pt, pt)
                    if pt < 10.0:
                        errors.append(f"slide {s_idx + 1}: unreadable text < 10pt ({pt}pt) in '{sh.name}'")
                    elif pt < 12.0 and not getattr(sh, "has_table", False) and sh.name not in IGNORE_OVERLAP_NAMES and not sh.name.startswith("FigureCaption_"):
                        warnings.append(f"slide {s_idx + 1}: body text {pt}pt < 12pt readable floor in '{sh.name}'")

                fg_rgb = _extract_run_color_rgb(run)
                if fg_rgb is not None and not getattr(sh, "has_table", False):
                    cr = wcag_contrast_ratio(fg_rgb, bg_rgb)
                    if cr < 3.0:
                        errors.append(f"slide {s_idx + 1}: critical contrast failure ({cr}:1) in '{sh.name}'")
                    elif cr < 4.5:
                        warnings.append(f"slide {s_idx + 1}: low WCAG contrast ({cr}:1 < 4.5:1) in '{sh.name}'")

        if max_title_pt is not None and min_body_pt is not None and max_title_pt < min_body_pt:
            warnings.append(f"slide {s_idx + 1}: title font ({max_title_pt}pt) smaller than body font ({min_body_pt}pt)")

        # Pairwise shape overlap check
        for i in range(len(content_bboxes)):
            for j in range(i + 1, len(content_bboxes)):
                n1, b1 = content_bboxes[i]
                n2, b2 = content_bboxes[j]
                area = intersection_area(b1, b2)
                if area > 0.12:
                    errors.append(f"slide {s_idx + 1}: shapes '{n1}' and '{n2}' overlap ({area:.2f} sq in)")

        if role != "cover":
            non_cover_count += 1
            if has_footer_here:
                footer_present_count += 1
            if has_num_here:
                slide_num_present_count += 1

        slide_reports.append({
            "slide_index": s_idx,
            "role": role,
            "title": title_txt,
            "layout_name": slide.slide_layout.name,
            "master_index": m_idx,
            "evidence_count": len(evidence),
            "notes_characters": len(notes_text),
            "minimum_explicit_font_pt": min_font_pt,
            "shape_count": len(slide.shapes),
        })

    # Batch consistency metrics
    title_jitter = False
    if len(title_positions) >= 2:
        xs = [p[0] for p in title_positions]
        ys = [p[1] for p in title_positions]
        if (max(xs) - min(xs) > 0.25) or (max(ys) - min(ys) > 0.25):
            title_jitter = True
            warnings.append(f"title positions vary across content slides (dx={max(xs)-min(xs):.2f}in, dy={max(ys)-min(ys):.2f}in)")

    if non_cover_count >= 2:
        if 0 < footer_present_count < non_cover_count:
            warnings.append(f"footer inconsistent: present on {footer_present_count}/{non_cover_count} non-cover slides")
        if 0 < slide_num_present_count < non_cover_count:
            warnings.append(f"slide numbers inconsistent: present on {slide_num_present_count}/{non_cover_count} non-cover slides")

    duration = plan.get("duration_minutes")
    if duration and total_seconds > float(duration) * 60.0:
        errors.append(f"planned speaking time {total_seconds:.0f}s exceeds budget {duration} min")

    gate_details["layout_geometry"] = {"slide_reports": slide_reports}
    gate_details["batch_consistency"] = {
        "title_position_jitter": title_jitter,
        "title_fonts_seen": sorted(title_fonts_seen),
        "body_fonts_seen": sorted(body_fonts_seen),
        "footer_coverage": f"{footer_present_count}/{non_cover_count}",
        "slide_number_coverage": f"{slide_num_present_count}/{non_cover_count}",
    }
    gate_details["evidence_and_notes"] = {
        "planned_seconds": total_seconds,
        "duration_minutes": duration,
        "slides_with_evidence": sum(1 for r in slide_reports if r["evidence_count"] > 0),
        "slides_with_notes": sum(1 for r in slide_reports if r["notes_characters"] > 0),
    }

    # --- Gate 5: Export parity (PPTX vs rendered PDF) ---
    pdf_parity: Dict[str, Any] = {"pdf_checked": False}
    if rendered_dir:
        rdir = Path(rendered_dir)
        pdf_candidate = rdir / f"{Path(deck_path).stem}.pdf"
        if not pdf_candidate.is_file():
            pdfs = list(rdir.glob("*.pdf"))
            pdf_candidate = pdfs[0] if pdfs else pdf_candidate
        if pdf_candidate.is_file():
            pdf_info = inspect_pdf_render(pdf_candidate, Path(deck_path), rdir)
            pdf_parity = {
                "pdf_checked": True,
                "pdf_path": str(pdf_candidate),
                "pptx_slide_count": pdf_info["pptx_slide_count"],
                "pdf_page_count": pdf_info["pdf_page_count"],
                "embedded_fonts": pdf_info["embedded_fonts"],
                "pptx_explicit_fonts": sorted(all_pptx_fonts),
                "contact_sheet": pdf_info["contact_sheet"],
            }
            if pdf_info["pdf_page_count"] != len(deck_prs.slides):
                errors.append(
                    f"PDF page count ({pdf_info['pdf_page_count']}) != PPTX slide count ({len(deck_prs.slides)})"
                )
            warnings.extend(pdf_info["warnings"])
            # Font substitution check
            if all_pptx_fonts and pdf_info["embedded_fonts"]:
                emb_low = " ".join(pdf_info["embedded_fonts"]).lower()
                missing_in_pdf = [f for f in all_pptx_fonts if f.lower() not in emb_low]
                pdf_parity["possibly_substituted_fonts"] = missing_in_pdf
                if missing_in_pdf:
                    warnings.append(f"fonts potentially substituted in PDF export: {missing_in_pdf}")
    gate_details["export_parity"] = pdf_parity

    # --- Gate 6: 6-element coverage summary ---
    roles_present = {r["role"] for r in slide_reports}
    gate_details["six_element_coverage"] = {
        "1_paper_narrative": bool(plan.get("goal") and len(slide_reports) >= 1),
        "2_page_structure": len(roles_present) >= 1,
        "3_figure_citations": any(bool(s.get("figures")) for s in planned_slides),
        "4_speaking_logic": all(r["notes_characters"] > 0 for r in slide_reports if r["role"] not in ("cover", "divider", "blank")),
        "5_template_constraints": theme_match and inherited_layout_ok == len(deck_prs.slides),
        "6_export_rendering": bool(pdf_parity.get("pdf_checked")),
    }

    status = "failed" if errors else ("completed_with_warnings" if warnings else "completed")
    report = {
        "status": status,
        "errors": errors,
        "warnings": warnings,
        "slide_count": len(deck_prs.slides),
        "gates": gate_details,
        "checked_at": now_iso(),
    }
    if out_path:
        save_json(out_path, report)
    return report
