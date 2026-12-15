#!/usr/bin/env python3
"""Unified CLI entrypoint for Academic PPT Template & Layout Adaptation Skill."""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from contract_manager import audit_contract, finalize_result, init_contract, write_failure_result
from deck_adapter import build_deck, scaffold_migration_plan
from ooxml_utils import load_json, save_json
from render_and_audit import audit_deck, render_deck
from source_inspector import (
    crop_pdf_figure,
    inspect_pdf,
    inspect_starting_deck,
    inspect_template,
    inventory_workspace,
)


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)

    p_init = sub.add_parser("init", help="Scaffold contract checklist and initial partial result.json")
    p_init.add_argument("--case", required=True)
    p_init.add_argument("--work", required=True)
    p_init.add_argument("--out", required=True)

    p_inv = sub.add_parser("inventory", help="Scan /input for templates, starting decks, PDFs, and media")
    p_inv.add_argument("--input", required=True)
    p_inv.add_argument("--work", required=True)

    p_itpl = sub.add_parser("inspect-template", help="Deeply inspect PPTX template across all masters & themes")
    p_itpl.add_argument("--template", required=True)
    p_itpl.add_argument("--out", required=True)

    p_ideck = sub.add_parser("inspect-deck", help="Extract slides, tables, notes, and images from starting PPTX")
    p_ideck.add_argument("--deck", required=True)
    p_ideck.add_argument("--media-dir")
    p_ideck.add_argument("--out", required=True)

    p_epdf = sub.add_parser("extract-figures", help="Extract text, page PNGs, and embedded figures from PDF")
    p_epdf.add_argument("--pdf", required=True)
    p_epdf.add_argument("--work", required=True)
    p_epdf.add_argument("--max-pages", type=int, default=15)
    p_epdf.add_argument("--out", required=True)

    p_crop = sub.add_parser("crop-pdf-figure", help="Crop a vector/raster region from a PDF page to crisp PNG")
    p_crop.add_argument("--pdf", required=True)
    p_crop.add_argument("--page", type=int, required=True)
    p_crop.add_argument("--bbox", nargs=4, type=float, required=True, metavar=("X0", "Y0", "X1", "Y1"))
    p_crop.add_argument("--out", required=True)
    p_crop.add_argument("--points", action="store_true", help="Treat bbox as PDF points instead of normalized 0..1")
    p_crop.add_argument("--dpi", type=int, default=250)
    p_crop.add_argument("--no-trim", action="store_true")

    p_scaf = sub.add_parser("scaffold-plan", help="Auto-scaffold adaptation-plan.json from starting deck + template")
    p_scaf.add_argument("--source-deck", required=True)
    p_scaf.add_argument("--template", required=True)
    p_scaf.add_argument("--case")
    p_scaf.add_argument("--media-dir", required=True)
    p_scaf.add_argument("--mode", default="migrate", choices=("migrate", "edit", "create"))
    p_scaf.add_argument("--out", required=True)

    p_build = sub.add_parser("build", help="Build/migrate/edit deck.pptx from adaptation-plan.json + template")
    p_build.add_argument("--plan", required=True)
    p_build.add_argument("--template", required=True)
    p_build.add_argument("--source-root")
    p_build.add_argument("--work")
    p_build.add_argument("--out", required=True)
    p_build.add_argument("--no-render", action="store_true")

    p_ren = sub.add_parser("render", help="Export deck.pptx to PDF/PNG + contact sheet via LibreOffice/PyMuPDF")
    p_ren.add_argument("--deck", required=True)
    p_ren.add_argument("--out", required=True)

    p_aud = sub.add_parser("audit", help="Run independent 6-gate QA on deck.pptx + template + rendered PDF")
    p_aud.add_argument("--plan", required=True)
    p_aud.add_argument("--template", required=True)
    p_aud.add_argument("--deck", required=True)
    p_aud.add_argument("--source-root")
    p_aud.add_argument("--rendered")
    p_aud.add_argument("--out", required=True)

    p_fin = sub.add_parser("finalize", help="Assemble and validate final /app/output/result.json")
    p_fin.add_argument("--case", required=True)
    p_fin.add_argument("--work", required=True)
    p_fin.add_argument("--out", required=True)
    p_fin.add_argument("--fields-json")
    p_fin.add_argument("--status")
    p_fin.add_argument("--uncertainty", action="append", default=[])

    p_fail = sub.add_parser("fail", help="Write honest failed result.json on unrecoverable blocker")
    p_fail.add_argument("--case", required=True)
    p_fail.add_argument("--out", required=True)
    p_fail.add_argument("--reason", required=True)

    args = parser.parse_args(argv)

    if args.command == "init":
        res = init_contract(args.case, args.work, args.out)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if args.command == "inventory":
        res = inventory_workspace(args.input, args.work)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if args.command == "inspect-template":
        res = inspect_template(args.template)
        save_json(args.out, res)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if args.command == "inspect-deck":
        res = inspect_starting_deck(args.deck, args.media_dir)
        save_json(args.out, res)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if args.command == "extract-figures":
        res = inspect_pdf(args.pdf, args.work, max_render_pages=args.max_pages)
        save_json(args.out, res)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if args.command == "crop-pdf-figure":
        res = crop_pdf_figure(
            args.pdf, args.page, tuple(args.bbox), args.out,
            normalized=not args.points, dpi=args.dpi, auto_trim=not args.no_trim,
        )
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if args.command == "scaffold-plan":
        src_rep = inspect_starting_deck(args.source_deck, args.media_dir)
        tpl_rep = inspect_template(args.template)
        case_info = load_json(args.case) if args.case else None
        plan = scaffold_migration_plan(src_rep, tpl_rep, case_info=case_info, mode=args.mode)
        save_json(args.out, plan)
        print(json.dumps({"plan_path": str(args.out), "slide_count": len(plan["slides"])}, ensure_ascii=False, indent=2))
        return 0

    if args.command == "build":
        plan = load_json(args.plan)
        out_dir = Path(args.out)
        manifest = build_deck(
            plan, args.template, out_dir,
            source_root=args.source_root, work_dir=args.work,
        )
        rendered_dir = out_dir / "rendered"
        if not args.no_render:
            render_rep = render_deck(manifest["deck_path"], rendered_dir)
        else:
            render_rep = {"status": "skipped"}
        audit_rep = audit_deck(
            plan, args.template, manifest["deck_path"],
            source_root=args.source_root,
            rendered_dir=rendered_dir if not args.no_render else None,
            out_path=out_dir / "audit-report.json",
        )
        summary = {
            "manifest": manifest,
            "render_status": render_rep.get("status"),
            "audit_status": audit_rep.get("status"),
            "audit_errors": audit_rep.get("errors"),
            "audit_warnings": audit_rep.get("warnings"),
        }
        print(json.dumps(summary, ensure_ascii=False, indent=2))
        return 2 if audit_rep.get("errors") else 0

    if args.command == "render":
        rep = render_deck(args.deck, args.out)
        print(json.dumps(rep, ensure_ascii=False, indent=2))
        return 1 if rep.get("status") != "completed" else 0

    if args.command == "audit":
        plan = load_json(args.plan)
        rep = audit_deck(
            plan, args.template, args.deck,
            source_root=args.source_root, rendered_dir=args.rendered, out_path=args.out,
        )
        print(json.dumps(rep, ensure_ascii=False, indent=2))
        return 2 if rep.get("errors") else 0

    if args.command == "finalize":
        res = finalize_result(
            args.case, args.work, args.out,
            fields_json=args.fields_json, status_override=args.status,
            uncertainties=args.uncertainty or None,
        )
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 2 if res["contract_audit"]["errors"] else 0

    if args.command == "fail":
        res = write_failure_result(args.case, args.out, args.reason)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    return 1


if __name__ == "__main__":
    sys.exit(main())
