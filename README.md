# Academic PPT Template & Format Adaptation Skill (`academic-ppt-template-adapter`)

An evidence-mapped, multi-master academic PowerPoint template adaptation Skill (`ppt-710fbc72`) built around `python-pptx`, `lxml`, `Pillow`, and `PyMuPDF`.

## Features

- **Full Multi-Master Inspection**: Enumerates every `SlideMaster`, `clrScheme`, `fontScheme`, `theme_xml_sha256`, layout placeholder, and fixed master/layout decorative element (logos, header/footer bars) to compute collision-free safe zones (`safe_zone`) and automatic narrative-role mappings.
- **Three Production Modes**:
  - `create`: Paper PDF / materials + target template -> editable `deck.pptx`.
  - `migrate`: Existing `.pptx` (e.g., 4:3 legacy deck) + target template (e.g., 16:9 multi-master) via `scaffold-plan` + `build`.
  - `edit`: Surgical in-place updates + `batch_rules` (fix out-of-bounds shapes, restore stretched image aspect ratios, unify footers and slide numbers).
- **CJK + Latin Dual-Font & Typography Ladder**: Configures `<a:latin>`, `<a:ea>`, and `<a:cs>` XML nodes cleanly, parses inline `**bold**` / `*italic*` into native runs, and steps spacing/font size deterministically without violating readable floors (`13pt`/`12pt`).
- **6-Gate Independent Audit & Render Parity**: Re-opens `template.pptx`, `deck.pptx`, and rendered `deck.pdf` / `slide-XX.png` / `review_contact_sheet.png` to verify template inheritance, geometry/overlap/contrast, batch consistency, evidence & speaker notes, PDF page count & font embedding, and Harbor `output_contract` compliance.

## Dependencies

- Python 3.9+
- Python packages (`requirements.txt`): `python-pptx`, `Pillow`, `PyMuPDF`, `lxml`
- Optional host utilities: `libreoffice` / `soffice` (real PPTX → PDF export), `fc-list` (installed font discovery), `pdftoppm` / `rsvg-convert`

## CLI Quick Reference

```bash
python3 scripts/ppt_adapter.py init --case /input/case.json --work /app/work --out /app/output
python3 scripts/ppt_adapter.py inventory --input /input --work /app/work
python3 scripts/ppt_adapter.py inspect-template --template /input/template.pptx --out /app/work/template.json
python3 scripts/ppt_adapter.py crop-pdf-figure --pdf /input/paper.pdf --page 3 --bbox 0.1 0.1 0.9 0.5 --out /app/work/fig1.png
python3 scripts/ppt_adapter.py scaffold-plan --source-deck /input/old.pptx --template /input/template.pptx --media-dir /app/work/media --out /app/work/adaptation-plan.json
python3 scripts/ppt_adapter.py build --plan /app/work/adaptation-plan.json --template /input/template.pptx --source-root /input --work /app/work --out /app/output
python3 scripts/ppt_adapter.py finalize --case /input/case.json --work /app/work --out /app/output
```

## Self-Test

```bash
PYTHONDONTWRITEBYTECODE=1 uv run --with python-pptx --with pillow --with pymupdf --with lxml \
  python3 tests/test_suite.py
```

## Known Limitations

- Real PPTX-to-PDF rendering requires `libreoffice` / `soffice` in the runtime environment; when unavailable, `render` honestly marks `render-report.json` as `partial` while preserving `deck.pptx` and running all structural, geometric, evidence, and contract checks.
- Complex vector SmartArt/chart XML groups in legacy starting decks are summarized structurally; if a diagram must remain editable vector artwork rather than an image, re-insert source SVG/PNG figures or native tables.
