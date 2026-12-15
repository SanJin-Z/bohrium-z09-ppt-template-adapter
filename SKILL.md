---
name: academic-ppt-template-adapter
description: "Adapt academic papers, tables, figures, or existing slide decks to supplied multi-master PPTX templates while genuinely preserving masters, layouts, theme fonts/colors, CJK+Latin dual fonts, aspect ratios, batch consistency, page-level evidence mapping, and PDF/PNG render parity. Use for 学术 PPT 模板与格式适配, 学术模板迁移, multi-master layout mapping, overflow/logo-collision prevention, and Harbor /app/output/result.json delivery."
---

# Academic PPT Template & Layout Adaptation

Make the supplied target `.pptx` template—never a default theme or flattened image—the visual source of truth. Preserve its slide masters, layouts, theme colors, theme fonts, and fixed decorative elements while adapting academic claims, figures, tables, and speaker notes cleanly into editable `.pptx`, rendered PDF/PNG previews, and evidence-mapped `result.json`.

> Default Skill path: `SKILL_DIR="${SKILL_DIR:-/skills/weekly-skill}"`. Always read actual `/input/case.json`, `/input/task.md`, and source files; never fabricate scientific numbers, citations, or missing renderer state.

## Core Rules

1. **Read & protect early.** Inspect `/input/case.json`, `/input/task.md`, and `/input/environment/resources.yaml` (if present). Initialize `/app/work/result-scaffold.json` and an initial honest `partial` `/app/output/result.json` before heavy extraction.
2. **True template inheritance across ALL masters.** `python-pptx`'s `prs.slide_layouts` only exposes Master 0; always use `ppt_adapter.py` to inspect and address layouts across *every* `slide_master` (`{"master": m, "layout": l}` or `"m:l"`). Never flatten slides to images.
3. **Hard typography & editability floors.** Step down spacing/font size via the deterministic typography ladder only down to readable floors (`body >= 13pt` on 16:9 or `12pt` on 4:3, `title >= 18pt`, `table >= 10.5pt`). If text still overflows, split the slide or tighten bullets—never crush font size to `< 10pt`. Keep text editable with native runs (no raw `**bold**` or `###` markdown leaks).
4. **CJK + Latin dual-font & contrast safety.** Set `a:latin` + `a:ea` cleanly on Chinese/bilingual runs and verify installed host fonts (`fc-list`) so LibreOffice PDF export does not silently substitute tofu boxes or wrap onto logos.
5. **Preserve figure aspect ratios & primary evidence.** Insert figures with `crop_allowed: false` (`contain`) by default, extract crisp PDF figures at `>= 250 DPI` when vector/embedded, and map every content slide to explicit `evidence` (`file`, `locator`, `figure_or_table`) plus non-duplicative speaker notes.
6. **Verify rendered previews.** Run `render` + 6-gate `audit`, inspect `/app/output/rendered/review_contact_sheet.png` and individual flagged `slide-XX.png` images, iterate on `adaptation-plan.json` if any overlap/clipping/substitution appears, then run `finalize`.

---

## 6-Step Execution Workflow

### Step 1 — Initialize Contract & Inventory `/input`

```bash
SKILL_DIR="${SKILL_DIR:-/skills/weekly-skill}"
mkdir -p /app/work /app/output

python3 "$SKILL_DIR/scripts/ppt_adapter.py" init \
  --case /input/case.json --work /app/work --out /app/output

python3 "$SKILL_DIR/scripts/ppt_adapter.py" inventory \
  --input /input --work /app/work
```

Review `/app/work/input-inventory.json`, `/app/work/contract-checklist.json`, and `/app/work/inspected_pptx/*_template.json`:
- Check `slide_width_inches` × `slide_height_inches`, `master_count`, `recommended_role_map`, `safe_zone`, `fixed_decorations` (logos/headers/footers), and `system_fonts.theme_font_audit`.
- If a PDF paper is provided, read `/app/work/source_text/*.txt` and inspect `/app/work/source_pages/*.png` to locate exact claims, numbers, tables, and figure regions. To extract a crisp vector/raster figure from a PDF page:
  ```bash
  python3 "$SKILL_DIR/scripts/ppt_adapter.py" crop-pdf-figure \
    --pdf /input/paper.pdf --page 4 --bbox 0.08 0.12 0.92 0.48 \
    --out /app/work/fig_page4.png --dpi 250
  ```

### Step 2 — Choose Adaptation Path & Build `adaptation-plan.json`

Read [references/template-adaptation-guide.md](references/template-adaptation-guide.md) and [references/font-and-rubric-matrix.md](references/font-and-rubric-matrix.md).

- **Path A — `mode: "create"` (Paper/Materials + Target Template)**
  Author `/app/work/adaptation-plan.json` mapping the research storyline (cover, agenda/motivation, method, experiments/tables, key figures, limitations/conclusion) to exact `(master, layout)` pairs from `recommended_role_map`.
- **Path B — `mode: "migrate"` (Starting `.pptx` Deck + Target Template, e.g. 4:3 → 16:9 or Rebrand)**
  Scaffold a complete migration draft automatically, then enrich `claim`, `evidence`, `notes`, and `layout` choices:
  ```bash
  python3 "$SKILL_DIR/scripts/ppt_adapter.py" scaffold-plan \
    --source-deck /input/starting_deck.pptx --template /input/template.pptx \
    --case /input/case.json --media-dir /app/work/extracted_media \
    --mode migrate --out /app/work/adaptation-plan.json
  ```
- **Path C — `mode: "edit"` (In-Place Surgical Revision & Batch Consistency)**
  Pass the starting deck as both `--template` and target, set `"mode": "edit"`, list only slides needing content/layout updates with 0-based `"index"`, and configure `"batch_rules"` (`unify_footer`, `unify_slide_numbers`, `fix_out_of_bounds`, `fix_stretched_pictures`) to repair deck-wide consistency without destroying untouched slides.

### Step 3 — Build, Render & Run 6-Gate QA

```bash
python3 "$SKILL_DIR/scripts/ppt_adapter.py" build \
  --plan /app/work/adaptation-plan.json \
  --template /input/template.pptx \
  --source-root /input \
  --work /app/work \
  --out /app/output
```

`build` saves `/app/output/deck.pptx`, `template-mapping.json`, `evidence-map.json`, `change-log.json`, `adaptation-manifest.json`, `reproduce_deck.py`, runs sandboxed LibreOffice PDF + PNG rendering (`rendered/deck.pdf`, `rendered/slide-XX.png`, `rendered/review_contact_sheet.png`), and writes `/app/output/audit-report.json`.

### Step 4 — Visual Read-Back & Iterative Refinement

Open `/app/output/rendered/review_contact_sheet.png` (and any slide flagged in `audit-report.json`) to verify:
1. Master backgrounds, theme colors, and logos match the template with zero content overlap.
2. No clipped/overflowing text, no raw markdown (`**`, `###`), no tofu boxes (`□`) from missing CJK fonts.
3. Figures retain true aspect ratios and readable axes/legends; tables fit cleanly with legible headers.
4. Cover-to-conclusion pacing matches `duration_minutes` and `slide_count`.

If anything needs adjustment, update `/app/work/adaptation-plan.json` (split dense slides, switch layout, adjust figure/body split) and re-run `build`.

### Step 5 — Finalize & Verify `result.json`

```bash
python3 "$SKILL_DIR/scripts/ppt_adapter.py" finalize \
  --case /input/case.json --work /app/work --out /app/output
```

Verify `/app/output/result.json` has `case_id` matching `/input/case.json`, zero `<REQUIRED:...>` / `TODO` placeholders, accurate relative artifact paths, and honest `status` (`completed`, `completed_with_warnings`, or `partial`).

### Step 6 — Honest Failure Handling

If an unrecoverable input error or missing dependency blocks completion, retain whatever valid `deck.pptx` / partial artifacts exist and record the blocker honestly:
```bash
python3 "$SKILL_DIR/scripts/ppt_adapter.py" fail \
  --case /input/case.json --out /app/output --reason "<exact blocker>"
```
