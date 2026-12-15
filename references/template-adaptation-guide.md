# Template Adaptation Guide & `adaptation-plan.json` Schema

> All coordinates in `box` fields are in **inches** relative to the inspected template slide dimensions (`slide_width_inches` × `slide_height_inches`). Examples below are synthetic and never substitute for real `/input` files.

## 1. Narrative Role-to-Layout Mapping

Run `inspect-template` (or `inventory`) first and review `recommended_role_map` and `layouts[]` across **all** masters:

| Narrative Role | Typical Layout Target | Preferred Addressing | Capacity & Geometry Rule |
|---|---|---|---|
| `cover` | Title Slide / 封面 | `{"master": m, "layout": l}` | Short title (`<= 14` words / `<= 26` CJK chars), venue/presenter subtitle; preserve cover graphics. |
| `divider` | Section Header / 过渡页 | `"m:l"` or `{"master": m, "layout": l}` | One section claim; use dark/accent master if template provides one. |
| `agenda` | Title & Content / 目录 | `{"master": m, "layout": l}` | 3–5 concise numbered sections; avoid dense paragraphs. |
| `content` | Title & Content / 正文 | `{"master": m, "layout": l}` | One slide = one claim; 3–5 bullets, `<= 160` chars per bullet. |
| `two_column` / `comparison` | Two Content / Comparison | `{"master": m, "layout": l}` | Use `columns: [{heading, bullets}, {heading, bullets}]`; respects 2 template placeholders when present. |
| `figure_right` / `figure_left` | Content + Figure | `{"master": m, "layout": l}` | Auto-splits text & figure inside `safe_zone`; 1–4 figures auto-tiled with `crop_allowed: false`. |
| `table` | Title & Content / Table | `{"master": m, "layout": l}` | Use native `table` spec (`headers`, `rows`, `highlight_rows`) rather than screenshots. |
| `conclusion` / `references` | Summary / Closing | `{"master": m, "layout": l}` | 3–4 supported takeaways + explicit limitations; place extra citations in notes if dense. |

## 2. Complete `adaptation-plan.json` Schema

```json
{
  "case_id": "synthetic-case-id",
  "mode": "create",
  "goal": "Core research takeaway tailored to the target audience",
  "audience": "Conference peers / thesis committee",
  "duration_minutes": 10,
  "slide_count": 6,
  "title_font_size": 26,
  "body_font_size": 18,
  "min_body_font_size": 13,
  "font_family": null,
  "cjk_font_family": null,
  "batch_rules": {
    "unify_footer": "Lab Seminar | Paper Evidence Deck",
    "unify_slide_numbers": true,
    "include_cover_footer": false,
    "fix_out_of_bounds": true,
    "fix_stretched_pictures": true
  },
  "slides": [
    {
      "role": "cover",
      "layout": {"master": 0, "layout": 0},
      "title": "Concise Source-Faithful Study Title",
      "subtitle": "Authors, Venue / Date",
      "time_seconds": 30,
      "notes": {"delivery": "Opening hook and core question.", "transition": "Move to motivation."}
    },
    {
      "role": "figure_right",
      "layout": {"master": 0, "layout": 1},
      "title": "Action-Title Summarizing Key Finding",
      "claim": "Full verifiable claim supported by Fig. 2",
      "bullets": [
        "**Key metric**: +14.2% gain over baseline (n = 5).",
        {"text": "Observed consistently across all three test splits.", "level": 1}
      ],
      "figures": [
        {
          "path": "extracted_fig2.png",
          "source_ref": "paper.pdf p. 5, Fig. 2",
          "caption": "Fig. 2: Performance comparison across benchmarks.",
          "crop_allowed": false
        }
      ],
      "evidence": [
        {"file": "paper.pdf", "locator": "p. 5, Section 4.1 & Fig. 2", "figure_or_table": "Fig. 2"}
      ],
      "time_seconds": 90,
      "notes": {
        "delivery": "Walk through the upper curve first, then highlight the ablation gap.",
        "emphasis": "Point out error bars representing +/- 1 SD.",
        "transition": "Next we examine failure cases and compute cost.",
        "backup_answer": "See Table 3 (p. 7) for per-seed breakdown."
      },
      "uncertainties": []
    }
  ],
  "uncertainties": [],
  "change_log": [{"version": "1.0", "change": "Initial template-adapted deck plan"}]
}
```

## 3. Mode-Specific Rules

- **`create`**: Clears sample slides from `--template` while preserving all masters, themes, and layouts; creates `len(slides)` new slides.
- **`migrate`**: Uses `scaffold-plan` to extract text, tables, images, and notes from a starting `.pptx` (e.g., 4:3) and rebuilds onto the target `--template` (e.g., 16:9). Always review auto-scaffolded `claim`, `evidence`, and layout indices before running `build`.
- **`edit`**: Retains existing slides in `--template` (passing the starting deck as `--template`), updates only slides listed with 0-based `"index"`, and runs `batch_rules` across the entire deck (`fix_out_of_bounds`, `fix_stretched_pictures`, `unify_footer`, `unify_slide_numbers`).
