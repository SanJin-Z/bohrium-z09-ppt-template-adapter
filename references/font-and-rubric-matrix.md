# Font Pairing, Typography Floors, 6-Element Rubric & Exception Playbook

## 1. CJK + Latin Dual-Font Policy

- Always inspect `system_fonts.theme_font_audit` from `inspect-template`.
- When slide text contains Chinese/CJK characters (`[\u4e00-\u9fff]`), `deck_adapter.py` configures `<a:latin>` and `<a:ea>` independently on `<a:rPr>`:
  - **Latin installed chain**: `Calibri` → `Arial` → `Liberation Sans` → `DejaVu Sans` → `Noto Sans` → `Helvetica`
  - **CJK installed chain**: `Noto Sans CJK SC` → `Noto Sans SC` → `Source Han Sans SC` → `PingFang SC` → `Microsoft YaHei` → `SimHei` → `WenQuanYi Zen Hei` → `Hiragino Sans GB`
- Never override a template placeholder's inherited theme font unless (a) the requested theme font is missing on the host (recorded in `adaptation-manifest` / audit), or (b) CJK runs need `a:ea` populated to prevent LibreOffice PDF tofu boxes.

## 2. Deterministic Typography Ladder & Readability Floors

| Element | 16:9 Default | 4:3 Default | Hard Readable Floor | Audit Threshold |
|---|---|---|---|---|
| Cover Title | `34–40 pt` | `30–36 pt` | `24 pt` | `< 18 pt` warning |
| Content Slide Title | `24–28 pt` | `22–26 pt` | `18 pt` | Must be `>= body_pt` |
| Body Bullets | `16–20 pt` | `15–18 pt` | `13 pt` (16:9) / `12 pt` (4:3) | `< 12 pt` warning, `< 10 pt` **error** |
| Native Table Cells | `11.5–14 pt` | `11–13 pt` | `10.5 pt` | `< 10 pt` **error** |
| Captions / Footers | `10–11 pt` | `10–11 pt` | `10 pt` | `< 10 pt` **error** |

If `solve_typography_ladder` hits the readable floor and still reports `overflow_detected: true`:
1. Condense bullet phrasing without dropping scientific qualifiers or numbers; or
2. Split the slide into two focused slides (preserving evidence mapping on both); or
3. Move secondary details into structured `notes` (`backup_answer`).

## 3. WCAG 2.1 Contrast Guard

- Effective background RGB is resolved in priority order: `slide cSld/bg` → `layout cSld/bg` → `master cSld/bg` → `theme lt1`.
- Contrast thresholds for explicit ink colors:
  - `>= 4.5:1`: Pass (AA normal text)
  - `3.0:1 – 4.5:1`: Warning (low contrast; switch ink to `dk1`/`lt1`)
  - `< 3.0:1`: Error (critical legibility failure)

## 4. Six Required Elements Coverage

1. **论文主线 (Paper Narrative)**: `goal`, `cover` → `agenda`/motivation → method → results → `conclusion`/limitations.
2. **页结构 (Page Structure)**: Distinct narrative roles mapped to appropriate layouts across masters.
3. **图表引用 (Figure Citations)**: Crisp extracted/source figures with `crop_allowed: false`, `source_ref`, and matching captions.
4. **讲解逻辑 (Speaking Logic)**: Time-budgeted `time_seconds` + non-duplicative structured `notes` + `evidence`.
5. **模板约束 (Template Constraints)**: `theme_xml_sha256` preserved, valid `(master, layout)` assignments, zero logo/decoration overlap.
6. **导出渲染 (Export Rendering)**: Sandboxed LibreOffice PDF + PyMuPDF PNG + contact sheet + font embedding audit.

## 5. Exception Handling Playbook

| Exception / Edge Case | Detection | Deterministic Mitigation |
|---|---|---|
| Missing expected layout | `inspect-template` role score low | Pick closest layout via `recommended_role_map`, document minimal override in `template-mapping.json`. |
| Missing title/body placeholder | `layout.placeholders` empty | Place `AdaptedTitle` / `AdaptedBody` strictly inside computed `safe_zone` avoiding `fixed_decorations`. |
| Multi-master template | `master_count > 1` | Address via `{"master": m, "layout": l}` so dark closing / section masters inherit their own backgrounds & logos. |
| Stretched picture in source deck | `abs(shape_ratio / img_ratio - 1) > 0.025` | `fix_stretched_pictures` restores exact aspect ratio centered in the original box. |
| Font missing on host | `fc-list` audit | Resolve deterministic fallback (`a:latin` / `a:ea`), record in `audit-report.json` & `uncertainties`. |
| LibreOffice unavailable | `shutil.which("soffice")` is `None` | Retain valid editable `deck.pptx`, record `render-report.json` status `partial`, set honest `result.json` status. |
