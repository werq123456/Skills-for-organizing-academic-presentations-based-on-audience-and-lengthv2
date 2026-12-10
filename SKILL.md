---
name: paper-to-ppt-forge
description: Convert a scientific paper or starting deck into an audience- and time-constrained academic presentation with native editable PPTX slides, preserved master/layout templates, figure extraction and cropping, complementary speaker notes, page-level evidence mapping, and rendered PDF/PNG visual verification.
---

# Paper to Academic Presentation (`paper-to-ppt-forge`)

Use this skill to transform a research paper (PDF/text/data tables) or adapt an existing starting deck into a structured, audience- and time-budgeted, source-traceable, editable academic PPTX presentation with real rendered PDF and PNG previews.

## 0. Setup & Core Ground-Truth Rules

```bash
export SKILL_DIR="${SKILL_DIR:-/skills/weekly-skill}"
[ -d "$SKILL_DIR/scripts" ] || export SKILL_DIR="$(cd "$(dirname "${BASH_SOURCE[0]:-$0}")" && pwd)"
mkdir -p /app/work /app/output
```

### Non-Negotiable Rules
1. **Primary Files Are Ground Truth**: Read `/input/case.json`, `task.md`, full extracted PDF pages, actual CSV/XLSX tables, and the real `.pptx`/`.potx` template or starting deck. Never fabricate metrics, sample sizes, units, figure numbers, or override actual paper content with noisy domain labels.
2. **Restructure for Audience & Duration (Never Copy-Paste Sections)**: Select the appropriate arc and bullet density from `$SKILL_DIR/references/audience_profiles.json` for the work order's exact audience, duration (`max_seconds`), and slide limit (`slide_count` / `max_slides`). Give every slide **one clear assertion claim** supported by concrete paper evidence.
3. **Strict Evidence Traceability & Figure Honesty**: Map every slide claim, number, table, chart, and cropped figure back to exact PDF page + figure/table/section locators. Explicitly distinguish `experimental_data` vs `schematic_diagram` vs `prior_work` (never present a schematic or prior baseline as new experimental data).
4. **Preserve Real Masters, Layouts & Starting Slides**: Always inspect the actual `.pptx`/`.potx` first and build inside its real placeholders/layouts so masters, themes, fonts, logos, and footers stay intact. In `edit` mode, start from the real `starting_deck`, use `keep_slides` to shorten/reorder when required, use targeted `edits` for surgical revisions, and leave untouched slides unmodified.
5. **Complementary Speaker Notes (No Verbatim Parroting)**: Write native speaker notes covering delivery guidance, how to walk the audience through the figure, transitions, experimental conditions/caveats, and anticipated Q&A — never copy-paste slide bullets verbatim.
6. **Early-Save & Visual Verification**: Save a complete editable `.pptx`, rendered `.pdf`, per-slide `.png` + `contact_sheet.png`, `slide_evidence_map.json`, `speaker_notes.md`, and `/app/output/result.json` within your first ~15 turns, then inspect the rendered PNGs and refine any crowded or overlapping slides.

---

## 1. Execution Workflow

### Step 1 — Evidence-First Intake (Papers, Figures, Tables & Template Inventory)

```bash
python3 "$SKILL_DIR/scripts/paper_intake.py" inspect \
  --input-dir /input \
  --work-dir /app/work
```

Immediately read `/app/work/intake_summary.md`, `/app/work/template_inventory.json`, and the full extracted text `/app/work/pdf_text_*.json`:
- Record exact `case_id`, required `output_contract` fields, audience, duration (`max_seconds`), slide count/limit, and whether the task requires `mode: "new"` (from template) or `mode: "edit"` (adapting a starting deck).
- Check `extracted_figures/` (embedded raster figures auto-extracted with nearest captions) and `figure_anchors` (exact PDF page + point coordinates of `Figure`/`Table` captions).
- Check `template_inventory.json` for exact slide dimensions, layout indices/names, placeholder `idx` numbers, theme fonts, and (in `edit` mode) existing `slide_number` and `shape_id` values.

### Step 2 — Optional Precision PDF Figure Cropping

When a paper figure is vector-drawn or multi-panel and needs a clean high-DPI crop (or when a formula is an image), inspect the reference page PNG in `/app/work/pdf_pages/` and crop with exact coordinates:

```bash
python3 "$SKILL_DIR/scripts/paper_intake.py" crop \
  /input/paper.pdf /app/work/crops/fig2.png \
  --page 4 --rect 50 90 545 360 --dpi 240 \
  --report /app/work/crops/fig2.json
```

Use native editable `chart` / `table` objects when clean tabular numbers are supplied and faithful; retain a high-DPI crop when the original visual encoding, microscopy, or complex annotations would lose scientific fidelity if redrawn.

### Step 3 — Author `slide_plan.json` & Build Native Editable PPTX

Consult `$SKILL_DIR/references/slide_plan_guide.md` and `$SKILL_DIR/references/audience_profiles.json`, then write `/app/work/slide_plan.json`:
- Choose `mode: "new"` (with supplied `template` `.pptx`/`.potx`, or omit for clean 16:9 fallback) OR `mode: "edit"` (with `starting_deck` `.pptx`, optional `keep_slides` to shorten/reorder, and targeted `edits`).
- Register every paper/table/figure source under `sources[]` with `id`, `file`, `locator`, and `evidence_kind`.
- Use `**Lead-in phrase:** concise point` for crisp scannable bullets (≤4–5 per slide), real placeholder `idx` indices from `template_inventory.json`, and structured `notes` (`guide`, `figure_reading`, `transition`, `caveats`, `questions`).

Compile to native editable PPTX + evidence map + standalone speaker script:

```bash
python3 "$SKILL_DIR/scripts/build_deck.py" build \
  /app/work/slide_plan.json /app/output/presentation.pptx \
  --out-map /app/output/slide_evidence_map.json \
  --out-notes /app/output/speaker_notes.md
cp /app/work/slide_plan.json /app/output/slide_plan.json
```

Review `warnings` in `slide_evidence_map.json` (crowding, speaking-rate pacing, notes-vs-slide overlap, template preservation). Treat warnings as helpful quality signals—fix genuine crowding or pacing issues without dropping essential scientific evidence.

### Step 4 — Native Office Render, Contact Sheet & Visual/Geometric Audit

```bash
python3 "$SKILL_DIR/scripts/render_and_audit.py" \
  /app/output/presentation.pptx /app/output/preview \
  --dpi 150 \
  --map /app/output/slide_evidence_map.json \
  --out-report /app/output/render_audit.json
```

Inspect `/app/output/render_audit.json` and visually inspect `/app/output/preview/contact_sheet.png` (and individual `slide-*.png` files):
- Confirm `verdict != "FAIL"`, exact slide count match, zero blank slides, readable fonts, zero severe `shape_overlaps`, and zero `clipped_shapes`.
- If a slide is crowded or shapes overlap, tighten wording or adjust `box_inches` / layout choice in `/app/work/slide_plan.json`, rebuild, and re-render (1–2 quick passes).

### Step 5 — Assemble & Verify `/app/output/result.json`

```bash
python3 "$SKILL_DIR/scripts/build_result.py" \
  --case-json /input/case.json \
  --status completed \
  --summary "Concise factual summary of audience/time-adapted academic presentation, template preservation, evidence mapping, and rendered previews." \
  --pptx /app/output/presentation.pptx \
  --pdf /app/output/preview/presentation.pdf \
  --preview-dir /app/output/preview \
  --evidence-map /app/output/slide_evidence_map.json \
  --notes-md /app/output/speaker_notes.md \
  --render-audit /app/output/render_audit.json \
  --intake-json /app/work/intake_report.json \
  --plan-json /app/output/slide_plan.json \
  --out /app/output/result.json
```

If `/input/case.json` defines custom `output_contract` fields, write them to `/app/work/extra_fields.json` and pass `--extra-fields /app/work/extra_fields.json`. Verify `contract_check.all_verified == true`.

## 2. Exception Handling

Consult `$SKILL_DIR/references/troubleshooting.md` for full recovery commands:
- **Scanned/image-only PDF**: Run `tesseract` on rendered page PNGs in `/app/work/pdf_pages/` and log OCR in `uncertainties`.
- **Encrypted PDF or missing input**: Never guess; deliver verified partial output with `--status partial` (or `blocked`) and log exact missing items in `--uncertainty`.
- **Font substitution or renderer limits**: Log exact PDF fonts from `render_audit.json` transparently in `uncertainties`; never fabricate empty PDFs or mock screenshots.
