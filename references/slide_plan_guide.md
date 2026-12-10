# Slide Plan JSON Reference (`build_deck.py`)

Always inspect the actual template or starting deck first via `paper_intake.py inspect` (or `build_deck.py inspect <file.pptx> --report template_inventory.json`). Use exact layout indices/names, placeholder `idx` numbers, and `shape_id` values from that inventory.

## Top-Level Fields

| Field | Required | Description |
|---|---|---|
| `mode` | Yes | `"new"` (build fresh deck from supplied `.pptx`/`.potx` template, preserving masters/layouts/theme) or `"edit"` (adapt supplied `starting_deck` `.pptx`, keeping untouched slides intact). |
| `input_id` | Yes | Exact `case_id` from `/input/case.json`. |
| `audience` | Recommended | Audience description or profile key (`domain_specialist`, `interdisciplinary`, `committee_defense`, `executive_industry`). |
| `template` | Optional | Path to supplied `.pptx` or `.potx` template (relative to plan directory or absolute). If omitted in `"new"` mode, creates a clean 16:9 (`13.333 x 7.5 in`) native deck. |
| `starting_deck` | Required in `edit` | Path to original `.pptx` to revise/adapt. Never overwritten. |
| `keep_slides` | Optional (`edit`) | 1-based list of original slide numbers to keep (in desired order), e.g. `[1, 2, 4, 6, 8]`. Unlisted slides are cleanly removed when shortening a talk. |
| `delete_slides` | Optional (`edit`) | Alternative to `keep_slides`: 1-based list of original slides to drop. |
| `slide_count` | Optional | Exact required final slide count (validated hard). |
| `max_slides` | Optional | Maximum permitted slide count (validated hard). |
| `max_seconds` | Optional | Total talk duration budget in seconds (e.g., `600` for 10 min). |
| `language` | Optional | `"en"`, `"zh"`, or `"auto"` (auto-detected for speaking-rate pacing audit). |
| `show_citation_footer` | Optional | `true` (default) adds a subtle bottom-left source cue on new slides when no template footer placeholder is occupied; set `false` if template footer covers it. |
| `sources` | Yes | Array of `{ "id": "S1", "file": "paper.pdf", "locator": "p. 4, Fig. 2A", "evidence_kind": "experimental_data", "excerpt": "..." }`. |
| `slides` | Yes | Array of slide directives (new slides or edits to existing slides). |

## Per-Slide Directive Fields

| Field | Description |
|---|---|
| `id` | Unique identifier (`s01_title`, `s02_gap`, ...). |
| `slide` | Omit (or `null`) to create a new slide using `layout`. In `edit` mode, set to the **original 1-based slide number** (or post-filter number if using `keep_slides`, matched via original index before filtering!) to modify that existing slide. |
| `layout` | Required for new slides: layout integer index (`0`, `1`), layout name (`"Title and Content"`), or `{"master": 0, "index": 1}`. |
| `role` | Narrative role (`title`, `motivation`, `method`, `result_primary`, `ablation`, `limitations`, `conclusion`, `backup`). |
| `claim` | One concise, evidence-backed claim this slide proves (assertion headline). |
| `title` | Slide title text (for new slides; for existing slides use `edits` or `replace_title: true`). |
| `seconds` | Allocated speaking time in seconds (used for pacing & duration checks). |
| `evidence` | List of source IDs from `sources` (e.g. `["S1", "S2"]`). Required unless `uncertainty` is explicitly stated. |
| `placeholders` | `[{"idx": 1, "replace_existing": false, "paragraphs": [{"text": "**Key finding:** 32% gain (p < 0.01)", "level": 0, "font_pt": 16, "evidence": ["S2"]}]}]`. Use `**Lead-in:** body` for crisp scannable bold prefixes! |
| `elements` | Native `chart`, `table`, `image`, or `text` objects placed via `"placeholder": <idx>` OR `"box_inches": [left, top, width, height]`. |
| `edits` | (`edit` mode) `[{"shape_id": 5, "before": "old phrase", "after": "new phrase", "evidence": ["S3"]}]`. Works even when PowerPoint splits text across multiple XML runs! |
| `notes` | Structured speaker notes: `{"guide": "How to deliver this slide...", "figure_reading": "Point to the blue curve first...", "transition": "Next we verify...", "caveats": "Measured at n=12...", "questions": "If asked about X..."}`. **Do NOT repeat slide bullets verbatim!** |
| `uncertainty` | Optional honest note if a figure was unreadable, a value was omitted in the paper, or extraction was partial. |

## Supported Native `elements`

- **`chart`**: `chart_type` in `["column", "stacked_column", "bar", "line", "scatter"]`, `categories` (or `x_values` for `scatter`), `units` (value axis title), optional `category_title`, `series: [{"label": "...", "values": [...], "evidence": ["S2"]}]`, optional `data_labels: true`, `number_format: "0.0"`.
- **`table`**: `rows: [["Metric", "Baseline", "Ours"], ["F1 (%)", "74.2", "82.6"]]`, optional `header_fill: "#1B365D"`, `font_pt: 13`, `col_widths_inches: [...]`.
- **`image`**: `file: "/app/work/crops/fig2.png"`, `figure: "Fig. 2A"`, `caption: "Fig. 2A: Dose response (mean +/- SD, n=3). Source: paper.pdf p. 5"`, `evidence_kind: "experimental_data"`, `evidence: ["S2"]`. Fits proportionally with zero stretching or cropping!
- **`text`**: `text: "..."`, optional `font_pt: 14`, `bold: false`, `color_hex: "#1E293B"`.

## Minimal Copy-Paste Example (`mode: "new"`)

```json
{
  "mode": "new",
  "input_id": "demo-case-01",
  "audience": "interdisciplinary",
  "template": "/input/template.pptx",
  "max_slides": 6,
  "max_seconds": 300,
  "sources": [
    { "id": "S1", "file": "paper.pdf", "locator": "p. 1, Abstract", "evidence_kind": "method_spec" },
    { "id": "S2", "file": "paper.pdf", "locator": "p. 4, Table 1", "evidence_kind": "experimental_data" }
  ],
  "slides": [
    {
      "id": "s01_title",
      "layout": 0,
      "role": "title",
      "title": "Fast Solar-Driven Water Purification via Bi-Layer Hydrogel",
      "claim": "Bi-layer photothermal hydrogel doubles solar evaporation flux at 1 sun.",
      "seconds": 30,
      "evidence": ["S1"],
      "placeholders": [
        { "idx": 1, "paragraphs": [{ "text": "Adapted from paper.pdf | 5-Min Interdisciplinary Talk", "evidence": ["S1"] }] }
      ],
      "notes": {
        "guide": "Open with the clean-water bottleneck and state our single headline gain right away.",
        "transition": "Let us look at why existing single-layer absorbers stall."
      }
    },
    {
      "id": "s02_results",
      "layout": 1,
      "role": "result_primary",
      "title": "Bi-Layer Design Doubles Flux Under 1-Sun Irradiation",
      "claim": "Evaporation rate reaches 2.42 vs 1.18 kg m^-2 h^-1 for control (n=5).",
      "seconds": 95,
      "evidence": ["S2"],
      "elements": [
        {
          "id": "c_flux",
          "kind": "chart",
          "chart_type": "column",
          "box_inches": [0.8, 1.8, 6.2, 4.4],
          "categories": ["Control", "Single-Layer", "Bi-Layer (Ours)"],
          "units": "Evaporation Flux (kg m^-2 h^-1)",
          "data_labels": true,
          "number_format": "0.00",
          "series": [{ "label": "1-Sun Flux", "values": [1.18, 1.65, 2.42], "evidence": ["S2"] }],
          "evidence": ["S2"]
        }
      ],
      "notes": {
        "guide": "Walk from left to right across the three bars to contrast our bi-layer gain against baseline.",
        "caveats": "Measured at 25 C ambient, 45% RH, n=5 independent replicates.",
        "questions": "If asked about salt fouling, cite the 7-day brine stability test in Section 3.3."
      }
    }
  ]
}
```
