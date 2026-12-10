# Offline Illustrative Example Output Summary

This directory contains a purely synthetic offline example (`paper_excerpt.md`, `make_demo_template.py`, `sample_slide_plan.json`) demonstrating how to invoke `paper-to-ppt-forge` end-to-end without storing binary PPTX/PDF/PNG artifacts in the Skill package.

## Reproduce Locally

```bash
mkdir -p /tmp/ppt_demo
python3 examples/make_demo_template.py /tmp/ppt_demo/template.pptx --potx /tmp/ppt_demo/template.potx
python3 scripts/build_deck.py inspect /tmp/ppt_demo/template.pptx --report /tmp/ppt_demo/template_inventory.json
python3 scripts/build_deck.py build examples/sample_slide_plan.json /tmp/ppt_demo/demo.pptx \
  --out-map /tmp/ppt_demo/slide_evidence_map.json \
  --out-notes /tmp/ppt_demo/speaker_notes.md
python3 scripts/render_and_audit.py /tmp/ppt_demo/demo.pptx /tmp/ppt_demo/preview \
  --map /tmp/ppt_demo/slide_evidence_map.json \
  --out-report /tmp/ppt_demo/render_audit.json
```

## Expected Deliverables (Illustrative Synthetic Run)
- **Editable PPTX**: 4-slide 16:9 widescreen deck (`demo.pptx`), 290 s planned speaking time (within 300 s 5-minute budget), native column chart + styled table + bold lead-in bullets + subtle source citation footers + native speaker notes on every slide.
- **Rendered Exports**: Native PDF (`demo.pdf`, 4 pages, 960 x 540 pt), per-slide PNGs (`slide-01.png` .. `slide-04.png`), and `contact_sheet.png`.
- **Verification Ledgers**: `slide_evidence_map.json`, `speaker_notes.md`, and `render_audit.json` confirming zero blank pages, zero shape overlaps, and 100% template XML preservation.
