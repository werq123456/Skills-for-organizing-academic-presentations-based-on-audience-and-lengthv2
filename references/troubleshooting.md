# Troubleshooting & Edge-Case Playbook

1. **Scanned or Image-Only PDF (`status: "needs_ocr"`)**:
   - `paper_intake.py` automatically flags pages with <30 selectable characters.
   - Render those pages with `pdftoppm -png -r 300 input.pdf /app/work/ocr_page` (or use `paper_intake.py`'s rendered page PNGs) and run `tesseract /app/work/ocr_page-1.png stdout` (add `-l chi_sim+eng` for Chinese PDFs). Log OCR usage in `uncertainties`.

2. **Encrypted or Password-Protected PDF**:
   - Never fabricate content from the title or metadata. Mark `status: "blocked"` or `"partial"` in `build_result.py` and record the exact file name and error in `uncertainties`.

3. **Composite Vector Figures in PDF (Not Stored as Single Embedded Raster)**:
   - Many LaTeX/Matplotlib papers draw figures as vector paths, so `extracted_figures/` won't have a single raster file for them.
   - Use the `figure_anchors` coordinates in `intake_report.json` + the rendered reference page PNG in `/app/work/pdf_pages/` to crop cleanly with:
     `python3 "$SKILL_DIR/scripts/paper_intake.py" crop /input/paper.pdf /app/work/crops/fig2.png --page 4 --rect X0 Y0 X1 Y1 --dpi 240 --report /app/work/crops/fig2.json`
   - Keep the figure's original encoding when redrawing would lose annotations, error bars, or microscopy detail.

4. **Formulas Stored as Images or Broken Ligatures**:
   - Inspect the rendered PDF page PNG directly; if a formula cannot be reliably transcribed as Unicode text, crop the clean formula region via `paper_intake.py crop` and place it as an `image` element with its exact equation number cited.

5. **Shortening or Reordering a Starting Deck (`mode: "edit"`)**:
   - Use `"keep_slides": [1, 2, 4, 7]` (1-based original slide indices) in `slide_plan.json` to keep only the required slides in the target order without breaking masters, themes, or untouched slides.
   - Always check `template_inventory.json` for exact `shape_id` values before writing `edits`.

6. **Text Overflow, Crowding, or Shape Overlaps in `render_audit.json`**:
   - First **shorten bullet wording** into crisp telegraphic phrases (move detailed qualifications into `notes.guide` or `notes.caveats`) rather than shrinking fonts below 14 pt.
   - If an added image/chart overlaps a body placeholder, switch to a two-column layout from `template_inventory.json` or explicitly size `box_inches` to the right half (`left >= 6.8 in` on 16:9) while keeping bullets in the left column.

7. **Missing Fonts / CJK Font Substitution in LibreOffice**:
   - Check `intake_report.json -> environment.fonts` (`fc-list`) and `render_audit.json -> checks[].pdf_fonts`.
   - Prefer the template's inherited theme fonts; if LibreOffice substitutes a missing commercial font (e.g. Calibri -> Carlito/Liberation Sans) or lacks a CJK font, log the exact substitution honestly in `uncertainties` and visually inspect the rendered PNGs to verify zero tofu boxes or line-wrap overflow.

8. **No Office Renderer Available or Export Failure**:
   - `render_and_audit.py` automatically cascades across `soffice`/`libreoffice` (Linux/macOS/Windows) and Microsoft PowerPoint COM (`win32com` on Windows). If both fail, report the exact renderer failure honestly in `result.json` (never fabricate empty PDFs or mock screenshots).
