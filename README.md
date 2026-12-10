# `paper-to-ppt-forge` — Audience- & Duration-Adapted Academic Presentation Skill

`paper-to-ppt-forge` is a deterministic, evidence-traceable Agent Skill that converts scientific papers (PDF, text, data tables) or adapts existing `.pptx` starting decks into **audience- and time-budgeted, template-preserving, editable native PowerPoint (`.pptx`) presentations** with verified **PDF / PNG rendered previews**, **complementary speaker notes**, and **page-level evidence mapping**.

```
Paper PDF / Tables / PPTX or POTX Template / Starting Deck
   │
   ▼  [1] paper_intake.py inspect  ──► SHA-256 hashes, page-indexed PDF text,
   │                                   Figure/Table anchors, embedded figure extraction,
   │                                   PPTX/POTX master/layout/placeholder inventory
   │
   ├──► (Optional) paper_intake.py crop ──► High-DPI lossless PDF figure crop + receipt
   │
   ▼  [2] build_deck.py build      ──► Native editable .pptx (new from POTX/PPTX OR edit/shorten),
   │                                   C14N master/theme & untouched-slide XML verification,
   │                                   slide_evidence_map.json + speaker_notes.md + pacing audit
   │
   ▼  [3] render_and_audit.py      ──► Native Office PDF export (LibreOffice / PowerPoint),
   │                                   per-slide PNGs + contact_sheet.png + overlap/font/canvas QA
   │
   ▼  [4] build_result.py          ──► Dynamic /input/case.json output_contract -> result.json
```

## Key Capabilities

1. **Audience × Duration Narrative Adaptation (`references/audience_profiles.json`)**:
   - Concrete pacing & density profiles for 4 audiences (`domain_specialist`, `interdisciplinary`, `committee_defense`, `executive_industry`) and 4 durations (`5 / 10 / 15 / 25 min`), plus automated speaking-rate pacing (EN ~145 wpm / ZH ~220 cpm) and notes-vs-slide redundancy checks.
2. **Evidence-First Intake & Automated Figure Extraction (`scripts/paper_intake.py`)**:
   - Page-indexed PDF extraction (`pdf_page`, `printed_label`, `needs_ocr` detection), automatic `Figure`/`Table` caption coordinate anchoring, embedded PDF figure image extraction, reference page thumbnails, exact high-DPI `crop`, CSV/XLSX profiling, and full `.pptx`/`.potx` template/slide inventory.
3. **Master-Preserving Native PPTX Builder & Resilient Editor (`scripts/build_deck.py`)**:
   - Preserves `.pptx`/`.potx` masters, layouts, themes, logos, and footers (verified by canonical C14N XML SHA-256 before/after save) with clean 16:9 widescreen fallback when no template is provided.
   - Full `edit` mode with `keep_slides`/`delete_slides` slide shortening & reordering, **cross-run safe text replacement**, and untouched-slide XML byte-identity verification.
   - 5 native editable chart types (`column`, `stacked_column`, `bar`, `line`, `scatter`) with colorblind-safe Okabe-Ito colors, styled native tables, aspect-preserving source images with captions, inline `**bold lead-in:**` formatting, subtle source citation footers, and complementary native speaker notes + `speaker_notes.md`.
4. **Native Office Rendering, Contact Sheet & Overlap Audit (`scripts/render_and_audit.py`)**:
   - Cascades across LibreOffice Impress (`soffice`/`libreoffice`) and Microsoft PowerPoint COM (`win32com`), renders per-slide PNGs + overview `contact_sheet.png`, verifies PDF page/canvas parity, font embedding, native object counts, expected text, and visible shape overlaps/canvas clipping.
5. **Dynamic Contract Assembly (`scripts/build_result.py`)**:
   - Reads `/input/case.json` dynamically to populate every required `output_contract` key, source hashes, change records, and honest uncertainties.

## Repository Structure

| Path | Role |
|---|---|
| `SKILL.md` | Agent-facing Skill manifest (YAML frontmatter + concise execution workflow) |
| `SUBMISSION.md` | Contest summary covering 好任务 / 好作品 / 好效果 |
| `README.md` | Documentation, architecture, CLI usage, dependencies, verification summary |
| `GITHUB_URL.txt` | Public GitHub repository link |
| `requirements.txt` | Python dependencies (`python-pptx`, `PyMuPDF`, `Pillow`, `lxml`) |
| `references/audience_profiles.json` | Audience × Duration narrative & speaking-rate profiles |
| `references/slide_plan_guide.md` | Complete `slide_plan.json` schema & copy-paste example |
| `references/troubleshooting.md` | Recovery playbooks (scanned/encrypted PDF, fonts, overlaps, renderers) |
| `scripts/paper_intake.py` | Input scanner, PDF text/anchor/figure extractor, cropper, template inventory |
| `scripts/build_deck.py` | Master-preserving PPTX builder, resilient editor, pacing & redundancy audits |
| `scripts/render_and_audit.py` | Native Office PDF/PNG exporter, `contact_sheet.png`, geometric/font audit |
| `scripts/build_result.py` | Dynamic `/input/case.json` `output_contract` assembler & artifact verifier |
| `scripts/self_test.py` | Offline end-to-end & adversarial verification suite |
| `examples/` | Synthetic offline paper excerpt, template generator, slide plan, output guide |

## Quick Start & Verification

```bash
pip install -r requirements.txt
python3 scripts/self_test.py
```

### Verified Offline Self-Test Summary (Synthetic Suite)
- **1. Intake & Precision Crop**: Detected `2` figure/table anchors, auto-extracted `1` embedded PDF figure, verified 220 DPI exact region crop, and inventoried both `.pptx` and `.potx` templates (`PASS`).
- **2. Mode `new` from `.potx`**: Built 4-slide 16:9 widescreen deck with native column chart, styled table, cropped PDF figure + caption, bold lead-in bullets, complementary speaker notes, and `speaker_notes.md`; verified `25` canonical master/layout/theme XML parts intact with `0` warnings (`PASS`).
- **3. Native Office Render & Audit**: Exported via `Microsoft PowerPoint 16.0` → 4-page PDF, 4 slide PNGs, and `1528x658` `contact_sheet.png` with `verdict: PASS` (zero blank slides, zero shape overlaps, expected text verified).
- **4. Mode `edit` (Shorten + Cross-Run Patch)**: Shortened 4 → 3 slides via `keep_slides`, replaced text split across multiple XML runs (`cross_run_paragraph`), and verified original slides `[1, 3]` remained byte-identical (`PASS`).
- **5–7. Adversarial Gates, Contract & Harbor Audit**: Caught `3/3` constraint violations (over-time, over-slides, unknown evidence), verified dynamic `output_contract`, and passed Harbor package rules (`17/50` UTF-8 text files, `177 KB / 2 MB`, zero binaries/symlinks).

## Scope & Limitations

- **In Scope**: Narrative restructuring from scientific papers to academic slides, audience/time adaptation, page-level evidence mapping, template-preserving PPTX creation/editing, complementary speaker notes, and native PDF/PNG verification.
- **Out of Scope**: Statistical recomputation, custom artistic illustration, and manuscript prose editing.
- **Environment Dependencies**: Native PDF export requires LibreOffice Impress (`soffice`/`libreoffice`, standard in Linux containers) or Microsoft PowerPoint on Windows (`pywin32`); scanned PDFs require `tesseract` OCR.
