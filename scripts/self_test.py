#!/usr/bin/env python3
"""Comprehensive end-to-end verification suite for paper-to-ppt-forge.

Tests:
  1. Synthetic multi-page scientific PDF (with embedded figure + caption + table text),
     CSV table, PPTX + POTX templates, and case.json contract.
  2. paper_intake.py inspect & crop: SHA-256 hashes, page-indexed text, figure caption
     anchors, embedded figure auto-extraction, high-DPI crop, and template inventory.
  3. build_deck.py (mode='new' from POTX + PPTX): 4-slide 5-min interdisciplinary deck with
     native column chart, styled table, extracted figure image with caption, bold lead-in
     bullets, complementary speaker notes, speaker_notes.md, and template XML byte preservation.
  4. build_deck.py (mode='edit'): Starting deck adaptation with keep_slides shortening/reordering,
     cross-run split text replacement, and untouched slide XML byte-identity verification!
  5. render_and_audit.py: Native Office PDF export + per-slide PNGs + contact_sheet.png +
     canvas/font/overlap/expected-text verification (and optional persistent preview export).
  6. Adversarial error checks: over-time budget, over-slide limit, unknown evidence ID.
  7. build_result.py: Dynamic output_contract verification.
  8. Harbor submission package constraints: <=50 UTF-8 text files, <=500KB/file, <=2MB total,
     zero symlinks/binaries, valid SKILL.md frontmatter, SUBMISSION.md sections, GITHUB_URL.txt.
"""

from __future__ import annotations

import argparse
import copy
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any, Dict, List

SCRIPT_DIR = Path(__file__).resolve().parent
SKILL_ROOT = SCRIPT_DIR.parent


def run_py(script_path: Path, args: List[str], expect_ok: bool = True) -> subprocess.CompletedProcess:
    cmd = [sys.executable, str(script_path)] + args
    proc = subprocess.run(cmd, capture_output=True, text=True, timeout=180, check=False)
    if expect_ok and proc.returncode != 0:
        raise AssertionError(f"{script_path.name} failed (rc={proc.returncode}):\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}")
    if not expect_ok and proc.returncode == 0:
        raise AssertionError(f"{script_path.name} expected FAIL but exited 0:\nSTDOUT:\n{proc.stdout}")
    return proc


def create_synthetic_pdf_and_figure(in_dir: Path) -> Path:
    import fitz  # type: ignore
    import matplotlib  # type: ignore

    matplotlib.use("Agg")
    import matplotlib.pyplot as plt  # type: ignore

    # Generate a crisp synthetic plot PNG to embed inside the test PDF
    fig_png = in_dir / "_tmp_fig.png"
    fig, ax = plt.subplots(figsize=(4.5, 2.6), dpi=180)
    ax.plot([0, 24, 48, 72], [2.49, 2.46, 2.47, 2.45], marker="o", color="#0072B2", linewidth=2.0, label="Bi-Layer (Ours)")
    ax.plot([0, 24, 48, 72], [1.54, 1.12, 0.78, 0.55], marker="s", color="#D55E00", linewidth=2.0, label="Single-Layer")
    ax.set_xlabel("Continuous Operation (h)")
    ax.set_ylabel("Flux (kg m^-2 h^-1)")
    ax.set_title("72-h Stability in 10 wt% NaCl Brine (n=5)")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(frameon=False, fontsize=8)
    fig.tight_layout()
    fig.savefig(str(fig_png), dpi=180)
    plt.close(fig)

    pdf_path = in_dir / "synthetic_paper.pdf"
    doc = fitz.open()
    p1 = doc.new_page(width=612, height=792)
    p1.insert_text(
        (54, 72),
        "Bi-Layer Photothermal Hydrogel Accelerates 1-Sun Solar Desalination\n\n"
        "Abstract: Conventional single-layer solar evaporators suffer downward heat loss and salt\n"
        "fouling within 10 h. Our 0.4 mm CNT / 4.0 mm PVA-alginate bi-layer hydrogel achieves\n"
        "2.48 +/- 0.11 kg m^-2 h^-1 (92.6% efficiency) under 1-sun irradiation (n=5).\n\n"
        "1. Motivation\n"
        "Bulk water evaporates at 0.42 +/- 0.04 kg m^-2 h^-1 under 1.0 kW m^-2 light.\n"
        "Single-layer carbon sponge reaches 1.54 +/- 0.08 kg m^-2 h^-1 (71.2% eff.) before crusting.",
        fontsize=11,
    )
    p2 = doc.new_page(width=612, height=792)
    p2.insert_text((54, 60), "2. Experimental Results & 72-h Brine Stability", fontsize=12)
    p2.insert_image(fitz.Rect(72, 95, 520, 355), filename=str(fig_png))
    p2.insert_text(
        (72, 372),
        "Figure 2. Continuous 72-h evaporation flux in 10 wt% NaCl brine under 1-sun light (25 C, 45% RH, n=5).\n"
        "Bi-layer hydrogel sustains 2.45-2.49 kg m^-2 h^-1 with zero salt crusting, whereas single-layer drops 64%.\n\n"
        "Table 1. Summary of 1-Sun Performance Metrics (n=5).\n"
        "System | Flux (kg/m2/h) | Efficiency (%) | Salt Fouling Onset\n"
        "Bulk Water | 0.42 +/- 0.04 | 28.4 | N/A\n"
        "Single-Layer | 1.54 +/- 0.08 | 71.2 | 10 h\n"
        "Bi-Layer (Ours) | 2.48 +/- 0.11 | 92.6 | >72 h (none)\n\n"
        "3. Limitations: Indoor lab testing only; outdoor wind, natural seawater biofouling, and >30-day durability pending.",
        fontsize=10.5,
    )
    doc.save(str(pdf_path))
    doc.close()
    fig_png.unlink()
    return pdf_path


def verify_harbor_package(root: Path) -> Dict[str, Any]:
    files, symlinks, non_utf8, oversized = [], [], [], []
    total_bytes = 0
    for p in sorted(root.rglob("*")):
        if any(part in (".git", "__pycache__", ".pytest_cache") for part in p.parts):
            continue
        if p.is_symlink():
            symlinks.append(str(p.relative_to(root)))
            continue
        if not p.is_file():
            continue
        raw = p.read_bytes()
        sz = len(raw)
        total_bytes += sz
        rel = p.relative_to(root).as_posix()
        files.append({"path": rel, "bytes": sz})
        if sz > 500 * 1024:
            oversized.append(rel)
        try:
            if b"\x00" in raw:
                raise UnicodeDecodeError("utf-8", raw, 0, 1, "NUL")
            raw.decode("utf-8")
        except UnicodeDecodeError:
            non_utf8.append(rel)

    skill_txt = (root / "SKILL.md").read_text(encoding="utf-8") if (root / "SKILL.md").is_file() else ""
    fm_ok = skill_txt.startswith("---\n") and "name:" in skill_txt[:400] and "description:" in skill_txt[:600]
    sub_txt = (root / "SUBMISSION.md").read_text(encoding="utf-8") if (root / "SUBMISSION.md").is_file() else ""
    sub_ok = all(k in sub_txt for k in ("好任务", "好作品", "好效果"))
    gh_txt = (root / "GITHUB_URL.txt").read_text(encoding="utf-8").strip() if (root / "GITHUB_URL.txt").is_file() else ""
    gh_ok = gh_txt.startswith("https://github.com/")

    ok = len(files) <= 50 and total_bytes <= 2 * 1024 * 1024 and not symlinks and not non_utf8 and not oversized and fm_ok and sub_ok and gh_ok
    return {
        "ok": ok,
        "file_count": len(files),
        "max_files": 50,
        "total_bytes": total_bytes,
        "max_total_bytes": 2 * 1024 * 1024,
        "symlinks": symlinks,
        "non_utf8_files": non_utf8,
        "oversized_files": oversized,
        "skill_md_frontmatter_ok": fm_ok,
        "submission_md_ok": sub_ok,
        "github_url_ok": gh_ok,
    }


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--save-preview-dir", type=Path, default=None, help="Optional outside folder to copy rendered PNGs/contact sheet for visual review.")
    args = ap.parse_args()

    summary: Dict[str, Any] = {"tests": {}}

    with tempfile.TemporaryDirectory(prefix="paper_to_ppt_selftest_") as td:
        tmp = Path(td)
        in_dir, work_dir, out_dir = tmp / "input", tmp / "work", tmp / "output"
        in_dir.mkdir()
        work_dir.mkdir()
        out_dir.mkdir()

        # 1. Create synthetic test inputs (PDF with embedded figure, CSV, PPTX+POTX templates, case.json)
        pdf_path = create_synthetic_pdf_and_figure(in_dir)
        (in_dir / "performance.csv").write_text(
            "System,Flux_kg_m2_h,SD,Efficiency_pct\nBulk Water,0.42,0.04,28.4\nSingle-Layer,1.54,0.08,71.2\nBi-Layer (Ours),2.48,0.11,92.6\n",
            encoding="utf-8",
        )
        tpl_pptx = in_dir / "template.pptx"
        tpl_potx = in_dir / "template.potx"
        run_py(SKILL_ROOT / "examples" / "make_demo_template.py", [str(tpl_pptx), "--potx", str(tpl_potx)])
        case_json = in_dir / "case.json"
        case_json.write_text(
            json.dumps(
                {
                    "case_id": "selftest-ppt-01",
                    "audience": "interdisciplinary",
                    "max_slides": 4,
                    "max_seconds": 300,
                    "output_contract": {"required": ["case_id", "status", "editable_deck", "rendered_pdf", "slide_evidence_map", "uncertainties"]},
                },
                indent=2,
            ),
            encoding="utf-8",
        )

        # 2. paper_intake.py inspect + crop
        run_py(SCRIPT_DIR / "paper_intake.py", ["inspect", "--input-dir", str(in_dir), "--work-dir", str(work_dir)])
        intake = json.loads((work_dir / "intake_report.json").read_text(encoding="utf-8"))
        assert intake["case_id"] == "selftest-ppt-01"
        assert len(intake["pdfs"]) == 1 and intake["pdfs"][0]["page_count"] == 2
        assert len(intake["pdfs"][0]["figure_anchors"]) >= 2, f"Expected >=2 figure/table anchors, got {intake['pdfs'][0]['figure_anchors']}"
        assert len(intake["pdfs"][0]["extracted_figures"]) >= 1, "Expected embedded PDF image extraction"
        assert len(intake["presentations_summary"]) == 2

        crop_png = work_dir / "crops" / "fig2_crop.png"
        run_py(
            SCRIPT_DIR / "paper_intake.py",
            ["crop", str(pdf_path), str(crop_png), "--page", "2", "--rect", "68", "90", "525", "360", "--dpi", "220", "--report", str(work_dir / "crops" / "fig2_crop.json")],
        )
        assert crop_png.is_file() and crop_png.stat().st_size > 1000
        summary["tests"]["1_intake_and_crop"] = {
            "status": "PASS",
            "figure_anchors": len(intake["pdfs"][0]["figure_anchors"]),
            "extracted_figures": len(intake["pdfs"][0]["extracted_figures"]),
            "crop_ok": True,
        }

        # 3. Mode 'new' from POTX template with chart + styled table + extracted figure + notes
        plan = json.loads((SKILL_ROOT / "examples" / "sample_slide_plan.json").read_text(encoding="utf-8"))
        plan["input_id"] = "selftest-ppt-01"
        plan["template"] = str(tpl_potx)
        # Attach our real cropped PDF figure on Slide 2 right-hand side!
        plan["slides"][1]["layout"] = 5  # Title Only so we place bullets on left and figure on right cleanly
        plan["slides"][1].pop("placeholders", None)
        plan["slides"][1]["elements"] = [
            {
                "id": "txt_design_bullets",
                "kind": "text",
                "box_inches": [0.6, 1.65, 5.7, 4.9],
                "font_pt": 16,
                "text": "**Prior Bottleneck:** Single-layer sponges lose heat and crust within 10 h.\n**Top Absorber (0.4 mm):** CNT film localizes 1-sun heat at the surface.\n**Insulating Sponge (4.0 mm):** PVA/alginate blocks conductive heat loss.\n**Capillary Channels:** Sustain 72-h brine transport with overnight salt diffusion.",
                "evidence": ["S1", "S2"],
            },
            {
                "id": "img_fig2_stability",
                "kind": "image",
                "file": str(crop_png),
                "box_inches": [6.6, 1.65, 6.1, 4.7],
                "figure": "Fig. 2",
                "caption": "Fig. 2: Continuous 72-h flux stability in 10 wt% NaCl brine (n=5). Source: synthetic_paper.pdf p. 2",
                "evidence_kind": "experimental_data",
                "evidence": ["S3"],
            },
        ]
        plan_path = work_dir / "slide_plan.json"
        plan_path.write_text(json.dumps(plan, indent=2), encoding="utf-8")

        out_pptx = out_dir / "presentation.pptx"
        out_map = out_dir / "slide_evidence_map.json"
        out_notes = out_dir / "speaker_notes.md"
        run_py(SCRIPT_DIR / "build_deck.py", ["build", str(plan_path), str(out_pptx), "--out-map", str(out_map), "--out-notes", str(out_notes)])
        mdata = json.loads(out_map.read_text(encoding="utf-8"))
        assert mdata["slides_total"] == 4
        assert mdata["template_preserved_intact"] is True
        assert mdata["template_xml_parts_verified"] >= 10
        assert out_notes.is_file() and "## Timing Schedule" in out_notes.read_text(encoding="utf-8")
        summary["tests"]["2_mode_new_from_potx"] = {
            "status": "PASS",
            "slides_total": mdata["slides_total"],
            "template_xml_parts_verified": mdata["template_xml_parts_verified"],
            "warnings": mdata["warnings"],
        }

        # 4. Native Office render & geometric/visual audit
        prev_dir = out_dir / "preview"
        audit_path = out_dir / "render_audit.json"
        run_py(
            SCRIPT_DIR / "render_and_audit.py",
            [
                str(out_pptx),
                str(prev_dir),
                "--dpi",
                "144",
                "--map",
                str(out_map),
                "--expect",
                "1=Bi-Layer Photothermal Hydrogel",
                "--expect",
                "3=92.6",
                "--out-report",
                str(audit_path),
            ],
        )
        adata = json.loads(audit_path.read_text(encoding="utf-8"))
        assert adata["verdict"] == "PASS", f"Expected PASS, got {adata['verdict']}: errors={adata['errors']} warnings={adata['warnings']}"
        assert (prev_dir / "contact_sheet.png").is_file()
        summary["tests"]["3_render_and_audit"] = {
            "verdict": adata["verdict"],
            "renderer": adata["renderer"],
            "slides_rendered": adata["slides_total"],
            "contact_sheet_px": adata["contact_sheet"]["pixel_size"],
        }

        if args.save_preview_dir:
            args.save_preview_dir.mkdir(parents=True, exist_ok=True)
            for p in prev_dir.glob("*.png"):
                shutil.copyfile(p, args.save_preview_dir / p.name)

        # 5. Mode 'edit': shorten 4->3 slides via keep_slides + cross-run text edit on slide 4 + untouched slide XML check!
        # First deliberately split Slide 4's title across two XML runs to prove cross-run edit resilience!
        from pptx import Presentation  # type: ignore

        split_start = work_dir / "starting_split.pptx"
        prs_s = Presentation(str(out_pptx))
        t4 = prs_s.slides[3].shapes.title
        t4_id = t4.shape_id
        t4.text_frame.clear()
        p = t4.text_frame.paragraphs[0]
        r1 = p.add_run()
        r1.text = "Takeaway & Open "
        r2 = p.add_run()
        r2.text = "Validation Gaps Before Field Deployment"
        prs_s.save(str(split_start))

        edit_plan = {
            "mode": "edit",
            "input_id": "selftest-ppt-01-edit",
            "audience": "executive_industry",
            "starting_deck": str(split_start),
            "keep_slides": [1, 3, 4],
            "slide_count": 3,
            "sources": plan["sources"],
            "slides": [
                {
                    "id": "edit_s4",
                    "slide": 4,
                    "role": "limitations",
                    "evidence": ["S4"],
                    "edits": [
                        {
                            "shape_id": t4_id,
                            "before": "Open Validation Gaps",
                            "after": "Field Deployment Roadmap",
                            "evidence": ["S4"],
                        }
                    ],
                }
            ],
        }
        edit_plan_p = work_dir / "edit_plan.json"
        edit_plan_p.write_text(json.dumps(edit_plan, indent=2), encoding="utf-8")
        edited_pptx = out_dir / "presentation_edited.pptx"
        edit_map_p = out_dir / "edit_map.json"
        run_py(SCRIPT_DIR / "build_deck.py", ["build", str(edit_plan_p), str(edited_pptx), "--out-map", str(edit_map_p)])
        em = json.loads(edit_map_p.read_text(encoding="utf-8"))
        assert em["slides_total"] == 3
        assert em["removed_original_slides"] == [2]
        assert em["untouched_original_slides_verified"] == [1, 3]
        assert em["slides"][0]["edits"][0]["mode"] == "cross_run_paragraph"
        assert "Field Deployment Roadmap" in Presentation(str(edited_pptx)).slides[2].shapes.title.text
        summary["tests"]["4_mode_edit_keep_and_cross_run"] = {
            "status": "PASS",
            "slides_after_shorten": em["slides_total"],
            "untouched_verified": em["untouched_original_slides_verified"],
            "edit_mode": em["slides"][0]["edits"][0]["mode"],
        }

        # 6. Adversarial checks (must exit non-zero)
        bad_time = copy.deepcopy(plan)
        bad_time["max_seconds"] = 100
        (work_dir / "bad_time.json").write_text(json.dumps(bad_time), encoding="utf-8")
        run_py(SCRIPT_DIR / "build_deck.py", ["build", str(work_dir / "bad_time.json"), str(work_dir / "bt.pptx"), "--out-map", str(work_dir / "bt.json")], expect_ok=False)

        bad_cnt = copy.deepcopy(plan)
        bad_cnt["max_slides"] = 2
        (work_dir / "bad_cnt.json").write_text(json.dumps(bad_cnt), encoding="utf-8")
        run_py(SCRIPT_DIR / "build_deck.py", ["build", str(work_dir / "bad_cnt.json"), str(work_dir / "bc.pptx"), "--out-map", str(work_dir / "bc.json")], expect_ok=False)

        bad_ev = copy.deepcopy(plan)
        bad_ev["slides"][0]["evidence"] = ["UNKNOWN_SOURCE"]
        (work_dir / "bad_ev.json").write_text(json.dumps(bad_ev), encoding="utf-8")
        run_py(SCRIPT_DIR / "build_deck.py", ["build", str(work_dir / "bad_ev.json"), str(work_dir / "be.pptx"), "--out-map", str(work_dir / "be.json")], expect_ok=False)
        summary["tests"]["5_adversarial_3_gates"] = "PASS (3/3 caught: over-time, over-slides, unknown evidence)"

        # 7. Dynamic output_contract assembly
        res_out = out_dir / "result.json"
        run_py(
            SCRIPT_DIR / "build_result.py",
            [
                "--case-json", str(case_json),
                "--status", "completed",
                "--pptx", str(out_pptx),
                "--pdf", str(prev_dir / "presentation.pdf"),
                "--preview-dir", str(prev_dir),
                "--evidence-map", str(out_map),
                "--notes-md", str(out_notes),
                "--render-audit", str(audit_path),
                "--intake-json", str(work_dir / "intake_report.json"),
                "--plan-json", str(plan_path),
                "--out", str(res_out),
            ],
        )
        rdata = json.loads(res_out.read_text(encoding="utf-8"))
        assert rdata["contract_check"]["all_verified"] is True
        summary["tests"]["6_build_result_contract"] = "PASS"

    # 8. Harbor package check
    pkg = verify_harbor_package(SKILL_ROOT)
    summary["package_constraints"] = pkg
    assert pkg["ok"], f"Harbor package check failed: {pkg}"

    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
