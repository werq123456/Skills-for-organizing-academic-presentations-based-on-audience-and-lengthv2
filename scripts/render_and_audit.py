#!/usr/bin/env python3
"""Native PPTX Renderer, Contact-Sheet Builder & Visual/Geometric Preflight Auditor.

Exports an editable PPTX through an installed Office engine (LibreOffice Impress or
Microsoft PowerPoint on Windows, or verifies a supplied native PDF), renders per-slide
PNGs and an overview contact_sheet.png, and runs non-destructive audits:
  - PPTX ZIP integrity & python-pptx round-trip readability
  - PDF page count & physical canvas dimension parity (+/- 1.5 pt)
  - Non-blank slide pixel check & PDF embedded font inventory
  - Native editability counts (text frames, charts, tables, pictures, speaker notes)
  - Visible content shape bounding-box overlap & out-of-canvas detection
  - Optional per-page expected text spot-checks (--expect PAGE=TEXT)
"""

from __future__ import annotations

import argparse
import hashlib
import importlib.util
import json
import math
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from zipfile import ZipFile

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE


def digest(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def export_libreoffice(soffice: str, pptx: Path, pdf_out: Path) -> None:
    with tempfile.TemporaryDirectory(prefix="ppt_lo_") as td:
        work = Path(td)
        cmd = [
            soffice,
            f"-env:UserInstallation={(work / 'profile').as_uri()}",
            "--headless",
            "--convert-to",
            "pdf:impress_pdf_Export",
            "--outdir",
            str(work),
            str(pptx),
        ]
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=150, check=False)
        gen = work / f"{pptx.stem}.pdf"
        if proc.returncode != 0 or not gen.is_file() or gen.stat().st_size < 100:
            raise RuntimeError((proc.stderr or proc.stdout).strip() or "LibreOffice produced no PDF")
        pdf_out.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(gen, pdf_out)


def export_powerpoint_win(pptx: Path, pdf_out: Path) -> str:
    import win32com.client  # type: ignore

    app = win32com.client.Dispatch("PowerPoint.Application")
    prior = app.Presentations.Count
    deck = None
    try:
        deck = app.Presentations.Open(str(pptx.resolve()), True, False, False)
        version = str(app.Version)
        pdf_out.parent.mkdir(parents=True, exist_ok=True)
        deck.SaveAs(str(pdf_out.resolve()), 32)  # ppSaveAsPDF = 32
        return version
    finally:
        if deck is not None:
            deck.Close()
        if prior == 0 and app.Presentations.Count == 0:
            app.Quit()


def export_pdf(pptx: Path, pdf_out: Path, backend: str) -> Tuple[str, List[str]]:
    failures: List[str] = []
    if backend in ("auto", "libreoffice"):
        exe = shutil.which("soffice") or shutil.which("libreoffice")
        if exe:
            try:
                export_libreoffice(exe, pptx, pdf_out)
                return f"LibreOffice Impress ({Path(exe).name})", failures
            except Exception as exc:
                failures.append(f"LibreOffice: {exc}")
        else:
            failures.append("LibreOffice not found on PATH")
    if backend in ("auto", "powerpoint") and os.name == "nt":
        try:
            ver = export_powerpoint_win(pptx, pdf_out)
            if pdf_out.is_file() and pdf_out.stat().st_size > 100:
                return f"Microsoft PowerPoint {ver}", failures
            failures.append("PowerPoint produced no PDF")
        except Exception as exc:
            failures.append(f"PowerPoint COM: {exc}")
    raise RuntimeError("No native PPTX->PDF renderer succeeded. " + " | ".join(failures))


def shape_is_visible_content(sh: Any, slide_w: float, slide_h: float) -> bool:
    if sh.left is None or sh.top is None or sh.width is None or sh.height is None:
        return False
    w = sh.width / 914400.0
    h = sh.height / 914400.0
    if w <= 0.05 or h <= 0.05:
        return False
    # Ignore full-bleed background panels
    if w >= slide_w * 0.88 and h >= slide_h * 0.78:
        return False
    if sh.has_chart or sh.has_table or sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
        return True
    if sh.has_text_frame and sh.text.strip():
        return True
    return False


def audit_slide_geometry(slide: Any, slide_w: float, slide_h: float) -> Tuple[List[Dict[str, Any]], List[str]]:
    boxes = []
    clipped: List[str] = []
    for sh in slide.shapes:
        if not shape_is_visible_content(sh, slide_w, slide_h):
            continue
        x = sh.left / 914400.0
        y = sh.top / 914400.0
        w = sh.width / 914400.0
        h = sh.height / 914400.0
        name = sh.name or f"shape_{sh.shape_id}"
        if x < -0.08 or y < -0.08 or x + w > slide_w + 0.08 or y + h > slide_h + 0.08:
            clipped.append(f"{name} [{x:.2f},{y:.2f},{w:.2f},{h:.2f}]")
        boxes.append((name, x, y, w, h))

    overlaps: List[Dict[str, Any]] = []
    for i in range(len(boxes)):
        na, ax, ay, aw, ah = boxes[i]
        area_a = aw * ah
        for j in range(i + 1, len(boxes)):
            nb, bx, by, bw, bh = boxes[j]
            ox = min(ax + aw, bx + bw) - max(ax, bx)
            oy = min(ay + ah, by + bh) - max(ay, by)
            if ox > 0.12 and oy > 0.12:
                inter = ox * oy
                min_area = max(1e-6, min(area_a, bw * bh))
                ratio = inter / min_area
                if ratio > 0.15:
                    overlaps.append({"a": na, "b": nb, "overlap_ratio": round(ratio, 3), "overlap_in": [round(ox, 2), round(oy, 2)]})
    return overlaps, clipped


def make_contact_sheet(png_paths: List[Path], out_path: Path, cols: int = 3, thumb_w: int = 480) -> Optional[Dict[str, Any]]:
    if not png_paths:
        return None
    thumbs = []
    for p in png_paths:
        with Image.open(p) as im:
            im = im.convert("RGB")
            ratio = thumb_w / max(1, im.width)
            th = max(1, int(round(im.height * ratio)))
            thumbs.append((p.stem, im.resize((thumb_w, th), Image.Resampling.LANCZOS)))
    max_th = max(im.height for _, im in thumbs)
    cols = min(cols, len(thumbs))
    rows = math.ceil(len(thumbs) / cols)
    pad = 22
    header_h = 26
    sheet_w = pad + cols * (thumb_w + pad)
    sheet_h = pad + rows * (max_th + header_h + pad)
    sheet = Image.new("RGB", (sheet_w, sheet_h), (244, 247, 250))
    draw = ImageDraw.Draw(sheet)

    for idx, (lbl, im) in enumerate(thumbs):
        r = idx // cols
        c = idx % cols
        x = pad + c * (thumb_w + pad)
        y = pad + r * (max_th + header_h + pad)
        draw.text((x + 4, y + 4), f"Slide {idx + 1} ({lbl})", fill=(15, 23, 42))
        sheet.paste(im, (x, y + header_h))
        draw.rectangle([x - 1, y + header_h - 1, x + im.width, y + header_h + im.height], outline=(148, 163, 184), width=1)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    sheet.save(str(out_path))
    return {"path": str(out_path), "pixel_size": [sheet_w, sheet_h], "slides_included": len(thumbs)}


def check_phrases(page: Any, phrases: List[str]) -> Dict[str, bool]:
    if not phrases:
        return {}
    norms = [" ".join((page.get_text(sort=s) or "").split()) for s in (False, True)]
    norms.extend(" ".join(str(b[4]).split()) for b in page.get_text("blocks") if b[6] == 0)
    return {ph: any(" ".join(ph.split()) in txt for txt in norms) for ph in phrases}


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("pptx", type=Path, help="Input editable .pptx file.")
    ap.add_argument("output_dir", type=Path, help="Directory for rendered PDF, slide PNGs, and contact_sheet.png.")
    ap.add_argument("--backend", choices=["auto", "libreoffice", "powerpoint"], default="auto")
    ap.add_argument("--existing-pdf", type=Path, default=None, help="Verify an already-exported native PDF.")
    ap.add_argument("--renderer", default=None, help="Renderer name/version when using --existing-pdf.")
    ap.add_argument("--dpi", type=int, default=150, help="Slide PNG rasterization DPI (72..300).")
    ap.add_argument("--expect", action="append", default=[], metavar="PAGE=TEXT", help="Expected text on 1-based page.")
    ap.add_argument("--map", dest="evidence_map", type=Path, default=None, help="Optional slide_evidence_map.json to cross-check.")
    ap.add_argument("--out-report", "--report", dest="out_report", type=Path, required=True, help="Output render_audit.json path.")
    ap.add_argument("--strict", action="store_true", help="Exit non-zero on advisory visual/overlap warnings too.")
    args = ap.parse_args()

    try:
        if not 72 <= args.dpi <= 300:
            raise ValueError("--dpi must be in 72..300")
        src = args.pptx.resolve()
        if not src.is_file():
            raise ValueError(f"PPTX not found: {src}")
        with ZipFile(src) as zf:
            bad = zf.testzip()
            if bad:
                raise ValueError(f"Corrupted PPTX zip entry: {bad}")

        prs = Presentation(str(src))
        n_slides = len(prs.slides)
        slide_w_in = prs.slide_width / 914400.0
        slide_h_in = prs.slide_height / 914400.0
        exp_pts = [prs.slide_width / 12700.0, prs.slide_height / 12700.0]

        expected: Dict[int, List[str]] = {}
        for spec in args.expect:
            p_str, txt = spec.split("=", 1)
            p_idx = int(p_str)
            if not 1 <= p_idx <= n_slides or not txt.strip():
                raise ValueError(f"Invalid --expect '{spec}'")
            expected.setdefault(p_idx, []).append(txt)

        out_dir = args.output_dir.resolve()
        out_dir.mkdir(parents=True, exist_ok=True)
        pdf_path = out_dir / f"{src.stem}.pdf"

        if args.existing_pdf:
            if not args.existing_pdf.is_file():
                raise ValueError(f"--existing-pdf not found: {args.existing_pdf}")
            if args.existing_pdf.resolve() != pdf_path:
                shutil.copyfile(args.existing_pdf, pdf_path)
            engine = args.renderer or "external_native_pdf"
            fallbacks: List[str] = []
        else:
            engine, fallbacks = export_pdf(src, pdf_path, args.backend)

        import fitz  # type: ignore

        errors: List[str] = []
        warnings: List[str] = []
        checks: List[Dict[str, Any]] = []
        png_paths: List[Path] = []

        with fitz.open(str(pdf_path)) as doc:
            if not doc.is_pdf or len(doc) != n_slides:
                errors.append(f"PDF has {len(doc)} pages for {n_slides} PPTX slides.")
            for idx, (page, slide) in enumerate(zip(doc, prs.slides), start=1):
                pts = [round(page.rect.width, 2), round(page.rect.height, 2)]
                size_ok = all(abs(a - b) <= 2.0 for a, b in zip(pts, exp_pts))
                if not size_ok:
                    warnings.append(f"Slide {idx}: PDF size {pts} pt differs from PPTX canvas {[round(v, 2) for v in exp_pts]} pt.")

                pix = page.get_pixmap(dpi=args.dpi, alpha=False)
                png_p = out_dir / f"slide-{idx:02d}.png"
                pix.save(str(png_p))
                png_paths.append(png_p)

                samples = pix.samples
                first_byte = samples[0] if samples else 255
                blank = (not page.get_contents()) or (not samples) or all(b == first_byte for b in samples[::17])
                if blank and samples:
                    blank = all(b == first_byte for b in samples)
                if blank:
                    errors.append(f"Slide {idx}: rendered PNG appears blank.")

                overlaps, clipped = audit_slide_geometry(slide, slide_w_in, slide_h_in)
                if overlaps:
                    warnings.append(f"Slide {idx}: {len(overlaps)} visible content overlap(s) detected: {overlaps[:3]}")
                if clipped:
                    warnings.append(f"Slide {idx}: shape(s) extend beyond slide canvas: {clipped[:3]}")

                t_checks = check_phrases(page, expected.get(idx, []))
                missing_txt = [k for k, ok in t_checks.items() if not ok]
                if missing_txt:
                    errors.append(f"Slide {idx}: expected text missing in rendered PDF: {missing_txt}")

                fonts = page.get_fonts()
                notes_tf = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
                checks.append(
                    {
                        "page": idx,
                        "title": slide.shapes.title.text.strip() if (slide.shapes.title and slide.shapes.title.text) else None,
                        "layout": slide.slide_layout.name,
                        "native_text_shapes": sum(1 for s in slide.shapes if s.has_text_frame and s.text.strip()),
                        "native_charts": sum(1 for s in slide.shapes if s.has_chart),
                        "native_tables": sum(1 for s in slide.shapes if s.has_table),
                        "pictures": sum(1 for s in slide.shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE),
                        "speaker_notes_present": bool(notes_tf and notes_tf.text.strip()),
                        "pdf_points": pts,
                        "size_matches_native": size_ok,
                        "pdf_selectable_chars": len((page.get_text("text") or "").strip()),
                        "pdf_fonts": sorted({f[3] for f in fonts if f[3]}),
                        "embedded_fonts": sorted({f[3] for f in fonts if f[0] and f[3] and doc.extract_font(f[0])[-1]}),
                        "shape_overlaps": overlaps,
                        "clipped_shapes": clipped,
                        "text_checks": t_checks,
                        "png": str(png_p),
                        "pixel_size": [pix.width, pix.height],
                        "png_sha256": digest(png_p),
                    }
                )

        contact_info = make_contact_sheet(png_paths, out_dir / "contact_sheet.png")

        # Optional cross-check with slide_evidence_map.json
        map_check = None
        if args.evidence_map and args.evidence_map.is_file():
            mdata = json.loads(args.evidence_map.read_text(encoding="utf-8-sig"))
            map_check = {
                "map_slides": mdata.get("slides_total"),
                "pptx_slides": n_slides,
                "slide_count_matches": mdata.get("slides_total") == n_slides,
                "template_preserved_intact": mdata.get("template_preserved_intact"),
                "timing": mdata.get("timing"),
            }

        verdict = "FAIL" if errors else ("WARN" if warnings else "PASS")
        report = {
            "verdict": verdict,
            "pptx": str(src),
            "pptx_sha256": digest(src),
            "pdf": str(pdf_path),
            "pdf_sha256": digest(pdf_path),
            "renderer": engine,
            "renderer_fallbacks": fallbacks,
            "slides_total": n_slides,
            "dpi": args.dpi,
            "contact_sheet": contact_info,
            "evidence_map_crosscheck": map_check,
            "checks": checks,
            "errors": errors,
            "warnings": warnings,
        }
        args.out_report.parent.mkdir(parents=True, exist_ok=True)
        args.out_report.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        print(
            json.dumps(
                {
                    "verdict": verdict,
                    "renderer": engine,
                    "slides_total": n_slides,
                    "pdf": str(pdf_path),
                    "contact_sheet": contact_info["path"] if contact_info else None,
                    "errors": errors,
                    "warnings": warnings,
                    "report": str(args.out_report),
                },
                ensure_ascii=False,
                indent=2,
            )
        )
        if errors or (args.strict and warnings):
            return 1
        return 0
    except Exception as exc:
        print(f"render_and_audit error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
