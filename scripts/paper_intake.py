#!/usr/bin/env python3
"""Evidence-First Paper, Template & Input Inspector + High-DPI PDF Figure Cropper.

Subcommands:
  inspect --input-dir /input --work-dir /app/work
      Scans all actual input files (case.json, task.md, PDFs, PPTX/POTX templates or
      starting decks, CSV/TSV/XLSX/JSON tables, images, Markdown/text), computes SHA-256
      fingerprints, extracts page-indexed PDF text + figure/table caption coordinates +
      embedded raster figures, inventories PPTX/POTX masters/layouts/placeholders/slides,
      and probes installed fonts and Office rendering backends.

  crop <paper.pdf> <out.png> --page N --rect X0 Y0 X1 Y1 [--dpi 240] [--report crop.json]
      Renders a high-DPI lossless PNG crop of an exact PDF point rectangle with auto-clamp
      and SHA-256 provenance receipt.
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import importlib.util
import json
import math
import os
import re
import shutil
import subprocess
import sys
from io import BytesIO
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from zipfile import ZipFile

from lxml import etree

CONTENT_NS = "{http://schemas.openxmlformats.org/package/2006/content-types}"
DRAWING_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
POTX_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
PPTX_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"

CAPTION_RE = re.compile(
    r"^\s*(?:(?:Extended\s+Data|Supplementary)\s+)?(?:Figure|Fig\.?|Table|Scheme|Box|图|表)\s*[S]?\d+[A-Za-z]?(?:[\.\:：\-\s]|$)",
    re.IGNORECASE,
)


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def discover_fonts() -> Dict[str, Any]:
    families: List[str] = []
    method = "none"
    fc_list = shutil.which("fc-list")
    if fc_list:
        try:
            proc = subprocess.run([fc_list, ":", "family"], capture_output=True, text=True, timeout=15, check=False)
            if proc.returncode == 0 and proc.stdout:
                seen = set()
                for line in proc.stdout.splitlines():
                    for part in line.split(","):
                        name = part.strip()
                        if name and name not in seen:
                            seen.add(name)
                            families.append(name)
                method = "fc-list"
        except Exception:
            pass
    if not families and os.name == "nt":
        win_fonts = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
        if win_fonts.exists():
            win_map = {
                "arial.ttf": "Arial", "calibri.ttf": "Calibri", "segoeui.ttf": "Segoe UI",
                "times.ttf": "Times New Roman", "msyh.ttc": "Microsoft YaHei",
                "simhei.ttf": "SimHei", "simsun.ttc": "SimSun", "deng.ttf": "DengXian",
            }
            for f in win_fonts.iterdir():
                m = win_map.get(f.name.lower())
                if m and m not in families:
                    families.append(m)
            method = "windows-fonts-dir"

    lower_set = {f.lower(): f for f in families}
    latin_pref = ["Arial", "Calibri", "Liberation Sans", "Carlito", "DejaVu Sans", "Noto Sans", "Helvetica"]
    cjk_pref = ["Noto Sans CJK SC", "Noto Sans SC", "WenQuanYi Micro Hei", "WenQuanYi Zen Hei", "Microsoft YaHei", "SimHei"]
    latin = [lower_set[k.lower()] for k in latin_pref if k.lower() in lower_set]
    cjk = [lower_set[k.lower()] for k in cjk_pref if k.lower() in lower_set]
    if not cjk:
        cjk = [f for f in families if any(t in f.lower() for t in ("cjk", "han sans", "wenquanyi", "yahei", "simhei", "heiti"))][:6]
    return {
        "method": method,
        "total_families": len(families),
        "latin_available": latin,
        "cjk_available": cjk,
    }


def probe_environment() -> Dict[str, Any]:
    cli_tools = ["soffice", "libreoffice", "pdftotext", "pdftoppm", "pdfinfo", "tesseract", "fc-list"]
    py_mods = ["pptx", "fitz", "PIL", "lxml", "pandas", "openpyxl", "matplotlib", "win32com"]
    return {
        "python_version": sys.version.split()[0],
        "platform": sys.platform,
        "cli": {t: shutil.which(t) for t in cli_tools},
        "python_packages": {m: bool(importlib.util.find_spec(m)) for m in py_mods},
        "fonts": discover_fonts(),
    }


def inches(emu: Optional[int]) -> Optional[float]:
    return round(emu / 914400.0, 4) if emu is not None else None


def load_pptx_or_potx(path: Path):
    from pptx import Presentation  # type: ignore

    if path.suffix.lower() == ".pptx":
        return Presentation(str(path))
    buf = BytesIO()
    with ZipFile(path) as src, ZipFile(buf, "w") as dst:
        ct = etree.fromstring(src.read("[Content_Types].xml"))
        for ov in ct.findall(f"{CONTENT_NS}Override"):
            if ov.get("ContentType") == POTX_TYPE:
                ov.set("ContentType", PPTX_TYPE)
        for name in src.namelist():
            dst.writestr(name, etree.tostring(ct) if name == "[Content_Types].xml" else src.read(name))
    buf.seek(0)
    return Presentation(buf)


def extract_theme_fonts(path: Path) -> Dict[str, Any]:
    fonts: Dict[str, Any] = {}
    try:
        with ZipFile(path) as zf:
            for name in sorted(zf.namelist()):
                if re.fullmatch(r"ppt/theme/theme\d+\.xml", name):
                    root = etree.fromstring(zf.read(name))
                    ns = {"a": DRAWING_NS}
                    maj_l = root.find(".//a:fontScheme/a:majorFont/a:latin", ns)
                    min_l = root.find(".//a:fontScheme/a:minorFont/a:latin", ns)
                    maj_ea = root.find(".//a:fontScheme/a:majorFont/a:ea", ns)
                    min_ea = root.find(".//a:fontScheme/a:minorFont/a:ea", ns)
                    fonts[name] = {
                        "major_latin": maj_l.get("typeface") if maj_l is not None else None,
                        "minor_latin": min_l.get("typeface") if min_l is not None else None,
                        "major_ea": maj_ea.get("typeface") if maj_ea is not None else None,
                        "minor_ea": min_ea.get("typeface") if min_ea is not None else None,
                    }
    except Exception:
        pass
    return fonts


def all_shapes(shapes):
    for s in shapes:
        yield s
        if hasattr(s, "shapes"):
            yield from all_shapes(s.shapes)


def inspect_presentation(path: Path) -> Dict[str, Any]:
    prs = load_pptx_or_potx(path)
    layout_list = []
    for mi, master in enumerate(prs.slide_masters):
        for li, layout in enumerate(master.slide_layouts):
            phs = []
            for p in layout.placeholders:
                phs.append(
                    {
                        "idx": p.placeholder_format.idx,
                        "type": str(p.placeholder_format.type),
                        "name": p.name,
                        "box_inches": [inches(p.left), inches(p.top), inches(p.width), inches(p.height)],
                    }
                )
            layout_list.append(
                {
                    "master": mi,
                    "index": li,
                    "name": layout.name,
                    "part": str(layout.part.partname).lstrip("/"),
                    "master_part": str(master.part.partname).lstrip("/"),
                    "placeholders": phs,
                }
            )
    slides_info = []
    for si, slide in enumerate(prs.slides, start=1):
        shapes_info = []
        for s in all_shapes(slide.shapes):
            shapes_info.append(
                {
                    "shape_id": s.shape_id,
                    "name": s.name,
                    "kind": str(s.shape_type),
                    "placeholder_idx": s.placeholder_format.idx if s.is_placeholder else None,
                    "box_inches": [inches(s.left), inches(s.top), inches(s.width), inches(s.height)],
                    "text": (s.text[:400] if s.has_text_frame and s.text else None),
                    "has_chart": bool(s.has_chart),
                    "has_table": bool(s.has_table),
                }
            )
        notes_txt = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes_txt = slide.notes_slide.notes_text_frame.text.strip()
        slides_info.append(
            {
                "slide_number": si,
                "slide_id": slide.slide_id,
                "slide_part": str(slide.part.partname).lstrip("/"),
                "layout": slide.slide_layout.name,
                "layout_part": str(slide.slide_layout.part.partname).lstrip("/"),
                "title": slide.shapes.title.text.strip() if (slide.shapes.title and slide.shapes.title.text) else None,
                "shapes": shapes_info,
                "notes_preview": notes_txt[:300] if notes_txt else None,
            }
        )
    return {
        "file": str(path),
        "filename": path.name,
        "sha256": sha256_file(path),
        "slide_inches": [inches(prs.slide_width), inches(prs.slide_height)],
        "slide_points": [round(prs.slide_width / 12700.0, 2), round(prs.slide_height / 12700.0, 2)],
        "theme_fonts": extract_theme_fonts(path),
        "masters_count": len(prs.slide_masters),
        "layouts_count": len(layout_list),
        "existing_slides_count": len(slides_info),
        "layouts": layout_list,
        "slides": slides_info,
    }


def extract_pdf_full(
    path: Path,
    work_dir: Path,
    max_pages: int = 40,
    render_dpi: int = 120,
    max_render_pages: int = 12,
) -> Dict[str, Any]:
    info: Dict[str, Any] = {
        "kind": "pdf",
        "file": str(path),
        "filename": path.name,
        "sha256": sha256_file(path),
        "size_bytes": path.stat().st_size,
        "extractor": None,
        "page_count": 0,
        "encrypted": False,
        "pages_summary": [],
        "figure_anchors": [],
        "extracted_figures": [],
        "rendered_reference_pages": [],
        "full_text_json": None,
        "warnings": [],
    }
    stem = re.sub(r"[^A-Za-z0-9_.-]+", "_", path.stem)
    fig_dir = work_dir / "extracted_figures"
    page_dir = work_dir / "pdf_pages"

    if importlib.util.find_spec("fitz") is not None:
        import fitz  # type: ignore

        try:
            with fitz.open(str(path)) as doc:
                info["extractor"] = "pymupdf"
                info["page_count"] = doc.page_count
                info["pdf_metadata"] = {k: str(v) for k, v in (doc.metadata or {}).items() if v}
                if doc.needs_pass:
                    info["encrypted"] = True
                    info["warnings"].append("PDF is encrypted/password-protected; cannot extract text without authorized copy.")
                    return info

                full_pages: List[Dict[str, Any]] = []
                rendered_count = 0
                seen_xrefs = set()

                for pno in range(1, min(doc.page_count, max_pages) + 1):
                    page = doc[pno - 1]
                    text = (page.get_text("text", sort=True) or "").strip()
                    status = "selectable_text_found" if len(text) >= 30 else "needs_ocr"
                    pw, ph = round(page.rect.width, 2), round(page.rect.height, 2)
                    full_pages.append(
                        {
                            "pdf_page": pno,
                            "printed_label": page.get_label(),
                            "rotation": page.rotation,
                            "size_points": [pw, ph],
                            "chars": len(text),
                            "status": status,
                            "text": text,
                        }
                    )
                    info["pages_summary"].append(
                        {
                            "pdf_page": pno,
                            "printed_label": page.get_label(),
                            "size_points": [pw, ph],
                            "chars": len(text),
                            "status": status,
                        }
                    )

                    # Detect Figure / Table caption anchor blocks with PDF point coordinates
                    page_anchors = []
                    for blk in page.get_text("blocks"):
                        if blk[6] != 0:
                            continue
                        btxt = " ".join(str(blk[4]).split())
                        if CAPTION_RE.match(btxt):
                            anc = {
                                "pdf_page": pno,
                                "printed_label": page.get_label(),
                                "rect_points": [round(blk[0], 1), round(blk[1], 1), round(blk[2], 1), round(blk[3], 1)],
                                "caption_preview": btxt[:220],
                            }
                            page_anchors.append(anc)
                            info["figure_anchors"].append(anc)

                    # Extract embedded raster figures (>= 80x80 px) with bbox & nearest caption
                    page_imgs = []
                    for img_idx, im in enumerate(page.get_images(full=True), start=1):
                        xref = im[0]
                        if xref in seen_xrefs:
                            continue
                        try:
                            base_im = doc.extract_image(xref)
                            iw, ih = int(base_im.get("width", 0)), int(base_im.get("height", 0))
                            if iw < 80 or ih < 80:
                                continue
                            seen_xrefs.add(xref)
                            ext = base_im.get("ext", "png").lower()
                            if ext not in ("png", "jpg", "jpeg"):
                                pix = fitz.Pixmap(doc, xref)
                                if pix.n - pix.alpha > 3:
                                    pix = fitz.Pixmap(fitz.csRGB, pix)
                                img_bytes = pix.tobytes("png")
                                ext = "png"
                            else:
                                img_bytes = base_im["image"]
                            fig_dir.mkdir(parents=True, exist_ok=True)
                            out_img = fig_dir / f"{stem}_p{pno:02d}_img{img_idx:02d}.{ext}"
                            out_img.write_bytes(img_bytes)
                            rects = page.get_image_rects(xref)
                            bbox = [round(rects[0].x0, 1), round(rects[0].y0, 1), round(rects[0].x1, 1), round(rects[0].y1, 1)] if rects else None
                            nearest_cap = None
                            if page_anchors and bbox:
                                best_anc = min(page_anchors, key=lambda a: abs(a["rect_points"][1] - bbox[3]))
                                nearest_cap = best_anc["caption_preview"]
                            rec = {
                                "pdf_page": pno,
                                "file": str(out_img),
                                "pixel_size": [iw, ih],
                                "bbox_points": bbox,
                                "nearest_caption": nearest_cap,
                                "sha256": sha256_file(out_img),
                            }
                            page_imgs.append(rec)
                            info["extracted_figures"].append(rec)
                        except Exception:
                            continue

                    # Render lightweight reference PNG on figure-bearing or needs_ocr pages
                    if (page_anchors or page_imgs or status == "needs_ocr") and rendered_count < max_render_pages:
                        page_dir.mkdir(parents=True, exist_ok=True)
                        out_p = page_dir / f"{stem}_p{pno:02d}.png"
                        pix = page.get_pixmap(dpi=render_dpi, alpha=False)
                        pix.save(str(out_p))
                        info["rendered_reference_pages"].append(
                            {"pdf_page": pno, "png": str(out_p), "dpi": render_dpi, "pixel_size": [pix.width, pix.height]}
                        )
                        rendered_count += 1

                if doc.page_count > max_pages:
                    info["warnings"].append(f"PDF has {doc.page_count} pages; extracted first {max_pages}. Read remaining pages directly if needed.")
                ocr_pages = [p["pdf_page"] for p in info["pages_summary"] if p["status"] == "needs_ocr"]
                if ocr_pages:
                    info["warnings"].append(f"Pages {ocr_pages} have minimal selectable text (needs_ocr); run tesseract or inspect rendered page PNGs.")

                full_txt_path = work_dir / f"pdf_text_{stem}.json"
                full_txt_path.write_text(
                    json.dumps(
                        {
                            "file": str(path),
                            "sha256": info["sha256"],
                            "page_count": doc.page_count,
                            "pages": full_pages,
                        },
                        ensure_ascii=False,
                        indent=2,
                    )
                    + "\n",
                    encoding="utf-8",
                )
                info["full_text_json"] = str(full_txt_path)
                return info
        except Exception as exc:
            info["warnings"].append(f"PyMuPDF extraction error: {exc}")

    # Fallback: pdftotext
    pdftotext = shutil.which("pdftotext")
    if pdftotext:
        proc = subprocess.run([pdftotext, "-layout", str(path), "-"], capture_output=True, text=True, timeout=30, check=False)
        if proc.returncode == 0:
            pages = [p.strip() for p in proc.stdout.split("\x0c") if p.strip()]
            info["extractor"] = "pdftotext"
            info["page_count"] = len(pages)
            full_pages = [{"pdf_page": i, "chars": len(t), "status": "selectable_text_found" if len(t) >= 30 else "needs_ocr", "text": t} for i, t in enumerate(pages, start=1)]
            full_txt_path = work_dir / f"pdf_text_{stem}.json"
            full_txt_path.write_text(json.dumps({"file": str(path), "pages": full_pages}, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
            info["full_text_json"] = str(full_txt_path)
            return info

    info["warnings"].append("No PDF extractor succeeded.")
    return info


def extract_tabular(path: Path) -> Dict[str, Any]:
    ext = path.suffix.lower()
    out: Dict[str, Any] = {"kind": "table", "file": str(path), "filename": path.name, "sha256": sha256_file(path), "sheets": [], "warnings": []}

    def profile_rows(name: str, headers: List[str], rows: List[Dict[str, Any]]) -> Dict[str, Any]:
        stats: Dict[str, Any] = {}
        for col in headers:
            vals = [str(r.get(col, "")).strip() for r in rows if r.get(col) is not None and str(r.get(col, "")).strip() != ""]
            nums = []
            for v in vals:
                try:
                    fv = float(v.replace(",", ""))
                    if math.isfinite(fv):
                        nums.append(fv)
                except ValueError:
                    pass
            if nums and len(nums) >= max(1, int(0.8 * len(vals))):
                stats[col] = {"type": "numeric", "count": len(nums), "min": min(nums), "max": max(nums)}
            else:
                uniq = sorted(set(vals))
                stats[col] = {"type": "categorical", "unique_count": len(uniq), "unique_values": uniq[:25]}
        return {"sheet": name, "columns": headers, "row_count": len(rows), "column_stats": stats, "sample_rows": rows[:6]}

    try:
        if ext in (".csv", ".tsv"):
            delim = "\t" if ext == ".tsv" else ","
            with path.open("r", encoding="utf-8-sig", newline="") as f:
                reader = csv.DictReader(f, delimiter=delim)
                out["sheets"].append(profile_rows("default", list(reader.fieldnames or []), list(reader)))
        elif ext in (".xlsx", ".xlsm", ".xls") and importlib.util.find_spec("pandas") is not None:
            import pandas as pd  # type: ignore

            xls = pd.ExcelFile(str(path))
            for sh in xls.sheet_names[:8]:
                df = xls.parse(sh)
                out["sheets"].append(profile_rows(str(sh), [str(c) for c in df.columns], df.to_dict(orient="records")))
    except Exception as exc:
        out["warnings"].append(f"Table parse error: {exc}")
    return out


def cmd_inspect(args: argparse.Namespace) -> int:
    in_dir = Path(args.input_dir)
    work_dir = Path(args.work_dir)
    work_dir.mkdir(parents=True, exist_ok=True)
    if not in_dir.exists():
        print(f"intake: input directory not found: {in_dir}", file=sys.stderr)
        return 1

    env = probe_environment()
    case_data: Optional[Dict[str, Any]] = None
    case_path = in_dir / "case.json"
    if case_path.exists():
        try:
            case_data = json.loads(case_path.read_text(encoding="utf-8-sig"))
        except Exception:
            case_data = None

    files_report: List[Dict[str, Any]] = []
    source_hashes: Dict[str, str] = {}
    templates_inventory: List[Dict[str, Any]] = []
    pdfs_info: List[Dict[str, Any]] = []
    tables_info: List[Dict[str, Any]] = []
    text_docs: List[Dict[str, Any]] = []
    images_info: List[Dict[str, Any]] = []

    for p in sorted(in_dir.rglob("*")):
        if not p.is_file() or any(part.startswith(".") for part in p.relative_to(in_dir).parts):
            continue
        rel = p.relative_to(in_dir).as_posix()
        fhash = sha256_file(p)
        source_hashes[rel] = fhash
        ext = p.suffix.lower()
        entry: Dict[str, Any] = {"relative_path": rel, "path": str(p), "size_bytes": p.stat().st_size, "sha256": fhash, "ext": ext}

        if ext == ".pdf":
            pinfo = extract_pdf_full(p, work_dir, max_pages=args.max_pdf_pages, render_dpi=args.render_dpi)
            entry["kind"] = "pdf"
            entry["page_count"] = pinfo["page_count"]
            entry["full_text_json"] = pinfo["full_text_json"]
            entry["figure_anchors_count"] = len(pinfo["figure_anchors"])
            entry["extracted_figures_count"] = len(pinfo["extracted_figures"])
            pdfs_info.append(pinfo)
        elif ext in (".pptx", ".potx"):
            tinfo = inspect_presentation(p)
            entry["kind"] = "presentation"
            entry["layouts_count"] = tinfo["layouts_count"]
            entry["existing_slides_count"] = tinfo["existing_slides_count"]
            templates_inventory.append(tinfo)
        elif ext in (".csv", ".tsv", ".xlsx", ".xlsm", ".xls"):
            tb = extract_tabular(p)
            entry["kind"] = "table"
            entry["sheets_count"] = len(tb["sheets"])
            tables_info.append(tb)
        elif ext in (".png", ".jpg", ".jpeg", ".tif", ".tiff", ".svg"):
            entry["kind"] = "image"
            images_info.append({"relative_path": rel, "path": str(p), "sha256": fhash})
        elif ext in (".md", ".txt", ".json", ".yaml", ".yml", ".tex"):
            txt = p.read_text(encoding="utf-8-sig", errors="replace")
            entry["kind"] = "text"
            entry["chars"] = len(txt)
            text_docs.append({"relative_path": rel, "path": str(p), "chars": len(txt), "preview": txt[:3000]})
        else:
            entry["kind"] = "other"
        files_report.append(entry)

    template_inv_path = work_dir / "template_inventory.json"
    if templates_inventory:
        template_inv_path.write_text(json.dumps({"presentations": templates_inventory}, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    report = {
        "case_id": (case_data.get("case_id") or case_data.get("id")) if isinstance(case_data, dict) else None,
        "case_json": case_data,
        "input_dir": str(in_dir),
        "work_dir": str(work_dir),
        "environment": env,
        "source_hashes": source_hashes,
        "files": files_report,
        "pdfs": pdfs_info,
        "presentations_inventory_path": str(template_inv_path) if templates_inventory else None,
        "presentations_summary": [
            {
                "filename": t["filename"],
                "path": t["file"],
                "slide_inches": t["slide_inches"],
                "layouts_count": t["layouts_count"],
                "existing_slides_count": t["existing_slides_count"],
                "theme_fonts": t["theme_fonts"],
            }
            for t in templates_inventory
        ],
        "tables": tables_info,
        "images": images_info,
        "text_docs": text_docs,
    }
    report_path = work_dir / "intake_report.json"
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    # Write concise scannable Markdown summary for fast agent intake
    md_lines = [
        f"# Intake Summary (`case_id`: `{report['case_id']}`)",
        "",
        f"- **Input files scanned**: {len(files_report)} (all SHA-256 hashed)",
        f"- **Office renderers**: soffice=`{env['cli']['soffice']}`, libreoffice=`{env['cli']['libreoffice']}`, win32com=`{env['python_packages']['win32com']}`",
        f"- **Installed fonts**: Latin={env['fonts']['latin_available'][:6]}, CJK={env['fonts']['cjk_available'][:4]}",
        "",
        "## Files Inventory",
    ]
    for f in files_report:
        md_lines.append(f"- `{f['relative_path']}` ({f['kind']}, {f['size_bytes']} bytes, sha256=`{f['sha256'][:12]}`)")
    if pdfs_info:
        md_lines += ["", "## PDFs & Figure/Table Anchors"]
        for p in pdfs_info:
            md_lines.append(
                f"- `{p['filename']}`: {p['page_count']} pages, full text -> `{p['full_text_json']}`, "
                f"{len(p['figure_anchors'])} caption anchors, {len(p['extracted_figures'])} extracted embedded images"
            )
            for anc in p["figure_anchors"][:15]:
                md_lines.append(f"  - p.{anc['pdf_page']} {anc['rect_points']}: {anc['caption_preview'][:120]}")
            for w in p["warnings"]:
                md_lines.append(f"  - WARNING: {w}")
    if templates_inventory:
        md_lines += ["", f"## PPTX / POTX Templates & Starting Decks (`{template_inv_path}`)"]
        for t in templates_inventory:
            md_lines.append(
                f"- `{t['filename']}`: {t['slide_inches'][0]}x{t['slide_inches'][1]} in, "
                f"{t['layouts_count']} layouts, {t['existing_slides_count']} existing slides"
            )
            for ly in t["layouts"][:12]:
                ph_str = ", ".join(f"idx={ph['idx']}({ph['name']})" for ph in ly["placeholders"])
                md_lines.append(f"  - Layout [{ly['master']}:{ly['index']}] `{ly['name']}`: {ph_str}")
    if tables_info:
        md_lines += ["", "## Tabular Data Files"]
        for tb in tables_info:
            for sh in tb["sheets"]:
                md_lines.append(f"- `{tb['filename']}` [{sh['sheet']}]: {sh['row_count']} rows, cols={sh['columns']}")

    md_path = work_dir / "intake_summary.md"
    md_path.write_text("\n".join(md_lines) + "\n", encoding="utf-8")

    print(
        json.dumps(
            {
                "status": "ok",
                "case_id": report["case_id"],
                "files_scanned": len(files_report),
                "pdfs": len(pdfs_info),
                "presentations": len(templates_inventory),
                "tables": len(tables_info),
                "intake_report": str(report_path),
                "intake_summary": str(md_path),
                "template_inventory": str(template_inv_path) if templates_inventory else None,
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0


def cmd_crop(args: argparse.Namespace) -> int:
    import fitz  # type: ignore

    pdf_path = Path(args.pdf)
    png_path = Path(args.png)
    if not pdf_path.exists():
        print(f"crop: PDF not found: {pdf_path}", file=sys.stderr)
        return 1
    if not 72 <= args.dpi <= 600:
        print("crop: DPI must be between 72 and 600.", file=sys.stderr)
        return 1

    with fitz.open(str(pdf_path)) as doc:
        if doc.needs_pass:
            print("crop: PDF is encrypted.", file=sys.stderr)
            return 1
        if not 1 <= args.page <= doc.page_count:
            print(f"crop: page {args.page} out of range 1..{doc.page_count}.", file=sys.stderr)
            return 1
        page = doc[args.page - 1]
        x0, y0, x1, y1 = args.rect
        # Auto-clamp gently to page.rect so minor point rounding never fails
        cx0 = max(page.rect.x0, min(page.rect.x1, x0))
        cy0 = max(page.rect.y0, min(page.rect.y1, y0))
        cx1 = max(page.rect.x0, min(page.rect.x1, x1))
        cy1 = max(page.rect.y0, min(page.rect.y1, y1))
        bounds = fitz.Rect(cx0, cy0, cx1, cy1)
        if not bounds.is_valid or bounds.is_empty or bounds.width < 4 or bounds.height < 4:
            print(f"crop: invalid or empty crop rectangle {args.rect} on page {args.page} ({list(page.rect)}).", file=sys.stderr)
            return 1
        pix = page.get_pixmap(dpi=args.dpi, clip=bounds, alpha=False)
        png_path.parent.mkdir(parents=True, exist_ok=True)
        pix.save(str(png_path))
        receipt = {
            "status": "ok",
            "source_pdf": str(pdf_path),
            "source_sha256": sha256_file(pdf_path),
            "page": args.page,
            "printed_label": page.get_label(),
            "rect_points": [round(bounds.x0, 2), round(bounds.y0, 2), round(bounds.x1, 2), round(bounds.y1, 2)],
            "dpi": args.dpi,
            "pixel_size": [pix.width, pix.height],
            "png": str(png_path),
            "png_sha256": sha256_file(png_path),
        }
    if args.report:
        rp = Path(args.report)
        rp.parent.mkdir(parents=True, exist_ok=True)
        rp.write_text(json.dumps(receipt, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(json.dumps(receipt, ensure_ascii=False, indent=2))
    return 0


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    sub = ap.add_subparsers(dest="command", required=True)

    sp_in = sub.add_parser("inspect", help="Inspect all inputs, PDFs, templates, tables, and environment.")
    sp_in.add_argument("--input-dir", required=True, help="Directory with /input files.")
    sp_in.add_argument("--work-dir", required=True, help="Work directory for extracted outputs.")
    sp_in.add_argument("--max-pdf-pages", type=int, default=40)
    sp_in.add_argument("--render-dpi", type=int, default=120)

    sp_cr = sub.add_parser("crop", help="Crop an exact PDF region to high-DPI PNG with provenance receipt.")
    sp_cr.add_argument("pdf", help="Source PDF path.")
    sp_cr.add_argument("png", help="Output PNG path.")
    sp_cr.add_argument("--page", type=int, required=True, help="1-based PDF page number.")
    sp_cr.add_argument("--rect", nargs=4, type=float, required=True, metavar=("X0", "Y0", "X1", "Y1"))
    sp_cr.add_argument("--dpi", type=int, default=240)
    sp_cr.add_argument("--report", default=None, help="Optional JSON crop receipt path.")

    args = ap.parse_args()
    if args.command == "inspect":
        return cmd_inspect(args)
    return cmd_crop(args)


if __name__ == "__main__":
    sys.exit(main())
