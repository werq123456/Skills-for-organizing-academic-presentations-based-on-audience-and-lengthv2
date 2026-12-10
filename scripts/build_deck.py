#!/usr/bin/env python3
"""Evidence-Bound Native Academic PPTX Builder & Source-Preserving Editor.

Features:
  - Preserves supplied .pptx / .potx masters, layouts, themes, logos & footers byte-for-byte
    (verified via canonical C14N SHA-256 checksums before and after save).
  - Clean 16:9 widescreen native fallback when no template is supplied.
  - Full edit/adapt mode: keep_slides / delete_slides / reordering, cross-run safe targeted
    text edits (never crashes when PowerPoint splits text across XML runs), untouched slide
    XML byte-identity verification, and appending new slides.
  - Rich native objects: 5 chart types (column, stacked_column, bar, line, scatter) with
    Okabe-Ito colorblind-safe styling, publication-styled native tables, aspect-preserving
    images with clean caption bars, inline **bold lead-in:** paragraph styling, and optional
    subtle slide-level source citation footers.
  - Structured complementary speaker notes written to PPTX notes pane AND standalone
    speaker_notes.md, with automated speaking-rate pacing & notes-vs-slide redundancy audits.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import math
import re
import sys
from io import BytesIO
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from zipfile import ZipFile

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.util import Inches, Pt

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))
from paper_intake import inspect_presentation, load_pptx_or_potx  # noqa: E402

VERSION = "2.0.0"
ID_RE = re.compile(r"[A-Za-z_][A-Za-z0-9_.-]*\Z")
TEMPLATE_PART_RE = re.compile(r"ppt/(slideMasters|slideLayouts|theme)/.*\.(xml|rels)\Z")
SLIDE_PART_RE = re.compile(r"ppt/slides/slide\d+\.xml\Z")
CJK_RE = re.compile(r"[\u3000-\u303F\u3400-\u4DBF\u4E00-\u9FFF\uF900-\uFAFF]")
BOLD_LEAD_RE = re.compile(r"^\*\*([^*]+)\*\*(.*)$", re.DOTALL)

OKABE_ITO_HEX = ["0072B2", "D55E00", "009E73", "CC79A7", "E69F00", "56B4E9", "334155"]


def require(ok: bool, msg: str) -> None:
    if not ok:
        raise ValueError(msg)


def digest(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def parse_rgb(hex_str: str) -> RGBColor:
    s = hex_str.strip().lstrip("#")
    if len(s) == 3:
        s = "".join(c * 2 for c in s)
    return RGBColor(int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))


def inches(emu: Optional[int]) -> Optional[float]:
    return round(emu / 914400.0, 4) if emu is not None else None


def geometry(shape: Any) -> List[Optional[float]]:
    return [inches(getattr(shape, k, None)) for k in ("left", "top", "width", "height")]


def finite_nums(vals: List[Any]) -> bool:
    return all(isinstance(v, (int, float)) and not isinstance(v, bool) and math.isfinite(v) for v in vals)


def canonical_parts(path: Path, pattern: re.Pattern) -> Dict[str, str]:
    with ZipFile(path) as zf:
        return {
            name: hashlib.sha256(etree.tostring(etree.fromstring(zf.read(name)), method="c14n")).hexdigest()
            for name in zf.namelist()
            if pattern.fullmatch(name)
        }


def all_shapes(shapes):
    for s in shapes:
        yield s
        if hasattr(s, "shapes"):
            yield from all_shapes(s.shapes)


def index_items(items: List[Dict[str, Any]], label: str) -> Dict[str, Dict[str, Any]]:
    out: Dict[str, Dict[str, Any]] = {}
    for item in items:
        ident = item.get("id")
        require(isinstance(ident, str) and bool(ID_RE.fullmatch(ident)), f"{label}: invalid id {ident!r}")
        require(ident not in out, f"{label}: duplicate id {ident!r}")
        out[ident] = item
    return out


def resolve_refs(item: Dict[str, Any], sources: Dict[str, Dict[str, Any]], label: str) -> List[str]:
    ids = item.get("evidence", [])
    require(isinstance(ids, list) and all(k in sources for k in ids), f"{label}: unknown evidence ID in {ids!r}")
    require(bool(ids) or bool(item.get("uncertainty")), f"{label}: provide evidence IDs or an explicit uncertainty note")
    return ids


def resolve_layout(prs: Presentation, target: Any):
    require(target is not None, "Specify a layout index, name, or {master, index/name} from template_inventory.json")
    if isinstance(target, int) and not isinstance(target, bool):
        require(0 <= target < len(prs.slide_masters[0].slide_layouts), f"Layout index {target} out of range")
        return prs.slide_masters[0].slide_layouts[target]
    if isinstance(target, str):
        target = {"name": target}
    require(isinstance(target, dict), f"Invalid layout specifier: {target!r}")
    mi = target.get("master", 0)
    require(isinstance(mi, int) and 0 <= mi < len(prs.slide_masters), f"Master index {mi} out of range")
    cands = prs.slide_masters[mi].slide_layouts
    if "index" in target:
        li = target["index"]
        require(isinstance(li, int) and 0 <= li < len(cands), f"Layout index {li} out of range")
        chosen = cands[li]
        require("name" not in target or target["name"] == chosen.name, "Layout index and name disagree")
        return chosen
    matches = [ly for ly in cands if ly.name == target.get("name")]
    if not matches:
        # Case-insensitive fallback
        matches = [ly for ly in cands if ly.name.lower() == str(target.get("name", "")).lower()]
    require(len(matches) == 1, f"Layout name must match uniquely: {target.get('name')!r}")
    return matches[0]


def discard_all_slides(prs: Presentation) -> None:
    sld_ids = prs.slides._sldIdLst
    for sid in list(sld_ids):
        sld_ids.remove(sid)
        prs.part.drop_rel(sid.rId)


def filter_and_reorder_slides(prs: Presentation, keep_1based: List[int]) -> Dict[int, Any]:
    """Keep only specified 1-based original slide indices in exact requested order."""
    sld_ids = prs.slides._sldIdLst
    orig_entries = list(sld_ids)
    total = len(orig_entries)
    require(all(isinstance(i, int) and 1 <= i <= total for i in keep_1based), f"keep_slides indices out of range 1..{total}")
    require(len(set(keep_1based)) == len(keep_1based), "keep_slides contains duplicate slide numbers")

    keep_set = set(keep_1based)
    # Map original 1-based slide index -> Slide object before mutation
    orig_slides = {i + 1: prs.slides[i] for i in range(total)}

    # Detach all entries cleanly; drop package relationships only for removed slides
    for idx_1, entry in enumerate(orig_entries, start=1):
        sld_ids.remove(entry)
        if idx_1 not in keep_set:
            prs.part.drop_rel(entry.rId)
    for idx_1 in keep_1based:
        sld_ids.append(orig_entries[idx_1 - 1])

    return {idx_1: orig_slides[idx_1] for idx_1 in keep_1based}


def find_placeholder(slide: Any, idx: int):
    require(isinstance(idx, int) and not isinstance(idx, bool), "Placeholder idx must be an integer")
    matches = [sh for sh in slide.placeholders if sh.placeholder_format.idx == idx]
    require(len(matches) == 1, f"Placeholder idx={idx} not found uniquely on layout '{slide.slide_layout.name}'")
    return matches[0]


def estimate_crowding(text: str, box: List[Optional[float]], font_pt: float, warnings: List[str], label: str) -> None:
    if not text or not box or box[2] is None or box[3] is None:
        return
    w_pt = max((box[2] - 0.18) * 72.0, 20.0)
    h_pt = max((box[3] - 0.12) * 72.0, 14.0)
    lines = 0
    for para in text.split("\n"):
        if not para.strip():
            lines += 1
            continue
        pw = sum(1.02 if ord(ch) > 0x2E80 else 0.54 for ch in para) * font_pt
        lines += max(1, math.ceil(pw / w_pt))
    if lines * font_pt * 1.28 > h_pt * 1.08:
        warnings.append(f"{label}: estimated text height ({lines} lines @ {font_pt}pt) may crowd box ({box[2]:.2f}x{box[3]:.2f} in); inspect rendered PNG.")


def write_rich_paragraphs(
    shape: Any,
    records: List[Dict[str, Any]],
    warnings: List[str],
    label: str,
    fallback_pt: float = 18.0,
    is_title: bool = False,
) -> str:
    require(shape.has_text_frame, f"{label}: target shape has no text frame")
    tf = shape.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.clear()
    box = geometry(shape)
    plain_lines: List[str] = []

    for i, rec in enumerate(records):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.level = int(rec.get("level", 0))
        if not is_title:
            p.space_after = Pt(5 if len(records) <= 5 else 3)
        raw_txt = str(rec.get("text", ""))
        fpt = rec.get("font_pt")
        col_hex = rec.get("color_hex")
        bold_flag = rec.get("bold")

        if fpt is not None:
            require(finite_nums([fpt]) and fpt > 0, f"{label}: invalid font_pt {fpt}")
            if fpt < 12 and not rec.get("allow_small_font"):
                warnings.append(f"{label}: explicit font_pt={fpt} < 12pt; check projection legibility.")

        m_bold = BOLD_LEAD_RE.match(raw_txt) if not is_title else None
        if m_bold:
            r1 = p.add_run()
            r1.text = m_bold.group(1)
            r1.font.bold = True
            r2 = p.add_run()
            r2.text = m_bold.group(2)
            for run in (r1, r2):
                if fpt is not None:
                    run.font.size = Pt(fpt)
                if col_hex:
                    run.font.color.rgb = parse_rgb(col_hex)
            plain_lines.append(m_bold.group(1) + m_bold.group(2))
        else:
            p.text = raw_txt
            if fpt is not None:
                p.font.size = Pt(fpt)
            if bold_flag is not None:
                p.font.bold = bool(bold_flag)
            if col_hex:
                p.font.color.rgb = parse_rgb(col_hex)
            plain_lines.append(raw_txt)

    est_pt = max((float(r.get("font_pt", fallback_pt)) for r in records), default=fallback_pt)
    combined = "\n".join(plain_lines)
    estimate_crowding(combined, box, est_pt, warnings, label)
    return combined


def apply_targeted_edit(slide: Any, item: Dict[str, Any]) -> Dict[str, Any]:
    """Apply exact single-run or cross-run paragraph text replacement on a native shape."""
    sid = item["shape_id"]
    matches = [s for s in all_shapes(slide.shapes) if s.shape_id == sid]
    require(len(matches) == 1 and matches[0].has_text_frame, f"shape_id={sid} must identify one editable text shape")
    target = matches[0]
    old = str(item["before"])
    new = str(item["after"])
    replace_all = bool(item.get("replace_all", False))
    require(bool(old) and old != new, "Edit requires non-empty 'before' distinct from 'after'")

    # 1. Preferred: exact single-run match (100% run formatting fidelity)
    single_runs = [r for p in target.text_frame.paragraphs for r in p.runs if old in r.text]
    if single_runs:
        if replace_all:
            cnt = 0
            for r in single_runs:
                cnt += r.text.count(old)
                r.text = r.text.replace(old, new)
            return {"shape_id": sid, "mode": "single_run_all", "replacements": cnt, "before": old, "after": new}
        total_occ = sum(r.text.count(old) for r in single_runs)
        require(total_occ == 1, f"shape_id={sid}: '{old}' occurs {total_occ} times; narrow 'before' or set replace_all=true")
        single_runs[0].text = single_runs[0].text.replace(old, new, 1)
        return {"shape_id": sid, "mode": "single_run", "replacements": 1, "before": old, "after": new}

    # 2. Fallback: cross-run paragraph match (handles PowerPoint splitting text across adjacent <a:r> runs!)
    matched_paras = []
    for p in target.text_frame.paragraphs:
        full_p = "".join(r.text for r in p.runs)
        if old in full_p:
            matched_paras.append((p, full_p))
    require(bool(matched_paras), f"shape_id={sid}: text '{old}' not found in shape")
    if not replace_all:
        total_occ = sum(fp.count(old) for _, fp in matched_paras)
        require(total_occ == 1, f"shape_id={sid}: '{old}' occurs {total_occ} times across paragraphs; set replace_all=true")

    replaced = 0
    for p, full_p in matched_paras:
        runs = list(p.runs)
        while old in "".join(r.text for r in runs):
            cur_full = "".join(r.text for r in runs)
            start = cur_full.index(old)
            end = start + len(old)
            pos = 0
            inserted = False
            for r in runs:
                rlen = len(r.text)
                r_end = pos + rlen
                if r_end > start and pos < end:
                    pre = r.text[: max(0, start - pos)]
                    post = r.text[max(0, end - pos) :] if r_end > end else ""
                    if not inserted:
                        r.text = pre + new + post
                        inserted = True
                    else:
                        r.text = post
                pos = r_end
            replaced += 1
            if not replace_all:
                break
    return {"shape_id": sid, "mode": "cross_run_paragraph", "replacements": replaced, "before": old, "after": new}


def resolve_box(slide: Any, element: Dict[str, Any], prs: Presentation) -> Tuple[int, int, int, int]:
    require(("placeholder" in element) != ("box_inches" in element), f"{element['id']}: provide exactly one of 'placeholder' or 'box_inches'")
    if "placeholder" in element:
        sh = find_placeholder(slide, element["placeholder"])
        require(not sh.has_text_frame or not sh.text.strip(), f"{element['id']}: placeholder {element['placeholder']} already contains text")
        box = geometry(sh)
    else:
        box = element["box_inches"]
    require(isinstance(box, (list, tuple)) and len(box) == 4 and finite_nums(list(box)), f"{element['id']}: box_inches must be [l, t, w, h]")
    x, y, w, h = [float(v) for v in box]
    sw = prs.slide_width / 914400.0
    sh_h = prs.slide_height / 914400.0
    require(x >= -0.01 and y >= -0.01 and w > 0.05 and h > 0.05 and x + w <= sw + 0.02 and y + h <= sh_h + 0.02, f"{element['id']}: box {box} outside slide canvas ({sw:.2f}x{sh_h:.2f} in)")
    return (Inches(max(0.0, x)), Inches(max(0.0, y)), Inches(w), Inches(h))


def add_native_chart(slide: Any, bounds: Tuple[int, int, int, int], item: Dict[str, Any], sources: Dict[str, Dict[str, Any]]):
    ctype_key = str(item.get("chart_type", "column")).lower()
    chart_types = {
        "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
        "stacked_column": XL_CHART_TYPE.COLUMN_STACKED,
        "bar": XL_CHART_TYPE.BAR_CLUSTERED,
        "line": XL_CHART_TYPE.LINE_MARKERS,
        "scatter": XL_CHART_TYPE.XY_SCATTER,
    }
    xl_type = chart_types.get(ctype_key)
    require(xl_type is not None, f"{item['id']}: unsupported chart_type '{ctype_key}'")
    require(bool(item.get("series")), f"{item['id']}: chart requires non-empty series")
    units = str(item.get("units", "")).strip()
    require(bool(units), f"{item['id']}: chart requires explicit 'units' for value axis")
    fmt_code = str(item.get("number_format", "General")).strip() or "General"

    if ctype_key == "scatter":
        data = XyChartData(number_format=fmt_code)
        for s in item["series"]:
            resolve_refs(s, sources, f"{item['id']}/{s['label']}")
            xs = s.get("x_values") or item.get("x_values") or []
            ys = s.get("values") or s.get("y_values") or []
            require(len(xs) == len(ys) and len(xs) > 0 and finite_nums(xs) and finite_nums(ys), f"{item['id']}/{s['label']}: invalid scatter x_values/values")
            ser = data.add_series(str(s["label"]))
            for xv, yv in zip(xs, ys):
                ser.add_data_point(xv, yv)
    else:
        cats = item.get("categories") or []
        require(bool(cats) and len(set(map(str, cats))) == len(cats), f"{item['id']}: categories must be non-empty and unique")
        data = CategoryChartData(number_format=fmt_code)
        data.categories = [str(c) for c in cats]
        for s in item["series"]:
            resolve_refs(s, sources, f"{item['id']}/{s['label']}")
            vals = s.get("values") or []
            require(len(vals) == len(cats) and finite_nums(vals), f"{item['id']}/{s['label']}: values must match categories length with finite numbers")
            data.add_series(str(s["label"]), vals)

    frame = slide.shapes.add_chart(xl_type, *bounds, data)
    ch = frame.chart
    ch.font.size = Pt(11)
    ch.has_legend = len(item["series"]) > 1
    if ch.has_legend:
        ch.legend.position = XL_LEGEND_POSITION.BOTTOM
        ch.legend.include_in_layout = False
        ch.legend.font.size = Pt(10.5)

    # Colorblind-safe Okabe-Ito series styling
    for idx_s, ser in enumerate(ch.series):
        hex_c = (item["series"][idx_s].get("color_hex") or OKABE_ITO_HEX[idx_s % len(OKABE_ITO_HEX)]).lstrip("#")
        rgb = parse_rgb(hex_c)
        if ctype_key in ("line", "scatter"):
            ser.format.line.color.rgb = rgb
            ser.format.line.width = Pt(2.0)
        else:
            ser.format.fill.solid()
            ser.format.fill.fore_color.rgb = rgb

    ch.value_axis.has_title = True
    ch.value_axis.axis_title.text_frame.text = units
    ch.value_axis.axis_title.text_frame.paragraphs[0].font.size = Pt(11)
    ch.value_axis.axis_title.text_frame.paragraphs[0].font.bold = True
    ch.value_axis.tick_labels.font.size = Pt(10)
    if ctype_key in ("column", "stacked_column", "bar"):
        all_v = [v for s in item["series"] for v in s["values"]]
        if all_v and all(v >= 0 for v in all_v):
            ch.value_axis.minimum_scale = 0
    if item.get("category_title"):
        ch.category_axis.has_title = True
        ch.category_axis.axis_title.text_frame.text = str(item["category_title"])
        ch.category_axis.axis_title.text_frame.paragraphs[0].font.size = Pt(11)
    ch.category_axis.tick_labels.font.size = Pt(10)

    if item.get("data_labels") and ctype_key != "scatter":
        plot = ch.plots[0]
        plot.has_data_labels = True
        plot.data_labels.show_value = True
        plot.data_labels.font.size = Pt(9.5)
        if "number_format" in item:
            plot.data_labels.number_format = fmt_code
            plot.data_labels.number_format_is_linked = False
        if ctype_key in ("column", "bar"):
            plot.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
    return frame


def add_styled_table(slide: Any, bounds: Tuple[int, int, int, int], item: Dict[str, Any]):
    rows = item.get("rows") or []
    require(bool(rows) and bool(rows[0]) and all(len(r) == len(rows[0]) for r in rows), f"{item['id']}: table must be non-empty rectangular matrix")
    n_r, n_c = len(rows), len(rows[0])
    shape = slide.shapes.add_table(n_r, n_c, *bounds)
    tbl = shape.table
    header_rgb = parse_rgb(item.get("header_fill", "#1B365D"))
    zebra_rgb = parse_rgb("#F4F7FA")
    white_rgb = parse_rgb("#FFFFFF")
    text_rgb = parse_rgb("#0F172A")
    default_pt = float(item.get("font_pt", 12.5 if n_r <= 6 else 11.0))

    if item.get("col_widths_inches") and len(item["col_widths_inches"]) == n_c:
        for ci, cw in enumerate(item["col_widths_inches"]):
            tbl.columns[ci].width = Inches(float(cw))

    for ri, row in enumerate(rows):
        for ci, val in enumerate(row):
            cell = tbl.cell(ri, ci)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.08)
            cell.margin_right = Inches(0.08)
            cell.margin_top = Inches(0.05)
            cell.margin_bottom = Inches(0.05)
            cell.fill.solid()
            cell.fill.fore_color.rgb = header_rgb if ri == 0 else (zebra_rgb if ri % 2 == 0 else white_rgb)
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            sval = str(val)
            p.text = sval
            p.font.size = Pt(default_pt if ri > 0 else default_pt + 0.5)
            p.font.bold = (ri == 0)
            p.font.color.rgb = parse_rgb("#FFFFFF") if ri == 0 else text_rgb
            # Right-align numeric data cells
            if ri > 0 and re.fullmatch(r"[\s+\-±<>~]*\d[\d.,%\s±eE\-/]*", sval):
                p.alignment = PP_ALIGN.RIGHT
            else:
                p.alignment = PP_ALIGN.LEFT
    return shape


def add_element(
    slide: Any,
    item: Dict[str, Any],
    prs: Presentation,
    plan_path: Path,
    sources: Dict[str, Dict[str, Any]],
    warnings: List[str],
) -> Dict[str, Any]:
    key = item["id"]
    src_ids = resolve_refs(item, sources, key)
    bounds = resolve_box(slide, item, prs)
    meta: Dict[str, Any] = {"id": key, "kind": item["kind"], "evidence": src_ids}

    if item["kind"] == "image":
        raw_p = Path(item["file"])
        img_path = raw_p if raw_p.is_absolute() else (plan_path.parent / raw_p).resolve()
        require(img_path.exists(), f"{key}: image file not found: {img_path}")
        with Image.open(img_path) as pic:
            iw, ih = pic.size
        x, y, w, h = bounds
        cap = str(item.get("caption", "") or "").strip()
        show_cap = bool(cap) and bool(item.get("show_caption", True))
        cap_h = Inches(0.38) if show_cap and h > Inches(1.4) else 0
        img_h_avail = h - cap_h
        scale = min(w / max(1, iw), img_h_avail / max(1, ih))
        pw, ph = int(iw * scale), int(ih * scale)
        shape = slide.shapes.add_picture(str(img_path), x + (w - pw) // 2, y + (img_h_avail - ph) // 2, width=pw, height=ph)
        if show_cap and cap_h:
            cb = slide.shapes.add_textbox(x, y + img_h_avail + Inches(0.03), w, cap_h - Inches(0.03))
            cb.name = f"{key}_caption"
            ctf = cb.text_frame
            ctf.word_wrap = True
            cp = ctf.paragraphs[0]
            cp.text = cap
            cp.font.size = Pt(9.5)
            cp.font.italic = True
            cp.font.color.rgb = parse_rgb("#475569")
            cp.alignment = PP_ALIGN.CENTER
        meta.update(
            {
                "file": str(img_path),
                "sha256": digest(img_path),
                "image_px": [iw, ih],
                "figure": item.get("figure"),
                "caption": cap or None,
                "evidence_kind": item.get("evidence_kind"),
            }
        )
    elif item["kind"] == "chart":
        shape = add_native_chart(slide, bounds, item, sources)
        meta.update({k: item.get(k) for k in ("chart_type", "categories", "units", "number_format") if item.get(k) is not None})
        meta["series_count"] = len(item["series"])
    elif item["kind"] == "table":
        shape = add_styled_table(slide, bounds, item)
        meta["rows_count"] = len(item["rows"])
        meta["cols_count"] = len(item["rows"][0])
    elif item["kind"] == "text":
        shape = slide.shapes.add_textbox(*bounds)
        raw_lines = [ln for ln in str(item["text"]).split("\n") if ln.strip()] or [str(item["text"])]
        para_recs = [
            {"text": ln, "font_pt": item.get("font_pt", 15), "bold": item.get("bold"), "color_hex": item.get("color_hex")}
            for ln in raw_lines
        ]
        write_rich_paragraphs(shape, para_recs, warnings, key)
        meta["text"] = item["text"]
    else:
        raise ValueError(f"{key}: unsupported element kind '{item['kind']}'")

    shape.name = key
    return {**meta, "shape_id": shape.shape_id, "box_inches": geometry(shape)}


def has_occupied_bottom_footer(slide: Any, prs: Presentation) -> bool:
    sh_in = prs.slide_height / 914400.0
    for sh in slide.shapes:
        if sh.has_text_frame and sh.text.strip() and sh.top is not None:
            if (sh.top / 914400.0) >= sh_in - 0.85:
                return True
    return False


def add_citation_footer(slide: Any, prs: Presentation, sources: Dict[str, Dict[str, Any]], used_ids: List[str]) -> Optional[str]:
    if not used_ids or has_occupied_bottom_footer(slide, prs):
        return None
    parts = []
    for sid in used_ids[:3]:
        s = sources[sid]
        ek = f" [{s['evidence_kind']}]" if s.get("evidence_kind") else ""
        parts.append(f"{Path(s['file']).name} ({s['locator']}){ek}")
    if len(used_ids) > 3:
        parts.append(f"+{len(used_ids) - 3} more")
    line = "Source: " + "; ".join(parts)
    sw = prs.slide_width
    sh = prs.slide_height
    tb = slide.shapes.add_textbox(Inches(0.45), sh - Inches(0.42), sw - Inches(0.9), Inches(0.30))
    tb.name = "evidence_citation_footer"
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = line
    p.font.size = Pt(9.0)
    p.font.color.rgb = parse_rgb("#64748B")
    return line


def count_speech_units(text: str) -> Tuple[int, str]:
    zh_chars = len(CJK_RE.findall(text))
    en_words = len(re.findall(r"[A-Za-z0-9]+(?:[-'][A-Za-z0-9]+)*", text))
    if zh_chars > en_words:
        return zh_chars + en_words, "zh"
    return en_words + zh_chars, "en"


def check_notes_redundancy(slide_text: str, notes_guide: str) -> float:
    tok_re = re.compile(r"[A-Za-z0-9]{3,}|[\u4e00-\u9fff]{2,}")
    s_toks = set(t.lower() for t in tok_re.findall(slide_text))
    n_toks = set(t.lower() for t in tok_re.findall(notes_guide))
    if not s_toks or not n_toks:
        return 0.0
    # Fraction of slide content tokens repeated verbatim inside notes when notes add very little new info
    overlap_on_notes = len(s_toks & n_toks) / max(1, len(n_toks))
    overlap_on_slide = len(s_toks & n_toks) / max(1, len(s_toks))
    return round(min(overlap_on_notes, overlap_on_slide), 3)


def write_speaker_notes(
    slide: Any,
    item: Dict[str, Any],
    sources: Dict[str, Dict[str, Any]],
    used_ids: List[str],
) -> Tuple[Dict[str, Any], str]:
    raw_notes = item["notes"]
    notes = {"guide": raw_notes} if isinstance(raw_notes, str) else dict(raw_notes)
    require(isinstance(notes.get("guide"), str) and bool(notes["guide"].strip()), f"{item['id']}: notes.guide must be non-empty")

    sections: List[str] = [notes["guide"].strip()]
    for label_k, heading in (
        ("figure_reading", "Figure Reading"),
        ("transition", "Transition"),
        ("caveats", "Conditions & Caveats"),
        ("questions", "Anticipated Q&A"),
    ):
        val = str(notes.get(label_k, "") or "").strip()
        if val:
            sections.append(f"{heading}: {val}")
    if used_ids:
        ev_lines = [f"- [{sid}] {sources[sid]['file']} | {sources[sid]['locator']}" for sid in used_ids]
        sections.append("Evidence:\n" + "\n".join(ev_lines))
    full_notes = "\n\n".join(sections)

    ns = slide.notes_slide
    frame = ns.notes_text_frame
    require(frame is not None, "Slide template has no native notes text placeholder")
    frame.text = full_notes
    return notes, full_notes


def compose(plan: Dict[str, Any], plan_path: Path, out_pptx: Path) -> Tuple[Dict[str, Any], str]:
    mode = str(plan.get("mode", "new")).lower()
    require(mode in ("new", "edit"), "plan.mode must be 'new' or 'edit'")

    template_path = (plan_path.parent / plan["template"]).resolve() if plan.get("template") else None
    if mode == "edit":
        require(bool(plan.get("starting_deck")), "edit mode requires 'starting_deck'")
        base_path = (plan_path.parent / plan["starting_deck"]).resolve()
        require(base_path.suffix.lower() == ".pptx", "starting_deck must be a .pptx file")
    else:
        base_path = template_path

    if base_path is not None:
        require(base_path.exists(), f"Input deck/template not found: {base_path}")
        require(base_path != out_pptx.resolve(), "Output PPTX path must not overwrite the template/starting deck")

    template_hashes = canonical_parts(base_path, TEMPLATE_PART_RE) if base_path else {}
    orig_slide_hashes = canonical_parts(base_path, SLIDE_PART_RE) if (mode == "edit" and base_path) else {}

    if base_path is not None:
        prs = load_pptx_or_potx(base_path)
    else:
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        scale_x = 13.333 / 10.0
        for li, ly in enumerate(prs.slide_masters[0].slide_layouts):
            for ph in ly.placeholders:
                old_l, old_t, old_w, old_h = ph.left, ph.top, ph.width, ph.height
                if old_l is not None and old_w is not None and old_t is not None and old_h is not None:
                    ph.left = int(round(old_l * scale_x))
                    ph.width = int(round(old_w * scale_x))
                    ph.top = old_t
                    ph.height = old_h
                elif li == 0 and ph.placeholder_format.idx == 0:
                    ph.left, ph.top, ph.width, ph.height = Inches(0.8), Inches(1.8), Inches(11.73), Inches(1.8)
                elif li == 0 and ph.placeholder_format.idx == 1:
                    ph.left, ph.top, ph.width, ph.height = Inches(1.2), Inches(3.9), Inches(10.93), Inches(1.4)
                elif ph.placeholder_format.idx == 0:
                    ph.left, ph.top, ph.width, ph.height = Inches(0.6), Inches(0.35), Inches(12.13), Inches(1.05)
                elif ph.placeholder_format.idx == 1:
                    ph.left, ph.top, ph.width, ph.height = Inches(0.6), Inches(1.60), Inches(12.13), Inches(5.15)

    kept_orig_map: Dict[int, Any] = {}
    removed_slides: List[int] = []
    if mode == "new":
        discard_all_slides(prs)
    else:
        orig_count = len(prs.slides)
        if plan.get("keep_slides"):
            keep_list = list(plan["keep_slides"])
            removed_slides = [i for i in range(1, orig_count + 1) if i not in set(keep_list)]
            kept_orig_map = filter_and_reorder_slides(prs, keep_list)
        elif plan.get("delete_slides"):
            del_set = set(plan["delete_slides"])
            keep_list = [i for i in range(1, orig_count + 1) if i not in del_set]
            removed_slides = sorted(del_set)
            kept_orig_map = filter_and_reorder_slides(prs, keep_list)
        else:
            kept_orig_map = {i + 1: prs.slides[i] for i in range(orig_count)}

    sources = index_items(plan.get("sources") or [], "sources")
    require(bool(sources), "At least one source entry is required in plan.sources")
    for sid, src in sources.items():
        require(bool(str(src.get("file", "")).strip()) and bool(str(src.get("locator", "")).strip()), f"source[{sid}] requires non-empty file and locator")

    slide_specs = index_items(plan.get("slides") or [], "slides")
    require(bool(slide_specs), "plan.slides must be non-empty")

    show_cit_default = bool(plan.get("show_citation_footer", True))
    warnings: List[str] = []
    slide_records: List[Dict[str, Any]] = []
    modified_orig_nums: set = set()
    total_seconds = 0.0
    timed_count = 0

    for item in slide_specs.values():
        key = item["id"]
        orig_num = item.get("slide")
        creating = orig_num is None
        if creating:
            layout = resolve_layout(prs, item.get("layout"))
            slide = prs.slides.add_slide(layout)
        else:
            require(mode == "edit" and isinstance(orig_num, int) and orig_num in kept_orig_map, f"{key}: original slide {orig_num} not available in kept starting slides")
            require(orig_num not in modified_orig_nums, f"{key}: duplicate directive targeting slide {orig_num}")
            slide = kept_orig_map[orig_num]
            modified_orig_nums.add(orig_num)

        used_ids = list(resolve_refs(item, sources, key))
        visible_text_parts: List[str] = []
        filled_phs: set = set()

        # Title
        title_txt = item.get("title")
        if title_txt:
            require(creating or bool(item.get("replace_title", False)), f"{key}: in edit mode use 'edits' or set replace_title=true to rewrite title")
            t_shape = find_placeholder(slide, item["title_placeholder"]) if "title_placeholder" in item else slide.shapes.title
            require(t_shape is not None, f"{key}: layout '{slide.slide_layout.name}' has no title placeholder")
            written_t = write_rich_paragraphs(
                t_shape,
                [{"text": title_txt, "font_pt": item.get("title_font_pt") or (28 if len(title_txt) > 48 else None)}],
                warnings,
                f"{key}/title",
                fallback_pt=28.0,
                is_title=True,
            )
            visible_text_parts.append(written_t)
            filled_phs.add(t_shape.placeholder_format.idx)

        # Placeholders
        authored_phs = []
        for field in item.get("placeholders") or []:
            pidx = field["idx"]
            require(pidx not in filled_phs, f"{key}: duplicate placeholder idx={pidx}")
            require(creating or bool(field.get("replace_existing", False)), f"{key}: set replace_existing=true to overwrite placeholder {pidx} in edit mode")
            sh = find_placeholder(slide, pidx)
            for para in field.get("paragraphs") or []:
                used_ids.extend(resolve_refs(para, sources, f"{key}/ph{pidx}"))
            written = write_rich_paragraphs(sh, field.get("paragraphs") or [], warnings, f"{key}/ph{pidx}", fallback_pt=17.0)
            visible_text_parts.append(written)
            filled_phs.add(pidx)
            authored_phs.append({"idx": pidx, "shape_id": sh.shape_id, "paragraphs_count": len(field.get("paragraphs") or [])})

        # Targeted edits (edit mode)
        edits_applied = []
        for ed in item.get("edits") or []:
            used_ids.extend(resolve_refs(ed, sources, f"{key}/edit"))
            res_ed = apply_targeted_edit(slide, ed)
            res_ed["evidence"] = ed.get("evidence", [])
            edits_applied.append(res_ed)

        # Native elements (chart, table, image, text)
        elements_meta = []
        for elem in index_items(item.get("elements") or [], f"{key}/elements").values():
            if "placeholder" in elem:
                pidx = elem["placeholder"]
                require(pidx not in filled_phs, f"{key}: duplicate placeholder idx={pidx}")
                filled_phs.add(pidx)
            placed = add_element(slide, elem, prs, plan_path, sources, warnings)
            if elem["kind"] == "chart":
                for ser in elem.get("series") or []:
                    used_ids.extend(ser.get("evidence") or [])
            used_ids.extend(placed["evidence"])
            if elem["kind"] == "text":
                visible_text_parts.append(str(elem.get("text", "")))
            elements_meta.append(placed)

        used_ids = list(dict.fromkeys(used_ids))

        # Subtle source citation footer on new non-title slides when enabled
        cit_line = None
        if creating and show_cit_default and item.get("show_citation_footer", True) and item.get("role") != "title":
            cit_line = add_citation_footer(slide, prs, sources, used_ids)

        # Speaker notes + pacing + redundancy audit
        notes_meta = None
        pacing_info = None
        redundancy_ratio = None
        if "notes" in item and item["notes"] is not None:
            notes_meta, full_notes_txt = write_speaker_notes(slide, item, sources, used_ids)
            guide_only = notes_meta["guide"]
            units_cnt, lang = count_speech_units(guide_only + " " + str(notes_meta.get("figure_reading", "")) + " " + str(notes_meta.get("transition", "")))
            rate = 220.0 if lang == "zh" else 145.0
            est_sec = round(units_cnt / (rate / 60.0), 1)
            alloc_sec = item.get("seconds")
            pacing_info = {"speech_units": units_cnt, "lang": lang, "estimated_seconds": est_sec, "allocated_seconds": alloc_sec}
            if alloc_sec is not None and alloc_sec > 0:
                if est_sec > alloc_sec * 1.45:
                    warnings.append(f"{key}: speaker notes (~{est_sec}s) may run long for allocated {alloc_sec}s slot.")
            redundancy_ratio = check_notes_redundancy(" ".join(visible_text_parts), guide_only)
            if redundancy_ratio >= 0.78 and len(visible_text_parts) > 0:
                warnings.append(f"{key}: speaker notes strongly overlap visible slide text (ratio={redundancy_ratio}); enrich with explanation/transitions.")
        elif creating:
            warnings.append(f"{key}: new slide has no speaker notes; academic talks should include complementary presenter notes.")

        if item.get("seconds") is not None:
            sec_v = float(item["seconds"])
            require(finite_nums([sec_v]) and sec_v > 0, f"{key}: seconds must be positive")
            total_seconds += sec_v
            timed_count += 1

        # Determine final 1-based slide page number
        final_page = list(prs.slides).index(slide) + 1
        slide_records.append(
            {
                "page": final_page,
                "original_slide_number": orig_num,
                "id": key,
                "slide_id": slide.slide_id,
                "slide_part": str(slide.part.partname).lstrip("/"),
                "layout": slide.slide_layout.name,
                "role": item.get("role"),
                "claim": item.get("claim") or title_txt,
                "title": slide.shapes.title.text.strip() if (slide.shapes.title and slide.shapes.title.text) else title_txt,
                "seconds": item.get("seconds"),
                "pacing": pacing_info,
                "notes_redundancy_ratio": redundancy_ratio,
                "evidence_ids": used_ids,
                "evidence_locators": [
                    {"id": sid, "file": sources[sid]["file"], "locator": sources[sid]["locator"], "evidence_kind": sources[sid].get("evidence_kind")}
                    for sid in used_ids
                ],
                "citation_footer": cit_line,
                "placeholders": authored_phs,
                "elements": elements_meta,
                "edits": edits_applied,
                "notes": notes_meta,
                "uncertainty": item.get("uncertainty"),
            }
        )

    # Hard structural constraints from workorder
    final_count = len(prs.slides)
    if plan.get("slide_count") is not None:
        require(final_count == int(plan["slide_count"]), f"Final slide count {final_count} != required slide_count {plan['slide_count']}")
    if plan.get("max_slides") is not None:
        require(final_count <= int(plan["max_slides"]), f"Final slide count {final_count} exceeds max_slides {plan['max_slides']}")
    if plan.get("max_seconds") is not None:
        require(total_seconds <= float(plan["max_seconds"]) + 1e-6, f"Planned speaking time {total_seconds}s exceeds max_seconds {plan['max_seconds']}s")

    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_pptx))

    # Post-save integrity & master/theme/untouched-slide byte verification
    preserved_tpl = canonical_parts(out_pptx, TEMPLATE_PART_RE)
    tpl_preserved_ok = all(preserved_tpl.get(k) == v for k, v in template_hashes.items())
    if template_hashes and not tpl_preserved_ok:
        warnings.append("One or more master/layout/theme XML parts differed after save; inspect template fidelity.")

    untouched_verified: List[int] = []
    if mode == "edit" and orig_slide_hashes:
        after_slide_hashes = canonical_parts(out_pptx, SLIDE_PART_RE)
        for orig_i, sl_obj in kept_orig_map.items():
            if orig_i in modified_orig_nums:
                continue
            pname = str(sl_obj.part.partname).lstrip("/")
            if orig_slide_hashes.get(pname) == after_slide_hashes.get(pname):
                untouched_verified.append(orig_i)
            else:
                warnings.append(f"Untargeted original slide {orig_i} ({pname}) XML differed after save.")

    # Round-trip reopen check
    reopened = Presentation(str(out_pptx))
    require(len(reopened.slides) == final_count, "PPTX round-trip reopen changed slide count")

    slide_records.sort(key=lambda r: r["page"])
    report = {
        "generator": f"paper-to-ppt-forge/build_deck.py {VERSION}",
        "input_id": plan.get("input_id"),
        "mode": mode,
        "audience": plan.get("audience"),
        "template": str(template_path) if template_path else None,
        "starting_deck": str(base_path) if mode == "edit" else None,
        "input_sha256": digest(base_path) if base_path else None,
        "template_xml_parts_verified": len(template_hashes),
        "template_preserved_intact": tpl_preserved_ok,
        "removed_original_slides": removed_slides,
        "untouched_original_slides_verified": untouched_verified,
        "pptx": str(out_pptx),
        "pptx_sha256": digest(out_pptx),
        "slides_total": final_count,
        "slide_inches": [inches(prs.slide_width), inches(prs.slide_height)],
        "timing": {
            "timed_slides": timed_count,
            "planned_seconds": round(total_seconds, 1),
            "max_seconds": plan.get("max_seconds"),
            "within_budget": (total_seconds <= float(plan["max_seconds"])) if plan.get("max_seconds") is not None else True,
        },
        "sources": list(sources.values()),
        "slides": slide_records,
        "warnings": warnings,
    }

    # Build clean standalone speaker_notes.md
    md_notes = [
        f"# Speaker Notes & Pacing Script — `{plan.get('input_id', out_pptx.stem)}`",
        "",
        f"- **Audience**: {plan.get('audience') or 'General Academic'}",
        f"- **Slides**: {final_count} | **Planned Time**: {round(total_seconds)}s" + (f" / {plan['max_seconds']}s budget" if plan.get("max_seconds") else ""),
        "",
        "## Timing Schedule",
        "| Slide | Role | Title | Alloc (s) | Est. (s) | Evidence |",
        "| :---: | :--- | :--- | :---: | :---: | :--- |",
    ]
    for sr in slide_records:
        est = sr["pacing"]["estimated_seconds"] if sr.get("pacing") else "-"
        ev = ", ".join(sr["evidence_ids"]) or "-"
        md_notes.append(f"| {sr['page']} | {sr.get('role') or '-'} | {(sr.get('title') or '')[:48]} | {sr.get('seconds') or '-'} | {est} | {ev} |")
    md_notes.append("")
    for sr in slide_records:
        md_notes.append(f"## Slide {sr['page']}: {sr.get('title') or sr['id']}")
        if sr.get("claim"):
            md_notes.append(f"- **Core Claim**: {sr['claim']}")
        nm = sr.get("notes") or {}
        if nm.get("guide"):
            md_notes.append(f"- **Delivery Guide**: {nm['guide']}")
        if nm.get("figure_reading"):
            md_notes.append(f"- **Figure Reading**: {nm['figure_reading']}")
        if nm.get("transition"):
            md_notes.append(f"- **Transition**: {nm['transition']}")
        if nm.get("caveats"):
            md_notes.append(f"- **Conditions & Caveats**: {nm['caveats']}")
        if nm.get("questions"):
            md_notes.append(f"- **Anticipated Q&A**: {nm['questions']}")
        if sr["evidence_locators"]:
            locs = "; ".join(f"[{e['id']}] {e['file']} ({e['locator']})" for e in sr["evidence_locators"])
            md_notes.append(f"- **Evidence**: {locs}")
        md_notes.append("")

    return report, "\n".join(md_notes)


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    sub = ap.add_subparsers(dest="command", required=True)

    sp_i = sub.add_parser("inspect", help="Inspect a PPTX/POTX template or starting deck.")
    sp_i.add_argument("input", type=Path)
    sp_i.add_argument("--report", type=Path, required=True)

    sp_b = sub.add_parser("build", help="Build or edit a native PPTX from slide_plan.json.")
    sp_b.add_argument("plan", type=Path)
    sp_b.add_argument("pptx", type=Path)
    sp_b.add_argument("--out-map", "--report", dest="out_map", type=Path, required=True, help="Output slide_evidence_map.json path.")
    sp_b.add_argument("--out-notes", type=Path, default=None, help="Optional standalone speaker_notes.md path.")

    args = ap.parse_args()
    try:
        if args.command == "inspect":
            res = inspect_presentation(args.input)
            args.report.parent.mkdir(parents=True, exist_ok=True)
            args.report.write_text(json.dumps(res, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
            print(json.dumps({"status": "ok", "file": str(args.input), "layouts": res["layouts_count"], "slides": res["existing_slides_count"], "report": str(args.report)}, ensure_ascii=False))
            return 0

        require(args.pptx.suffix.lower() == ".pptx", "Output deck path must end with .pptx")
        plan = json.loads(args.plan.read_text(encoding="utf-8-sig"))
        report, notes_md = compose(plan, args.plan, args.pptx)
        args.out_map.parent.mkdir(parents=True, exist_ok=True)
        args.out_map.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        if args.out_notes:
            args.out_notes.parent.mkdir(parents=True, exist_ok=True)
            args.out_notes.write_text(notes_md, encoding="utf-8")
        for w in report["warnings"]:
            print(f"warning: {w}", file=sys.stderr)
        print(
            json.dumps(
                {
                    "status": "ok",
                    "pptx": str(args.pptx),
                    "slides_total": report["slides_total"],
                    "template_preserved_intact": report["template_preserved_intact"],
                    "warnings_count": len(report["warnings"]),
                    "out_map": str(args.out_map),
                    "out_notes": str(args.out_notes) if args.out_notes else None,
                },
                ensure_ascii=False,
                indent=2,
            )
        )
        return 0
    except Exception as exc:
        print(f"build_deck error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
