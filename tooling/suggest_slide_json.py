#!/usr/bin/env python3
"""
suggest_slide_json.py
Iterate over slides in a PPTX, infer a tagging JSON skeleton per slide, and
optionally write that JSON into the slide Notes.

Usage:
  python tooling/suggest_slide_json.py input.pptx --out catalog.json
  python tooling/suggest_slide_json.py input.pptx --stdout
  python tooling/suggest_slide_json.py input.pptx --write_notes --backup

Notes:
- Reads existing JSON from Notes if present (keeps as 'existing_meta').
- Heuristics add tags like 'process', 'chevron', 'table', 'chart', 'image'.
- Table headers (first row) are used as columns when detected.
"""

import argparse
import json
import re
from pathlib import Path
from typing import Any, Dict, List, Optional

from pptx import Presentation  # type: ignore[import]
from pptx.enum.shapes import MSO_SHAPE_TYPE, MSO_AUTO_SHAPE_TYPE  # type: ignore[import]

JSON_START_RE = re.compile(r'^\s*\{', re.DOTALL)

def read_notes_json(slide) -> Optional[Dict[str, Any]]:
    """Return a JSON object if slide notes contain JSON; else None."""
    if slide.notes_slide and slide.notes_slide.notes_text_frame:
        raw = slide.notes_slide.notes_text_frame.text or ""
        raw = raw.strip()
        if not raw:
            return None
        # If multiple blocks, try to find a JSON-looking block
        candidates = [raw]
        # Split by lines of dashes just in case
        parts = re.split(r'\n-{2,}\n', raw)
        if len(parts) > 1:
            candidates = parts
        for c in candidates:
            c = c.strip()
            if not c:
                continue
            if JSON_START_RE.match(c):
                try:
                    return json.loads(c)
                except Exception:
                    continue
    return None

def safe_text(shape) -> str:
    try:
        if hasattr(shape, "text_frame") and shape.text_frame:
            return (shape.text or "").strip()
        if hasattr(shape, "text"):
            return (shape.text or "").strip()
    except Exception:
        pass
    return ""

def detect_title(slide):
    # Prefer the built-in title placeholder if available
    if slide.shapes.title:
        t = safe_text(slide.shapes.title)
        return "title", t
    # Fallback: the largest text box with few words
    best = None
    best_len = 999999
    for shp in slide.shapes:
        if hasattr(shp, "text_frame") and shp.text_frame:
            txt = safe_text(shp)
            if not txt:
                continue
            # Heuristic: consider as title if <= 10 words and visually large placeholder
            wc = len(txt.split())
            if wc <= 10 and (getattr(shp, "is_placeholder", False) or shp.width > slide.width * 0.6):
                if wc < best_len:
                    best = txt
                    best_len = wc
    if best:
        return "title", best
    return None, None

def detect_tables(slide):
    tables = []
    for shp in slide.shapes:
        if shp.shape_type == MSO_SHAPE_TYPE.TABLE and shp.has_table:
            tbl = shp.table
            rows = tbl.rows
            cols = tbl.columns
            # Build header from first row if it looks like headers
            headers = []
            if rows and cols:
                for c in range(len(cols)):
                    cell_txt = (tbl.cell(0, c).text or "").strip()
                    headers.append(cell_txt if cell_txt else f"Col {c+1}")
            tables.append({
                "columns": headers,
                "rows": len(rows),
                "cols": len(cols),
            })
    return tables

def detect_text_boxes(slide):
    boxes = []
    for shp in slide.shapes:
        if shp.shape_type in (MSO_SHAPE_TYPE.TEXT_BOX, MSO_SHAPE_TYPE.PLACEHOLDER):
            if hasattr(shp, "text_frame") and shp.text_frame:
                txt = safe_text(shp)
                if txt:
                    boxes.append(txt)
    return boxes

def detect_images(slide):
    count = 0
    for shp in slide.shapes:
        if shp.shape_type == MSO_SHAPE_TYPE.PICTURE:
            count += 1
    return count

def detect_charts(slide):
    count = 0
    for shp in slide.shapes:
        if getattr(shp, "has_chart", False):
            count += 1
    return count

def _has(ast_name: str) -> bool:
    # Safely check if an enum member exists on this install
    return hasattr(MSO_AUTO_SHAPE_TYPE, ast_name)

def _get(ast_name: str):
    return getattr(MSO_AUTO_SHAPE_TYPE, ast_name, None)

def detect_autoshapes(slide):
    """Return a dict of interesting autoshape counts (e.g., chevron, arrow, rect, circle)."""
    counts = {"chevron": 0, "arrow": 0, "rect": 0, "circle": 0}
    for shp in slide.shapes:
        if shp.shape_type != MSO_SHAPE_TYPE.AUTO_SHAPE:
            continue
        try:
            ast = shp.auto_shape_type
        except Exception:
            continue

        # chevrons
        if _has("CHEVRON") and ast == _get("CHEVRON"):
            counts["chevron"] += 1

        # arrows (include a few common types if available)
        arrow_names = ["RIGHT_ARROW", "BENT_ARROW", "CURVED_RIGHT_ARROW", "LEFT_RIGHT_ARROW", "QUAD_ARROW"]
        if any(_has(n) and ast == _get(n) for n in arrow_names):
            counts["arrow"] += 1

        # rectangles / rounded rectangles
        rect_names = ["RECTANGLE", "ROUNDED_RECTANGLE"]
        if any(_has(n) and ast == _get(n) for n in rect_names):
            counts["rect"] += 1

        # circles: python-pptx uses OVAL (no CIRCLE member in many versions)
        if (_has("OVAL") and ast == _get("OVAL")) or (_has("DONUT") and ast == _get("DONUT")):
            counts["circle"] += 1

    return counts

def infer_tags(tables, images, charts, autoshapes) -> List[str]:
    tags = []
    if tables:
        tags += ["table", "comparison"]
    if charts:
        tags += ["chart"]
    if images:
        tags += ["image"]
    if autoshapes.get("chevron", 0) >= 3:
        tags += ["process", "chevron", "sequence"]
    # simple heuristic: many rectangles often indicate process blocks
    if autoshapes.get("rect", 0) >= 4 and "process" not in tags:
        tags += ["process", "flow"]
    return list(dict.fromkeys(tags))  # dedupe, keep order

def propose_slots(slide, title_key, tables, text_boxes, autoshapes) -> List[Dict[str, Any]]:
    slots: List[Dict[str, Any]] = []
    # Title slot first
    if title_key:
        slots.append({"name": "title", "type": "text"})
    # Table slot(s)
    for i, t in enumerate(tables, start=1):
        name = "table" if len(tables) == 1 else f"table_{i}"
        slots.append({
            "name": name,
            "type": "table",
            "columns": t["columns"],
            "max_rows": max(t["rows"] - 1, 10)  # guess
        })
    # If chevrons detected, propose numbered steps
    chev = autoshapes.get("chevron", 0)
    if chev >= 3:
        for i in range(1, chev + 1):
            slots.append({"name": f"step_{i}", "type": "text"})
        return slots
    # Otherwise, propose body bullets if there are text boxes (excluding title text)
    if text_boxes:
        slots.append({"name": "body", "type": "bullets", "max_items": 6})
    return slots

def build_template_id(slide_idx: int, tags: List[str]) -> str:
    base = "template"
    for t in tags:
        if t in ("process", "chevron", "table", "chart", "image", "flow", "comparison", "sequence"):
            base = f"{base}_{t}"
    return f"{base}_s{slide_idx}_v1"

def serialize_slide(slide, slide_idx: int) -> Dict[str, Any]:
    existing = read_notes_json(slide)

    title_key, title_val = detect_title(slide)
    tables = detect_tables(slide)
    text_boxes = detect_text_boxes(slide)
    images = detect_images(slide)
    charts = detect_charts(slide)
    autoshapes = detect_autoshapes(slide)

    tags = infer_tags(tables, images, charts, autoshapes)
    content_slots = propose_slots(slide, title_key, tables, text_boxes, autoshapes)
    template_id = build_template_id(slide_idx, tags) if not existing else existing.get("template_id", f"template_s{slide_idx}_v1")

    meta: Dict[str, Any] = {
        "slide_number": slide_idx,
        "template_id": template_id,
        "tags": tags or ["core"],
        "content_slots": content_slots,
        "constraints": {
            "max_words_per_bullet": 8
        },
        "description": "Auto-generated skeleton. Review and refine."
    }

    if existing:
        meta["existing_meta"] = existing
    if title_val and not any(s["name"] == "title" for s in content_slots):
        # Ensure title slot present if we found a title shape
        meta["content_slots"].insert(0, {"name": "title", "type": "text"})

    return meta

def write_notes_json(slide, meta: Dict[str, Any]):
    # Replace notes with only the JSON block (or append if you prefer)
    txt = json.dumps({k: v for k, v in meta.items() if k not in ("slide_number", "existing_meta")}, indent=2)
    if slide.notes_slide is None:
        slide.notes_slide = slide.part.notes_slide  # ensure notes slide exists
    tf = slide.notes_slide.notes_text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = txt

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx", help="Path to input .pptx")
    ap.add_argument("--out", help="Path to write combined JSON catalog")
    ap.add_argument("--stdout", action="store_true", help="Print JSON to stdout")
    ap.add_argument("--write_notes", dest="write_notes", action="store_true", help="Write suggested JSON back into slide Notes")
    ap.add_argument("--backup", action="store_true", help="When writing notes, save a .bak copy of the PPTX first")
    args = ap.parse_args()

    pptx_path = Path(args.pptx)
    if not pptx_path.exists():
        raise SystemExit(f"File not found: {pptx_path}")

    prs = Presentation(str(pptx_path))
    results: List[Dict[str, Any]] = []

    for idx, slide in enumerate(prs.slides, start=1):
        meta = serialize_slide(slide, idx)
        results.append(meta)
        if args.write_notes:
            write_notes_json(slide, meta)

    if args.write_notes:
        if args.backup:
            backup = pptx_path.with_suffix(".bak.pptx")
            backup.write_bytes(pptx_path.read_bytes())
        prs.save(str(pptx_path))

    if args.stdout:
        print(json.dumps({"templates": results}, indent=2))
    elif args.out:
        Path(args.out).write_text(json.dumps({"templates": results}, indent=2), encoding="utf-8")
    else:
        # default to stdout
        print(json.dumps({"templates": results}, indent=2))

if __name__ == "__main__":
    main()
