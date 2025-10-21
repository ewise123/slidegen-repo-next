#!/usr/bin/env python3
"""
validate_brand.py
Validate PPTX templates against brand rules in brand/brand_config.yaml.

Checks:
- Notes JSON present per slide (and includes template_id, tags, content_slots)
- Duplicate template_id across decks
- Bullet max words (from brand_config.yaml)
- Title Case (optional, from brand_config.yaml)
- Off-brand fonts (best-effort)
- Off-palette fills (best-effort)
- Margin encroachment (approximate, based on brand_config.yaml margins)

Usage:
  python tooling/validate_brand.py
  python tooling/validate_brand.py --deck templates/01_process_diagrams.pptx
"""

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Dict, Any, List, Optional, Tuple

import yaml
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

ROOT = Path(__file__).resolve().parent.parent
BRAND_YAML = ROOT / "brand" / "brand_config.yaml"
TEMPLATES_DIR = ROOT / "templates"
REPORT_PATH = ROOT / "catalog" / "brand_validation.report.json"

WORD_RE = re.compile(r"\b[\w'-]+\b")
STOPWORDS = {"a","an","the","and","or","but","for","nor","on","in","to","of","at","by","via","with"}

EMU_PER_INCH = 914400

def load_brand() -> Dict[str, Any]:
    if not BRAND_YAML.exists():
        print(f"ERROR: {BRAND_YAML} not found.", file=sys.stderr)
        sys.exit(2)
    return yaml.safe_load(BRAND_YAML.read_text(encoding="utf-8"))

def read_notes_json(slide) -> Optional[Dict[str, Any]]:
    try:
        if slide.notes_slide and slide.notes_slide.notes_text_frame:
            raw = (slide.notes_slide.notes_text_frame.text or "").strip()
            if not raw:
                return None
            # try direct parse, fallback to brace-bounded substring
            try:
                return json.loads(raw)
            except Exception:
                s = raw.find("{"); e = raw.rfind("}")
                if s != -1 and e != -1 and e > s:
                    return json.loads(raw[s:e+1])
    except Exception:
        pass
    return None

def is_title_case(text: str) -> bool:
    words = [w for w in re.findall(WORD_RE, text)]
    if not words:
        return True
    for i, w in enumerate(words):
        if i > 0 and w.lower() in STOPWORDS:
            continue
        if not w[0].isupper():
            return False
    return True

def rgb_hex(rgb) -> Optional[str]:
    try:
        return f"#{int(rgb[0]):02X}{int(rgb[1]):02X}{int(rgb[2]):02X}"
    except Exception:
        return None

def collect_text_shapes(slide):
    for shp in slide.shapes:
        if hasattr(shp, "text_frame") and shp.text_frame:
            yield shp

EMU_PER_INCH = 914400

def within_margins(shp, prs, cfg) -> bool:
    """Check shape bbox is inside configured margins using presentation slide size."""
    try:
        ml = float(cfg["layout"]["margin_left_in"]) * EMU_PER_INCH
        mr = float(cfg["layout"]["margin_right_in"]) * EMU_PER_INCH
        mt = float(cfg["layout"]["margin_top_in"]) * EMU_PER_INCH
        mb = float(cfg["layout"]["margin_bottom_in"]) * EMU_PER_INCH
    except Exception:
        return True  # no margin config -> skip

    sw = prs.slide_width
    sh = prs.slide_height
    x, y, w, h = shp.left, shp.top, shp.width, shp.height
    return (x >= ml and (x + w) <= (sw - mr) and y >= mt and (y + h) <= (sh - mb))

def count_words(text: str) -> int:
    return len(re.findall(WORD_RE, text))

def validate_deck(pptx_path: Path, cfg: Dict[str, Any]) -> List[Dict[str, Any]]:
    prs = Presentation(str(pptx_path))
    palette = set([c.upper() for c in cfg.get("chart_palette", [])] +
                  [str(v).upper() for v in cfg.get("colors", {}).values()])
    heading = cfg.get("fonts", {}).get("heading")
    body = cfg.get("fonts", {}).get("body")
    max_words_per_bullet = cfg.get("guidelines", {}).get("max_words_per_bullet", 12)
    title_case_required = cfg.get("guidelines", {}).get("title_case_required", False)

    findings: List[Dict[str, Any]] = []

    for idx, slide in enumerate(prs.slides, start=1):
        meta = read_notes_json(slide)
        if not meta:
            findings.append({"level":"error","deck":pptx_path.name,"slide":idx,
                             "code":"missing_notes_json","msg":"No JSON in Notes"})
            continue

        # Required JSON keys
        for key in ("template_id","tags","content_slots"):
            if key not in meta:
                findings.append({"level":"error","deck":pptx_path.name,"slide":idx,
                                 "code":"missing_json_key","msg":f"Notes JSON missing '{key}'"})

        # Title Case (optional)
        if title_case_required and slide.shapes.title is not None:
            t = (slide.shapes.title.text or "").strip()
            if t and not is_title_case(t):
                findings.append({"level":"warn","deck":pptx_path.name,"slide":idx,
                                 "code":"title_case","msg":f"Title not in Title Case: '{t}'"})

        # Bullet length
        for shp in collect_text_shapes(slide):
            try:
                tf = shp.text_frame
                for p in tf.paragraphs:
                    # treat any paragraph as potential bullet; conservative
                    text = "".join(r.text for r in p.runs)
                    if text and count_words(text) > max_words_per_bullet:
                        findings.append({"level":"warn","deck":pptx_path.name,"slide":idx,
                                         "code":"bullet_length",
                                         "msg":f"Bullet has {count_words(text)} words (> {max_words_per_bullet})",
                                         "shape": getattr(shp, "name", "")})
            except Exception:
                continue

        # Fonts (best-effort)
        allowed_fonts = {f for f in (heading, body) if f}
        if allowed_fonts:
            for shp in collect_text_shapes(slide):
                try:
                    for p in shp.text_frame.paragraphs:
                        for r in p.runs:
                            name = r.font.name
                            if name and name not in allowed_fonts:
                                findings.append({"level":"warn","deck":pptx_path.name,"slide":idx,
                                                 "code":"font_off_brand",
                                                 "msg":f"Run font '{name}' not in {sorted(allowed_fonts)}",
                                                 "shape": getattr(shp,"name","")})
                except Exception:
                    continue

        # Fill colors (best-effort)
        for shp in slide.shapes:
            try:
                if shp.fill and shp.fill.type and shp.fill.fore_color and shp.fill.fore_color.rgb:
                    hx = rgb_hex(shp.fill.fore_color.rgb)
                    if hx and palette and hx.upper() not in palette:
                        findings.append({"level":"info","deck":pptx_path.name,"slide":idx,
                                         "code":"color_off_palette","msg":f"Fill {hx} not in brand palette"})
            except Exception:
                pass

        # Margins (approx)
        for shp in slide.shapes:
            if shp.shape_type in (MSO_SHAPE_TYPE.TEXT_BOX, MSO_SHAPE_TYPE.PLACEHOLDER, MSO_SHAPE_TYPE.TABLE):
                if not within_margins(shp, prs, cfg):  # pass the slide (not the presentation)
                    findings.append({"level":"info","deck":pptx_path.name,"slide":idx,
                                     "code":"margin_violation","msg":"Shape exceeds configured margins",
                                     "shape": getattr(shp,"name","")})

    return findings

def duplicate_ids_across(decks: List[Path]) -> List[Dict[str, Any]]:
    results: List[Dict[str, Any]] = []
    seen: Dict[str, Tuple[str,int]] = {}
    for d in decks:
        prs = Presentation(str(d))
        for idx, slide in enumerate(prs.slides, start=1):
            meta = read_notes_json(slide)
            if not meta or "template_id" not in meta:
                continue
            tid = meta["template_id"]
            if tid in seen:
                prev_deck, prev_idx = seen[tid]
                results.append({"level":"error","deck":d.name,"slide":idx,
                                "code":"duplicate_template_id",
                                "msg":f"template_id '{tid}' duplicates {prev_deck} slide {prev_idx}"})
            else:
                seen[tid] = (d.name, idx)
    return results

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--deck", help="Validate a single deck (.pptx). If omitted, validate all in /templates.")
    args = ap.parse_args()

    cfg = load_brand()
    decks = [Path(args.deck)] if args.deck else sorted(TEMPLATES_DIR.glob("*.pptx"))

    all_findings: List[Dict[str, Any]] = []
    for d in decks:
        if not d.exists():
            print(f"WARNING: deck not found: {d}")
            continue
        all_findings.extend(validate_deck(d, cfg))
    all_findings.extend(duplicate_ids_across(decks))

    errors = [f for f in all_findings if f["level"] == "error"]
    warns  = [f for f in all_findings if f["level"] == "warn"]
    infos  = [f for f in all_findings if f["level"] == "info"]

    print(f"Validation complete: {len(errors)} errors, {len(warns)} warnings, {len(infos)} infos.")
    if errors:
        print("Errors:")
        for f in errors:
            print(f" - {f['deck']} s{f['slide']} [{f['code']}] {f['msg']}")
    if warns:
        print("Warnings (first 20):")
        for f in warns[:20]:
            print(f" - {f['deck']} s{f['slide']} [{f['code']}] {f['msg']}")
        if len(warns) > 20:
            print(f"   ...and {len(warns)-20} more warnings")

    REPORT_PATH.parent.mkdir(parents=True, exist_ok=True)
    REPORT_PATH.write_text(json.dumps({
        "errors": errors, "warnings": warns, "infos": infos
    }, indent=2), encoding="utf-8")

    # Exit non-zero if any errors (useful for CI)
    sys.exit(1 if errors else 0)

if __name__ == "__main__":
    main()
