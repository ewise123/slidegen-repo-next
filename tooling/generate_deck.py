#!/usr/bin/env python3
"""
generate_deck.py
MVP generator: parse a structured outline and produce a branded .pptx.

Layer 1 (this file):
- Parse outline text (your SCQA/pyramid format)
- Choose a template per slide (heuristics + tags, fallback to baseline)
- Build a new deck using brand/company_theme.pptx
- For each slide: add Title + Content and populate bullets
- Write result to /examples/generated_<slug>.pptx

Later (Layer 2/3):
- Place content into exact templates by template_id using slide clone + named shapes
- Add AI expansion / auto-tagging / feedback capture
"""

import argparse
import json
import re
import shutil
import tempfile
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parent.parent
BRAND_THEME = ROOT / "brand" / "company_theme.pptx"
MASTER_BASE = ROOT / "templates" / "Master_Template_Deck.pptx"
CATALOG_JSON = ROOT / "catalog" / "templates.catalog.json"
EXAMPLES_DIR = ROOT / "examples"

# ---------------------------
# Outline parser
# ---------------------------

SLIDE_HEADER_RE = re.compile(r'^\s*Slide\s+(\d+)\s+"?(.*?)"?\s*$', re.IGNORECASE)
SECTION_RE = re.compile(r"^(Content\s*\(Bullets\):|Graphic/Layout Instructions:|Image/Icon Suggestions:|Speaker Notes:)\s*$", re.IGNORECASE)

def parse_outline(text: str) -> Dict[str, Any]:
    lines = [l.rstrip() for l in text.splitlines()]
    deck_meta: Dict[str, Any] = {"title": None, "objective": None, "audience": None, "storyline": None, "slide_count": None}
    slides: List[Dict[str, Any]] = []

    # capture basic metadata
    def get_meta(block: List[str]):
        nonlocal deck_meta
        # very tolerant parsing of the "Deck Overview" section
        blob = "\n".join(block)
        m = re.search(r"Objective:\s*(.*)", blob, re.IGNORECASE)
        if m: deck_meta["objective"] = m.group(1).strip()
        m = re.search(r"Audience\s*&\s*Time:\s*(.*)", blob, re.IGNORECASE)
        if m: deck_meta["audience"] = m.group(1).strip()
        m = re.search(r"Storyline.*?:\s*(.*)", blob, re.IGNORECASE)
        if m: deck_meta["storyline"] = m.group(1).strip()
        m = re.search(r"Slide count:\s*([0-9]+)", blob, re.IGNORECASE)
        if m: deck_meta["slide_count"] = int(m.group(1))

    i = 0
    # First, try to find "Deck Overview:" and read until first Slide header
    if "Deck Overview:" in text:
        start = None
        for idx, line in enumerate(lines):
            if (line or "").strip().lower().startswith("deck overview"):
                start = idx
                break
        if start is not None:
            # collect until first slide header
            end = start + 1
            while end < len(lines) and not SLIDE_HEADER_RE.match(lines[end] or ""):
                end += 1
            get_meta(lines[start:end])

    # Now parse slides
    while i < len(lines):
        m = SLIDE_HEADER_RE.match(lines[i] or "")
        if not m:
            i += 1
            continue
        slide_num = int(m.group(1))
        title = m.group(2).strip()
        i += 1

        # Sections we recognize
        content_bullets: List[str] = []
        gfx_instructions: List[str] = []
        icon_suggestions: List[str] = []
        speaker_notes: List[str] = []

        current = None
        while i < len(lines):
            if SLIDE_HEADER_RE.match(lines[i] or ""):
                break
            sm = SECTION_RE.match(lines[i] or "")
            if sm:
                label = sm.group(1).lower()
                if "content" in label:
                    current = "content"
                elif "graphic/layout" in label:
                    current = "gfx"
                elif "image/icon" in label:
                    current = "icons"
                elif "speaker notes" in label:
                    current = "notes"
                i += 1
                continue

            # bullet or free line handling
            line = lines[i].strip()
            if current == "content":
                if line:
                    # handle bullets that may not be prefixed with '-'
                    content_bullets.append(line.lstrip("-• ").strip())
            elif current == "gfx":
                if line:
                    gfx_instructions.append(line.lstrip("-• ").strip())
            elif current == "icons":
                if line:
                    icon_suggestions.append(line.lstrip("-• ").strip())
            elif current == "notes":
                speaker_notes.append(line)
            i += 1

        slides.append({
            "number": slide_num,
            "title": title,
            "bullets": content_bullets,
            "gfx": gfx_instructions,
            "icons": icon_suggestions,
            "notes": "\n".join(speaker_notes).strip()
        })

    return {"meta": deck_meta, "slides": slides}

# ---------------------------
# Template selection (simple heuristics for MVP)
# ---------------------------

def clear_all_slides(prs: Presentation):
    """Remove all slides from a presentation (python-pptx lacks public API)."""
    sld_id_lst = getattr(prs.slides, "_sldIdLst", None)  # pylint: disable=protected-access
    if sld_id_lst is None:
        return
    for sld_id in list(sld_id_lst):
        r_id = sld_id.rId  # type: ignore[attr-defined]
        prs.part.drop_rel(r_id)  # pylint: disable=protected-access
        sld_id_lst.remove(sld_id)

def load_base_presentation(path: Path) -> Tuple[Presentation, Callable[[], None]]:
    """
    Load a template or presentation file. If the input is a .potx theme, copy it to a
    temporary .pptx so python-pptx can open it. Returns the presentation instance and a
    cleanup callback.
    """
    cleanup: Callable[[], None] = lambda: None
    if path.suffix.lower() == ".potx":
        tmp_dir = Path(tempfile.mkdtemp(prefix="slidegen_theme_"))
        tmp_path = tmp_dir / f"{path.stem}.pptx"
        shutil.copyfile(path, tmp_path)
        try:
            prs = Presentation(str(tmp_path))
        except Exception:
            shutil.rmtree(tmp_dir, ignore_errors=True)
            raise
        cleanup = lambda: shutil.rmtree(tmp_dir, ignore_errors=True)
        return prs, cleanup
    prs = Presentation(str(path))
    return prs, cleanup

def load_catalog() -> List[Dict[str, Any]]:
    if not CATALOG_JSON.exists():
        return []
    data = json.loads(CATALOG_JSON.read_text(encoding="utf-8"))
    return data.get("templates", [])

def choose_template(slide: Dict[str, Any], catalog: List[Dict[str, Any]]) -> Dict[str, Any]:
    """
    Very simple heuristic:
    - If title contains 'Decision tree' or 'flow', prefer a process/flow template (chevron/flow)
    - If '2×2', '2x2', 'quadrant' in text, pick a 2x2 (if present; else fallback)
    - Else fallback to core title+content layout (from your Master deck)
    """
    title = (slide.get("title") or "").lower()
    text_blob = " ".join(slide.get("bullets", []) + slide.get("gfx", []))
    blob = f"{title} {text_blob}".lower()

    # keyword to tags
    if any(k in blob for k in ["2x2", "2×2", "quadrant"]):
        for t in catalog:
            if "matrix" in t.get("tags", []) and "2x2" in t.get("tags", []):
                return t
    if any(k in blob for k in ["flowchart", "decision tree", "flow", "chevron"]):
        for t in catalog:
            if "process" in t.get("tags", []) or "chevron" in t.get("tags", []):
                return t

    # fallback: core title+content (we'll just generate a simple slide)
    return {
        "template_id": "core_title_content_fallback",
        "source_deck": str((ROOT / "templates" / "Master_Template_Deck.pptx").relative_to(ROOT).as_posix()),
        "content_slots": [
            {"name": "title", "type": "text"},
            {"name": "content", "type": "bullets", "max_items": 8}
        ],
        "description": "Basic branded title + content slide (fallback)"
    }

# ---------------------------
# Deck builder (MVP: Title+Content)
# ---------------------------

def add_title_content_slide(prs: Presentation, title: str, bullets: List[str], footer_hint: Optional[str] = None):
    title_types = {PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE}
    body_types = {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT}

    layout = None
    fallback_layout = None
    for lo in prs.slide_layouts:
        name = (lo.name or "").lower()
        ph_types = [ph.placeholder_format.type for ph in lo.placeholders]
        has_title = any(t in title_types for t in ph_types)
        body_count = sum(1 for t in ph_types if t in body_types)
        if not has_title or body_count == 0:
            continue
        if "content" in name and body_count == 1:
            layout = lo
            break
        if fallback_layout is None and "title slide" not in name:
            fallback_layout = lo
    if layout is None:
        layout = fallback_layout or prs.slide_layouts[0]

    slide = prs.slides.add_slide(layout)

    # Title
    if slide.shapes.title:
        slide.shapes.title.text = title or ""

    # Body: prefer BODY/CONTENT placeholders, fall back to first text placeholder
    body = None
    fallback_text = None
    for ph in slide.placeholders:
        t = ph.placeholder_format.type
        if t in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE):
            continue
        if hasattr(ph, "text_frame"):
            if t in (PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT):
                body = ph
                break
            if fallback_text is None:
                fallback_text = ph

    if body is None:
        body = fallback_text

    if body is not None and hasattr(body, "text_frame") and body.text_frame:
        tf = body.text_frame
        tf.clear()
        for i, b in enumerate(bullets[:12]):
            if i == 0:
                tf.text = b
            else:
                p = tf.add_paragraph()
                p.text = b
                p.level = 0

    # Optional footer hint with layout intent
    if footer_hint:
        left = Inches(0.5)
        top = prs.slide_height - Inches(0.6)
        width = prs.slide_width - Inches(1.0)
        height = Inches(0.4)
        box = slide.shapes.add_textbox(left, top, width, height)
        para = box.text_frame.paragraphs[0]
        run = para.add_run()
        text = f"Layout hint: {footer_hint}"
        run.text = text if len(text) <= 180 else text[:180] + "..."
        run.font.size = Pt(10)

def slugify(name: str) -> str:
    return re.sub(r"[^a-z0-9]+", "-", (name or "deck").lower()).strip("-")

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("outline_path", help="Path to outline .txt/.md")
    ap.add_argument("--title", help="Deck title override")
    ap.add_argument("--out", help="Output pptx path", default=None)
    args = ap.parse_args()

    text = Path(args.outline_path).read_text(encoding="utf-8")
    outline = parse_outline(text)
    catalog = load_catalog()

    candidates: List[Path] = []
    if BRAND_THEME.exists():
        candidates.append(BRAND_THEME)
    if MASTER_BASE.exists():
        candidates.append(MASTER_BASE)
    if not candidates:
        print(f"ERROR: No base deck found. Expected at least {MASTER_BASE}")
        return

    prs: Optional[Presentation] = None
    cleanup: Callable[[], None] = lambda: None
    last_error: Optional[Exception] = None
    for candidate in candidates:
        try:
            prs, cleanup = load_base_presentation(candidate)
            break
        except Exception as exc:
            cleanup()
            cleanup = lambda: None
            last_error = exc
    if prs is None:
        checked = ", ".join(str(p) for p in candidates)
        print(f"ERROR: Unable to load base deck (checked: {checked})")
        if last_error:
            print(f"  Reason: {last_error}")
        return

    try:
        clear_all_slides(prs)

        deck_title = args.title or (outline["meta"].get("objective") or "Generated Deck")
        try:
            title_layout = prs.slide_layouts[0]
            s0 = prs.slides.add_slide(title_layout)
            if s0.shapes.title:
                s0.shapes.title.text = deck_title
            for ph in s0.placeholders:
                if ph != s0.shapes.title and hasattr(ph, "text_frame"):
                    ph.text_frame.text = outline["meta"].get("audience") or ""
                    break
        except Exception:
            pass

        for slide_data in outline["slides"]:
            chosen = choose_template(slide_data, catalog)
            footer = f"{chosen.get('template_id')} - {chosen.get('description', '')}"
            bullets = slide_data.get("bullets", [])
            if not bullets and slide_data.get("notes"):
                bullets = [ln for ln in slide_data["notes"].splitlines() if ln.strip()][:5]
            gfx_hint = (slide_data.get("gfx") or [""])[0].strip()
            footer_hint_parts = [part for part in (gfx_hint, footer.strip()) if part]
            footer_hint = " | ".join(footer_hint_parts) if footer_hint_parts else None
            add_title_content_slide(
                prs,
                slide_data.get("title", ""),
                bullets,
                footer_hint=footer_hint,
            )

        EXAMPLES_DIR.mkdir(parents=True, exist_ok=True)
        out_path = args.out or (EXAMPLES_DIR / f"generated_{slugify(deck_title)}.pptx")
        prs.save(str(out_path))
        print(f"Wrote {out_path}")
    finally:
        cleanup()

if __name__ == "__main__":
    main()
