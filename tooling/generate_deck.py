#!/usr/bin/env python3
"""
generate_deck.py
MVP generator: parse a structured outline and produce a branded .pptx.

Layer 1 (this file):
- Parse outline text (your SCQA/pyramid format)
- Map outline sections into master_template_deck layouts (title + two content columns)
- Build a new deck using templates/master_template_deck.pptx
- Keep the branded outro slide from the master deck at the end
- Write result to /examples/generated_<slug>.pptx

Later (Layer 2/3):
- Place content into exact templates by template_id using slide clone + named shapes
- Add AI expansion / auto-tagging / feedback capture
"""

import argparse
import re
from pathlib import Path
from typing import Any, Dict, List

from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER

ROOT = Path(__file__).resolve().parent.parent
MASTER_TEMPLATE = ROOT / "templates" / "master_template_deck.pptx"
EXAMPLES_DIR = ROOT / "examples"

# ---------------------------
# Outline parser
# ---------------------------

SLIDE_HEADER_RE = re.compile(r'^\s*#*\s*Slide\s+(\d+)\s*["\-??:]*\s*(.*)$', re.IGNORECASE)
SECTION_RE = re.compile(r'^\s*\**\s*(Content(?:\s*\(Bullets\))?|Graphic/Layout Instructions|Image/Icon Suggestions|Speaker Notes)\s*\**:?\s*$', re.IGNORECASE)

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
        line_for_match = lines[i] or ""
        m = SLIDE_HEADER_RE.match(line_for_match)
        if not m:
            i += 1
            continue
        slide_num = int(m.group(1))
        title = m.group(2).strip().strip("\"'“”‘’-–—: ").strip()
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
            raw_line = lines[i]
            line = raw_line.strip()
            if not line or not line.strip('-*_ '):
                i += 1
                continue
            if current == "content":
                content_bullets.append(line.lstrip("-• ").strip())
            elif current == "gfx":
                gfx_instructions.append(line.lstrip("-• ").strip())
            elif current == "icons":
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
# Deck helpers
# ---------------------------

def remove_slide(prs: Presentation, index: int) -> None:
    """Remove a slide by index without disturbing other layouts."""
    sld_id_lst = getattr(prs.slides, "_sldIdLst", None)  # pylint: disable=protected-access
    if sld_id_lst is None or not (0 <= index < len(sld_id_lst)):
        return
    sld_id = sld_id_lst[index]
    prs.part.drop_rel(sld_id.rId)  # pylint: disable=protected-access
    sld_id_lst.remove(sld_id)

def move_slide(prs: Presentation, old_index: int, new_index: int) -> None:
    """Move slide from old_index to new_index (0-based)."""
    sld_id_lst = getattr(prs.slides, "_sldIdLst", None)  # pylint: disable=protected-access
    if sld_id_lst is None or not (0 <= old_index < len(sld_id_lst)):
        return
    new_index = max(0, min(new_index, len(sld_id_lst) - 1))
    sld_id = sld_id_lst[old_index]
    sld_id_lst.remove(sld_id)
    sld_id_lst.insert(new_index, sld_id)

def find_two_column_layout(prs: Presentation):
    """Locate a layout with a title placeholder and at least two body placeholders."""
    title_types = {PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE}
    body_types = {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT}
    fallback = None
    for layout in prs.slide_layouts:
        ph_types = [ph.placeholder_format.type for ph in layout.placeholders]
        if not any(t in title_types for t in ph_types):
            continue
        body_count = sum(1 for t in ph_types if t in body_types)
        if body_count < 2:
            continue
        name = (layout.name or "").lower()
        if "two" in name or "2" in name:
            return layout
        if fallback is None:
            fallback = layout
    return fallback

def get_body_placeholders(slide) -> List[Any]:
    body_types = {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT}
    return sorted(
        [
            ph for ph in slide.placeholders
            if ph.placeholder_format.type in body_types and hasattr(ph, "text_frame")
        ],
        key=lambda ph: ph.placeholder_format.idx
    )

def populate_text_frame(tf, lines: List[str]) -> None:
    tf.clear()
    clean_lines = [line.strip() for line in lines if line and line.strip()]
    if not clean_lines:
        return
    tf.text = clean_lines[0]
    for line in clean_lines[1:]:
        para = tf.add_paragraph()
        para.text = line
        para.level = 0

def populate_instruction_frame(tf, gfx: List[str], icons: List[str]) -> None:
    tf.clear()
    sections = [
        ("Graphic/Layout Instructions", [item.strip() for item in gfx if item and item.strip()]),
        ("Image/Icon Suggestions", [item.strip() for item in icons if item and item.strip()]),
    ]
    first_section = True
    for heading, items in sections:
        if not items:
            continue
        paragraph = tf.paragraphs[0] if first_section else tf.add_paragraph()
        paragraph.text = f"{heading}:"
        paragraph.level = 0
        for run in paragraph.runs:
            run.font.bold = True
        for item in items:
            bullet = tf.add_paragraph()
            bullet.text = item
            bullet.level = 1
        first_section = False
    if first_section:
        tf.clear()

def set_speaker_notes(slide, notes: str) -> None:
    notes_frame = slide.notes_slide.notes_text_frame
    notes_frame.clear()
    if not notes or not notes.strip():
        return
    lines = [line.rstrip() for line in notes.splitlines()]
    if not lines:
        return
    notes_frame.text = lines[0]
    for line in lines[1:]:
        para = notes_frame.add_paragraph()
        para.text = line

def populate_content_slide(slide, slide_payload: Dict[str, Any]) -> None:
    if slide.shapes.title:
        slide.shapes.title.text = slide_payload.get("title", "") or ""

    bodies = get_body_placeholders(slide)
    bullets = slide_payload.get("bullets", []) or []
    if not bullets and slide_payload.get("notes"):
        fallback = [ln.strip() for ln in slide_payload["notes"].splitlines() if ln.strip()]
        bullets = fallback[:5]
    if bodies:
        populate_text_frame(bodies[0].text_frame, bullets)
    if len(bodies) > 1:
        populate_instruction_frame(
            bodies[1].text_frame,
            slide_payload.get("gfx", []),
            slide_payload.get("icons", []),
        )
    for extra in bodies[2:]:
        extra.text_frame.clear()
    set_speaker_notes(slide, slide_payload.get("notes", ""))


def add_content_slide(prs: Presentation, layout, slide_payload: Dict[str, Any]):
    slide = prs.slides.add_slide(layout)
    populate_content_slide(slide, slide_payload)
    return slide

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

    if not MASTER_TEMPLATE.exists():
        print(f"ERROR: Master template not found at {MASTER_TEMPLATE}")
        return

    master_reference = Presentation(str(MASTER_TEMPLATE))
    prs = Presentation(str(MASTER_TEMPLATE))
    if len(prs.slides) < 2:
        print("ERROR: Master template must contain at least a title and content layout slide.")
        return

    content_layout = prs.slides[1].slide_layout if len(prs.slides) > 1 else None
    if content_layout is None:
        content_layout = find_two_column_layout(prs)
    if content_layout is None:
        print("ERROR: Unable to locate a title + two content layout in the master template.")
        return

    deck_title = args.title or (outline["meta"].get("objective") or "Generated Deck")
    title_slide = prs.slides[0]
    if title_slide.shapes.title:
        title_slide.shapes.title.text = deck_title
    for ph in title_slide.placeholders:
        if ph != title_slide.shapes.title and hasattr(ph, "text_frame"):
            ph.text_frame.clear()
    set_speaker_notes(title_slide, "")

    slides_data = outline["slides"]

    if slides_data:
        first_content_slide = prs.slides[1]
        populate_content_slide(first_content_slide, slides_data[0])
        for slide_data in slides_data[1:]:
            add_content_slide(prs, content_layout, slide_data)
            move_slide(prs, len(prs.slides) - 1, len(prs.slides) - 2)
    else:
        remove_slide(prs, 1)


    EXAMPLES_DIR.mkdir(parents=True, exist_ok=True)
    out_path = args.out or (EXAMPLES_DIR / f"generated_{slugify(deck_title)}.pptx")
    prs.save(str(out_path))
    print(f"Wrote {out_path}")

if __name__ == "__main__":
    main()
