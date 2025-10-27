from __future__ import annotations

import re
from typing import Dict, List, Optional

from .schemas import SlideCardDraft

SLIDE_HEADER_RE = re.compile(
    r"^\s*(?:#+\s*)?Slide\s+(\d+)\s*[:\-–]?\s*(.*)$",
    re.IGNORECASE,
)

SECTION_RE = re.compile(
    r"^\s*\**\s*(Content(?:\s*\(Bullets\))?|"
    r"Graphic/Layout Instructions|"
    r"Layout(?:\s*Instructions)?|"
    r"Visual(?:\s*Hints)?|"
    r"Image/Icon Suggestions|"
    r"Speaker Notes)\s*\**:?\s*$",
    re.IGNORECASE,
)


def _clean_leaf(text: str) -> str:
    cleaned = re.sub(r"^\s*[-*+\d.]+\s*", "", text).strip()
    return cleaned


def _normalize_section(name: str) -> str:
    key = name.lower()
    if "content" in key:
        return "bullets"
    if "layout" in key or "graphic" in key:
        return "layout"
    if "visual" in key or "image" in key or "icon" in key:
        return "visual"
    if "speaker" in key:
        return "notes"
    return "other"


def parse_outline(markdown: str, *, deck_id: str) -> List[SlideCardDraft]:
    lines = [line.rstrip("\n") for line in markdown.splitlines()]
    slides: List[SlideCardDraft] = []
    current: Optional[Dict[str, Optional[List[str]]]] = None
    section: Optional[str] = None

    def finalize_slide() -> None:
        nonlocal current
        if not current:
            return
        order = len(slides)
        slides.append(
            SlideCardDraft(
                slide_id=f"{deck_id}-{order:03d}",
                deck_id=deck_id,
                order=order,
                title=current.get("title") or "",
                bullets=current.get("bullets", []) or [],
                layout_instructions="\n".join(current.get("layout", []) or []) or None,
                visual_hints=current.get("visual", []) or [],
                speaker_notes="\n".join(current.get("notes", []) or []) or None,
            )
        )
        current = None

    idx = 0
    while idx < len(lines):
        raw_line = lines[idx]
        match = SLIDE_HEADER_RE.match(raw_line.strip())
        if match:
            finalize_slide()
            title = match.group(2).strip().strip('"').strip()
            current = {
                "title": title,
                "bullets": [],
                "layout": [],
                "visual": [],
                "notes": [],
            }
            section = None
            idx += 1
            continue

        if current is None:
            idx += 1
            continue

        section_match = SECTION_RE.match(raw_line.strip())
        if section_match:
            section = _normalize_section(section_match.group(1))
            idx += 1
            continue

        stripped = raw_line.strip()
        if not stripped:
            if section == "notes":
                current["notes"].append("")
            idx += 1
            continue

        if section == "bullets":
            cleaned = _clean_leaf(raw_line)
            if cleaned:
                current["bullets"].append(cleaned)
        elif section == "layout":
            cleaned = _clean_leaf(raw_line)
            if cleaned:
                current["layout"].append(cleaned)
        elif section == "visual":
            cleaned = _clean_leaf(raw_line)
            if cleaned:
                current["visual"].append(cleaned)
        elif section == "notes":
            current["notes"].append(raw_line.strip())
        else:
            cleaned = _clean_leaf(raw_line)
            if cleaned:
                current["bullets"].append(cleaned)
        idx += 1

    finalize_slide()
    return slides

