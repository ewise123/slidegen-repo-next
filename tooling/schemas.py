from __future__ import annotations

from typing import List, Optional

from pydantic import BaseModel, Field


class TagEntry(BaseModel):
    tag: str
    source: str = "user"


class SlideCardDraft(BaseModel):
    slide_id: str
    deck_id: str
    order: int
    title: str = ""
    bullets: List[str] = Field(default_factory=list)
    layout_instructions: Optional[str] = None
    visual_hints: List[str] = Field(default_factory=list)
    speaker_notes: Optional[str] = None
    tags: List[TagEntry] = Field(default_factory=list)

    class Config:
        anystr_strip_whitespace = True


class IngestResponse(BaseModel):
    deck_id: str
    slides: List[SlideCardDraft]

