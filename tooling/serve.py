from __future__ import annotations

import hashlib
from typing import Dict, List

from fastapi import FastAPI, File, HTTPException, UploadFile

from .parse_outline import parse_outline
from .schemas import IngestResponse, SlideCardDraft

app = FastAPI(title="AI SlideGen")

_DECK_STORE: Dict[str, List[SlideCardDraft]] = {}


@app.get("/health")
async def health_check() -> Dict[str, str]:
    return {"status": "ok"}


@app.post("/decks:ingest", response_model=IngestResponse)
async def ingest_outline(file: UploadFile = File(...)) -> IngestResponse:
    raw_bytes = await file.read()
    if not raw_bytes:
        raise HTTPException(status_code=400, detail="Uploaded file is empty.")

    try:
        text = raw_bytes.decode("utf-8")
    except UnicodeDecodeError:
        raise HTTPException(status_code=400, detail="Outline must be UTF-8 encoded.") from None

    deck_id = hashlib.sha256(raw_bytes).hexdigest()[:12]
    slides = parse_outline(text, deck_id=deck_id)
    _DECK_STORE[deck_id] = slides
    return IngestResponse(deck_id=deck_id, slides=slides)


@app.get("/decks/{deck_id}/slides", response_model=IngestResponse)
async def get_deck_slides(deck_id: str) -> IngestResponse:
    slides = _DECK_STORE.get(deck_id)
    if slides is None:
        raise HTTPException(status_code=404, detail="Deck not found.")
    return IngestResponse(deck_id=deck_id, slides=slides)

