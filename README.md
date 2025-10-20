# SlideGen — AI Presentation Generator

SlideGen turns consultant-style outlines into fully branded PowerPoint decks by selecting from a tagged template library and auto-populating content.

## Structure (planned)
- `/brand` — theme `.potx`, brand_config.yaml, logos
- `/templates` — master & category template decks
- `/catalog` — generated catalog (JSON), previews, embeddings
- `/examples` — scrubbed example slides for retrieval grounding
- `/tooling` — ingestion, validation, and generation scripts

## Quick Start (will evolve)
1. Add company theme to `/brand/company_theme.potx`
2. Run ingestion to build `/catalog/templates.catalog.json`
3. Generate decks from an outline via `/tooling/generate_deck.py`

## Governance
- Librarians manage template/tag quality via PRs.
- Users have read access to template decks and catalog.

## Version
- Brand version: TBD (e.g., `2025.1`)
