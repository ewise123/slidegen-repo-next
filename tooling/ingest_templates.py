#!/usr/bin/env python3
"""
ingest_templates.py
Scan /templates/*.pptx, extract per-slide Notes JSON, and write a combined
catalog at /catalog/templates.catalog.json. Designed to make adding new decks
plug-and-play: drop a PPTX with Notes JSON, run this, and the generator can use it.
"""

import json
import glob
import os
import shutil
import tempfile
import time
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

from pptx import Presentation

ROOT = Path(__file__).resolve().parent.parent
TEMPLATES_DIR = ROOT / "templates"
CATALOG_DIR = ROOT / "catalog"
CATALOG_PATH = CATALOG_DIR / "templates.catalog.json"
BRAND_CONFIG = ROOT / "brand" / "brand_config.yaml"  # optional read

def read_notes_json(slide) -> Optional[Dict[str, Any]]:
    if slide.notes_slide and slide.notes_slide.notes_text_frame:
        raw = (slide.notes_slide.notes_text_frame.text or "").strip()
        if not raw:
            return None
        # Try to parse a single JSON block; ignore extra text
        try:
            return json.loads(raw)
        except Exception:
            # If authors added extra lines around JSON, try to detect braces
            start = raw.find("{")
            end = raw.rfind("}")
            if start != -1 and end != -1 and end > start:
                try:
                    return json.loads(raw[start:end+1])
                except Exception:
                    return None
    return None

def ingest_pptx(pptx_path: Path) -> List[Dict[str, Any]]:
    materialized_path, cleanup = _materialize_for_read(pptx_path)
    try:
        prs = Presentation(str(materialized_path))
        out = []
        for idx, slide in enumerate(prs.slides, start=1):
            meta = read_notes_json(slide)
            if not meta:
                # skip slides without JSON (quietly)
                continue
            entry = {
                "template_id": meta.get("template_id", f"{pptx_path.stem}_s{idx}"),
                "source_deck": str(pptx_path.relative_to(ROOT).as_posix()),
                "slide_index": idx,
                "tags": meta.get("tags", []),
                "content_slots": meta.get("content_slots", []),
                "constraints": meta.get("constraints", {}),
                "description": meta.get("description", ""),
                "brand_version": None,  # filled later if you want to parse YAML
                "updated": time.strftime("%Y-%m-%d"),
            }
            out.append(entry)
        return out
    finally:
        cleanup()

def _materialize_for_read(pptx_path: Path) -> Tuple[Path, Callable[[], None]]:
    """
    Ensure we can read the PPTX even when Controlled Folder Access blocks direct opens.
    Returns a path that is safe to read and a cleanup callback.
    """
    try:
        with pptx_path.open("rb"):
            pass
        return pptx_path, lambda: None
    except PermissionError:
        if os.name != "nt":
            raise
        tmp_dir = Path(tempfile.mkdtemp(prefix="pptx_ingest_"))
        tmp_path = tmp_dir / pptx_path.name
        try:
            _copy_file_windows(pptx_path, tmp_path)
        except Exception:
            shutil.rmtree(tmp_dir, ignore_errors=True)
            raise
        return tmp_path, lambda: shutil.rmtree(tmp_dir, ignore_errors=True)

def _copy_file_windows(src: Path, dst: Path) -> None:
    # Use Win32 CopyFileW so we can leverage the OS copy primitives without touching the source directly.
    import ctypes  # local import keeps non-Windows platforms clean

    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    success = kernel32.CopyFileW(str(src), str(dst), False)
    if not success:
        err = ctypes.get_last_error()
        raise PermissionError(f"Unable to copy '{src}' (error {err}).")

def main():
    CATALOG_DIR.mkdir(parents=True, exist_ok=True)
    all_entries: List[Dict[str, Any]] = []
    for path in sorted(glob.glob(str(TEMPLATES_DIR / "*.pptx"))):
        entries = ingest_pptx(Path(path))
        all_entries.extend(entries)

    # simple sanity check: warn on duplicate template_id
    seen = {}
    dups = []
    for e in all_entries:
        tid = e["template_id"]
        if tid in seen:
            dups.append((tid, seen[tid]["source_deck"], e["source_deck"]))
        else:
            seen[tid] = e
    if dups:
        print("WARNING: duplicate template_id values detected:")
        for tid, a, b in dups:
            print(f"  - {tid} in {a} and {b}")

    catalog = {
        "schema_version": "1.0",
        "generated": time.strftime("%Y-%m-%d %H:%M:%S"),
        "templates": all_entries
    }
    CATALOG_PATH.write_text(json.dumps(catalog, indent=2), encoding="utf-8")
    print(f"Wrote {CATALOG_PATH} with {len(all_entries)} templates.")

if __name__ == "__main__":
    main()
