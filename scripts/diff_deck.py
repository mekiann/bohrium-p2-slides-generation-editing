#!/usr/bin/env python3
"""Slide-level change list between two deck versions (JSON + Markdown).
Usage: python3 diff_deck.py old.pptx new.pptx [--json diff.json] [--md diff.md]"""
import argparse, json, sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent))
import deckkit
ap=argparse.ArgumentParser(); ap.add_argument("old"); ap.add_argument("new")
ap.add_argument("--json"); ap.add_argument("--md"); a=ap.parse_args()
d=deckkit.diff_decks(a.old,a.new)
if a.json: Path(a.json).write_text(json.dumps(d,ensure_ascii=False,indent=2),encoding="utf-8")
md=deckkit.diff_markdown(d)
if a.md: Path(a.md).write_text(md,encoding="utf-8")
print(md)
