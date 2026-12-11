#!/usr/bin/env python3
"""Build an editable .pptx from an outline JSON (see templates/outline-template.json).
Usage: python3 build_deck.py outline.json out.pptx [--template master.pptx]"""
import argparse, json, sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent))
import deckkit
ap=argparse.ArgumentParser(); ap.add_argument("outline"); ap.add_argument("out")
ap.add_argument("--template"); a=ap.parse_args()
outline=json.loads(Path(a.outline).read_text(encoding="utf-8"))
print(json.dumps(deckkit.build_deck(outline,a.out,a.template),ensure_ascii=False,indent=2))
