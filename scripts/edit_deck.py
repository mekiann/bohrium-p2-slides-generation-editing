#!/usr/bin/env python3
"""Apply scoped edit instructions to a deck; writes a NEW file (never in place)
plus a change log JSON. Usage: python3 edit_deck.py in.pptx edits.json out.pptx [--log log.json]
Exits non-zero and writes nothing if any op is ambiguous or out of range."""
import argparse, json, sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent))
import deckkit
ap=argparse.ArgumentParser(); ap.add_argument("deck"); ap.add_argument("edits"); ap.add_argument("out")
ap.add_argument("--log"); a=ap.parse_args()
ins=json.loads(Path(a.edits).read_text(encoding="utf-8"))
try:
    result=deckkit.apply_edits(a.deck,ins,a.out)
except deckkit.EditError as e:
    print(f"EDIT REFUSED: {e}",file=sys.stderr); raise SystemExit(2)
if a.log: Path(a.log).write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding="utf-8")
print(json.dumps(result,ensure_ascii=False,indent=2))
