#!/usr/bin/env python3
"""Re-open a deck and check bounds, overflow estimate, titles, notes,
evidence footers, font floor and (with --outline) table data fidelity.
Usage: python3 verify_deck.py deck.pptx [--outline outline.json] [--out report.json]
Exit code 0 = PASS (no issues), 1 = FAIL."""
import argparse, json, sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent))
import deckkit
ap=argparse.ArgumentParser(); ap.add_argument("deck"); ap.add_argument("--outline"); ap.add_argument("--out"); a=ap.parse_args()
outline=json.loads(Path(a.outline).read_text(encoding="utf-8")) if a.outline else None
report=deckkit.verify_deck(a.deck,outline)
if a.out: Path(a.out).write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding="utf-8")
print(json.dumps(report,ensure_ascii=False,indent=2))
raise SystemExit(0 if report["verdict"]=="PASS" else 1)
