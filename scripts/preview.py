#!/usr/bin/env python3
"""Write inspectable previews: HTML (full text+notes) and SVG contact sheet.
Usage: python3 preview.py deck.pptx preview.html [contact.svg]"""
import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent))
import deckkit
deck,html=sys.argv[1],sys.argv[2]
Path(html).write_text(deckkit.preview_html(deck),encoding="utf-8")
print(f"wrote {html}")
if len(sys.argv)>3:
    Path(sys.argv[3]).write_text(deckkit.preview_svg(deck),encoding="utf-8")
    print(f"wrote {sys.argv[3]}")
