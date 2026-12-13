#!/usr/bin/env python3
"""Render a .pptx to a real PDF + per-slide PNG previews for inspection.

Uses LibreOffice headless (soffice) and pdftoppm when available. The
render is a runtime artifact for /app/output; it never goes into the
text-only submission package. If soffice is absent the script says so
and exits 2 — record that limit in result.json limitations instead of
claiming a render check that never happened. The HTML/SVG previews from
preview.py are geometry/text views, not a substitute for this render.

Usage:
    python3 scripts/render_preview.py /app/output/deck.pptx /app/output/render
"""
import argparse, json, shutil, subprocess, sys
from pathlib import Path


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("out_dir")
    ap.add_argument("--dpi", type=int, default=110)
    a = ap.parse_args()
    out = Path(a.out_dir); out.mkdir(parents=True, exist_ok=True)
    if not shutil.which("soffice"):
        print("RENDER_UNAVAILABLE soffice not found; record as limitation, "
              "do not claim a render check")
        return 2
    r = subprocess.run(["soffice", "--headless", "--convert-to", "pdf",
                        "--outdir", str(out), a.pptx],
                       capture_output=True, text=True, timeout=300)
    pdf = out / (Path(a.pptx).stem + ".pdf")
    if r.returncode != 0 or not pdf.exists():
        print(f"RENDER_UNAVAILABLE soffice rc={r.returncode} "
              f"{(r.stderr or r.stdout).strip()[:300]}")
        return 2
    pngs = []
    if shutil.which("pdftoppm"):
        r2 = subprocess.run(["pdftoppm", "-png", "-r", str(a.dpi),
                             str(pdf), str(out / "slide")],
                            capture_output=True, text=True, timeout=300)
        if r2.returncode == 0:
            pngs = sorted(str(p) for p in out.glob("slide-*.png"))
    report = {"pptx": a.pptx, "pdf": str(pdf), "png_previews": pngs,
              "renderer": "LibreOffice headless + pdftoppm",
              "note": "Inspect every PNG: overflow, overlap, placeholder "
                      "labels, footer legibility, template intact. "
                      "Fix the outline/edits, rebuild, re-verify."}
    (out / "render_report.json").write_text(
        json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"OK rendered {pdf} pngs={len(pngs)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
