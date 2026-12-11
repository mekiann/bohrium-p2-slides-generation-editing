#!/usr/bin/env python3
"""End-to-end self-test on the bundled example (fictional paper).

Builds a deck from examples/sample-outline.json, applies
examples/sample-edit-instructions.json (set_title, scoped replace_text,
set_table, add_slide, set_evidence, set_notes), checks that an ambiguous
replace is refused, verifies both decks, diffs them and writes text
previews/structure into examples/. The .pptx files go to a temp dir only —
the submission package stays text-only.

Usage: python3 scripts/selftest.py [--keep /tmp/dir]
Exit code 0 only if every check passes.
"""
import argparse
import json
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
import deckkit

ROOT = Path(__file__).resolve().parent.parent
EX = ROOT / "examples"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--keep", help="directory for the .pptx files (default: temp)")
    args = ap.parse_args()
    work = Path(args.keep) if args.keep else Path(tempfile.mkdtemp(prefix="deckkit-"))
    work.mkdir(parents=True, exist_ok=True)
    checks = []

    def check(name, ok, detail=""):
        checks.append({"check": name, "ok": bool(ok), "detail": detail})
        print(f"{'PASS' if ok else 'FAIL'}  {name}  {detail}")

    outline = json.loads((EX / "sample-outline.json").read_text(encoding="utf-8"))
    edits = json.loads((EX / "sample-edit-instructions.json").read_text(encoding="utf-8"))

    v1 = work / "sample-v1.pptx"
    built = deckkit.build_deck(outline, v1)
    check("build from outline", built["slides"] == len(outline["slides"]),
          f"{built['slides']} slides")

    rep1 = deckkit.verify_deck(v1, outline)
    check("verify v1 (bounds/overflow/notes/evidence/table fidelity)",
          rep1["verdict"] == "PASS",
          f"issues={rep1['issues']} warnings={rep1['warnings']}")

    # scoped edits, incl. structural add_slide
    v2 = work / "sample-v2.pptx"
    log = deckkit.apply_edits(v1, edits, v2)
    check("apply 6 edit ops", len(log["operations"]) == 6,
          f"touched={log['touched_slides']}")

    rep2 = deckkit.verify_deck(v2)
    check("verify v2 after edits", rep2["verdict"] == "PASS" and rep2["slides"] == 10,
          f"slides={rep2['slides']} issues={rep2['issues']}")

    # non-structural edit must provably leave other slides byte-identical
    v3 = work / "sample-v3.pptx"
    log3 = deckkit.apply_edits(v1, {"operations": [
        {"op": "set_title", "slide": 3, "text": "Question restated for the test",
         "reason": "selftest"}]}, v3)
    check("untouched slides byte-identical after scoped edit",
          len(log3["untouched_slides_verified"]) == 8 and log3["changed_slides"] == [3],
          f"untouched={log3['untouched_slides_verified']} changed={log3['changed_slides']}")

    # ambiguous replace must be refused, and write nothing
    bad = work / "should-not-exist.pptx"
    try:
        deckkit.apply_edits(v1, {"operations": [
            {"op": "replace_text", "slide": "all", "old": "PC-4", "new": "PC-X"}]}, bad)
        check("ambiguous replace refused", False, "no error raised")
    except deckkit.EditError as e:
        check("ambiguous replace refused", not bad.exists(), str(e)[:90])

    # delete + move round-trip
    v4 = work / "sample-v4.pptx"
    deckkit.apply_edits(v2, {"operations": [
        {"op": "move_slide", "from": 10, "to": 9, "reason": "selftest"},
        {"op": "delete_slide", "slide": 10, "reason": "selftest"}]}, v4)
    rep4 = deckkit.verify_deck(v4)
    check("move+delete slides", rep4["slides"] == 9 and rep4["verdict"] == "PASS",
          f"slides={rep4['slides']}")

    diff = deckkit.diff_decks(v1, v2)
    kinds = [c["type"] for c in diff["changes"]]
    check("diff v1->v2 lists changes", "added" in kinds and "modified" in kinds,
          f"changes={kinds}")

    # text-only example artefacts (regenerated, deterministic content)
    (EX / "sample-change-log.json").write_text(
        json.dumps(log, ensure_ascii=False, indent=2), encoding="utf-8")
    (EX / "sample-change-list.md").write_text(
        deckkit.diff_markdown(diff), encoding="utf-8")
    (EX / "sample-diff.json").write_text(
        json.dumps(diff, ensure_ascii=False, indent=2), encoding="utf-8")
    (EX / "sample-verify-report.json").write_text(
        json.dumps(rep2, ensure_ascii=False, indent=2), encoding="utf-8")
    (EX / "sample-deck-structure.json").write_text(
        json.dumps(deckkit.deck_structure(v2), ensure_ascii=False, indent=2),
        encoding="utf-8")
    (EX / "sample-preview.html").write_text(deckkit.preview_html(v2), encoding="utf-8")
    (EX / "sample-contact-sheet.svg").write_text(deckkit.preview_svg(v2), encoding="utf-8")
    check("text previews/structure written to examples/", True,
          "html+svg+json+md, no binary in package")

    failed = [c for c in checks if not c["ok"]]
    print(json.dumps({"verdict": "PASS" if not failed else "FAIL",
                      "checks": len(checks), "failed": len(failed),
                      "pptx_dir": str(work)}, ensure_ascii=False))
    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())
