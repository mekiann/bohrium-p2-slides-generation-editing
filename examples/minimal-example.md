# Minimal example (fictional paper — format illustration only)

Input: `sample-outline.json` — a 9-slide outline for an invented sodium-ion
battery paper (title, motivation, question, method, two results with a
figure placeholder and a data table, mechanism, limitations, conclusion).
Every number carries a `source`; Fig. 3 is `cite-original` because its raw
points are not tabulated.

```bash
pip install python-pptx
python3 scripts/build_deck.py examples/sample-outline.json /tmp/deck-v1.pptx
python3 scripts/verify_deck.py /tmp/deck-v1.pptx --outline examples/sample-outline.json
python3 scripts/preview.py /tmp/deck-v1.pptx /tmp/preview.html /tmp/contact.svg

# edit: retitle slide 5, scoped replace on slide 6, replace its table,
# add a backup slide, update evidence footer, append a rehearsal note
python3 scripts/edit_deck.py /tmp/deck-v1.pptx examples/sample-edit-instructions.json \
    /tmp/deck-v2.pptx --log /tmp/change-log.json
python3 scripts/diff_deck.py /tmp/deck-v1.pptx /tmp/deck-v2.pptx --md /tmp/change-list.md
python3 scripts/verify_deck.py /tmp/deck-v2.pptx
```

Expected: v1 = 9 slides, verify PASS; v2 = 10 slides, verify PASS; the
diff lists slides 5–6 modified, a backup slide added at 8, limitations
moved 8→9, conclusion notes changed. The generated text artefacts from
exactly this run are in this folder (`sample-change-log.json`,
`sample-change-list.md`, `sample-diff.json`, `sample-verify-report.json`,
`sample-deck-structure.json`, `sample-preview.html`,
`sample-contact-sheet.svg`, `sample-result.json`). The `.pptx` files
themselves are not in the package (text-only submission); regenerate them
with the commands above or `python3 scripts/selftest.py`.
