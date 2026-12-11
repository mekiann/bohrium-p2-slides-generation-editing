# Academic Slides — Generation & Editing

A Skill for turning a paper or research material into an **editable,
evidence-traced** academic deck, and for editing existing decks by scoped,
auditable instructions.

**Core ideas**

1. **One claim per slide — the claim is the title.** Bullets are evidence,
   each tagged with its source (§ / Fig. / Table).
2. **Figures are redrawn only from tabulated data.** Otherwise a labelled
   cite-original placeholder states exactly what to insert and where it
   comes from. No invented curves.
3. **Edits are scoped and provable.** Instruction ops name their slide and
   reason; ambiguous text replacement is refused; untouched slides are
   hash-verified byte-identical; versions are diffed slide-by-slide.
4. **The deck is re-opened and checked** before delivery: bounds, text
   overflow estimate, titles, speaker notes, evidence footers, font floor,
   table-cell fidelity — plus HTML/SVG previews for inspection.

## Quick start

Requires Python 3.10+ and `python-pptx` (`pip install python-pptx`).

```bash
# 1. build from an outline (see templates/outline-template.json)
python3 scripts/build_deck.py examples/sample-outline.json /tmp/deck-v1.pptx

# 2. verify + preview
python3 scripts/verify_deck.py /tmp/deck-v1.pptx --outline examples/sample-outline.json
python3 scripts/preview.py /tmp/deck-v1.pptx /tmp/preview.html /tmp/contact.svg

# 3. edit by instruction (writes a new version + change log)
python3 scripts/edit_deck.py /tmp/deck-v1.pptx examples/sample-edit-instructions.json \
    /tmp/deck-v2.pptx --log /tmp/change-log.json
python3 scripts/diff_deck.py /tmp/deck-v1.pptx /tmp/deck-v2.pptx --md /tmp/change-list.md

# full self-test (build, 6 edit ops, safety proofs, diff, previews)
python3 scripts/selftest.py
```

With a template: `build_deck.py outline.json deck.pptx --template master.pptx`
keeps the template's slide size, master and layouts.

## Layout

- `SKILL.md` — the skill itself: triggers, workflow, output contract,
  exception handling, limits.
- `scripts/` — `deckkit.py` library + CLIs (`build_deck`, `edit_deck`,
  `verify_deck`, `preview`, `diff_deck`, `selftest`).
- `templates/` — outline and edit-instruction JSON templates.
- `resources/` — claim–evidence guide, editing-safety rules, pre-delivery
  checklist, `result.json` schema.
- `examples/` — a complete worked example on a fictional paper (outline,
  edit instructions, generated change log/list, verify report, deck
  structure, HTML/SVG previews, sample result). Text only, by design;
  run `selftest.py` to regenerate the `.pptx` files locally.

## Known limits

Overflow checking is a character-width estimate, not a pixel render.
Figure placeholders need the original figure inserted before presenting
(unless image files are supplied via `image_path`). Slide-number footers
are static and are flagged stale after insert/delete edits. See
`SKILL.md` § Limits.
