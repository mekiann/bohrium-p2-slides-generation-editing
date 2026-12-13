---
name: academic-slides-generation-editing
description: Generate and edit academic presentation decks from a paper or research material — one claim per slide, every number/figure/table traced to its source location, scoped versioned edits that provably leave other slides untouched, and a re-open verification pass (bounds, overflow estimate, notes/evidence presence, table fidelity) with HTML/SVG previews. Use when the task is to make, adapt, or revise slides for a group meeting, defence, review, or conference from given material, a template, or a starting deck.
---

# Academic Slides — generation & editing with evidence mapping

**Version 1.0.1** (2026-12-12). The failure modes this skill exists to prevent:
paper paragraphs pasted into text boxes; numbers copied wrong or rounded
from memory; placeholder curves invented where a figure should be cited;
template masters overwritten; an edit to one slide silently breaking the
rest; exported decks with overflowing text nobody checked; and version
chaos where nobody can say what changed. Every step below maps to one of
those.

## When to use

Use when the input is a paper / research material (PDF, text, data tables),
optionally with a template deck, a starting deck to adapt, a fixed audience,
talk length or slide count — and the output must be an **editable** deck a
human can present, check and revise. Not for: literature review or paper
summarisation for its own sake, plotting algorithms, or prose polishing.

## What you produce (per case)

Work in `/app/work/`, deliver in `/app/output/`:

| File | What it is |
|---|---|
| `deck.pptx` | Editable deck: claim titles, evidence bullets, figure placeholders or redraws, data tables, evidence footer + slide number on every slide, speaker notes with talk track and evidence mapping. |
| `preview.html` | Full-text preview: per slide title, body, tables, figure placeholders, evidence footer, notes. Inspectable without PowerPoint. |
| `contact-sheet.svg` | Thumbnail contact sheet (titles + first lines) for a whole-deck glance. |
| `outline.json` | The outline the deck was built from — the deck is reproducible from it. |
| `evidence-map.json` | Per slide: role, claim, evidence locations, figure modes/sources, uncertainty. |
| `verify-report.json` | `scripts/verify_deck.py` output: bounds, overflow estimate, titles, notes, evidence footers, font floor, table fidelity; verdict PASS/FAIL. |
| `change-log.json` + `change-list.md` | Edit/adapt cases: every op with slide, before/after, reason; slide-level diff vs the previous version. |
| `render/deck.pdf` + `render/slide-*.png` | Real rendered preview (`scripts/render_preview.py`, LibreOffice) for page-by-page inspection; exit 2 = no renderer, recorded as a limitation. |
| `result.json` | Structured result per `resources/result-schema.json`: case_id, status, deliverables, per-slide evidence, verification, changes, uncertainty, limitations, plus every `output_contract` field from case.json verbatim. |

The rendered PDF/PNG preview is part of the deliverable (Step 5) —
but never claim a render you did not produce.

## Workflow

### Step 0 — Discover the input (never assume)

1. Read `/input/case.json` and `task.md`. Record `case_id` (`case_id`, else
   `id`, else file stem) — never guess it. Note every `output_contract`
   field: each must appear in `result.json` verbatim (Step 6).
2. Inventory the actual material: paper PDF/text, data files, template
   `.pptx`, starting deck. Read the real files; a filename or label is not
   evidence of content. Note constraints verbatim: audience, minutes,
   slide count, language, template rules, what must be edited vs created.
3. Create `/app/work/` and `/app/output/` immediately. Save a partial
   `result.json` (status `partial`) early; improve it as you go.
4. Check the toolchain: `python3 -c "import pptx"`. If missing,
   `pip install python-pptx` (≥0.6.19; developed/tested on 1.0.2). If it
   cannot be installed, deliver outline + evidence map + notes as the
   partial result and say so — do not fabricate a deck.

### Step 1 — Read for the argument, not the abstract

For a PDF paper, extract the real text first (`pdftotext -layout
paper.pdf /app/work/source.txt` if poppler is present; else pypdf/
PyMuPDF if importable). No text layer (scanned/encrypted) → OCR if
available, otherwise status `partial` naming the unreadable material;
never reconstruct numbers from labels or memory.

Extract: research question, method in one breath, each result with its
exact numbers and locations (§/Fig./Table), mechanism claims, and the
paper's own limitations. Keep a source index as you read: every number you
might put on a slide, with where it lives. Numbers you cannot locate do
not go on slides ("not reported" is the honest slide text).

### Step 2 — Plan the deck as claims (outline.json)

Follow `resources/claim-evidence-guide.md` and
`templates/outline-template.json`:

- One claim per slide; **the claim is the title**. Topic labels ("Results")
  are rejected at this stage, by you.
- Order by the argument (motivation → question → method → results →
  mechanism → limitations → conclusion), not necessarily paper order.
  Respect the case's slide count; overflow goes to labelled Backup slides.
- Each bullet: evidence statement + `source`. Each figure: `mode`
  (`redraw-from-data` only when raw data are tabulated; otherwise
  `cite-original` placeholder naming figure, insertion and source — never
  an invented curve). Tables transcribed cell-exact with source caption.
- Each slide: `evidence[]`, `talk_track`, `transition`, `uncertainty`
  where the paper is silent or ambiguous.

### Step 3 — Build the editable deck

```bash
python3 scripts/build_deck.py outline.json /app/output/deck.pptx \
    [--template template.pptx]     # keeps template size/master/layouts
```

The builder (16:9 by default, or the template's size) renders claim title
(auto-shrunk if long), role line, bullets with `[source]` tags, figure
placeholder/redraw with caption, styled data table, formula line, evidence
footer, slide number, and speaker notes (claim, role, talk track, evidence
mapping, per-bullet sources, uncertainty, transition). It never rewrites a
template master.

**Adapting a starting deck instead:** do not rebuild from scratch. Inspect
it first (`deckkit.deck_structure`), then apply scoped edits (Step 4) so
the author's slides, master and formatting survive.

### Step 4 — Edit by instruction, with proof (edit/adapt cases)

Write `edits.json` per `templates/edit-instructions-template.json`, then:

```bash
python3 scripts/edit_deck.py deck-v1.pptx edits.json deck-v2.pptx --log change-log.json
python3 scripts/diff_deck.py deck-v1.pptx deck-v2.pptx --json diff.json --md change-list.md
```

Ops: `set_title`, `set_bullets`, `replace_text` (scoped; ambiguous matches
refused unless `allow_multiple`), `add_slide`, `delete_slide`,
`move_slide`, `set_table`, `add_figure`, `set_evidence`, `set_notes`.
Rules in `resources/editing-safety.md`: never edit in place; every op has a
reason; untouched slides are hash-verified (XML + notes) and reported;
structural changes are diffed slide-by-slide; stale slide-number footers
after insert/delete are flagged in the log, then fixed by rebuild or noted.
Changing a claim/number requires updating that slide's evidence in the
same instruction file.

Content-edit requests ("compress", "for reviewers", "in English") are
translated into concrete ops against the outline first — selection and
emphasis may change, numbers and citations may not. Keep terminology,
symbols and units identical to the paper.

### Step 5 — Verify by re-opening (mandatory)

```bash
python3 scripts/verify_deck.py /app/output/deck.pptx --outline outline.json \
    --out /app/output/verify-report.json
python3 scripts/preview.py /app/output/deck.pptx /app/output/preview.html \
    /app/output/contact-sheet.svg
python3 scripts/render_preview.py /app/output/deck.pptx /app/output/render
```

Checks: shapes within slide bounds; per-shape text-overflow estimate
(character-width model incl. CJK); claim title present; speaker notes and
evidence footer present and non-empty; body font-size floor; fonts/title
sizes inventory; table cells identical to the outline. Fix every issue
(shorten claim, split slide, move to Backup) and re-verify. Warnings
(tight text, missing evidence) are either fixed or carried into
`result.json` uncertainty — never silently dropped. Then read
`preview.html` yourself, slide by slide, against the source index from
Step 1: this is the check that catches a wrong digit. Inspect every
rendered PNG in `/app/output/render/` too (overflow, overlap,
placeholder labels, template intact) — the HTML/SVG preview is a
text/geometry view, not a render. `render_preview.py` exit 2
(`RENDER_UNAVAILABLE`, no LibreOffice) goes into `result.json`
limitations; do not claim a render check that did not run.

### Step 6 — result.json and honesty

Assemble per `resources/result-schema.json`, including every
`output_contract` field from case.json verbatim (fill values with the
real deliverables; never drop or rename a contract field): case_id, status
(`complete`/`partial`/`failed`), task summary with the case's constraints,
deliverable filenames, per-slide role/claim/evidence/figure modes,
sources actually read, verification verdict with issues/warnings, change
list for edit cases, uncertainty (missing figures, unreadable tables,
conflicting numbers) and limitations. Run `resources/checklist.md` before
finishing. Do not invent benchmark scores or comparison results.

## Exception handling

| Situation | Handling |
|---|---|
| Paper figure missing/unreadable, or bitmap with no data | `cite-original` placeholder + uncertainty entry; never redraw from memory |
| Table values illegible/conflicting | Transcribe what is legible, mark cells `?`, flag in uncertainty; do not interpolate |
| Template slots/layouts don't fit content | Build on emptiest layout keeping master/size; note the deviation; never overwrite the master |
| Slide count exceeded | Move to Backup, compress motivation/method; do not shrink body text below floor |
| Font unavailable | Deck names Calibri + Microsoft YaHei (CJK); substitution is the renderer's — record fonts in verify report |
| Starting deck has no notes/evidence | Add via `set_notes`/`set_evidence` ops; log as additions, don't pretend they existed |
| python-pptx unavailable and uninstallable | Partial delivery: outline + evidence map + talk track; status `partial` with reason |
| Edit instruction ambiguous | Refuse/flag (tool refuses ambiguous replace); record interpretation as op reason |

## Limits

- Overflow detection is a character-width **estimate**, not a pixel render;
  tight-text warnings deserve a visual check of the preview.
- Figure placeholders require a human (or a real extraction step) to insert
  the original figure before presenting — by design, since fabricating it
  would be worse. If the runtime provides the figure image files, pass
  `image_path` and they are embedded.
- The builder's own theme is clean and neutral; a supplied template's
  master is preserved but its decorative layout placeholders are not
  auto-filled — content is placed in named shapes (`claim-title`,
  `bullets`, `data-table`, `figure-placeholder`, `evidence-footer`) so
  later edits can find them.
- Slide-number footers are static text; after structural edits they are
  flagged stale (rebuild from outline to renumber).

## Files in this skill

- `scripts/deckkit.py` — library: build / edit / verify / diff / preview.
- `scripts/build_deck.py`, `edit_deck.py`, `verify_deck.py`, `preview.py`,
  `diff_deck.py`, `render_preview.py` — CLIs (see `--help` via argparse;
  edit refuses ambiguity with exit 2, verify exits 1 on FAIL, render
  exits 2 when no renderer is available).
- `scripts/selftest.py` — end-to-end test on the bundled example: build,
  6 edit ops, untouched-slide proof, ambiguous-replace refusal,
  move/delete, diff, previews. Run it after any change.
- `templates/` — outline and edit-instruction templates.
- `resources/` — claim–evidence guide, editing-safety rules, checklist,
  result.json schema.
- `examples/` — fictional-paper example: outline, edit instructions, and
  the generated change log/list, verify report, deck structure, HTML/SVG
  previews, sample result.json. Example only; not a real study.
