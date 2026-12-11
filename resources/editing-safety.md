# Editing safety: change one slide, prove the rest did not move

The classic failure of AI deck editing is collateral damage: fix slide 5,
silently reflow the master, renumber nothing, and nobody can say what
changed between v1 and v2. This skill makes edits **scoped, logged and
provable**.

## Rules

1. **Never edit in place.** Every edit run reads `deck-vN.pptx` and writes
   `deck-vN+1.pptx`. The previous version is the rollback.
2. **Every op names its slide(s) and its reason.** The reason is written to
   the change log; "why" is what makes a diff reviewable months later.
3. **Ambiguous text replacement is refused.** `replace_text` counts matches
   in its scope first. Zero matches → error (typo or already changed).
   More than one → refused unless `allow_multiple: true` is set
   deliberately. A global find-replace across a deck is how "74%" in a
   table and "74%" in a bullet both change when only one should.
4. **Untouched slides are verified, not assumed.** For non-structural
   edits the tool hashes every slide (XML + notes) before and after and
   reports `untouched_slides_verified` vs `changed_slides`. If a slide you
   did not name changed, the run is wrong — investigate, don't ship.
5. **Structural ops (add/delete/move) are logged with titles**, and the
   slide-level diff (`diff_deck.py`) classifies every slide of the new
   deck as unchanged / moved / modified (with removed/added text) /
   added / removed, so a human can audit the whole transition.
6. **Slide-number footers go stale after insert/delete.** The edit log
   says so explicitly. Fix by rebuilding from the outline (preferred when
   the outline is the source of truth) or accept and note it — never leave
   it silent.
7. **Template masters are not rewritten.** With `--template`, the builder
   keeps the template's slide size/master/layouts, removes its example
   slides, and adds content on the emptiest layout. If the case supplies a
   starting deck to adapt, edit that deck with scoped ops instead of
   rebuilding from scratch, so the author's existing slides survive.
8. **Evidence survives edits.** Changing a claim or a number requires
   updating that slide's evidence footer/notes in the same instruction
   file (`set_evidence`, `set_notes`). A changed number with a stale
   citation is worse than no citation.

## Version naming

`deck-v1.pptx`, `deck-v2.pptx`, … with `change-log-v1-to-v2.json` and
`change-list-v1-to-v2.md` beside them. The deliverable is the highest
version that passes `verify_deck.py`; say which one in result.json.

## When an edit instruction is underspecified

"Make slide 5 punchier" is not an op. Translate it into a concrete op
(new claim text, fewer bullets) and record the interpretation as the
reason; if two readings are plausible and they change facts, flag it in
`uncertainty` rather than guessing silently.
