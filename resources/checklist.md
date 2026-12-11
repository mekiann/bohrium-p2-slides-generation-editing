# Pre-delivery checklist (run before writing result.json)

## Content
- [ ] Every content slide title is a claim sentence, not a topic label.
- [ ] Slide count matches the case constraint; overflow is in Backup, labelled.
- [ ] Every number on every slide has a source tag (§/Fig./Table) and was
      copied exactly — spot-check at least the headline numbers against the paper.
- [ ] Figures are either redrawn from tabulated data (caption says so) or
      labelled cite-original placeholders. No invented curves or stock data.
- [ ] Table cells match the source table (verifier checks outline vs deck;
      you check outline vs paper).
- [ ] Limitations slide present (or explicit reason it is not).
- [ ] Terminology, symbols and units match the paper.

## Deck mechanics (scripts/verify_deck.py must PASS)
- [ ] No shape extends past the slide edge; no estimated text overflow.
- [ ] Body text at/above the size floor; long claims shrunk, not clipped.
- [ ] Every slide has speaker notes (claim, talk track, evidence mapping)
      and an evidence footer that is not empty.
- [ ] Fonts: one family (+ CJK fallback); template master untouched if a
      template was supplied.

## Traceability
- [ ] outline.json saved (the deck can be rebuilt from it).
- [ ] Edit/adapt cases: change log + change list saved; untouched slides
      verified; version named in result.json.
- [ ] preview.html + contact-sheet.svg generated from the final deck.
- [ ] result.json: case_id, status, deliverables, per-slide evidence map,
      verification verdict, uncertainty and limitations — honest, no
      invented scores.

## Failure honesty
- [ ] Missing/unreadable material is named in `uncertainty`, with what was
      done instead (placeholder, "not reported", partial deck).
- [ ] If the deck could not be built at all, status is `failed`/`partial`
      with the outline and notes still delivered — never a fabricated deck.
