# Changelog

## 1.0.1 — 2026-12-12

- New `scripts/render_preview.py`: real LibreOffice PDF + per-slide PNG
  render (exit 2 `RENDER_UNAVAILABLE` without a renderer); SKILL Step 5
  now requires inspecting the PNGs, not only the HTML/SVG preview.
- `output_contract` fields from case.json must appear in result.json
  verbatim (SKILL Step 0/6, result-schema comment).
- PDF reading route documented (pdftotext/pypdf, no-text-layer path).
- Added MIT `LICENSE`.

## 1.0 — 2026-12-11

Initial release for Bohrium 北化分站赛第二期 ppt-6ad93034
「幻灯片生成与编辑」.

- `scripts/deckkit.py`: build decks from a claim-per-slide outline
  (evidence footers, speaker notes with evidence mapping, figure
  placeholders with redraw/cite-original modes, data tables, formulas);
  template-aware (keeps master/size/layouts).
- Scoped edit engine: 10 ops, mandatory reasons, ambiguous
  `replace_text` refused, untouched-slide hash proof (XML + notes),
  structural-change logging.
- Verification by re-opening: bounds, CJK-aware text-overflow estimate,
  title/notes/evidence presence, font floor, table-cell fidelity.
- Slide-level diff (modified/added/removed/moved with text deltas),
  HTML preview and SVG contact sheet, deck-structure JSON export.
- Templates (outline, edit instructions), resources (claim–evidence
  guide, editing-safety rules, checklist, result schema), and a complete
  fictional-paper example with generated text artefacts.
- `scripts/selftest.py`: 9 end-to-end checks, all passing at release.
