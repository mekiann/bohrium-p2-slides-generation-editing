# Claim–evidence guide: turning a paper into slides without inventing anything

## The one rule

**One claim per slide, and the claim is the title.** "Results" is not a claim;
"Capacity tracks micropore volume (R² = 0.93), not BET area" is. If you cannot
write the claim, the slide is not ready — split it or cut it. Bullets are the
evidence for the claim, not a summary of the section.

## Narrative skeleton (adapt, don't force)

Title → Motivation (why care) → Question/hypothesis → Method (only what the
audience needs to trust the result) → Result 1..n (one claim each, in the
order the argument needs, which is often not the paper's order) → Mechanism
(if claimed) → Limitations (say them before the audience finds them) →
Conclusion (the design rule / takeaway) → Backup slides (anticipated
questions; label them Backup and keep them out of the timed flow).

Slide budget: roughly one content slide per 1–1.5 minutes of talk. If the
case fixes a slide count, that count wins; move overflow to Backup, never
shrink body text below the floor to fit.

## Numbers: copy, never recompute from memory

- Copy every number, unit, error bar and sample size exactly as printed;
  keep the paper's significant figures. Do not round "for the slide".
- Each bullet that carries a number gets a `source` (§ / Fig. / Table).
  The builder renders it as a small `[§4.1, Fig. 3]` tag and the notes
  repeat the mapping, so any number can be checked in seconds.
- If two places in the paper disagree (text vs table, erratum), show the
  value you use, cite both locations, and flag it in `uncertainty`.
- A number you cannot locate in the material does not go on a slide.
  Write "not reported" instead — that is information, not a gap to fill.

## Figures: redraw vs cite-original

| Situation | Mode | What to do |
|---|---|---|
| Raw data tabulated in the paper / supplement | `redraw-from-data` | Redraw from the table, keep axis labels/units, caption says "redrawn from Table n" |
| Figure is a photo, micrograph, schematic, or points not tabulated | `cite-original` | Labelled placeholder naming the figure, what to insert, and its source; caption written in full |
| Figure unreadable / missing in the material | `cite-original` + uncertainty | Placeholder + explicit note in result.json; never sketch a plausible curve |

Inventing a curve, bar heights "approximately like the paper", or a stock
image that looks like data is fabrication. A labelled placeholder is an
honest, editable deliverable; a fake figure is not.

## Tables and formulas

- Tables: transcribe cells exactly (the verifier compares cell-by-cell
  against the outline). Keep units in the header, cite the source table in
  the caption. Trim columns for the audience only by dropping whole
  columns and saying so in the caption ("excerpt").
- Formulas: keep the paper's symbols; define any symbol the audience has
  not seen in a bullet. If the formula cannot be typeset faithfully as
  text, put the equation number and a verbal statement, and note it.

## Audience switches (same evidence, different emphasis)

- **Advisor / group meeting:** method detail and limitations get slides;
  backup carries raw distributions.
- **Reviewers / defence:** claim titles carry the contribution; limitations
  slide is mandatory; every result slide's evidence footer must be exact.
- **Peers / conference:** motivation compresses to one slide; mechanism and
  comparison-to-prior-work expand.
Changing audience changes selection and order — never the numbers.
