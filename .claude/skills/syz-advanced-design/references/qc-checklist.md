# QC checklist

Run `python scripts/qc.py deck.pptx` (geometry, fonts, footnote line, small text, palette),
then look at every page of the contact sheet and at full size for each new recipe.

**Story**
- [ ] Each title is a full message, one line; kicker in caps; standfirst one sentence or none.
- [ ] One message per slide; recipes vary from slide to slide.

**Figures**
- [ ] Every number traces to a source document or to `closes()`; dates of prices stated.
- [ ] Hypothetical values say so on the slide and in the footnote.
- [ ] No client name, account number or amount that identifies a client.

**Design**
- [ ] Cards aligned on the grid, same gaps, nothing touching the right strip or the footnote.
- [ ] Shadow tones alternate; at most one gradient call-out per slide.
- [ ] Icons match their idea and are consistent across slides; no emoji, no grey boxes.
- [ ] Text fits its card at ≥ 8 pt (autofit is a safety net; shorten copy rather than shrink).
- [ ] Charts: tidy axis, readable labels, dashed level lines, legend not clipped.

**Frame**
- [ ] Cover, *Important Information* and closing page present.

## Guideline style checks

- [ ] Title orange, 3-7 words, one line; subtitle navy, one line.
- [ ] Vertical section label and spaced footer on every content page.
- [ ] At most one glow box (or one group) per slide; no stack of text cards.
- [ ] Under ~40 words of body per slide; numbers in `stats`, not sentences.
- [ ] Figures centred in their glow box; no empty band at the bottom of a box.
- [ ] One `message` line at most; a section divider before each new part.
