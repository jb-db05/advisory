# Syz design system (summary for slides)

Source of truth: `syz/tokens.py` and the Syz Visual Guidelines (`reference/visual-guidelines.pdf`).
Where they differ, a newer reference deck beats the PDF, and the PDF beats the library.

## Colour

| Role | Name | Hex | Use |
| --- | --- | --- | --- |
| Primary | Tiger Orange | FF6C0E | kickers, key series, gradients, emphasis |
| Primary | Mango Amber | FFA400 | gradient middle, card shadow (orange tone) |
| Primary | Gold Yellow | FFC545 | gradient end, highlights |
| Primary | Blueberry Blue | 4B5F80 | blue-tone titles, labels, second series, card shadow (blue tone) |
| Primary | Space Blue | 202945 | titles, big figures, main price line |
| Secondary | Mint 3BAF90, Teal 9DD9D2, Sky 79D6FF, Peach E6A4AD, Mulberry AC5D85 | | data only; Mint = favourable, Mulberry = unfavourable; max 3 per slide |
| Ink | BODY_INK 2A3252, MUTED_INK 66708A, HAIRLINE (Blueberry 25%) | | body, notes, rules |
| Small orange text | RUST C2500A | | orange text under 14 pt (contrast) |

Gradients: orange Tiger → Mango → Gold (left to right, or diagonal in icon circles);
blue Space → Blueberry. Tints exist at 100/75/50/25 only (`T.tint`).

## Type (template theme)

| Element | Font | Size |
| --- | --- | --- |
| Slide title | Nunito Sans ExtraBold, Space Blue | 20 pt, one line (auto-shrinks to 13) |
| Kicker | Nunito SemiBold caps, Tiger | 13 pt |
| Standfirst | Nunito SemiBold, body ink | 12 pt, one sentence |
| Card title | ExtraBold, Rust or Blueberry | 13 pt |
| Body | Nunito Sans | 10.5-12 pt; never below 8 |
| Big figure | ExtraBold, Space Blue | 17-24 pt |
| Footnote | Nunito Sans, muted | 8-9 pt, at 7.60 in |

## Grid

Slide 11.69 x 8.27 in (A4 landscape). Content x 0.60 → 11.09 (10.49 wide). Top 2.17 in without
standfirst, 2.70 in with. Bottom 7.49 in. Gap 0.18 in between cards; 0.2 in padding inside.
Two-column split that reads well: 5.0-5.6 in left, rest right. Logo and the vertical
disclaimer strip on the right are the template's: keep clear of x > 11.1 in.

## Boxes, icons, shadows (guidelines 5, 8)

- Box = rounded rectangle (adj 0.09), white, no outline, soft shadow (blur ~24 pt, 28% alpha):
  Mango for orange tone, Blueberry for blue tone. Alternate tones along a row or a column.
- Icons: filled, rounded. Gradient glyph alone; white glyph inside a gradient circle as the
  "button" treatment; white glyph on orange or dark grounds. Icons are images (PowerPoint
  cannot gradient-fill an icon).
- Strong colour box (call-out): orange gradient, white text and icon, one per slide at most.
- No grey filled text boxes, no outlines, no drop shadows in black, no clip-art, no emoji.

## Guideline page anatomy (default)

- **Title:** Nunito Sans ExtraBold 30 pt (26 / 22 pt if long), Tiger → Mango gradient, top left.
- **Subtitle:** Nunito Sans regular 15 pt, Space Blue, one short line under the title.
- **Section label:** vertical, left edge, 8 pt spaced caps (spc 2.5 pt), Blueberry: `SECTION 2 | OUR APPROACH`.
- **Footer:** deck name in 8 pt spaced caps, Blueberry, next to the template page number.
- **Glow box:** white, 0.28 in corner radius, Mango Amber glow 22%, blur 45 pt, no offset. One per slide.
- **Figures:** ExtraBold 24-34 pt in Tiger or Space Blue on white; label under in Muted Ink 10.5 pt.
- **Icons:** gradient circles (`_c`) for steps and messages; gradient glyphs (`_g`) above figures.
- **Divider:** "Title slide gradient" layout, logo top centre, `SECTION n` 12 pt spaced white caps, title 40 pt white.
