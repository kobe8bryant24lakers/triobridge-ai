# Balanced PowerPoint slide layouts (piece 3a)

Date: 2026-12-02 · Status: approved · Size: project (full design)

## Intent

Generated decks are clean but sparse. Exports in real PowerPoint, and now the drawn preview, show:

- **Lists spread to fill the area.** Each bullet gets `area height ÷ count`, so two bullets sit far apart and short lists float.
- **Metrics and process steps scatter.** Value, label and detail sit at fixed heights (30%, 55% and 69% of the slide), leaving wide gaps, and the bottom third of process slides is empty.
- **Leftover decoration.** The cover shows a large “01” and the closing slide a large “END”.
- **Long titles get squeezed.** The 2a plan asks for one-sentence takeaway titles, but titles are laid out for one line. Long takeaways shrink to fit, and 检查成稿 flags anything over 42 characters even though plans allow 64.
- **Hard-to-edit bullets.** Each bullet is its own text box with a separate dot shape.

This piece makes layouts balance themselves around their content, keeps text readable, and makes lists ordinary PowerPoint lists. It touches no layout choice, theme, or content.

## Piece 3 as a whole, and the order

1. **3a, balanced layouts** (this document). Every deck benefits, it is measurable, and it carries the lowest risk.
2. **3b, company template match.** Read the palette and fonts from a chosen .pptx/.potx (browser-testable) or the open deck (needs real Office), map them into `PresentationTheme` (including the chart palette), and they flow through `layoutSlide` and the preview with no new paths.
3. **3c, new layouts and theme styles:** statement or quote, agenda or section divider, comparison cards, and theme style variants.

## Goals (acceptance criteria)

1. **Lists are real lists.**
   - **Box structure.** Bullets, each column of a two-column slide, the two halves of `bulletsInColumns`, and the bullets beside an image each become one text box of bullet paragraphs.
   - **Spacing.** Spacing between paragraphs is proportional to the font size.
   - **Vertical anchoring.** A single list is anchored middle in its area. Paired lists are anchored top, so they align.
   - **Font size.** The largest size that fits by estimate within a range: single list 20–28 pt, columns and image lists 18–24 pt, all times the page scale.
   - **Editing.** Users edit them as normal bullets.
2. **Grouped metrics.** Each metric is a tinted card (accent mixed 8% into the background) holding value, label and detail stacked closely. All cards share one height sized to the content, and the row of cards is centered vertically.
3. **Grouped process steps.**
   - **Horizontal steps.** A connector line runs behind the numbered circles, each step's title and detail sit directly beneath its circle, and the group is centered vertically.
   - **`stackSteps`.** Rows take their height from their content, and the rows are centered as a block.
4. **Two-line titles.**
   - A content-slide title that needs two lines at 30 pt gets the largest size from 30 to 24 pt that fits in two lines.
   - The title box grows to two lines, and the rule and content area move down to match.
   - Titles that need more than two lines at 24 pt keep auto-shrink, and 检查成稿 flags them as “标题超过两行，可提炼成一句结论”. This replaces today's 42-character rule.
5. **Cover and closing.** The “01” and “END” text goes away. The accent band, title and subtitle stay.
6. **Never worse, and measured.**
   - No two text boxes overlap in any scene. This is checked on scene geometry over a stress fixture: long Chinese and English titles and bullets, maximum item counts, both sizes and both languages.
   - The number of drawn text boxes that overflow before shrink, measured by browser text metrics in a Playwright harness on the same stress fixture, does not exceed today's number.
7. **Deliberate output change.**
   - The characterization snapshot is updated in the same commit as the layout change, and in no other commit.
   - Expected changed files: slide XML for the cover, closing, bullets (both), twoColumn, metrics, process (both) and image-with-bullets slides.
   - Unchanged: the chart, table and image-only slide XML (their fixture titles stay one line), all chart XML, notes, and embedded sheets. The test asserts this set.
8. **Look approved by seeing it.** A before/after gallery of drawn fixture slides (WIDE and STANDARD, Chinese and English) is shared as a private page before the PR. Each layout change is a separate, revertible commit, so any part can be dropped.
9. **Unchanged:**
   - all 9 layouts, the 3 arrangements, the 2a plan bindings and parsing limits
   - footers, notes, charts and tables
   - every control name
   - every string has both `t(zh, en)` halves

Verified by:
- Vitest: the scene geometry, list fit, title fit and the snapshot set
- Playwright: the overflow-count harness and the existing deck flows
- a LibreOffice render of the PPTX, as a geometry check only, because its Chinese font fallback differs from PowerPoint's

Whether real PowerPoint shows the same balance needs a manual check on Windows and Mac.

## Non-goals

- New layouts, themes or template import (3b and 3c).
- Changing which layout the model picks, or any content.
- Pixel-exact preview fidelity, which 2b's caption already covers.

## Anti-goals

- Text that overlaps or overflows more than today. Tighter layouts must never trade safety for density.
- A layout change that silently alters chart, table or notes output.
- Lists that stop being editable as lists.

## Constraints

- **Branch.** `feat/ppt-slide-design` stacks on #25 → #24 → #23 + #22. Merging #22 → #23 → #24 → #25 first lowers the restacking risk.
- **Auto-fit.** PowerPoint does not reliably recompute `normAutofit` on open (DESIGN.md), so starting font sizes stay pre-estimated with `textUnits`, with a 10% safety margin.
- **Readers of generated decks.** Reading open decks classifies shapes as title, body or footer by name and position. Layout optimization and the working-copy editor work per text box. One box per list keeps those working, but tests that pick a single bullet's box need to pick the list box.

## Design

### Scene (`src/presentation/slide-scene.ts`)

- The `text` element gains optional fields:
  - `paragraphs?: string[]`, which replaces `text` for lists
  - `bullet?: boolean`
  - `paraSpace?: number` (points)
  - `lineSpacing?: number`
- A new `fitList(values, box, range)` returns the largest font size in range whose estimated height fits 90% of the box height. Estimated height is lines × size × 1.2, plus spacing; lines come from `textUnits(value) × size ÷ width`.
- A new `titleFit(title, w)` returns `{ fontSize, lines: 1 | 2 }`. The content area's top follows the title.
- A new `tint(accent, background, 0.08)` returns the metric card fill.
- Metrics and process heights come from the same estimates plus a 20% margin, and are stacked without overlap by construction.

### Renderer (`src/presentation/render.ts`)

A list element becomes `addText(paragraphs.map((p, i) => ({ text: p, options: { bullet: true, breakLine: i < last } })), { …box, fontSize, valign, paraSpaceAfter, lineSpacingMultiple, fit: 'shrink', objectName })`.

### Canvas (`src/components/SlideCanvas.tsx`)

- A list element renders as a `<ul>` with matching font size, paragraph spacing and anchoring.
- Decorative lists use `data-text` items.
- Shrink-to-fit applies to the whole box, as in PowerPoint.

### Review (`src/components/DeckReview.tsx`)

The 42-character rule becomes `titleFit(title).lines > 2 at 24 pt`.

## Testing

- **`tests/slide-scene.test.ts` (extended):**
  - lists become one element with paragraphs, using the anchoring rules from goal 1
  - list fit chooses a smaller size for more or longer bullets
  - two-line titles push the rule and content down
  - no text boxes overlap across a stress fixture (`tests/render-stress-fixture.ts`) in both sizes and both languages
  - metric cards share one height and are centered as a row
  - cover and closing have no “01” or “END”
- **`tests/render-characterization.test.ts`:** the snapshot is updated once, and a companion assertion compares against the committed fingerprints to check the expected set of changed files from goal 7.
- **`tests/e2e/layout-overflow.spec.ts`:** a harness page renders the stress fixture's canvases at both sizes and counts text boxes whose `scrollHeight > clientHeight` before shrinking. The count must be ≤ the baseline recorded before the change.
- **Existing suites** stay green, with picks of single bullet boxes updated to the list box.

## Edge-case decisions (builder check)

- **Paired lists share one font size.** That covers the two columns and the two halves of `bulletsInColumns`. The size is the smaller of the two fits, so both sides look the same.
- **Overflow baseline.** The overflow harness is first committed and run on today's layout. Its count becomes a named constant in the spec, with the commit it came from. The layout commit must stay at or below it.
- **Stress fixture.** It covers 5 long bullets in Chinese and in English, a 64-character takeaway title, 4 metrics with 80-character details, 5 steps with 80-character details, and `stackSteps` with 5 steps, at both sizes.

## Left to the builder

- The exact ranges and spacing ratios within the stated bounds.
- The connector line weight and the card corner styling (pptxgenjs rect vs roundRect).
- The gallery's visual layout.

## Changes during implementation (2026-12-03)

These decisions differ from the approved text above. Each was made while building, and each is its own commit.

- **Overflow guard.** It does not use a recorded count. It compares the new layout with a frozen copy of today's layout (`tests/e2e/fixtures/legacy-slide-scene.ts`) drawn in the same browser:
  - It counts whole shrink-to-fit steps per element name (title, content, footer), so one roomier box cannot hide a more squeezed one.
  - It also runs with a wide font forced on slide text.
  - Why: CI runs on Ubuntu with other fonts, Chromium and WebKit already disagreed on macOS, and fractional pixel sizes at 4:3 rounded when read back.
- **Order.** Two-line titles landed after lists, cards and steps. Taking height from today's fixed-size content made that content shrink more. The new layouts size their text to the space left.
- **Paired lists and two-column slides.** They are centered as a block rather than pinned to the top, and both columns still start on the same line. Top-pinned short columns left the lower half of the slide empty while every other layout centers its content.
- **Two-line titles.**
  - A mostly-CJK two-line title gets the narrowest box that keeps it on two lines, so the lines come out about equally long. Otherwise a 26–30 character takeaway left one or two characters on the second line.
  - Titles with more Latin text keep the full width, because Latin glyph widths vary by a quarter or more between fonts.
- **Estimates.**
  - Line counts are estimated word by word for Latin text, per character for CJK text, and with spaces at 0.28 em. Lists, cards, steps and titles share this estimate.
  - Cards and steps try every size with the 20% margin, then without it. Stacked-step gaps close from 3% to 1% of the page before any text shrinks.
- **Points with line breaks.** These become one bullet per line, as the export writes them, so the preview, the export and a working copy agree.
- **Bullet colour.** pptxgenjs cannot colour bullets, so `renderDeck` adds `a:buClr` (the accent) after it writes each slide with a list.
- **Remaining smaller text.** Four parse-limit stress slides end 1–2 pt smaller than today's preview: Chinese stacked steps under a two-line title, English 4:3 bullets and columns, and English metrics. Today's sizes fit there only through the preview's shrink-to-fit, which PowerPoint does not apply on open.
