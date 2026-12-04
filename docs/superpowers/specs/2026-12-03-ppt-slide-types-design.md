# Four new slide types for generated decks (piece 3c-1)

Date: 2026-12-03 · Status: approved ("go", approach A) · Size: project

## Intent

Generated decks can only use nine slide types today: cover, bullets, two columns, metrics, process, chart, image, table and closing. An agenda, a section break or a one-sentence "remember this" slide can only be a bullet slide, and a decision between options has no slide of its own. Good decks lean on exactly these slides to show their structure and their asks. This piece adds four slide types that the model can choose, the user can plan and edit, and the preview and export draw alike, including inside a company template.

Theme styles (经典 / 醒目 / 简约) follow as 3c-2 and are not part of this piece.

## Approaches

- **A. Slide types first, styles in a second PR.** Chosen by the user ("go").
  - It changes what a deck can say: an agenda, sections, key messages and decision slides.
- **B. Styles first.** Rejected. Decks would look more varied sooner, but still have no agenda or sections.
- **C. Both in one PR.** Rejected. It would be one review, but a very large change.

Within A, the new types reuse the slide fields that exist (`title`, `subtitle`, `bullets`, `columns`) wherever they fit. Parsing, the plan step, the per-slide editor and the working copy then handle them with little new code. Only the comparison's recommended option needs a new field.

## Goals (acceptance criteria)

1. **Four new layouts.**

   | Layout | 中文 | Fields | Limits |
   |---|---|---|---|
   | `statement` | 观点 | `title` (the statement), optional `subtitle` (source of a quote, or one supporting line) | title 64, subtitle 180 |
   | `agenda` | 目录 | `title`, `bullets` (the sections) | 2–6 items of up to 50 characters |
   | `section` | 章节页 | `title` (the section name), optional `subtitle` | title 64, subtitle 180 |
   | `comparison` | 方案对比 | `title`, `columns` (the options, heading and points), optional `recommended` (0-based index of one option) | 2–3 options; heading 32; 1–3 points of up to 50 characters each |

   - The parser rejects other fields on these slides, wrong counts and lengths, and a `recommended` index that is not an option. It also rejects `recommended` on any other layout.
2. **The model uses them well.** The deck prompt and the plan prompt (Chinese and English) list the new layouts, their fields and when to use them:
   - An agenda goes right after the cover in decks of eight or more slides.
   - A section slide opens each part of a longer deck, and its title matches the agenda item.
   - A statement carries one key message or a quote, used at most twice per deck.
   - A comparison sets two or three options side by side and marks the recommended one.
3. **Planning and editing.**
   - The plan cards offer the new layouts without needing any material, and building from a plan keeps them.
   - The per-slide editor shows a subtitle field for statement and section slides (and for cover and closing slides), even when the subtitle is empty.
   - On agenda slides, the bullets field is labelled as agenda items.
   - On comparison slides, there is a choice of the recommended option (none, or option 1–3).
4. **Drawing.** The preview and the export draw each type from the shared layout code:
   - **Statement:** a short accent bar, then the statement in large type (44 down to 28 pt, fitted), left-aligned and centered vertically, with the subtitle below it in smaller, muted type. It has no title rule.
   - **Agenda:** the title and its rule as on content slides, then one row per item: a large accent number (01, 02, …) and the item. The rows share one size, fitted from 26 down to 18 pt, and are centered as a block.
   - **Section:** a large accent number for the section, then the section name in large type (40 down to 28 pt) and the subtitle below it. It has no title rule.
     - The number counts the section slides in deck order, so reordering renumbers them.
     - Without a number (for example when drawn alone in a test), the slide still draws.
   - **Comparison:** the title and its rule, then two or three tinted cards of one height in a row, each with its heading and points as a list.
     - The recommended card is tinted more strongly and carries a small 推荐 / Recommended tag.
     - Text in all cards shares one size, fitted from 22 down to 16 pt.
   - Each title is named `TrioBridge Title`, so the working copy reads it as the slide title. Numbers and tags are never named as titles.
5. **Fit.** At the maximum lengths, in Chinese and English, at 16:9 and 4:3, and with a wide font forced on the slide text (Verdana), no text on the new slide types shrinks to fit in the preview.
6. **Inside a company template** (3b-2):
   - Statement, agenda and comparison slides sit in the template's content frame, like other content slides.
   - Section slides use the template's Section Header layout (`secHead`) when it has one. The section name goes in its title placeholder, with the number before it, and the subtitle goes in its body placeholder. Text uses the colours that layout shows, and the preview draws that layout's background and art.
   - Without a Section Header layout, section slides sit in the content frame.
7. **Review.** **检查成稿 / Review deck** does not ask for sources on agenda and section slides, which make no claims.
8. **Unchanged.**
   - Existing slide types export byte-for-byte as before; the characterization snapshot and the frozen map do not change.
   - The browser demo deck is unchanged.
   - Every new string has both `t(zh, en)` halves.

## Non-goals

- Theme styles (3c-2).
- An agenda generated automatically from the section slides. The model writes both; the prompt asks them to match.
- Highlighting the current section on repeated agenda slides.
- New arrangements (layout variants) for the new types.
- Changing the browser demo deck.

## Constraints and risks

- **Text estimates.** Fitting relies on the same line estimates as 3a. Latin widths vary by font, so the fit test also forces Verdana, as 3a's does.
- **Template placeholders.** A Section Header layout's title placeholder can be short. The number shares the title's line, so no extra height is needed.
- **Prompt length.** The deck prompt grows by a few lines. The new rules are kept short.
- **Stacking.** This piece is stacked on #28 (3b-2).

## Design

### Types and parsing (`types.ts`, `content.ts`)

- `SlideLayout` gains `'statement' | 'agenda' | 'section' | 'comparison'`, and `DeckSlide` gains `recommended?: number`.
- `LAYOUT_LABELS` gains 观点 / Statement, 目录 / Agenda, 章节页 / Section divider and 方案对比 / Comparison.
- `parseDeck` gives each new layout its allowed fields and checks the limits in the table:
  - Agenda bullets: 2–6 items of up to 50 characters.
  - Comparison: 2–3 columns, each with a heading of up to 32 characters and 1–3 points of up to 50.
  - Statement and section: an optional subtitle.
- Required content:
  - Agenda: at least 2 items.
  - Comparison: 2–3 columns.
  - Statement and section: the title alone is enough.
- `deckSystem` (both languages) describes the layouts, fields and usage rules from goal 2.

### Plan (`plan.ts`)

- `TEXT_LAYOUTS` gains the four layouts, giving the order cover, agenda, section, statement, bullets, twoColumn, comparison, metrics, process.
- The plan prompt's layout list and usage line gain them as well.

### Layout (`slide-scene.ts`)

- `layoutSlide(page, index, total, context, theme, size, section?)` takes the section number.
- `sectionNumber(slides, index)` returns the 1-based count of section slides up to and including `index`, or `undefined` for other slides.
- The new cases use the existing `tx`, `rect`, `list`, `lineCount`, `fitList` and `fitSizes` helpers. Positions are in page fractions, like the other layouts.
- Statement and section slides skip the title-and-rule block that content slides draw. Agenda and comparison slides keep it.
- **Inside a template's frame** (`theme.frame`):
  - Statement, agenda and comparison slides are laid out on the frame's virtual page, as content slides are.
  - A section slide with `frame.section` gets a template branch like the cover's. The number and name share the title box, the subtitle goes in the body box, and the colours come from `frame.section`.

### Template Section Header (`template-art.ts`, `template-build.ts`, `render.ts`)

- `readTemplateArt` picks `layouts.section` as the master's `secHead` layout, else the content layout.
- With a `secHead` layout:
  - `frame.section` gets that layout's title and body placeholder boxes and the text colours it shows. Colours are read as for the cover: the placeholder's own, else the master's text style, through the layout's colour map.
  - `art.section` holds that layout's art and background.
- `buildInTemplate(rendered, art, layoutOf)` takes a function from a slide index to `'cover' | 'section' | 'content'`, in place of the cover index list.
- `renderDeck` computes section numbers and passes them to `layoutSlide`.

### UI (`DeckGenerator.tsx`, `DraftLayout.tsx`, `SlideCanvas.tsx`, `DeckReview.tsx`)

- `SlideCanvas` takes an optional `section` number. The thumbnails, the main preview and the reflow preview pass `sectionNumber(draft.slides, i)`.
- `artFor(slide)` picks `art.section` for section slides.
- The editor changes are those in goal 3.
- `deckFindings` skips the missing-source reason on agenda and section slides.

## Testing

- **Parsing:** each new layout parses, and its limits, field rules and `recommended` rules are enforced.
- **Plan:** the supported layouts include the new ones without materials, and a plan using them builds into a deck that keeps them.
- **Scene:**
  - Each new type stays inside its content area at both sizes, and none of its text boxes overlap.
  - Titles carry the `TrioBridge Title` name, and numbers do not.
  - Section numbers count section slides.
  - The recommended card is marked.
  - Inside a template frame, the new types stay inside the frame. A section slide uses the Section Header placeholders and colours.
- **Template:** the fixture gains a Section Header layout with its own art. The tests check the reader (layouts, frame and art), and that the build puts section slides on that layout while still passing the package checks.
- **Export:** a deck with all four types renders, reopens in the working copy with its titles, and passes the package checks inside a template.
- **UI:**
  - The editor shows the subtitle field, the agenda label and the recommended choice.
  - Section numbers reach the preview.
  - The review skips sources on agenda and section slides.
- **e2e:** `layout-overflow.spec.ts` gains a new-types stress deck in both languages, at both sizes and with Verdana forced, where no text shrinks.

## Left to the builder

- Exact positions, sizes and spacing within the rules above.
- The order in which the new layouts are described in the prompts.

## Changes during implementation

- **Width limits.** Agenda items, comparison headings and comparison points are limited by width, not characters. The budgets are 30, 20 and 30 em, measured with the layout's own estimate (`textUnits`): about 30 Chinese or 50 English characters for items and points, and 20 or 35 for headings. Character caps of 60, 40 and 60 stay as a backstop.
  - At the spec's character limits, six agenda rows or three cards of three points could not fit at 18 pt and 16 pt under a two-line title, which would break goal 5.
  - A plain character limit sized for Chinese would refuse ordinary English, and one item over the limit fails the whole deck.
  - Refinement shows the model the limit in its field's own script and checks the same width.
- **Agenda and sections are optional, from 10 slides.** The prompts say decks of 10 or more slides *may* open with an agenda and section slides. Goal 2 said 8 or more, as a rule: an 8-slide deck would spend three slides on structure.
- **The recommended tag** straddles the top edge of the recommended card, so the cards keep their full height.
- **Section subtitles inside a template.** The subtitle box is only as tall as its text. A Section Header's text placeholder can reach down to the footer line.
- **The plan's demo builder** (`demoDeckFromPlan`) also builds the four new layouts, so a demo plan card set to one of them builds.
- **The plan prompt** lets agenda and section titles be short section names. Other plan titles stay one-sentence takeaways.
- **The slide editor** removes any field set to `undefined`, which is how a cleared recommendation leaves no key in the export.
- **The reflow preview** (`DraftLayout`) shows only slides with layout variants, so it never shows section slides. It gets section art but no section number.
