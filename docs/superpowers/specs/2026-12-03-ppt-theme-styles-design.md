# Theme styles for generated decks (piece 3c-2)

Date: 2026-12-03 · Status: approved ("go ahead", including the preset mapping) · Size: project

## Intent

Every generated deck today has one look: a colour band on the cover and a thin rule under each title. Themes and company templates change only colours and fonts. This piece adds three styles that change the decoration, so decks can look clearly different while keeping the same layouts and the same guarantee that text fits.

## Approaches

- **A style field on the theme, drawn by the shared layout code.** Chosen.
  - `PresentationTheme.style` is one of `classic`, `bold` or `minimal`.
  - `layoutSlide` draws covers, closing slides, section slides, title rules and card tints from it.
  - The preview and the export stay identical because both use the scene.
- **Styles as separate built-in themes.** Rejected. Each style would need its own colours, and a company template or a model-suggested theme could not take one.
- **Styles as master decorations in the exported file.** Rejected. The preview could not show them, and template decks already have their own master.

## Goals (acceptance criteria)

1. **Choosing a style.**
   - 字体与主题 offers **风格 / Style** with three options and a one-line description each:
     - 经典 / Classic: today's look.
     - 醒目 / Bold: covers and section slides in the accent colour, with bolder title marks.
     - 简约 / Minimal: no bands, more white space.
   - The preview redraws as the choice changes.
   - Without a choice, the deck is 经典.
2. **What each style draws.**

   | | 经典 classic | 醒目 bold | 简约 minimal |
   |---|---|---|---|
   | Cover and closing | colour band on the left (today) | whole slide in the accent colour, title and subtitle in the colour readable on it | plain; a short thin accent line over a large title, subtitle in a quieter ink |
   | Section slides | large accent number (3c-1) | whole slide in the accent colour, number, name and subtitle readable on it | smaller accent number over the name |
   | Content titles | thin full-width rule (today) | short thick accent bar under the title | no rule |
   | Metric and comparison cards | light tint (today) | stronger tint | very light tint |

   - On slides filled with the accent colour, footers use the colour readable on it.
   - A slide's own background, if the user set one, is not covered by the accent fill.
   - Statement and agenda slides look the same in all three styles.
3. **Fit.**
   - Content-slide text keeps the same positions and sizes in every style.
   - Bold and minimal covers size their title from 44 down to 28 pt and the subtitle from 22 down to 16 pt, as section slides do.
   - At the parse limits, in Chinese and English, at 16:9 and 4:3 and with Verdana forced, no text on bold or minimal covers, closing slides and the 3c-1 slide types shrinks.
4. **Quick themes.**
   - The built-in themes carry a style: 蓝色简报 classic, 夜间讲堂 bold, 纸本阅读 minimal.
   - Themes the model suggests include a style (one of the three). Saved themes keep theirs.
   - Applying a theme applies its style. Theme cards name their style, and their sample tile hints at it.
5. **Company templates.**
   - Picking a template, or using the last one, keeps the chosen style.
   - With a template's logos and backgrounds on, covers and section slides keep the template's own layouts. The style then changes only content titles and cards.
6. **Unchanged.**
   - With no style or 经典, exports are byte-for-byte as before; the characterization snapshot does not change.
   - "Apply to an existing presentation" still changes only colours and fonts.
   - Every string has both `t(zh, en)` halves.
   - An unknown style is refused as an invalid theme.

## Non-goals

- Restyling slides in an already-open presentation.
- A style per slide.
- New fonts or colour schemes. The style only changes decoration.

## Design

- **`types.ts`.** `export type DeckStyle = 'classic' | 'bold' | 'minimal'` and `PresentationTheme.style?: DeckStyle`.
- **`design-themes.ts`.**
  - `STYLE_LABELS` and `STYLE_HINTS` hold the localized names and descriptions.
  - `builtInThemes` sets each preset's style.
  - `validatedTheme` accepts an optional `style` from the three, and refuses any other.
  - `parseThemes` counts the style when it judges themes too similar.
- **`slide-scene.ts`.** Reads `theme.style ?? 'classic'`:
  - Bold and minimal covers and closing slides use the large-type block from the statement and section layouts (a lead mark, title and subtitle), centered between the top margin and the footer.
  - The title rule becomes a bar (bold) or nothing (minimal).
  - Card tints follow a per-style table.
  - Footers take `onAccent` on accent-filled slides.
- **`render.ts`.** `validateTheme` refuses an unknown style.
- **`DeckGenerator.tsx`.**
  - A radio group in 字体与主题 sets the style.
  - `applyTemplate` keeps the current style.
  - "Restore default theme" returns to classic with the rest of the default.
- **`ThemeDesigner.tsx`.**
  - The prompt asks for a style.
  - Cards show the style's name, and their tile reflects it: an accent-filled tile for bold, no top border for minimal.

## Testing

- **Scene, per style:**
  - The cover and closing decorations and colours.
  - Section slides.
  - The title rule or bar.
  - Card tints.
  - Footers on accent-filled slides.
  - No fill over a slide's own background.
  - Everything on the page, with no overlapping text and one title per slide.
- **Characterization:** unchanged.
- **Theme presets and validation:** the built-in styles, an invalid style refused, and a model theme set with styles parsing.
- **UI:**
  - The style choice redraws the cover.
  - Applying 夜间讲堂 sets bold.
  - A template keeps the style.
  - Theme cards name their style.
- **e2e:** the harness also draws bold and minimal covers, closing slides and the 3c-1 types at their limits, and the no-shrink test covers them.

## Left to the builder

- Exact bar sizes, tints and the minimal number size, within the table above.

## Changes during implementation

- **Footers on large-type slides.** The visual check showed bold and minimal cover footers at the classic band offset, so they floated mid-slide. Footers on bold and minimal covers and closing slides, and on statements and sections, now start at the block's left edge.
- **No fill inside any template frame.** Bold never fills a slide when the deck is built inside a template, even when the template has no title slide or Section Header. The template's layouts own those slides.
- **Cover lead marks.** Bold and minimal covers keep a short mark over the title: a bar in the readable-on-accent colour (bold), or a hairline (minimal). They reuse the statement and section block, so their fit matches section slides.
- **One description.** 字体与主题 shows only the chosen style's description, not all three.
