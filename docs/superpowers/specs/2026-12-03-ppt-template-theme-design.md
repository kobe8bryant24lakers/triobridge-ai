# Match a company template's theme (piece 3b)

Date: 2026-12-03 · Status: approved (scope A) · Size: project

## Intent

Companies keep their look in a PowerPoint template (a `.potx`, or a branded `.pptx`). Generated decks today use a built-in theme, a brand accent, or a model-designed theme, with fonts limited to Aptos, Arial, Georgia, 等线 and 宋体. None of these match the company's colours and fonts, so people restyle every generated deck by hand.

This piece reads a template's colours, fonts and page size and applies them to the generated deck.

## Approaches

- **A. Colours, fonts and page size.** This is the chosen approach.
  - The template supplies the background and text colours, all six accents (for charts too), heading and body fonts in Latin and East Asian, and the page size.
  - Everything flows through `layoutSlide`, so the preview and the export stay one path.
- **B. A, plus the template's master art** (logo, background pictures, footer graphics), with the export built inside the template.
  - This is deferred to a possible 3b-2. It is about three times A, and needs real company templates to tune.

## Goals (acceptance criteria)

1. **Choosing a template.**
   - In 素材生成 → 字体与主题, **使用模板文件… / Use a template file…** accepts a `.pptx` or `.potx`.
   - When PowerPoint can export the open deck (`capabilities.backup`), **使用当前演示稿 / Use the open presentation** reads it instead.
   - The template is read locally. Nothing is sent to a model.
2. **Colours.**
   - The template supplies the background (master background colour, else light 1 through the master colour map), the text colour (dark 1 through the map, kept readable on the background) and the accent (accent 1).
   - It also supplies a second colour (accent 2) and the chart colours: the accent and second colour first, then accents 3–6.
   - Bullets, rules, circles, card tints and table headers already follow the accent.
   - A master gradient background becomes the deck's gradient. A picture background is not carried (scope B); its light colour is used instead.
3. **Fonts.**
   - Heading text uses the template's major font, and other text its minor font.
   - Any text that contains CJK characters uses the template's East Asian font for that role, if it has one: the `ea` typeface, else the `Hans` script font, else the `Hant` script font. Other text uses the Latin font.
   - Fonts outside today's five are allowed for template themes. The font list shows the template font.
4. **Page size.**
   - The deck takes the template's slide size. 16:9 and 4:3 map to today's choices.
   - Any other size within the renderer's limits (200–4000 pt per side) appears as a third choice, 模板尺寸 / Template size.
5. **What it shows.**
   - While active, 字体与主题 says which template is in use and its size.
   - **改回默认主题 / Restore default theme** returns to the default theme and 16:9.
   - The last template theme is remembered on this device. **使用上次的模板 / Use last template** reapplies it in one click.
6. **Failure is clear and changes nothing.**
   - A file that is not a PowerPoint presentation or template, or has no readable theme, shows a message and leaves the current theme and size unchanged.
   - Each missing piece falls back to the current choice. For example, with no East Asian font, the Latin font is used.
7. **Unchanged.**
   - Decks built with existing themes export byte-for-byte as before; the characterization snapshot does not change.
   - Model-designed themes keep the five-font rule.
   - The theme designer works as before, and every string has both `t(zh, en)` halves.

## Non-goals

- Master art: logos, background pictures, placeholders and footer graphics (scope B).
- Inserting slides with the destination theme.
- Reading a template's layouts or placeholder positions.
- Saving template themes into the theme designer's 我的主题.

## Constraints

- The branch is `feat/ppt-template-theme`, stacked on #26 (3a).
- A template can be large because of media, so only the XML parts the theme needs are extracted. Part paths get the same safety checks as `unpack`.
- `pptxgenjs` writes one typeface for Latin, East Asian and complex script. The East Asian choice is therefore made per text element in the scene: one face per text box.

## Design

### Reading (`src/presentation/template-theme.ts`)

The entry point is `readTemplateTheme(file: Blob, name: string, current: PresentationTheme): Promise<TemplateTheme>`. It returns `{ name, theme, size? }`.

1. **Unzip.** Extract only these parts: `[Content_Types].xml`, `_rels/.rels`, the main part and its rels, the first slide master and its rels, and its theme.
2. **Main part.** It is the `officeDocument` target, with the presentation, template or slideshow main content type.
3. **Size.** It comes from `p:sldSz` (EMU ÷ 12700) when within limits.
4. **Master and theme.** The master is the first `p:sldMasterId`; the theme is the master's theme relationship.
5. **Colours.**
   - They come from `a:clrScheme` (`srgbClr` or `sysClr lastClr`). `bg1` and `tx1` resolve through the master `p:clrMap`.
   - Background colours honour `lumMod` and `lumOff`.
   - The master `p:bg` may be a `solidFill`, a `gradFill` (first and last stops), a `bgRef` with a colour child, or a `blipFill` (falls back to light 1).
6. **Fonts.** They come from `a:fontScheme`, as above.

### Theme model

`PresentationTheme` gains optional fields:

- `palette?: string[]` for chart colours 3–6.
- `fontEa?` and `headingFontEa?`.

`chartPalette(theme)` keeps the accent and second colour first, then palette entries 3–6, then today's fixed colours. Existing themes set none of these fields, so their output is unchanged. `validateTheme` in `render.ts` checks palette colours and font lengths.

### Scene and renderer

- **Scene.** A `face(text, heading)` helper in `layoutSlide` picks the font for every text element, list and table.
- **Charts.** Axis and legend text uses the East Asian body font when the categories or series names contain CJK.

### UI (`DeckGenerator`)

- **Controls.** The template controls live in 字体与主题, next to the font, accent and background.
- **State.** The active template's name and size live in component state, and its theme becomes the deck theme.
- **Remembering.** `{ name, theme, size }` is stored under `triobridge.presentation.template-theme.v1`, wrapped in try/catch.
- **Page size.** The ratio select gains `template` when the template size is neither 16:9 nor 4:3.
- **Where the size applies.** The preview and the download use the chosen size. Inserting still matches the open deck's size, as today.

## Testing

- **`tests/template-fixture.ts`.** It builds template bytes from a `pptxgenjs` deck by replacing its theme colour and font schemes and the master background. It works in Vitest and in Playwright.
- **`tests/template-theme.test.ts`.** It covers:
  - colours, palette, `clrMap` resolution and `lumMod`/`lumOff`
  - gradient and picture backgrounds
  - fonts with `ea` and script fallbacks
  - a 16:10 size
  - `.potx` content types
  - files that are not presentations, and decks without a theme
- **Scene and render tests.**
  - East Asian fonts per element, with English text keeping the Latin font.
  - Chart series colours from the palette.
  - `typeface` values in the slide XML.
  - The characterization snapshot does not change.
- **UI tests.**
  - Choosing a template file updates the preview font and colour and shows the template name and size.
  - Restore default, and use last template.
  - Reading the open presentation through `access.backup()`.
  - An invalid file leaves everything unchanged.
- **e2e.** In the browser demo, upload a template, generate a deck, and check the drawn preview uses the template's accent and font.

## Edge-case decisions

- **A theme named "Office Theme".** The display name is the file name without its extension, or 当前演示稿 / Open presentation, never the theme's internal name.
- **Low contrast.**
  - Text stays readable through `readableOn`, as today.
  - Accent shapes (rules, bullets) use the raw accent even when it is light; they are decoration, not text.
- **Hand edits after applying.** Editing the font or accent afterwards edits the active theme. The template label stays until the default is restored.

## Left to the builder

- The exact wording of the help text.
- How the template controls are arranged within 字体与主题.

## Changes during implementation (2026-12-03)

- **Title colour.** The reader also takes the title colour from the master's title style (`titleInk`), and titles use it, kept readable.
  - This wasn't in the approved text.
  - Without it, every template theme coloured its titles with the accent, because the scene does that whenever a heading font is set. Company templates usually title in dark text.
- **No East Asian font.** When the template has no East Asian font, Chinese text uses the template's Latin font, and Office substitutes a Chinese font. It does not keep the previous theme's Chinese font.
  - The message that asked for approval said missing pieces keep "the current choice".
  - Keeping an earlier template's Chinese font would mix two templates.
- **Reading the open presentation can fail.** For example, an unsaved deck or the Mac offline entry. The export's own messages are about backups and Chinese only, so they are replaced with a bilingual message that suggests saving first or choosing a saved `.pptx`.

