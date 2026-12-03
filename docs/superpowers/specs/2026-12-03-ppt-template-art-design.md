# Carry a company template's master art (piece 3b-2)

Date: 2026-12-03 · Status: approved · Size: project

## Intent

3b takes a template's colours, fonts and page size, but not what makes a deck recognisably the company's: the logo, background pictures, colour bands and footer graphics on the template's slide master and layouts. This piece builds the exported deck inside the template, so every generated slide sits on the template's own layouts, and keeps generated content clear of that art.

## Approaches

- **Build inside the template.** This is the chosen approach.
  - The generated slides, notes, charts and pictures are moved into a copy of the template, and each slide points to one of the template's layouts.
  - PowerPoint then draws the template's art exactly, whatever shapes it uses.
- **Recreate the art in `pptxgenjs`.** Rejected.
  - Pictures and rectangles could be copied into a `pptxgenjs` master.
  - But custom shapes, gradients, groups and placeholders would be lost, and the result would only look like the template.

## Goals (acceptance criteria)

1. **Building inside the template.**
   - When a template has art, 字体与主题 shows **带入徽标和背景 / Include logos and backgrounds**, on by default.
   - With it on, download, open-in-PowerPoint and insert produce a deck built inside the template: its masters, layouts, theme and media, with every generated slide on its layouts.
   - The template's own slides are not included.
2. **Choosing layouts.**
   - Content slides use the template's Title Only layout, else Title and Content, else its first layout. Cover and closing slides use its Title Slide layout.
   - Generated slides carry no background of their own, so the layout's or master's background shows.
3. **Keeping content clear of the art.**
   - Content slides are laid out inside the union of the content layout's title and body placeholders (inherited from the master when the layout has none).
   - On the fixture, no generated text box overlaps the template's art.
   - Cover and closing slides drop the accent band. They put the title and subtitle in the Title Slide layout's title and subtitle placeholders.
4. **Content comes through unchanged.** Charts (with their data), tables, pictures, bullets and speaker notes come through as today. A working copy can reopen the file.
5. **The preview.**
   - It draws the layout's or master's background (colour, gradient or picture) and the art: pictures, filled shapes, lines and text, including grouped shapes.
   - Art the browser cannot draw (such as EMF pictures) is skipped. The export still has it.
6. **The open presentation.** It works the same way. Inserting into the open deck uses `keepSourceFormatting`, as today, so PowerPoint may add the template's master as a second master.
7. **Remembering.**
   - The template's art (the template without its slides) is remembered on this device in IndexedDB.
   - **使用上次的模板** restores it with the colours and fonts.
   - If storage fails, only colours and fonts return, and the note asks to choose the file again.
8. **Page size and the switch.**
   - With art included, the deck size is the template's size; the page-size choice is locked, with a short reason.
   - Turning the switch off restores 3b's behaviour.
9. **Unchanged.**
   - Without art, exports are byte-identical. The characterization snapshot and frozen map do not change.
   - The template is still read locally and never sent to a model, and every string has both `t(zh, en)` halves.

## Non-goals

- Filling the template's placeholders. Generated shapes stay our own text boxes, charts and tables.
- Choosing a different layout per slide type beyond cover and content.
- Inserting with `useDestinationTheme`.

## Constraints and risks

- **PowerPoint is stricter than LibreOffice.** The output is therefore checked structurally:
  - every internal relationship resolves
  - every part has a content type
  - slide ids are unique and at least 256
  - a notes master exists when there are notes
  - the main part is a presentation, not a template

  It is also reopened with `PptxWorkingCopy` and opened in LibreOffice by hand. A real-PowerPoint check with a company template is required before release.
- **Size.** Templates can be large because of media. The stored template keeps only parts reachable once its slides are removed.
- **Stacking.** This piece is stacked on #27 (3b).

## Design

### Reading (`src/presentation/template-art.ts`)

The entry point is `readTemplateArt(file: Blob): Promise<TemplateArt | undefined>`. It returns `undefined` when the master and the chosen layouts have no art: no non-placeholder shapes, and no picture or gradient background.

**Template without slides.**
1. Unzip with `unpack`'s limits.
2. Drop the slide relationships and `sldIdLst` entries, the custom shows, the section list, and viewProps' slide list.
3. Remove relationships whose targets are gone, then every part no longer reachable from the package root.
4. Mark the main part as a presentation.

**Layouts.** The master's `sldLayoutIdLst` gives each layout's `type`. The content layout is Title Only, else Title and Content, else the first layout. The cover layout is Title Slide, else the content layout.

**Frames (in page fractions).**
- `content` is the union of the title and body placeholders.
- `cover` is `{ title, subtitle? }`, from `ctrTitle`/`title` and `subTitle`.
- Placeholder boxes come from the layout's `a:xfrm`, else the master placeholder of the matching type.

**Art per slide kind.**
- The background is the layout's `p:bg`, else the master's, as solid, gradient or picture (data URL).
- The elements are the master shapes (unless the layout has `showMasterSp="0"`) and then the layout's shapes, excluding placeholders:
  - pictures (PNG, JPEG, GIF, SVG, WebP)
  - `prstGeom` shapes with a solid fill, as rect or ellipse
  - lines
  - text
  - groups, with their child transforms

**Output.** `TemplateArt = { bytes, size, layouts: { content, cover }, frame, art: { content, cover } }`.

### Layout (`slide-scene.ts`)

`PresentationTheme` gains `frame?: { content: Box; cover?: { title: Box; subtitle?: Box } }`, in page fractions.

`layoutSlide` with a frame works on a virtual page the size of `frame.content`, then moves every element by the frame's origin. Fonts scale with the frame, as they scale with page size today.

Cover and closing slides with `frame.cover` are laid out as follows:
- No accent band.
- The title is in the title box, at the largest size from 40 down to 28 that fits.
- The subtitle is in the subtitle box, else below the title, at 22 down to 16.
- The footer sits at the bottom of the content frame.

### Building (`src/presentation/template-build.ts`)

`buildInTemplate(rendered: string, art: TemplateArt, coverSlides: number[]): string` works in a copy of the template.

**Each generated slide.**
1. Copy the slide XML. Write its rels with the same ids and retargeted paths, and point the layout relationship to the cover or content layout.
2. Copy its notes slide. Notes point to the template's notes master; when the template has none, the generated notes master (with its theme) is added, together with `notesMasterIdLst`.
3. Copy charts with their embedded workbooks, and copy media.
4. Add content-type overrides, `sldIdLst` entries (ids from 256) and the presentation relationships.

**Metadata.** The document properties are the generated deck's.

**Renderer.** `renderDeck` takes `art?`. With art it writes no slide backgrounds and no master fill, then builds inside the template.

### Preview and UI

- `SceneCanvas` takes `art?: ArtSlide` and draws the background and art under the scene, as a decorative layer that is not counted as slide text.
- In `DeckGenerator`:
  - The template's art is read with its theme.
  - **带入徽标和背景** sits in 字体与主题, and the page size is locked while art is included.
  - The theme gets its `frame`, and the canvas gets the art for each slide.
  - The template is remembered in IndexedDB.

## Testing

- **Fixture.** `tests/template-fixture.ts` gains master art:
  - a logo picture
  - a footer band
  - a picture background on the Title Slide layout
  - Title Slide and Title Only layouts with placeholders
  - a template sample slide with notes
- **`template-art` tests.** Layout choice, frames, art elements (including a group), background kinds, the template without slides, and `undefined` for a template with no art.
- **Layout tests.**
  - The content scene lies inside the frame, and no text box overlaps an art box.
  - The template cover has no band, with the title and subtitle in their boxes.
  - Without a frame, output is unchanged (snapshot).
- **`template-build` tests.**
  - The structural checker described above.
  - The template's master, layout and media parts are byte-identical.
  - Each slide points to the right layout, with no slide background.
  - Charts keep their workbooks, and notes are kept.
  - The template's own slides are gone.
  - A working copy reopens the deck with its titles and notes.
- **UI tests.** The switch, the locked size, the preview drawing the logo, and the switch turned off giving 3b's behaviour.
- **e2e.** Upload a template with a logo, check the preview draws it, then reload and use the last template, and the logo is back.

## Left to the builder

- Fallbacks when a template has no usable placeholders: use the full page, as 3b does.
- How the switch and hints are worded and placed in 字体与主题.

## Changes during implementation

- **Cover text colours.** The visual check showed dark cover text on the fixture's dark title-slide picture: the layout code cannot see a picture background. `frame.cover` gains `titleColor` and `subtitleColor`, read from the Title Slide's placeholders (their list style or sample text), else from the master's title and body text styles, through the layout's colour map override (`clrMapOvr`), which dark title slides often use. The subtitle and footers follow the subtitle colour, else the title's.
- **A slide's own background is kept.** Generated slides write no default fill inside a template, but a background the user chose for one slide is still written on that slide.
- **Empty subtitles.** On a template cover, an empty subtitle writes no text box.
- **Fixture pictures.** The fixture's logo and cover pictures are generated solid PNGs, so every reader decodes them.
- **Package rules.** The structural checker tolerates content-type overrides for missing parts, which `pptxgenjs` writes for every deck and PowerPoint accepts.
- **Inserting into a deck of another size.** With art included, inserting into an open presentation whose slide size differs from the template's is refused, and the notice says to turn the switch off to insert, or to download the deck.
- **Remembered art is tied to its template.** The stored template and the remembered theme share an id. Art stored under another template's id (for example, when the last template's art failed to store) is never restored; only colours and fonts return, with the notice.
