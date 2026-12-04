# Template Theme Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Read a company template's colours, fonts and page size from a `.pptx`/`.potx` file or the open presentation, and apply them to the generated deck.

**Architecture:**
- A reader turns template bytes into a `PresentationTheme`, plus the template's name and size.
- The theme gains three optional fields (`palette`, `fontEa`, `headingFontEa`) that `layoutSlide` and the chart renderer use. Existing themes set none of them, so their output stays byte-identical.
- `DeckGenerator` gets the controls.

**Tech Stack:** TypeScript 7, React 19, pptxgenjs 4, fflate, Vitest 4, Playwright 1.65.

**Spec:** `docs/superpowers/specs/2026-12-03-ppt-template-theme-design.md`

## Global Constraints

- Nothing about the template is sent to a model.
- With existing themes, the characterization snapshot (`tests/__snapshots__/render-characterization.test.ts.snap`) must not change.
- Every string has both halves of `t(zh, en)`.
- Template fonts are 1–80 characters with no control characters, and model-designed themes keep the five-font rule (`validatedTheme`).
- Page sizes must be 200–4000 pt per side, or the size is ignored.
- Only these parts are extracted, with `unpack`'s path checks and at most 10 MB each:
  - `[Content_Types].xml` and `_rels/.rels`
  - the main part and its rels
  - the first master and its rels
  - the theme part

## Review Focus

- **Template themes.** Many name their theme "Office Theme", put fonts only in `<a:font script="Hans">` (with an empty `ea`), and colour the background through `bg1` with `lumMod`. Pinned in Task 1.
- **Light accents.** A light accent (such as yellow on white) must leave all text readable. Text colours already go through `readableOn`; pinned in Task 2.
- **Mixed Chinese and English decks.** An English chart category on a Chinese deck still uses the Latin font, and a Chinese bullet uses the East Asian one. Pinned in Task 2.
- **Picking the same file twice.** The file input must reset, so picking the same template again re-reads it. Pinned in Task 3.
- **A custom-size template, then 改回默认主题.** The size returns to 16:9, and the template-size choice disappears. Pinned in Task 3.

---

### Task 1: Template reader

**Files:**
- Create: `tests/template-fixture.ts`. It exports `templateBytes(options?: TemplateFixture): Promise<Uint8Array>`. Options:
  - `colors?` (scheme overrides) and `fonts?: { major?: Fonts; minor?: Fonts }`, where `Fonts = { latin?: string; ea?: string; hans?: string; hant?: string }`
  - `background?: string` (raw `<p:bg>` XML)
  - `size?: { cx: number; cy: number }` (EMU), `template?: boolean` (`.potx` content type) and `theme?: false` (no theme relationship)

  It builds from a `pptxgenjs` deck by string replacement only, so it runs in jsdom and in Node.
- Create: `src/presentation/template-theme.ts`
- Test: `tests/template-theme.test.ts`

**Interfaces (produces):**
- `export interface TemplateTheme { name: string; theme: PresentationTheme; size?: PageSize }`
- `export async function readTemplateTheme(file: Blob, name: string, current: PresentationTheme): Promise<TemplateTheme>`
- `PresentationTheme` gains `palette?: string[]`, `fontEa?: string` and `headingFontEa?: string` in `src/presentation/types.ts`.

- [ ] **Step 1: Failing tests** (`readTemplateTheme`):
  - **Colours.**
    - With a custom scheme (`dk1 1F2937`, `lt1 FFFFFF`, `accent1 C8102E`, `accent2 0F4C81`, `accent3`–`accent6`), the theme is `background #FFFFFF`, `ink #1F2937`, `accent #C8102E`, `secondary #0F4C81`.
    - `palette` holds accents 3–6 as `#RRGGBB`.
  - **Colour map.** With `clrMap bg1="dk1"` (a dark master), the background is dk1 and the ink is lt1.
  - **Master backgrounds.**
    - `<p:bg><p:bgPr><a:solidFill><a:schemeClr val="bg1"><a:lumMod val="95000"/></a:schemeClr>` gives a background 95% as light as lt1.
    - A `gradFill` with two stops gives `fill: { kind: 'gradient', from, to }`.
    - A `blipFill` gives the lt1 background and no fill.
  - **Fonts.**
    - `major { latin: 'Montserrat', ea: '' , hans: '思源黑体' }` and `minor { latin: 'Source Sans 3', ea: '微软雅黑' }` give `headingFont 'Montserrat'`, `headingFontEa '思源黑体'`, `font 'Source Sans 3'` and `fontEa '微软雅黑'`.
    - With no East Asian font, `fontEa` is undefined.
  - **Size and name.**
    - A size of `cx 9144000 cy 5715000` (16:10) gives `size { width: 720, height: 450 }`.
    - The name is the one passed in.
  - **File type.**
    - `template: true` (`.potx`) reads the same.
    - A ZIP without a presentation (a `.docx`-like package) and plain text both reject with `不是 PowerPoint 演示稿或模板`.
    - `theme: false` rejects with `没有可读取的主题`.
- [ ] **Step 2: Run** `npx vitest run tests/template-theme.test.ts`. Expected: FAIL (module missing).
- [ ] **Step 3: Implement.**
  - Use a filtered `unzipSync` and `OfficePackage`.
  - Resolve colours via the clrScheme, with `lumMod`/`lumOff` in HSL.
  - Choose the East Asian font: `ea` typeface if non-empty, else `script="Hans"`, else `script="Hant"`.
  - Fill missing values from `current`.
  - Font names must pass the length and control-character checks, or they are dropped.
- [ ] **Step 4: Run** the tests. Expected: PASS.
- [ ] **Step 5: Commit** "Read a template's colours, fonts and size".

### Task 2: Template themes in slides and charts

**Files:** `src/presentation/design-themes.ts` (`chartPalette`), `src/presentation/slide-scene.ts` (`face`), `src/presentation/render.ts` (`validateTheme`, chart fonts), and tests in `tests/slide-scene.test.ts` and `tests/render-template.test.ts` (new).

**Interfaces:**
- **Consumes** the `PresentationTheme` fields from Task 1.
- **Produces** `export const hasCjk: (text: string) => boolean` in `slide-scene.ts`.

- [ ] **Step 1: Failing tests.**
  - **Chart colours.** `chartPalette({ ...DEFAULT_THEME, secondary: '#111111', palette: ['#A1A1A1', '#B2B2B2', '#C3C3C3', '#D4D4D4'] })` is `[accent, '#111111', '#A1A1A1', '#B2B2B2', '#C3C3C3', '#D4D4D4']`. With no palette, today's list.
  - **Fonts per element.** With `font 'Source Sans 3'`, `fontEa '微软雅黑'`, `headingFont 'Montserrat'` and `headingFontEa '思源黑体'`:
    - a Chinese title gets `思源黑体`
    - an English title gets `Montserrat`
    - a list with Chinese gets `微软雅黑`
    - an English-only list gets `Source Sans 3`
    - the footer `Sources: …` in an English UI gets `Source Sans 3`
    - a table with Chinese cells gets `微软雅黑`
  - **Rendered XML (`render-template.test.ts`).** The fixture rendered with that theme plus a palette:
    - slide 2's title run has `typeface="思源黑体"`
    - the chart XML series colours include the palette's third colour
    - with a light accent (`#FFE066`), every text run's colour has contrast at least 4.5 against the background
  - **Validation.** `renderDeck` rejects a palette colour that is not `#RRGGBB` with the existing invalid-theme message.
- [ ] **Step 2: Run** to confirm FAIL.
- [ ] **Step 3: Implement.**
  - `face(text, heading)` uses `hasCjk` with the CJK, kana, hangul and full-width ranges.
  - Chart axis and legend fonts use `theme.fontEa` when the categories or series names have CJK.
  - `validateTheme` checks `palette`, `fontEa` and `headingFontEa`.
- [ ] **Step 4: Run** `npx vitest run`. Expected: PASS, with **no snapshot change**.
- [ ] **Step 5: Commit** "Use template fonts and chart colours in slides".

### Task 3: Template controls in 素材生成

**Files:** `src/components/DeckGenerator.tsx`, `src/styles.css` (if needed), `tests/deck-template.test.tsx` (new).

**Interfaces:** consumes `readTemplateTheme`.

- [ ] **Step 1: Failing tests** (render `DeckGenerator` as `tests/deck-preview.test.tsx` does):
  - **Choosing a file.**
    - Choosing the fixture file through **使用模板文件…** shows `正在使用模板：公司模板（16:9）`.
    - The font select shows `Source Sans 3`.
    - After generating, the preview's rule colour (`.slide-canvas-stage` line) is the template accent, and the title font family starts with the template heading font.
  - **Restore default.** **改回默认主题** removes the label, sets the font back to `Aptos` and the size to 16:9.
  - **Reuse.** After a reload, **使用上次的模板：公司模板** reapplies it.
  - **Template size.** A 16:10 template adds and selects `模板尺寸（10 × 6.25 英寸）`, and the preview's aspect ratio is `720 / 450`.
  - **Bad file.** A non-presentation file shows `不是 PowerPoint 演示稿或模板` and leaves the font and label unchanged.
  - **Open presentation.**
    - With an `access` whose `capabilities.backup` is true and whose `backup()` returns the fixture, **使用当前演示稿** applies it with the name `当前演示稿`.
    - Without `backup`, the button is absent.
  - **English.** In English, the labels read **Use a template file…**, **Use the open presentation**, **Restore default theme** and `Using template: …`.
  - **Same file twice.** Picking the same file twice reads it twice.
- [ ] **Step 2: Run** to confirm FAIL.
- [ ] **Step 3: Implement.**
  - The controls sit in 字体与主题 above the font row, using a hidden file input (`accept=".pptx,.potx"`).
  - Clicks go through `run(t('读取模板主题', 'Reading the template theme'), …)`.
  - `localStorage` reads and writes are wrapped in try/catch.
  - The ratio state `'wide' | 'standard' | 'template'` sets `previewSize`, the download size and the plan count.
- [ ] **Step 4: Run** `npx vitest run` and `npx tsc -b`. Expected: PASS.
- [ ] **Step 5: Commit** "Let 素材生成 match a company template".

### Task 4: e2e, docs, verification

- [ ] **Step 1: e2e.** In `tests/e2e/presentation-workflows.spec.ts`:
  - upload `templateBytes()` as `公司模板.potx` via the file chooser
  - generate the demo deck
  - assert the drawn preview's rule uses `rgb(200, 16, 46)` and the title font family contains `Montserrat`

  Run on Chromium and WebKit.
- [ ] **Step 2: Docs.**
  - `docs/POWERPOINT.md`: the 字体与主题 paragraph.
  - `CHANGELOG.md` `Unreleased`, in EN and 简体中文.
  - `DESIGN.md`: one sentence on template themes.
- [ ] **Step 3: Full verification.** Run `npx tsc -b && npm test && npm run build && npx playwright test --trace off && npm run test:pages && npm run format:check`. Expected: all green.
- [ ] **Step 4: Commit** "Document template themes".
