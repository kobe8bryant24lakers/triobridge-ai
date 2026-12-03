# Drawn Deck Preview Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Draw generated slides from the same layout that writes the PPTX, show the whole deck as thumbnails, move delivery under the preview and group the per-slide tools, all without changing the exported file.

**Architecture:**
- `layoutSlide()` in `src/presentation/slide-scene.ts` records each slide as an ordered list of scene elements, with geometry in inches computed by exactly today's expressions, plus a problem list.
- `renderDeck` replays the elements into pptxgenjs.
- `SlideCanvas` draws them as positioned HTML on a point-sized stage scaled with `transform`.
- A characterization snapshot proves the PPTX is byte-for-byte unchanged.

**Tech Stack:** React 19, TypeScript 7, pptxgenjs 4, fflate, Vitest 4 + Testing Library, Playwright 1.65.

**Spec:** `docs/superpowers/specs/2026-12-02-ppt-deck-preview-design.md`

## Global Constraints

- **The exported PPTX must not change.** `tests/render-characterization.test.ts` is committed first and its `.snap` file is never edited afterwards.
- **Same geometry, same arithmetic.** Scene geometry is in inches and computed with the same expressions as today's `render.ts` (for example `x * w`, `(0.44 * scale) / w * w`), so EMU rounding is identical. Element order equals today's call order.
- **Layout code never throws.** It reports problems. `renderDeck` throws `problems[0]`, keeping the exact current messages.
- **Names stay.** All existing tool and button names stay, as does the `预览页面` picker. Every string uses `t(zh, en)`.
- **Safari 15.** No `cqw` units. `ResizeObserver` and `scrollIntoView` use is guarded, because jsdom has neither.

## Review Focus

- A user edits a slide's text into something the export rejects (6 bullets, a 140-character bullet). The preview must still draw it. Pinned in Task 2 (the scene draws whatever it gets) and Task 4 (an edit test).
- A background picture or table is removed after generation. The canvas must show a problem badge, not crash the workbench. Pinned in Task 2 (`problems`) and Task 3 (badge).
- Typing in the text editor must not re-draw all thumbnails. Pinned in Task 3 (memo test) and Task 4 (a stable preview context).
- Slides are reordered or removed. Thumbnail labels and the page numbers in footers must follow. Pinned in Task 4.
- English UI: the thumbnail labels and the caption need English text. Pinned in Task 4.

---

### Task 1: Characterization snapshot of today's PPTX output

**Files:**
- Create: `tests/render-fixture.ts` (shared fixture: context, 12-slide deck, the two theme/size configs)
- Create: `tests/render-characterization.test.ts`
- Create (generated): `tests/__snapshots__/render-characterization.test.ts.snap`

- [ ] **Step 1: Write the test.** No production code changes in this task.
  - **Fixture context:**
    - material `m1` with a chartable table `m1-t1` (headers `['月份','收入','成本']`, 3 rows of numbers) and a small table `m1-t2`
    - an image material `img` whose `image.data` is a 2×2 PNG data URL
  - **Fixture deck (12 slides):** cover; bullets; bullets with `bulletsInColumns`; twoColumn; metrics (3 items); process; process with `stackSteps`; chart (line, `unit: '万元'`); image with bullets and `imageRight`; table `m1-t2`; image without bullets; closing. Slide 2 has `background: { kind: 'gradient', from: '#EEF4FA', to: '#FFFFFF' }`.
  - **Configs:**
    - `WIDE` with `DEFAULT_THEME`
    - `STANDARD` with `{ ...DEFAULT_THEME, headingFont: 'Georgia', secondary: '#728DA2', fill: { kind: 'solid', color: '#FAF3E6' } }`
  - **Helper `files(base64)`:**
    - Unzip the file and pick every name matching `^ppt/(slides|charts|notesSlides)/[^/]+\.xml$`.
    - Each embedded `.xlsx` is unzipped and its `xl/worksheets/sheet1.xml` added.
    - Normalize per-run values: replace `\{[0-9A-F]{8}-[0-9A-F-]{27}\}` with `{GUID}`, and `creationId[^>]*id="\d+"` with a fixed token.
    - Return path → `sha256:<hex> <length>`, using `node:crypto`.
  - **Test `the exported PPTX is unchanged`:**
    - `setUiLanguage('zh-CN')`.
    - For each config, render twice and assert both `files()` maps are equal.
    - `expect({ wide, standard }).toMatchSnapshot()`.
    - If `process.env.DUMP_RENDER` is set, write the normalized XML to that directory.
  - **Test `refuses a table too dense to read, with the same message`:** the existing dense fixture rejects with `/第 1 页表格文字过密/`.
- [ ] **Step 2: Run** `npx vitest run tests/render-characterization.test.ts`. Expected: PASS, with the snapshot written. Run it again. Expected: PASS against the stored snapshot, which proves determinism.
- [ ] **Step 3: Commit** the test and `.snap` file: "Snapshot the exported PPTX before refactoring the renderer".

### Task 2: Scene model and renderer refactor

**Files:**
- Create: `src/presentation/slide-scene.ts`
- Modify: `src/presentation/render.ts`. `renderDeck` keeps its exported signature, and `addNativeChart`, `DEFAULT_THEME`, `WIDE` and `STANDARD` stay exported. Move `textUnits` into `slide-scene.ts`.
- Test: `tests/slide-scene.test.ts`

**Interfaces (produced):**
```ts
export interface SceneBox { x: number; y: number; w: number; h: number } // inches, exactly as passed to pptxgenjs
export type SceneElement =
  | { kind: 'text'; text: string; box: SceneBox; fontSize: number; fontFace: string; color: string; // RRGGBB
      bold?: boolean; align?: 'left' | 'center' | 'right'; valign: 'top' | 'middle'; wrap?: false; name: string }
  | { kind: 'rect' | 'ellipse'; box: SceneBox; fill: string }
  | { kind: 'line'; box: SceneBox; color: string; width: number }
  | { kind: 'image'; box: SceneBox; data: string; alt: string }
  | { kind: 'chart'; box: SceneBox; data: ChartData; type: ChartKind; unit?: string }
  | { kind: 'table'; box: SceneBox; headers: string[]; rows: string[][]; fontSize: number; colW: number[];
      rowH: number[]; font: string; ink: string; headerFill: string; headerInk: string; bodyFill: string }
  | { kind: 'placeholder'; box: SceneBox; text: string }; // preview only, never exported
export interface SlideScene { elements: SceneElement[]; notes: string; problems: string[] }
export function layoutSlide(page: DeckSlide, index: number, total: number, context: MaterialContext,
  theme: PresentationTheme, size: PageSize): SlideScene
```

- [ ] **Step 1: Write the failing tests in `tests/slide-scene.test.ts`.** Import the fixture from `tests/render-fixture.ts` (Task 1).
  - `lays out each layout with today's elements`:
    - Cover: elements in order `rect, text, text, text`, then the footer `text, text`. Its first rect box equals `{ x: 0, y: 0, w: 0.36 * (960 / 72), h: 7.5 }`.
    - Chart slide: has exactly one `chart` element.
    - Table slide: has one `table` element.
    - Image slide: has one `image` element.
  - `reports problems instead of throwing`. Each case gives `problems.length === 1` and a `placeholder` element:
    - an image slide whose `imageId` is absent from the context
    - a table slide whose table was removed
    - a chart slide whose series index exceeds the table's columns
    - a 10×6 table of 78-character cells, whose problem text matches `/表格文字过密/`
  - `draws content the export would reject`: a bullets slide with 6 bullets, one of 140 characters, gives 6 text elements and no problems.
- [ ] **Step 2: Run** `npx vitest run tests/slide-scene.test.ts`. Expected: FAIL (module missing).
- [ ] **Step 3: Implement `layoutSlide`.** Port the per-slide body of `renderDeck`:
  - The `tx`, `rect` and `bullets` helpers push elements instead of calling pptxgenjs. They keep the same parameters and the same derived `fontFace`, `color` and `name` rules.
  - Footers and notes text stay as they are.
  - Missing data or a throwing `chartData` pushes a problem and a placeholder at the content box.
  - The dense-table loop pushes the exact existing message and draws the table at 12 pt.
- [ ] **Step 4: Rewrite the per-slide loop of `renderDeck`.**
  - Each slide calls `scene = layoutSlide(...)`. If `scene.problems[0]` exists, throw it.
  - Replay each element:
    - `addText(text, { x, y, w, h, fontSize, fontFace, lang, color, margin: 0, breakLine: false, valign, fit: 'shrink', objectName: name, ...(bold && { bold }), ...(align && { align }), ...(wrap === false && { wrap: false }) })`
    - `addShape` for `rect`, `ellipse` and `line`
    - `addImage`
    - `addNativeChart` (also pushing to `chartSources`)
    - `addTable`
  - Then call `addNotes(scene.notes)`. `placeholder` is never reached because problems throw first.
- [ ] **Step 5: Run** `npx vitest run tests/slide-scene.test.ts tests/render-characterization.test.ts tests/presentation.test.ts tests/presentation-layout-quality.test.ts`. Expected: PASS, with **no snapshot change** (`git diff --stat tests/__snapshots__` is empty).
- [ ] **Step 6: Commit** "Lay out slides as scenes shared by export and preview".

### Task 3: `SlideCanvas`

**Files:**
- Create: `src/components/SlideCanvas.tsx`, `src/components/slide-canvas.css`
- Modify: `src/components/SlideBackground.tsx`. `useBackgroundPictures` also returns `pictures`, so callers can memoize `withPictures`.
- Test: `tests/slide-canvas.test.tsx`

**Interfaces (produced):**
```ts
export const SlideCanvas: React.MemoExoticComponent<(props: {
  page: DeckSlide; index: number; total: number; context: MaterialContext; theme: PresentationTheme;
  size: PageSize; decorative?: boolean; label?: string; showProblems?: boolean;
}) => JSX.Element>
```
- Outer element: `<figure className="slide-canvas">`, with `aria-label={label}` when not decorative and `aria-hidden` when decorative.
- `.slide-canvas-stage`: `width: size.width px`, `height: size.height px`, `transform: scale(k)`.
- Each element is drawn at `box * 72` px. Text uses `font-size: {fontSize}px`, `font-family: "{fontFace}", system-ui, sans-serif`, `color: #RRGGBB`.
- Decorative text is drawn by `<span data-text="…">` with `::before { content: attr(data-text) }`.
- The problem badge, `.slide-canvas-problem`, carries `title` = the problems joined. With `showProblems`, a `<ul className="slide-canvas-problems">` is rendered after the figure.

- [ ] **Step 1: Write failing tests:**
  - `draws a slide's text once`: rendering the fixture's twoColumn slide gives `getAllByText(<column heading>)` length 1, and its style has `left` in px.
  - `decorative canvases add no text nodes`: `container.textContent` is `''` and `[data-text]` count is > 0.
  - `shows problems`: a slide with a missing image shows the badge, and `showProblems` lists the problem text.
  - `skips work when nothing changed`: with `vi.mock('../src/presentation/slide-scene', …)` wrapping `layoutSlide` in `vi.fn`, re-render a parent holding the same `page`, `theme`, `context` and `size`. The call count is unchanged. Passing a new `page` object adds exactly one call.
- [ ] **Step 2: Run** to confirm the tests fail.
- [ ] **Step 3: Implement.**
  - `k` comes from a `ResizeObserver` on the figure (`width / size.width`). Without an observer, `k` is 1.
  - Shrink-to-fit runs in `useLayoutEffect`: for each text element with `scrollHeight > clientHeight > 0`, multiply its font size by 0.9, up to 10 times.
  - Charts use `ChartPreview`, scaled to the box with `width: 100%; height: 100%`.
  - Tables are an HTML table with `rowH * 72` px row heights.
  - Images are an `<img alt="">` with `object-fit: fill` at the scene box.
  - The background uses `fillStyle(page.background ?? theme.fill ?? { kind: 'solid', color: theme.background }, id => image data)`.
  - `React.memo` with an identity comparator on all props.
- [ ] **Step 4: Run** `npx vitest run tests/slide-canvas.test.tsx`. Expected: PASS.
- [ ] **Step 5: Commit** "Draw slides from their scenes in the workbench".

### Task 4: Deck preview, delivery, grouped tools, DraftLayout

**Files:**
- Modify: `src/components/DeckGenerator.tsx`, `src/components/DraftLayout.tsx`, `src/components/PresentationPreview.tsx` (delete `SlidePreview`), `src/styles.css` (delete `.slide-preview*`), `src/components/deck-generator.css`
- Modify tests: `tests/e2e/generated-slide-editing.spec.ts`, `tests/e2e/presentation-workflows.spec.ts`
- Test: `tests/deck-preview.test.tsx`

- [ ] **Step 1: Write failing tests in `tests/deck-preview.test.tsx`.** Use the `startDraft` pattern from `tests/presentation-draft-flow.test.tsx` with 3 slides.
  - `shows every slide as a thumbnail and selects one`:
    - The `幻灯片缩略图` list has 3 buttons, labeled `第 1 页：开场` and so on.
    - Clicking the third thumbnail makes the `预览页面` picker value `'2'`, and that button has `aria-current="true"`.
  - `draws the current slide with an honest caption`:
    - The figure `第 1 页预览` contains the first title.
    - The text `预览按导出版式绘制` is present.
    - `内容与版式概览` is absent.
  - `puts delivery right under the preview`:
    - The heading `使用这份草稿` precedes the heading `修改第 1 页` in DOM order.
    - There is no button named `下载与使用`.
  - `follows edits and reordering`:
    - Changing `页面标题` on slide 2 to `新标题` relabels the thumbnail `第 2 页：新标题`.
    - Moving slide 2 up relabels both thumbnails.
  - `labels thumbnails in English`: under `setUiLanguage('en')`, the label is `Slide 1: …`.
- [ ] **Step 2: Run** to confirm the tests fail.
- [ ] **Step 3: Implement in DeckGenerator.**
  - `const previewContext = useMemo(() => usedContext && localPictures.withPictures(usedContext), [usedContext, localPictures.pictures])`.
  - Build the preview section in the spec's order:
    1. heading
    2. outdated notice and file title
    3. thumbnail `<ol aria-label={t('幻灯片缩略图','Slide thumbnails')}>`, holding buttons with decorative `SlideCanvas`
    4. the picker with Previous/Next
    5. a large `SlideCanvas` with `label={t(\`第 ${n} 页预览\`, \`Slide ${n} preview\`)}` and `showProblems`
    6. the sources line, then the caption `t('预览按导出版式绘制；字体和自动缩小以 PowerPoint 为准。', 'Drawn from the export layout. Fonts and automatic text shrinking follow PowerPoint.')`
    7. the delivery block, moved unchanged
    8. `<section className="slide-tools">` headed `修改第 N 页` / `Edit slide N` (renamed from `编辑第 N 页`), holding the existing per-slide tools
    9. the deck tools section unchanged
  - Remove the jump link and `deliveryHeading`'s jump use. The heading keeps its focusable ref if other code uses it.
  - Scroll the selected thumbnail into view (guarded) when `page` changes.
- [ ] **Step 4: DraftLayout and SlidePreview.**
  - DraftLayout renders `SlideCanvas` (index `previewSlide.i`, total `deck.slides.length`, size `WIDE`) in place of `SlidePreview`.
  - Delete `SlidePreview` and the `.slide-preview*` rules.
  - Update the two e2e specs:
    - remove the `下载与使用` click and assert that heading `使用这份草稿` exists below the preview
    - change `.slide-columns` to `.deck-preview .slide-canvas`
- [ ] **Step 5: Run** `npx vitest run` and `npx playwright test tests/e2e/generated-slide-editing.spec.ts tests/e2e/presentation-workflows.spec.ts tests/e2e/slide-plan.spec.ts --trace off`. Expected: all PASS. Also check that `git diff --stat tests/__snapshots__` is empty.
- [ ] **Step 6: Commit** "Preview the whole deck as drawn slides and move delivery up".

### Task 5: Visual check, docs, full verification

**Files:** `docs/POWERPOINT.md` (preview and delivery wording), `CHANGELOG.md` (`Unreleased`, EN and 简体中文), plus any layout fixes found.

- [ ] **Step 1: Screenshots.** Take screenshots at 360×760 and 1280×900 of the generated demo deck: thumbnails, large preview, delivery and grouped tools. Also take one of a chart, table and image deck built from the Task 1 fixture through `?demo-host=powerpoint` with local files when practical. Otherwise use the Vitest fixture in a scratch harness. Fix layout issues test-first.
- [ ] **Step 2: Update docs.** They must not claim a pixel-exact preview.
- [ ] **Step 3: Full verification.** Run `npx tsc -b && npm test && npm run build && npx playwright test --trace off && npm run test:pages && npm run format:check`, and confirm `git diff --stat 6017016 -- tests/__snapshots__` shows only Task 1's addition.
- [ ] **Step 4: Commit** "Document the drawn deck preview".
