# PowerPoint deck preview and simpler finishing (piece 2b)

Date: 2026-12-02 · Status: approved by the user · Size: project (full design)

## Intent

After a deck is generated, users judge and fix it in the workbench. Today that judgment is made blind:

- The preview is a text schematic of one slide at a time, captioned “最终排版请在 PowerPoint 中核对” (check the final layout in PowerPoint).
- Users can't see the deck as a whole.
- Getting the deck out means scrolling past every editing tool.

This piece draws the real slides from the same layout that produces the PPTX, shows the whole deck as thumbnails, and moves delivery up next to the preview. The aim is that a user sees what they will get, finds the slide that needs work, and finishes in fewer steps.

The approach (a shared slide-layout model) and the order (after 2a) were agreed in the 2a design.

## Goals (acceptance criteria)

1. **The PPTX is unchanged.**
   - A characterization test is committed before the refactor. It snapshots the generated slide, chart, notes and embedded-workbook XML for a fixture covering:
     - all 9 layouts and the 3 arrangements
     - both page sizes
     - a heading-font theme
     - a theme fill and a per-slide background
     - a chart, a table and an image
   - The snapshot stays identical after the refactor.
   - The dense-table export error keeps its exact message.
2. **One layout source.**
   - A pure `layoutSlide()` turns a slide into positioned elements and a problem list.
   - `renderDeck` draws those elements to PPTX and throws on the first problem.
   - The workbench draws the same elements on screen.
3. **Drawn preview.**
   - The current slide shows as a full-width drawing: background, text, shapes, image, chart (drawn with `ChartPreview`), table, sources footer and page number.
   - Text that overflows its box shrinks in the preview, the way PowerPoint's auto-fit does.
   - The caption says honestly that the preview is drawn from the export layout and that fonts and auto-shrink follow PowerPoint.
4. **Whole-deck thumbnails.**
   - Every slide appears as a small drawing in a strip above the large preview. It wraps into a grid when the workspace is wide.
   - Each thumbnail is a button labeled “第 N 页：title” / “Slide N: title” that selects the slide. The selected one is marked with `aria-current`.
   - Thumbnails add no text nodes to the page, so screen readers and page-text queries see each slide's text once, in the large preview.
   - The existing `预览页面` picker and Previous/Next stay.
5. **The preview never breaks the workbench.**
   - A slide the export would refuse still draws, with a visible problem note on the thumbnail and under the large preview. Examples: a table too dense for 12 pt, a missing picture or table, a chart whose data no longer fits.
   - The export still refuses it with today's message.
6. **Delivery next to the preview.**
   - **使用这份草稿 / Use this draft**, with all export and insert buttons and the insert confirmation, moves directly under the preview.
   - The **下载与使用** jump link goes away.
   - Every button keeps its name.
7. **Grouped slide tools.** The per-slide tools (优化本页内容, text and notes, background, order or remove) sit together in one bordered group headed **修改第 N 页 / Edit slide N**, before the whole-deck tools.
8. **Layout optimization shows the real reflow.** The before/after view in 优化布局 draws with the same canvas. The text-only `SlidePreview` and its CSS are deleted.
9. **Fast enough while editing.** Typing in a slide's text re-draws only that slide's thumbnail and the large preview. Canvases are memoized per slide object.
10. **Unchanged:**
    - every existing tool and export name
    - the 2a plan flow
    - the ThemeDesigner samples (a piece-3 candidate)
    - every string has both `t(zh, en)` halves

Verified by:
- the characterization snapshot and existing render tests
- Vitest for the scene problem cases, canvas output, thumbnail selection, delivery order and memoization
- Playwright for the deck flow at 1280 and 320 (no overflow, thumbnails selectable)

PowerPoint's own rendering is not reproduced pixel for pixel, and the caption says so.

## Non-goals

- Pixel-exact fidelity: fonts come from the browser, and PowerPoint's auto-fit is approximated.
- New layouts or visual design changes (piece 3).
- Theme picker samples, existing-slide previews in 编辑现有, chart-mode previews.
- Drag-and-drop reordering in the thumbnail strip. The existing order controls stay.

## Anti-goals

- Any change to the exported PPTX.
- A preview that crashes, or that silently hides a slide the export will reject.
- Duplicating slide text in the accessibility tree.

## Constraints

- **Base branch.** The base is `feat/ppt-deck-preview`, which stacks on #24 → #23 + #22. The PR says so.
- **Browser support.** The build targets Safari 15:
  - no `cqw` units for font scaling
  - scale with a `transform` driven by a guarded `ResizeObserver`, because jsdom lacks it
- **Error boundary.** The app's error boundary turns a render-time exception into “界面暂时无法显示”, so layout code used by the UI must not throw.

## Design

### Scene model: `src/presentation/slide-scene.ts`

Points (`size.width × size.height`) are the coordinate space throughout. The PPTX drawer divides by 72 for inches.

```ts
type Box = { x: number; y: number; w: number; h: number }; // points
type SceneText = { kind: 'text'; box: Box; text: string; size: number; font: string; color: string;
  bold?: boolean; align?: 'left' | 'center' | 'right'; valign: 'top' | 'middle'; wrap?: boolean;
  name: 'TrioBridge Title' | 'TrioBridge Content' | 'TrioBridge Footer' };
type SceneElement =
  | SceneText
  | { kind: 'rect' | 'ellipse'; box: Box; fill: string }
  | { kind: 'line'; box: Box; color: string; width: number }
  | { kind: 'image'; box: Box; materialId: string; alt: string }
  | { kind: 'chart'; box: Box; data: ChartData; type: ChartKind; unit?: string }
  | { kind: 'table'; box: Box; headers: string[]; rows: string[][]; fontSize: number;
      rowHeights: number[]; headerFill: string; headerInk: string; bodyFill: string; ink: string; font: string };
interface SlideScene { elements: SceneElement[]; notes: string; problems: string[] }
export function layoutSlide(page: DeckSlide, index: number, total: number,
  context: MaterialContext, theme: PresentationTheme, size: PageSize): SlideScene
```

- **Element order is z-order** and must match today's `addText`/`addShape` call order exactly. Each element carries every value today's helpers computed implicitly: the heading font and color rules, `objectName`, `lang` (the drawer adds it), and the metric value's no-wrap.
- **Problems instead of throws:**
  - A missing table, image or chart becomes a problem plus a placeholder rectangle.
  - Chart data that no longer fits (`chartData` throws) becomes a problem plus a placeholder.
  - A table that stays too dense at 12 pt becomes the existing `第 N 页表格文字过密…` message, and the table is drawn at 12 pt.
- **`renderDeck`** keeps its signature and post-processing. It parses the deck, lays out each slide, throws `problems[0]` if any, and maps elements to `addText`, `addShape`, `addImage`, `addNativeChart` and `addTable` with today's options. It also adds the notes and collects chart sources.

### Canvas: `src/components/SlideCanvas.tsx`

- Signature: `SlideCanvas({ page, index, total, context, theme, size, decorative?, label? })`.
- **Structure.** An aspect-ratio box holds a `size.width × size.height` px stage, scaled with `transform: scale(k)`. `k` comes from a `ResizeObserver` and defaults to a CSS fallback width when the observer is unavailable.
- **Background** uses `fillStyle` from `SlideBackground`.
- **Elements** become absolutely positioned elements, with text at point size in px.
- **Charts** use `ChartPreview`, scaled into the box.
- **Tables** are a `<table>` with the computed font size and row heights.
- **Images** are an `<img>` from the material's preview data.
- **Text fitting.** After layout, an overflowing text element shrinks by 10% steps, at most 10 steps. Measuring is skipped when a box has no layout height (jsdom).
- **Decorative thumbnails** render text through `data-text` with CSS `::before { content: attr(data-text) }` and are `aria-hidden`.
- **Problems** show as a corner badge on the canvas. The large preview also lists them under the canvas.
- **Memoization.** The component is wrapped in `React.memo`. Props are compared by identity of `page`, `theme`, `context` and `size`, plus `index` and `total`.

### Deck preview: `DeckGenerator.tsx`

The preview section, in order:
1. heading and slide count
2. the outdated notice and file title
3. a thumbnail strip: `<ol>` of buttons, each holding a decorative canvas
4. the picker with Previous/Next
5. the large canvas in a `<figure>` labeled “第 N 页预览” / “Slide N preview”
6. a sources line and a fidelity caption: “预览按导出版式绘制；字体和自动缩小以 PowerPoint 为准。” / “Drawn from the export layout. Fonts and automatic text shrinking follow PowerPoint.”
7. **使用这份草稿** and its buttons and confirmation, moved up unchanged
8. a `div.slide-tools` group headed **修改第 N 页** with the four per-slide tools
9. **调整整份草稿** and the conversation, unchanged

The thumbnail strip, built with CSS on the workspace container:
- it scrolls sideways (`scroll-snap`) below 560px and wraps into a grid at 560px and above
- the selected thumbnail scrolls into view on change, with `block: 'nearest'` (guarded)

### Layout optimization: `DraftLayout.tsx`

The reflow preview renders `SlideCanvas` for the slide with the suggested arrangement. `SlidePreview` and its `.slide-preview*` CSS are removed.

## Testing

- **`tests/render-characterization.test.ts`**, written and committed first.
  - Fix the UI language with `setUiLanguage('zh-CN')`.
  - Fixture: 12 slides covering all layouts and arrangements, plus one per-slide gradient background.
  - Run two renders: WIDE with `DEFAULT_THEME`, and STANDARD with a heading-font theme and a solid `fill`.
  - Render each config twice and assert the two outputs are identical, normalizing any per-run IDs.
  - Snapshot a map of file path → `sha256 + length` for slide, chart, notes and embedded sheet XML. Setting `DUMP_RENDER=1` writes the XML to the scratch directory for debugging.
- **`tests/slide-scene.test.ts`:**
  - the element kinds per layout
  - problems for a dense table, a missing image, a deleted table and an over-long chart
  - `renderDeck` still throws `表格文字过密`
- **`tests/slide-canvas.test.tsx`:**
  - the large canvas renders slide text once
  - a decorative canvas has no text nodes but has `data-text`
  - the problem badge shows
  - memoization: re-rendering with the same page object skips work (render counter via a spy on `layoutSlide`)
- **`tests/deck-preview.test.tsx`** (DeckGenerator):
  - the thumbnails list every slide
  - clicking a thumbnail selects it, and the picker value follows
  - **使用这份草稿** comes before **修改第 N 页** in DOM order
  - the jump link is gone
  - editing slide 2's title updates its thumbnail label and the large preview
- **Existing suites** updated:
  - `generated-slide-editing.spec.ts`: remove the jump-link step and assert that the delivery heading follows the preview
  - `presentation-workflows.spec.ts`: point `.slide-columns` at the large canvas
- **Full runs:** `tsc`, Vitest, `node --test`, e2e on Chromium and WebKit, Pages and format.

## Edge-case decisions (builder check)

- **Image data.** The preview uses `material.image.data`, the local data URL the export also uses. Background images use the existing `fillStyle` path.
- **Chart drawing.** `ChartPreview` keeps its own axis styling. The chart preview is approximate and the caption covers it.
- **Thumbnail count.** At 20 slides, 20 memoized canvases render once, and editing re-renders 2.
- **Scaling fallback.** Without `ResizeObserver` the scale is 1 and the box clips. This only happens in jsdom.
- **A stale preview** (inputs changed since generation) still draws, with today's outdated notice above it.

## Left to the builder

- Thumbnail size and gap, the badge styling and the grouped-tools border, all built from existing tokens.
