# Balanced Slide Layouts Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Make generated slides balance around their content. Lists become real PowerPoint bullet lists, metrics become cards, process steps are grouped, long takeaways get two-line titles, and the cover and closing lose “01” and “END”. All of this without overlap, more overflow, or unintended output changes.

**Architecture:** Every change lives in `layoutSlide()`, so the PPTX and the drawn preview change together. The renderer and canvas each learn one new element shape: a text element with bullet paragraphs. Guards are set up in Task 1 on today's layout:
- an overlap check on scene geometry over a stress fixture
- a browser overflow comparison against a frozen copy of today's layout
- a fingerprint guard for files that must not change

**Tech Stack:** TypeScript 7, React 19, pptxgenjs 4, Vitest 4, Playwright 1.65.

**Spec:** `docs/superpowers/specs/2026-12-02-ppt-balanced-layouts-design.md`

## Global Constraints

- One-line titles keep today's exact title, rule and content geometry. With every layout untouched, chart, table and image-only slides of the fixture stay byte-identical.
- Charts, tables, notes and embedded sheets must never change. A fingerprint guard (Task 1) enforces this.
- The `.snap` file changes only inside the commit of the layout change that causes it, and the commit message lists which entries changed.
- Text boxes must never overlap (text against text) and must end above the footer (`y + h ≤ 0.9 × page height`).
- Starting font sizes come from `textUnits` estimates, with a fit target of 90% of the box (height for lists, width for titles). Card and step heights get a 20% margin on top of the estimate.
- Parse limits bound every input: title 64, subtitle 180, 5 bullets × 130, 2 columns × (heading 32, 4 bullets × 100), 4 metrics × (label 24, value 16, detail 80), 5 steps × (title 24, detail 80).
- All 9 layouts, the 3 arrangements, the 2a plan bindings, parse limits, footers, notes and control names stay. Every string uses `t(zh, en)`.

## Review Focus

- **English text.** `textUnits` weighs Latin letters at 0.56 em, and real Latin text may run wider (W, M) and wastes space at word wraps. Pinned by the English stress deck in the Task 1 overflow comparison.
- **A one-item list.** It must not balloon past the 28 pt cap. Pinned in Task 3.
- **The longest legal takeaway (64 CJK characters).** It must fit two lines at 24 pt at both sizes and must not be flagged by 检查成稿. Pinned in Task 2.
- **Four metrics with empty details.** Cards keep one height and the row stays centered. Pinned in Task 4.
- **Editing a list after export.** The working copy must read a list as one line per bullet, and an edit must keep the bullets. Pinned in Task 3.

---

### Task 1: Guards on today's layout (no output change)

**Files:**
- Create: `tests/render-stress-fixture.ts`. It exports `stressDecks: { zh: DeckContent; en: DeckContent }`, each 13 slides at the parse limits, using `renderContext`:
  - a cover and a closing slide with a 64-character title and a 180-character subtitle
  - bullets with a 64-character title and 5 bullets of 130 characters
  - `bulletsInColumns` with 5 bullets of 130 characters
  - `twoColumn` with 32-character headings and 4+4 bullets of 100 characters
  - metrics with 4 items at full length, and 4 items with empty details
  - process with 5 steps at full length, and `stackSteps` with 5 steps
  - an image slide with `imageRight` and one with the default arrangement, each with 5 bullets
  - a chart slide and a table slide with 64-character titles

  Every deck must pass `parseDeck`, so it can also be rendered to PPTX.
- Create: `tests/e2e/fixtures/legacy-slide-scene.ts`. This is a verbatim copy of today's `layoutSlide`, exported as `legacyLayoutSlide`. Scene types are imported from `src`. It is the "before" side of the overflow comparison.
- Create: `tests/e2e/fixtures/slide-canvas.html` and `slide-canvas.tsx`. For `?lang=zh|en`, the harness draws, at `WIDE` and `STANDARD`:
  - for `zh`: every slide of `renderDeckFixture` and of `stressDecks.zh`
  - for `en`: every slide of `stressDecks.en`

  Each slide is drawn twice, legacy and current. Each figure carries `data-layout`, `data-deck`, `data-size` and `data-slide`.
- Create: `tests/e2e/layout-overflow.spec.ts`
- Modify: `src/components/SlideCanvas.tsx`. Export `SceneCanvas` (draws a given `scene`). `SlideCanvas` becomes `useMemo(layoutSlide)` plus `SceneCanvas`. There is no behavior change.
- Modify: `tests/slide-scene.test.ts` (the overlap and footer guard)
- Modify: `tests/render-characterization.test.ts` (the unchanged-files guard against a frozen map)

- [ ] **Step 1: Overlap guard.** Add a test, `no text boxes overlap and all end above the footer`, to `tests/slide-scene.test.ts`.
  - It covers every slide of `renderDeckFixture` and of both stress decks, at both sizes, with the UI language matching the deck.
  - Text boxes must pairwise have an intersection area of at most `0.5 pt²`.
  - Every non-footer text box must satisfy `y + h ≤ 0.9 × size.height / 72 + 1e-6`.
  - Run it. Expected: PASS on today's layout.
- [ ] **Step 2: Unchanged-files guard.**
  - Copy today's `.snap` fingerprints into a `FROZEN` map for both configs:
    - `ppt/charts/*`
    - `ppt/notesSlides/*`
    - the embedded sheet
    - `ppt/slides/slide8.xml` (chart), `slide10.xml` (table) and `slide11.xml` (image only)
  - Add the test `charts, tables, notes and sheets never change`.
  - Run it. Expected: PASS.
- [ ] **Step 3: Overflow comparison.**
  - For each figure, the spec reads `ratio = rendered font size ÷ data-size` for every `.slide-canvas-text` and takes `worst = min(ratios)`.
  - It asserts that every figure measured at least one text box.
  - It asserts that, per deck, size and language, the current layout's count of slides with `worst < 1` is at most the legacy count.
  - It asserts that no slide's current `worst` is below its legacy `worst`.
  - Both layouts are measured in the same browser, so the check holds on any OS and engine.
  - Run it on Chromium and WebKit. Expected: PASS (current equals legacy now). Log both counts.
- [ ] **Step 4: Run and commit.** Run `npx tsc -b`, `npx vitest run` and `npx playwright test tests/e2e/layout-overflow.spec.ts --trace off`. Expected: all PASS. Commit "Guard slide layouts against overlap, overflow and unintended output changes".

### Task 2: Two-line takeaway titles and the review check

> **Execution order: 1, 3, 4, 5, 6, 2, 7.** Two-line titles take height from the content area. On today's fixed-size content, that made the overflow comparison fail on four stress slides. The layouts from Tasks 3–5 fit their text to the area, so this task runs after them and every commit stays green.

**Files:** `src/presentation/slide-scene.ts`, `src/components/DeckReview.tsx`, `tests/slide-scene.test.ts`, `tests/deck-review.test.ts` (new).

**Interfaces:** produces `titleFit(title: string, widthPt: number, scale = 1): { fontSize: number; lines: 1 | 2; overflow: boolean }`. `fontSize` is in design points (24–30, before `scale`). A title fits `lines` when `ceil(textUnits × fontSize × scale ÷ (0.9 × widthPt)) ≤ lines`.

- [ ] **Step 1: Write the failing tests.**
  - **`titleFit`.**
    - `'三项指标向好'` gives `{ fontSize: 30, lines: 1, overflow: false }`.
    - A 40-character Chinese title gives `{ fontSize: 30, lines: 2 }`.
    - A 64-character Chinese title gives `{ fontSize: 24, lines: 2, overflow: false }` at `0.89 × 960` (scale 1) and at `0.89 × 720` (scale 0.75).
    - A 76-character Chinese title gives `overflow: true` with `fontSize: 24`.
  - **Scene.**
    - A one-line title's title box, rule and content are exactly today's values: title `y 0.06h`, `h 0.115h`; rule `y 0.2h`; bullets area `y 0.27h`.
    - A two-line title's box is taller than `0.115h`.
    - The rule `y` equals the title bottom plus `0.025h`.
    - Content moves down by the same amount (`shift`), and content bottoms stay where they were. For example, a chart area becomes `y (0.25 + shift)h` with its bottom still at `0.84h`.
  - **`deckFindings`.**
    - It flags a 76-character takeaway with `标题超过两行`.
    - It does not flag the 64-character one.
    - It no longer flags a 43-character title.
- [ ] **Step 2: Run** them to confirm they FAIL.
- [ ] **Step 3: Implement.**
  - **Shift.** `shift` is exactly `0` for one line. Every content y constant gains `+ shift` and every content height loses `- shift`. That covers the chart unit label at `0.205`, stackSteps, the table density limit `0.57`, and the rule. Because `0.27 + 0 === 0.27`, frozen slides stay byte-identical.
  - **Two-line box.** The title box height is `2 × fontSize × scale × 1.2 / 72` inches plus `0.02h`. The rule sits at the title bottom plus `0.025h`, so `shift = rule − 0.2`.
  - **DeckReview** uses `titleFit(title, 0.89 × WIDE.width).overflow` with the copy `t('标题超过两行，可提炼成一句结论', 'The title runs past two lines; condense it into one claim')`.
- [ ] **Step 4: Run** `npx vitest run`. Expected: PASS, with **no snapshot change**, because the fixture titles are one line.
- [ ] **Step 5: Commit** "Give long takeaway titles two lines".

### Task 3: Lists as real bullet paragraphs

**Files:** `src/presentation/slide-scene.ts`, `src/presentation/render.ts`, `src/components/SlideCanvas.tsx`, `src/components/slide-canvas.css`, the snapshot (list slides only), `tests/slide-scene.test.ts`, `tests/slide-canvas.test.tsx`, `tests/render-lists.test.ts` (new).

**Interfaces:**
- The `text` element gains `paragraphs?: string[]` and `bullet?: { indent: number; space: number; color: string }` (points, points, RRGGBB). `text` stays `paragraphs.join('\n')`.
- Produces `fitList(values: string[], widthPt: number, heightPt: number, min: number, max: number, scale = 1): number`. It returns the largest design size `d` in `[min, max]` whose estimate fits `0.9 × heightPt`, else `min`.
  - Estimate = `Σ lines_i × s × 1.2 + (n − 1) × 0.5s`, with `s = d × scale`.
  - `lines_i = max(1, ceil(textUnits(v_i) × s ÷ (widthPt − 0.9s)))`.

- [ ] **Step 1: Write the failing tests.**
  - **Scene.**
    - Bullets give exactly one list element with `paragraphs` equal to the bullets, `valign: 'middle'`, and no ellipse elements.
    - `bulletsInColumns` gives two lists with equal `fontSize` and `valign: 'top'`.
    - Each twoColumn column's list is `valign: 'top'` below its heading, and both columns share one `fontSize`.
    - An image slide with bullets gives one list with `valign: 'middle'`.
  - **`fitList`.**
    - It returns less for 5 bullets of 130 characters than for 2 short ones.
    - It returns 28 for one short bullet with range 20–28.
  - **Canvas.**
    - A list renders a `<ul>` with one `<li>` per bullet, inside a `.slide-canvas-text` that keeps `data-size`.
    - A decorative list has no text nodes.
  - **PPTX (`render-lists.test.ts`).** It renders the fixture and unzips `slide2.xml`. The shape named `TrioBridge Content` that holds the bullets has:
    - 3 `<a:p>`
    - an `a:buChar` and an accent `a:buClr` in each
    - `a:spcAft` on all but the last paragraph
  - **Round trip (`render-lists.test.ts`).**
    - It opens the rendered deck as a `PptxWorkingCopy`.
    - The body shape's text is the bullets joined by `\n`.
    - It applies a text change with 4 lines and reads the result back. There are 4 paragraphs, each still with `a:buChar`.
- [ ] **Step 2: Run** to confirm FAIL.
- [ ] **Step 3: Implement.**
  - **Font ranges.** A single list uses 20–28. Paired lists and image lists use 18–24. Paired lists share the smaller fit.
  - **Spacing.** `indent = round(0.9s)`, `space = round(0.5s)`, and `color` is the theme accent.
  - **Renderer.** `drawElement` calls `addText(paragraphs.map((p, i) => ({ text: p, options: { bullet: { indent }, ...(i < last && { paraSpaceAfter: space }) } })), { …box, fontSize, fontFace, lang, color, margin: 0, valign, fit: 'shrink', objectName })`. Pass no top-level `breakLine` or `paraSpaceAfter`, because pptxgenjs copies them into every paragraph.
  - **Bullet colour.** pptxgenjs cannot colour bullets. `renderDeck` therefore inserts `<a:buClr>` before `a:buSzPct` in each generated slide that has bullets, using the package helpers it already uses for backgrounds.
  - **Canvas.** It draws `<ul class="slide-canvas-list">` inside the `.slide-canvas-text` box, with `padding-left` of `indent/fontSize` em, `margin-bottom` of `space/fontSize` em on every item but the last, and `::marker` in the bullet colour.
- [ ] **Step 4: Run** the new tests. Expected: PASS.
- [ ] **Step 5: Snapshot and guards.**
  - Run `npx vitest run tests/render-characterization.test.ts -u`.
  - Confirm with `git diff` that only slides 2, 3, 4 and 9 changed, for both configs.
  - Run the full `npx vitest run`, the overflow spec and `npx tsc -b`. Expected: PASS.
- [ ] **Step 6: Commit** "Lay out lists as real bullet paragraphs", listing the changed snapshot entries.

### Task 4: Metric cards

**Files:** `src/presentation/slide-scene.ts`, the snapshot (slide 5 only), `tests/slide-scene.test.ts`.

**Interfaces:** produces `tint(a: string, b: string, amount: number): string`. It takes `#RRGGBB` or `RRGGBB` and returns `RRGGBB`, mixing `amount` of `a` into `b`.

- [ ] **Step 1: Failing tests.**
  - The metrics scene has `n` rect elements of equal height, and the row's middle is within 0.5 pt of the content area's middle.
  - Each card's value, label and detail boxes lie inside its rect, stacked without overlap.
  - Four metrics with empty details keep equal card heights.
  - The card fill is `tint(accent, background, 0.08)`.
  - `tint('#000000', '#FFFFFF', 0.5)` is `'808080'`.
- [ ] **Step 2: Run** to confirm FAIL.
- [ ] **Step 3: Implement.**
  - The card height is the estimated value, label and detail heights, plus 20%, plus `0.03h` padding top and bottom. All cards take the maximum, capped at the content area.
  - The value keeps today's width-fit formula.
  - The label is 20–23 and the detail 15–17, each picked by fit within the card's inner width.
- [ ] **Step 4: Run** the tests. Update the snapshot and check that only slide 5 changed. Run the full suite, the overflow spec and `tsc`. Expected: PASS.
- [ ] **Step 5: Commit** "Group metrics into cards".

### Task 5: Grouped process steps

**Files:** `src/presentation/slide-scene.ts`, the snapshot (slides 6 and 7), `tests/slide-scene.test.ts`.

- [ ] **Step 1: Failing tests.**
  - **Horizontal steps.**
    - A `line` element precedes the first ellipse and runs from the first circle's center to the last circle's center, at circle mid-height.
    - Each step's title top is within `0.03h` of its circle bottom.
    - The group's middle is within 0.5 pt of the content area's middle.
  - **`stackSteps`.** Rows are content-sized and the block is vertically centered.
- [ ] **Step 2: Run** to confirm FAIL.
- [ ] **Step 3: Implement** with the same estimate-plus-margin approach as Task 4. The connector uses the accent colour at width 1.5. Font ranges: step title 18–22, detail 15–17.
- [ ] **Step 4: Run** the tests. Update the snapshot and check that only slides 6 and 7 changed. Run the full suite, the overflow spec and `tsc`. Expected: PASS.
- [ ] **Step 5: Commit** "Group process steps around a connector".

### Task 6: Cover and closing without “01” and “END”

**Files:** `src/presentation/slide-scene.ts`, the snapshot (slides 1 and 12), `tests/slide-scene.test.ts`.

- [ ] **Step 1: Failing test.** The cover and closing scenes have no text element `'01'` or `'END'`. Their element kinds are `['rect', 'text', 'text', 'text', 'text']`.
- [ ] **Step 2: Run** to confirm FAIL.
- [ ] **Step 3: Implement.** Remove the element.
- [ ] **Step 4: Run** the tests. Update the snapshot and check that only slides 1 and 12 changed. Run the full suite. Expected: PASS.
- [ ] **Step 5: Commit** "Drop the cover number and END marker".

### Task 7: Gallery, docs, full verification

- [ ] **Step 1: Gallery.**
  - Screenshot legacy and current figures from the harness for the fixture and both stress decks at both sizes.
  - Build a before/after HTML page with the images inlined.
  - Publish it as a private Artifact: call `quickstart` first, then publish.
- [ ] **Step 2: Real-file check.** Render the fixture and both stress decks to PPTX, then convert them to PDF with the local `soffice`. Check the pages for overlap by eye, as a geometry check only.
- [ ] **Step 3: Docs.**
  - `DESIGN.md`: update the native PowerPoint output paragraph.
  - `docs/POWERPOINT.md`: one sentence.
  - `CHANGELOG.md` `Unreleased`, in EN and 简体中文.
- [ ] **Step 4: Full verification.** Run `npx tsc -b && npm test && npm run build && npx playwright test --trace off && npm run test:pages && npm run format:check`. Expected: all green.
- [ ] **Step 5: Commit** "Document balanced slide layouts".
