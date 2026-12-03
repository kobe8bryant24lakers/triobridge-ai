# Balanced Slide Layouts Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Make generated slides balance around their content. Lists become real PowerPoint bullet lists, metrics become cards, process steps are grouped, long takeaways get two-line titles, and the cover and closing lose “01” and “END”. All of this without overlap, more overflow, or unintended output changes.

**Architecture:** Every change lives in `layoutSlide()`, so the PPTX and the drawn preview change together. The renderer and canvas each learn one new element shape: a text element with bullet paragraphs. Guards, set up in Task 1 on today's layout:
- an overlap check on scene geometry over a stress fixture
- a browser overflow count (shrunk text boxes) over the same fixture
- a fingerprint guard for files that must not change

**Tech Stack:** TypeScript 7, React 19, pptxgenjs 4, Vitest 4, Playwright 1.65.

**Spec:** `docs/superpowers/specs/2026-12-02-ppt-balanced-layouts-design.md`

## Global Constraints

- One-line titles keep today's exact title, rule and content geometry. With every layout untouched, chart, table and image-only slides of the fixture stay byte-identical.
- Charts, tables, notes and embedded sheets must never change. A fingerprint guard (Task 1) enforces this.
- The `.snap` file changes only inside the commit of the layout change that causes it, and the commit message lists which entries changed.
- Text boxes must never overlap (text against text) and must end above the footer (`y + h ≤ 0.9 × page height`).
- Starting font sizes come from `textUnits` estimates, with a fit target of 90% of the box height. Box heights get a 20% margin on top of the estimate.
- All 9 layouts, the 3 arrangements, the 2a plan bindings, parse limits, footers, notes and control names stay. Every string uses `t(zh, en)`.

## Review Focus

- **English text.** `textUnits` weighs Latin letters at 0.56 em, and real Latin text may run wider (W, M). Pinned by the English stress slides in Task 1's overflow count.
- **A one-item list.** It must not balloon to the maximum font and look odd. The 28 pt cap holds, and it is checked in Task 3.
- **Very long takeaways (64 characters) at 4:3.** These need two lines at 24 pt or less, so they shrink but stay above the rule. Pinned in Task 2 (STANDARD case).
- **Four metrics with empty details.** Cards keep one height and the row stays centered. Pinned in Task 4.
- **Five process steps at 4:3.** Narrow columns must not overlap their neighbours. Pinned by the overlap check over the stress fixture at STANDARD.

---

### Task 1: Guards on today's layout (no output change)

**Files:**
- Create: `tests/render-stress-fixture.ts`, a 12-slide stress deck. It includes:
  - a 64-character Chinese takeaway and a 64-character English takeaway
  - 5 bullets of 120–130 characters in Chinese, and 5 in English
  - `bulletsInColumns` with 5 bullets
  - `twoColumn` with 4+4 bullets of about 90 characters
  - metrics with 4 items and 75-character details, and a metrics slide with 4 empty details
  - process with 5 steps and 75-character details
  - `stackSteps` with 5 steps
  - an image slide with 5 bullets
  - a cover with a long subtitle, and a closing slide

  It uses the `renderContext` from `tests/render-fixture.ts`.
- Create: `tests/e2e/fixtures/slide-canvas.html`, `tests/e2e/fixtures/slide-canvas.tsx`. The harness renders every slide of `renderDeckFixture` and the stress deck as `SlideCanvas`, at `WIDE` and `STANDARD`, each in a `<section data-deck data-size>`.
- Create: `tests/e2e/layout-overflow.spec.ts`
- Modify: `tests/slide-scene.test.ts` (overlap and footer guard)
- Modify: `tests/render-characterization.test.ts` (an unchanged-files guard against a frozen map)

- [ ] **Step 1: Overlap guard.** Add a test, `no text boxes overlap and all end above the footer`, to `tests/slide-scene.test.ts`.
  - For every slide of both fixtures, at both sizes, in both UI languages:
    - text boxes pairwise satisfy `intersectionArea ≤ 0.5 pt²`
    - every text box has `y + h ≤ 0.9 × size.height / 72 + 1e-6`
  - Footer text (`name === 'TrioBridge Footer'`) is exempt from the footer rule.
  - Run it. Expected: PASS on today's layout. If it fails, stop and record the pre-existing overlap as a ruling before going on.
- [ ] **Step 2: Unchanged-files guard.**
  - Extract the 2b fingerprints for these keys into a `FROZEN` map at the top of the test:
    - `ppt/charts/*`
    - `ppt/notesSlides/*`
    - the embedded sheet
    - slides 8 (chart), 10 (table) and 11 (image only)
  - The keys come from the current `.snap` file, for both configs.
  - Add the test `charts, tables, notes and sheets never change`. It asserts that those fingerprints are equal.
  - Run it. Expected: PASS.
- [ ] **Step 3: Overflow count.**
  - The harness marks every `.slide-canvas-text` whose inline font size ended up below its `data-size`. Those are the boxes that shrink-to-fit reduced.
  - `layout-overflow.spec.ts` loads the harness at 1600×1200 in Chromium and counts the marked boxes.
  - Run it on today's layout. Record the count as `BASELINE_SHRUNK = <n> // measured on <commit>`.
  - Assert `count <= BASELINE_SHRUNK`.
  - Skip on WebKit, since font metrics differ: `test.skip(browserName === 'webkit', …)`.
- [ ] **Step 4: Before shots.** Screenshot every harness canvas into the scratchpad's `gallery/before/` folder. This is scratch, not committed.
- [ ] **Step 5: Run and commit.** Run `npx vitest run` and `npx playwright test tests/e2e/layout-overflow.spec.ts --project=chromium --trace off`. Expected: all PASS. Commit "Guard slide layouts against overlap, overflow and unintended output changes".

### Task 2: Two-line takeaway titles and the review check

**Files:**
- Modify: `src/presentation/slide-scene.ts`. Export `titleFit(title: string, widthPt: number, scale: number): { fontSize: number; lines: 1 | 2; overflow: boolean }`.
- Modify: `src/components/DeckReview.tsx`
- Test: `tests/slide-scene.test.ts`, `tests/deck-review.test.ts` (new)

- [ ] **Step 1: Write the failing tests.**
  - `titleFit` keeps 30 pt and one line for `'三项指标向好'`.
  - A 40-character Chinese title gives `lines: 2` and `fontSize` between 24 and 30.
  - A 64-character title at STANDARD gives `overflow: true` and `fontSize: 24 × scale`.
  - The scene for a two-line title has:
    - a title box `h` larger than one line's
    - a rule `y` below the title box bottom
    - the first content element's `y` at or below the rule
  - A one-line title's title box and rule are exactly today's values: `x 0.055w`, `y 0.06h`, `h 0.115h`, rule `y 0.2h`.
  - In `tests/deck-review.test.ts`:
    - `deckFindings` flags a 64-character takeaway with text containing `超过两行`
    - it does not flag a 45-character takeaway that fits in two lines
- [ ] **Step 2: Run** them to confirm they FAIL.
- [ ] **Step 3: Implement.**
  - **One-line path.** It is byte-identical to today.
  - **Two-line path.**
    - Title box height = `2 × fontSize × 1.2 / 72` inches plus `0.02h`.
    - The rule sits at the title bottom plus `0.025h`.
    - The content area top = rule + `0.05h`.
    - Layouts receive their content top and bottom (`0.85h`) as parameters instead of constants.
  - **DeckReview** uses `titleFit(title, 0.89 × WIDE.width, 1).overflow`.
- [ ] **Step 4: Run** `npx vitest run`. Expected: PASS, with **no snapshot change**, because fixture titles are one line.
- [ ] **Step 5: Commit** "Give long takeaway titles two lines".

### Task 3: Lists as real bullet paragraphs

**Files:**
- Modify: `src/presentation/slide-scene.ts`
  - Add `paragraphs?: string[]; bullet?: boolean; paraSpace?: number; indent?: number` to the `text` element.
  - Export `fitList(values: string[], widthPt: number, heightPt: number, min: number, max: number): number`.
- Modify: `src/presentation/render.ts` (list replay), `src/components/SlideCanvas.tsx` and `slide-canvas.css` (list drawing)
- Modify: the snapshot, in this commit only for the list slides
- Test: `tests/slide-scene.test.ts`, `tests/slide-canvas.test.tsx`

- [ ] **Step 1: Write the failing tests.**
  - The bullets scene has exactly one bullet text element with `paragraphs` equal to the bullets, `valign: 'middle'`, and no ellipse elements.
  - `bulletsInColumns` gives two list elements with equal `fontSize` and `valign: 'top'`.
  - In twoColumn, each column's list is `valign: 'top'` below its heading.
  - An image with bullets gives one list with `valign: 'middle'`.
  - `fitList` returns a smaller size for 5 long bullets than for 2 short ones. A single short bullet returns at most `28 × scale`.
  - In the canvas, a list renders a `<ul>` with one `<li>` per bullet. A decorative list has no text nodes.
- [ ] **Step 2: Run** to confirm FAIL.
- [ ] **Step 3: Implement.**
  - Font ranges: a single list 20–28 × scale, paired lists and image lists 18–24 × scale. Paired lists share the smaller fit.
  - `paraSpace = round(0.5 × fontSize)`, `indent = round(0.9 × fontSize)`.
  - The renderer calls `addText(paragraphs.map((p, i) => ({ text: p, options: { bullet: { indent }, ...(i < last && { breakLine: true }) } })), { …box, fontSize, fontFace, lang, color, margin: 0, valign, fit: 'shrink', objectName, paraSpaceAfter: paraSpace })`.
  - The canvas draws `<ul class="slide-canvas-list">` with `padding-left: indent`, and `margin-bottom: paraSpace` on every `<li>` except the last.
- [ ] **Step 4: Run** `npx vitest run tests/slide-scene.test.ts tests/slide-canvas.test.tsx`. Expected: PASS.
- [ ] **Step 5: Snapshot and checks.**
  - Run `npx vitest run tests/render-characterization.test.ts -u`.
  - Confirm with `git diff` that only the bullets, `bulletsInColumns`, twoColumn and image-with-bullets slide entries changed, for both configs.
  - Run the full `npx vitest run`, which includes the overlap and frozen guards, and the overflow spec. Expected: PASS, with the count ≤ baseline.
- [ ] **Step 6: Commit** "Lay out lists as real bullet paragraphs". The commit message lists the changed snapshot entries.

### Task 4: Metric cards

**Files:** `src/presentation/slide-scene.ts`, the snapshot (metrics slide only), `tests/slide-scene.test.ts`.

- [ ] **Step 1: Failing tests.**
  - The metrics scene has `n` rect elements of equal height, and the row is vertically centered within ±0.5 pt of the content area's middle.
  - Each card's value, label and detail boxes lie inside its rect, stacked without overlap.
  - Four metrics with empty details keep equal card heights.
  - The card fill equals `tint(accent, background, 0.08)`, implemented as an exported helper `tint(a: string, b: string, amount: number): string` (RRGGBB).
- [ ] **Step 2: Run** to confirm FAIL.
- [ ] **Step 3: Implement.**
  - Each card's height is the estimated value, label and detail heights, plus 20%, plus `0.03h` padding top and bottom. All cards take the maximum.
  - The value font keeps today's width-fit formula.
  - Label 20–23 × scale, detail 15–17 × scale, picked by fit within the card's inner width.
- [ ] **Step 4: Run** the tests. Update the snapshot and check that only the metrics entries changed. Run the full suite and the overflow spec. Expected: PASS.
- [ ] **Step 5: Commit** "Group metrics into cards".

### Task 5: Grouped process steps

**Files:** `src/presentation/slide-scene.ts`, the snapshot (both process slides), `tests/slide-scene.test.ts`.

- [ ] **Step 1: Failing tests.**
  - **Horizontal steps.**
    - A `line` element precedes the first ellipse and spans from the first circle's center to the last circle's center, at circle mid-height.
    - Each step's title box top is within `0.03h` of its circle bottom.
    - The group is vertically centered (±0.5 pt).
  - **`stackSteps`.** Rows are content-sized, and the block is vertically centered.
  - **No overlap.** The overlap guard passes at STANDARD with 5 steps.
- [ ] **Step 2: Run** to confirm FAIL.
- [ ] **Step 3: Implement** with the same estimate-plus-margin approach as Task 4. The connector line uses `color(theme.accent)` at width 1.5.
- [ ] **Step 4: Run** the tests. Update the snapshot and check that only the process entries changed. Run the full suite and the overflow spec. Expected: PASS.
- [ ] **Step 5: Commit** "Group process steps around a connector".

### Task 6: Cover and closing without “01” and “END”

**Files:** `src/presentation/slide-scene.ts`, the snapshot (cover and closing), `tests/slide-scene.test.ts`.

- [ ] **Step 1: Failing test.** The cover and closing scenes have no text element whose text is `'01'` or `'END'`. The element kinds are `['rect', 'text', 'text', 'text', 'text']`: band, title, subtitle, sources, page number.
- [ ] **Step 2: Run** to confirm FAIL.
- [ ] **Step 3: Implement.** Remove the element. Nothing else changes.
- [ ] **Step 4: Run** the tests. Update the snapshot and check that only the cover and closing entries changed. Run the full suite. Expected: PASS.
- [ ] **Step 5: Commit** "Drop the cover number and END marker".

### Task 7: Gallery, docs, full verification

- [ ] **Step 1: After shots.** Capture the harness after-shots into `gallery/after/`. Build `gallery.html`, which shows before and after for each slide (fixture and stress, WIDE and STANDARD), with images inlined. Publish it as a private Artifact: call `quickstart` first, then publish.
- [ ] **Step 2: Real-file geometry check.** Render the fixture PPTX with the local `soffice` to PDF for both configs. Check pages for overlap by eye, as a geometry check only.
- [ ] **Step 3: Docs.**
  - `DESIGN.md`: update the native PowerPoint output paragraph for lists, cards and two-line titles.
  - `docs/POWERPOINT.md`: one sentence.
  - `CHANGELOG.md` `Unreleased`, in EN and 简体中文.
- [ ] **Step 4: Full verification.** Run `npx tsc -b && npm test && npm run build && npx playwright test --trace off && npm run test:pages && npm run format:check`. Expected: all green.
- [ ] **Step 5: Commit** "Document balanced slide layouts".
