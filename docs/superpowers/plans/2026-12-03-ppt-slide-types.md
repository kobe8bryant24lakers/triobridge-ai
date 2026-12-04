# Four New Slide Types Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Add statement, agenda, section and comparison slides that the model can choose, the plan and editor can handle, and the preview and export draw alike, including on a company template's Section Header layout.

**Architecture:** The new layouts reuse the existing slide fields (`title`, `subtitle`, `bullets`, `columns`). Only the comparison gains `recommended`. They are drawn by new cases in `layoutSlide`, which feeds both the export and the preview. Section numbers are computed from the deck and passed into the layout. Template decks map section slides to the template's `secHead` layout, the same way covers map to its Title Slide.

**Tech Stack:** React 19, TypeScript, Vitest (jsdom), Playwright, pptxgenjs, fflate.

**Spec:** `docs/superpowers/specs/2026-12-03-ppt-slide-types-design.md`

## Global Constraints

- Limits:
  - Statement and section: title 64, optional subtitle 180.
  - Agenda: 2–6 items of up to 50 characters.
  - Comparison: 2–3 options, heading 32, 1–3 points of up to 50; optional `recommended` (0-based option index, comparison only).
- Existing slide types export byte-for-byte as before. `tests/render-characterization.test.ts` and its snapshot and `FROZEN` map stay untouched. The browser demo deck is unchanged.
- Every user-visible string uses `t(zh, en)` with both halves.
- Titles of the new types are named `TrioBridge Title`. Numbers and tags never are (pass `heading: false`).
- Prettier formatting (`npm run format:check`) and `tsc -b` (TypeScript lib ES2020: no `.at()`).

## Review Focus

- **Moving a section slide** (plan reorder or the deck editor) renumbers every section. Pinned in Task 2 (`sectionNumber` after a reorder).
- **A model reply with `recommended` past the last option, or on a non-comparison slide,** is refused with a clear message, and nothing is half-applied. Pinned in Task 1.
- **A deck with section slides built inside a template that has no Section Header** puts them in the content frame, and the file still passes the package checks. Pinned in Task 3.
- **Statement and section slides reopened as a working copy** keep their titles. Pinned in Task 3's export test.
- **Choosing "no recommended option" in the editor** removes the field, so the export carries none. Pinned in Task 4.

---

### Task 1: Types, parsing, prompts and plan support

**Files:**
- Modify: `src/presentation/types.ts` (`SlideLayout`, `DeckSlide`)
- Modify: `src/presentation/content.ts` (`LAYOUT_LABELS`, `parseDeck`, `deckSystem`, new `fieldLimits`)
- Modify: `src/presentation/plan.ts` (`TEXT_LAYOUTS`, plan prompt)
- Modify: `src/components/SlideRefinement.tsx` (limits from `fieldLimits`)
- Test: `tests/slide-types.test.ts` (new), `tests/slide-plan.test.ts`

**Interfaces:**
- Produces:
  - `SlideLayout` gains `'statement' | 'agenda' | 'section' | 'comparison'`.
  - `DeckSlide.recommended?: number`.
  - `fieldLimits(layout: SlideLayout): { bullet: number; bullets: number; columnBullet: number; columnBullets: number; columns: number }`:
    - agenda: bullet 50, bullets 6.
    - comparison: columnBullet 50, columnBullets 3, columns 3.
    - otherwise: today's 130 / 5 / 100 / 4 / 2.

- [ ] **Step 1: Write the failing tests** in `tests/slide-types.test.ts` (`describe('new slide types: parsing')`). Use `parseDeck(JSON.stringify(deck), renderContext)` with a one-slide deck per case:
  - The four layouts parse, with their fields kept as given. A statement and a section without a subtitle are also valid.
  - Agenda with 1 item, with 7 items, or with an item of 51 characters → throws.
  - Comparison with 1 option, 4 options, 4 points in one option, or a point of 51 characters → throws.
  - `recommended: 2` with 2 options, `recommended: -1`, `recommended: 0.5`, or `recommended` on a bullets slide → throws.
  - `recommended: 1` with 3 options → kept.
  - Statement with `bullets` → throws (field not allowed).
  - `LAYOUT_LABELS.statement` is `'观点'` and `LAYOUT_LABELS.section` is `'章节页'`. In English they are `'Statement'` and `'Section divider'`.
  - `deckSystem(8)` mentions `agenda`, `section`, `statement`, `comparison` and `recommended`.
  - In `tests/slide-plan.test.ts`, `supportedLayouts(layoutSupport(empty))` equals `['cover','agenda','section','statement','bullets','twoColumn','comparison','metrics','process','closing']`.

- [ ] **Step 2: Run them to watch them fail.** Run: `npx vitest run tests/slide-types.test.ts tests/slide-plan.test.ts`. Expected: FAIL (unsupported layout, missing labels).

- [ ] **Step 3: Implement.**
  - Add the union members, `recommended`, labels (观点 / Statement, 目录 / Agenda, 章节页 / Section divider, 方案对比 / Comparison) and `fieldLimits`.
  - In `parseDeck`:
    - `layoutFields` statement/section: `['subtitle']`; agenda: `['bullets']`; comparison: `['columns', 'recommended']`.
    - Use `fieldLimits` for bullet and column counts and lengths. Agenda and comparison need at least 2 items or options. `recommended` must be an integer within the options.
    - `required`: statement and section are `true`, agenda needs `bullets.length >= 2`, comparison needs `columns.length >= 2`.
  - Extend both language halves of `deckSystem` with the new layouts, fields and the usage rules in spec goal 2.
  - Plan: extend `TEXT_LAYOUTS` (order as in Step 1) and the plan prompt's layout list.
  - `SlideRefinement` takes bullet and column-bullet limits from `fieldLimits(page.layout)`.

- [ ] **Step 4: Run them to watch them pass**, plus the existing parser and plan suites. Run: `npx vitest run tests/slide-types.test.ts tests/slide-plan.test.ts tests/presentation.test.ts tests/presentation-draft-flow.test.tsx`. Expected: PASS.

- [ ] **Step 5: Commit** "Let decks use statement, agenda, section and comparison slides".

### Task 2: Drawing the new types

**Files:**
- Modify: `src/presentation/slide-scene.ts` (new cases, `sectionNumber`, `layoutSlide` signature)
- Modify: `src/presentation/render.ts` (pass section numbers)
- Modify: `tests/render-stress-fixture.ts` (new export `stressNewTypes: { zh: DeckContent; en: DeckContent }`)
- Test: `tests/slide-types.test.ts` (`describe('new slide types: layout')`)

**Interfaces:**
- Consumes: Task 1's types.
- Produces:
  - `sectionNumber(slides: DeckSlide[], index: number): number | undefined`.
  - `layoutSlide(page, index, total, context, theme, size, section?: number): SlideScene`.
  - `stressNewTypes` contains, in each language and at the parse limits:
    - a statement with a 180-character subtitle
    - an agenda with 6 items of 50 characters
    - a section with a 180-character subtitle
    - a 3-option comparison with 3 points of 50 characters each and `recommended: 1`
    - a 2-option comparison

- [ ] **Step 1: Write the failing tests.**
  - `sectionNumber` is 1 and 2 for the first and second section slides, and `undefined` for others. After moving the second section before the first, the numbers swap.
  - For each `stressNewTypes` slide at `WIDE` and `STANDARD`:
    - every element lies inside the page, and no two text boxes overlap
    - exactly one text element is named `TrioBridge Title`, and its text is the slide title
    - statement and section slides have no `line` element
  - Section with `section` 3 shows a text `'03'` that is not named `TrioBridge Title`. Without a number there is no number text.
  - Agenda shows `'01'`…`'06'` in the accent colour (`color(readableOn(theme.background, theme.accent))`). The item texts share one font size.
  - Comparison: three card `rect`s of equal height. The recommended card's fill differs from the others. A text `'推荐'` (`'Recommended'` in English) sits inside the recommended card. All point lists share one font size.
  - `parseDeck(JSON.stringify(stressNewTypes.zh), renderContext)` succeeds, which proves the stress decks sit within the limits.

- [ ] **Step 2: Run them to watch them fail.** Run: `npx vitest run tests/slide-types.test.ts`. Expected: FAIL (`sectionNumber` missing, nothing drawn).

- [ ] **Step 3: Implement** the four cases as specified in spec goal 4. Use `tx`, `rect`, `list`, `lineCount`, `fitList` and `fitSizes`.
  - Statement and section skip the content-title block.
  - In `layoutSlide`, pass `section` through, and treat statement, agenda and comparison as content slides inside a frame.
  - `renderDeck` passes `sectionNumber(deck.slides, index)`.

- [ ] **Step 4: Run** `npx vitest run tests/slide-types.test.ts tests/slide-scene.test.ts tests/render-characterization.test.ts tests/render-lists.test.ts tests/presentation-layout-quality.test.ts`. Expected: PASS, with the characterization snapshot unchanged.

- [ ] **Step 5: Commit** "Draw statement, agenda, section and comparison slides".

### Task 3: Section slides on a template's Section Header

**Files:**
- Modify: `tests/template-fixture.ts`:
  - New option `section?: true`, which adds `ppt/slideLayouts/slideLayout3.xml` named "Section Header" with `type="secHead"`.
  - That layout has a solid dark background, a left accent stripe `TEMPLATE_ART.stripe`, a title placeholder `TEMPLATE_ART.sectionTitle` and a body placeholder `TEMPLATE_ART.sectionBody`, both with white (`bg1`) text.
- Modify: `src/presentation/types.ts` (`frame.section`)
- Modify: `src/presentation/template-art.ts` (`layouts.section`, `frame.section`, `art.section`)
- Modify: `src/presentation/template-build.ts` (`layoutOf`)
- Modify: `src/presentation/render.ts` (`layoutOf`, frame validation for `section`)
- Modify: `src/presentation/slide-scene.ts` (template section branch)
- Test: `tests/template-art.test.ts`, `tests/template-build.test.ts`, `tests/slide-types.test.ts`

**Interfaces:**
- Consumes: Task 2's `sectionNumber` and `layoutSlide(…, section)`.
- Produces:
  - `TemplateArt.layouts: { content: string; cover: string; section: string }`.
  - `TemplateFrame.section?: { title: Box; subtitle?: Box; titleColor?: string; subtitleColor?: string }`, the same shape as `cover`.
  - `TemplateArt.art: { content: ArtSlide; cover: ArtSlide; section: ArtSlide }`.
  - `buildInTemplate(rendered: string, art: TemplateArt, layoutOf: (index: number) => 'cover' | 'section' | 'content'): string`.

- [ ] **Step 1: Write the failing tests.**
  - Template-art, with `{ art: true, section: true }`:
    - `layouts.section` is `'ppt/slideLayouts/slideLayout3.xml'`.
    - `frame.section.title` and `frame.section.subtitle` match the fixture boxes as fractions.
    - Both colours are `'#FFFFFF'`.
    - `art.section` includes the stripe `rect`.
  - Template-art, with `{ art: true }`: `layouts.section` equals `layouts.content`, and `frame.section` is undefined.
  - Template-build, with a deck of cover, section, bullets, section and closing slides built with the `section` template:
    - `checkPackage` reports no problems.
    - Slides 2 and 4 point to `slideLayout3.xml`, slide 3 to the content layout, and slides 1 and 5 to the cover layout.
    - The working copy reads all five titles.
  - The same deck with the `{ art: true }` template: section slides point to the content layout, and `checkPackage` reports no problems.
  - Scene, with a framed theme: a section slide's name and number lie within `frame.section.title`, and its subtitle within `frame.section.subtitle`. Their colours are `'FFFFFF'`, and no text overlaps `art.section` elements.

- [ ] **Step 2: Run them to watch them fail.** Run: `npx vitest run tests/template-art.test.ts tests/template-build.test.ts tests/slide-types.test.ts`. Expected: FAIL.

- [ ] **Step 3: Implement.**
  - In the reader, pick `secHead` like the cover. Read the section's boxes and colours with the cover's helpers, generalised to a layout and to placeholder types (`title`, `body`). Count `art.section` in `hasArt`.
  - The build maps the layout relationship through `layoutOf`.
  - `renderDeck` builds `layoutOf` from cover, closing and section layouts. It treats a section as `'content'` when `art.layouts.section === art.layouts.content`.
  - `validateTheme` checks `frame.section` like `frame.cover`.
  - In the scene, a section slide with `frame.section` uses the template branch: the number before the name in the title box, the subtitle in the body box, and colours from `frame.section`.

- [ ] **Step 4: Run** `npx vitest run tests/template-art.test.ts tests/template-build.test.ts tests/slide-types.test.ts tests/slide-scene.test.ts`. Expected: PASS.

- [ ] **Step 5: Commit** "Put section slides on a template's Section Header layout".

### Task 4: Preview, editor and review

**Files:**
- Modify: `src/components/SlideCanvas.tsx` (`section?: number` prop passed to `layoutSlide`)
- Modify: `src/components/DeckGenerator.tsx` (section numbers for thumbnails and the main preview; `artFor` for sections; editor)
- Modify: `src/components/DraftLayout.tsx` (section number and section art)
- Modify: `src/components/DeckReview.tsx` (no source reason on agenda or section slides)
- Test: `tests/deck-slide-types.test.tsx` (new, set up like `tests/presentation-draft-flow.test.tsx`), `tests/deck-review.test.ts`

**Interfaces:**
- Consumes: `sectionNumber` (Task 2), `art.section` (Task 3), `fieldLimits` (Task 1).

- [ ] **Step 1: Write the failing tests.** Mock the model to return a deck of cover, agenda, section, statement, comparison (with `recommended: 0`), section and closing slides.
  - The main preview of slide 6 contains `'02'`.
  - Selecting slide 4 (statement) shows the 副标题 field even though the model gave no subtitle. Typing in it updates the preview.
  - Slide 2's bullets field is labelled `目录项（每行一条）`.
  - Slide 5 shows a `推荐方案` select with options 无, 方案 1, 方案 2. Choosing 无 and downloading calls `renderDeck` with a slide that has no `recommended` key.
  - Review: `deckFindings` gives no 补上依据或核实来源 reason for agenda and section slides without sources, but still does for a statement without sources.

- [ ] **Step 2: Run them to watch them fail.** Run: `npx vitest run tests/deck-slide-types.test.tsx tests/deck-review.test.ts`. Expected: FAIL.

- [ ] **Step 3: Implement.**
  - The editor shows the subtitle for cover, closing, statement and section slides (`current.subtitle ?? ''`).
  - The bullets label depends on the layout. 目录项（每行一条） / Agenda items (one per line) for agenda slides.
  - The comparison gets a `<select aria-label=推荐方案 / Recommended option>`. Choosing none deletes the key.
  - Pass section numbers to every `SlideCanvas`, and section art to section slides.

- [ ] **Step 4: Run** `npx vitest run`. Expected: all PASS.

- [ ] **Step 5: Commit** "Edit, preview and review the new slide types".

### Task 5: Fit check, docs and verification

**Files:**
- Modify: `tests/e2e/fixtures/slide-canvas.tsx` (draw `stressNewTypes` with the current layout only, as `data-layout="new"`)
- Modify: `tests/e2e/layout-overflow.spec.ts` (new test: no new-type text shrinks)
- Modify: `CHANGELOG.md` (EN and ZH), `docs/POWERPOINT.md`, `DESIGN.md`, and the spec's "Changes during implementation"

- [ ] **Step 1: Write the e2e test.** For each run in `runs` (zh, en, and each again with Verdana forced), every `[data-layout="new"]` section has 0 shrink steps for every element name. The legacy and current comparison ignores `new` sections.
- [ ] **Step 2: Run it.** Run: `npx playwright test tests/e2e/layout-overflow.spec.ts --trace off`. Expected: PASS. If text shrinks, fix the fitting (not the test) and run again.
- [ ] **Step 3: Visual check.** Draw a deck with all four types, plain and inside the art and section template, at 1280px and 360px. Check readability, alignment and that nothing overlaps.
- [ ] **Step 4: Docs.** Describe the four types, their limits and when the model uses them in both changelog halves and in `docs/POWERPOINT.md`. Add a sentence on section numbers and the Section Header layout to `DESIGN.md`.
- [ ] **Step 5: Full verification.** Run: `npx tsc -b && npm test && npm run build && npx playwright test --trace off && npm run test:pages && npm run format:check`. Expected: all green.
- [ ] **Step 6: Commit** "Document the new slide types".
