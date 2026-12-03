# Template Art Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build exported decks inside a company template so its master art comes along. Lay content out inside the template's placeholders, and draw the art in the preview.

**Architecture:**
- A reader turns a template into `TemplateArt`: the template without its slides, the chosen layouts, frames, and preview art.
- `layoutSlide` honours `theme.frame`.
- `buildInTemplate` moves the rendered slides into the template.
- `SceneCanvas` draws the art.
- `DeckGenerator` wires it together and remembers the template in IndexedDB.

**Tech Stack:** TypeScript 7, React 19, pptxgenjs 4, fflate, Vitest 4, Playwright 1.65.

**Spec:** `docs/superpowers/specs/2026-12-03-ppt-template-art-design.md`

## Global Constraints

- Without art, exports must stay byte-identical. The characterization snapshot and `FROZEN` map must not change.
- With art, the deck size equals the template size.
- The template is read locally and never sent to a model.
- Every string has both halves of `t(zh, en)`.
- Templates are unzipped with `unpack` (150 MB and path checks).
- Output packages must pass `checkPackage` (Task 3) in every build test.

## Review Focus

- **A `.pptx` used as a template with sample slides, notes and sections.** The output contains none of them and still opens. Pinned in Tasks 1 and 3.
- **A template without a notes master.** The generated notes master is added with `notesMasterIdLst`. Pinned in Task 3.
- **Logos in groups.** Pinned in Task 1.
- **EMF logos.** Skipped in the preview, kept in the export. Pinned in Tasks 1 and 3.
- **Changing the page size with art on.** It is impossible (locked) until the switch is turned off. Pinned in Task 4.

---

### Task 1: Template art reader

**Files:**
- Modify: `tests/template-fixture.ts`
  - It gains `art?: true`. That adds to the master a logo `p:pic` (a PNG in `ppt/media`) in a group at top right, a footer band `p:sp` (rect, solid accent 2) and an EMF picture.
  - It adds a Title Slide layout (`type="title"`) with a picture background and `ctrTitle` and `subTitle` placeholders, and a Title Only layout (`type="titleOnly"`) with a title placeholder. The master keeps title and body placeholders.
  - It gains `sample?: true`, which keeps one template slide with notes and a section list.
- Modify: `src/presentation/package-xml.ts` (`OfficePackage.remove(path)`)
- Create: `src/presentation/template-art.ts`
- Test: `tests/template-art.test.ts`

**Interfaces (produces):**
- `type Box = { x: number; y: number; w: number; h: number }` (page fractions)
- `ArtElement`:
  - `{ kind: 'image'; box: SceneBox; data: string }`
  - `{ kind: 'rect' | 'ellipse'; box; fill: string }`
  - `{ kind: 'line'; box; color: string; width: number }`
  - `{ kind: 'text'; box; text: string; fontSize: number; fontFace: string; color: string; bold?: boolean }`

  The colours are RRGGBB and the boxes are in inches.
- `ArtSlide = { background?: { kind: 'solid'; color: string } | { kind: 'gradient'; from: string; to: string } | { kind: 'picture'; data: string }; elements: ArtElement[] }`
- `TemplateFrame = { content: Box; cover?: { title: Box; subtitle?: Box } }`
- `TemplateArt = { bytes: Uint8Array<ArrayBuffer>; size: PageSize; layouts: { content: string; cover: string }; frame: TemplateFrame; art: { content: ArtSlide; cover: ArtSlide } }`
- `readTemplateArt(file: Blob): Promise<TemplateArt | undefined>`

- [ ] **Step 1: Failing tests.**
  - **No art.** Without `art`, the result is `undefined`.
  - **Layouts.** With `art`, `layouts.content` is the Title Only layout and `layouts.cover` the Title Slide layout.
  - **Frames.**
    - `frame.content` is the union of Title Only's title box and the master's body box.
    - `frame.cover.title` is the `ctrTitle` box, and `frame.cover.subtitle` is the `subTitle` box.
  - **Content art.** `art.content.elements` holds an image (the logo, with its group transform applied) and a rect (the band, fill = accent 2). There is no EMF image and no placeholder.
  - **Cover art.** `art.cover.background.kind` is `'picture'`.
  - **Template without slides.** `bytes` has no `ppt/slides/`, no notes slides and no section list, and keeps the master, layouts, theme and logo media.
- [ ] **Step 2: Run.** `npx vitest run tests/template-art.test.ts`. Expected: FAIL.
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Run.** Expected: PASS.
- [ ] **Step 5: Commit** "Read a template's layouts, frames and master art".

### Task 2: Frames in the layout

**Files:** `src/presentation/types.ts` (`frame`), `src/presentation/slide-scene.ts`, `src/presentation/render.ts` (`validateTheme` checks frame numbers in 0–1), and `tests/slide-scene.test.ts`.

- [ ] **Step 1: Failing tests.**
  - **Content slides.** With `theme.frame = art.frame` from the fixture, every element of every non-cover fixture slide lies inside `frame.content` (in inches), and no text box intersects an art element box.
  - **Cover and closing.**
    - No rect.
    - The title inside `cover.title` at a size from 40 down to 28 × scale.
    - The subtitle inside `cover.subtitle`.
  - **No frame.** The scene is unchanged (`npx vitest run tests/render-characterization.test.ts` passes).
- [ ] **Step 2: Run** to confirm FAIL.
- [ ] **Step 3: Implement.** Rename today's body to `layoutOnPage`. `layoutSlide` applies the frame: a virtual page plus translation, or the template cover.
- [ ] **Step 4: Run** `npx vitest run`. Expected: PASS, with no snapshot change.
- [ ] **Step 5: Commit** "Lay slides out inside a template's placeholders".

### Task 3: Build inside the template

**Files:** create `src/presentation/template-build.ts`, modify `src/presentation/render.ts` (an `art?` parameter, no slide backgrounds with art), and test in `tests/template-build.test.ts` (which includes `checkPackage(bytes)`).

- [ ] **Step 1: Failing tests.**
  - **Structure.** `renderDeck(fixture deck, context, theme + frame, template size, art)`, with the fixture built with `sample`, passes `checkPackage`.
  - **Template parts.**
    - The template master, layouts, theme and logo media are byte-identical to the template's.
    - The template's sample slide is gone.
    - The main content type is `presentation.main+xml`.
  - **Slides.**
    - There are 12 slides. Slides 1 and 12 use the Title Slide layout, and the others Title Only.
    - No slide has `p:bg`.
    - The chart part has its workbook.
  - **Reopening.** `PptxWorkingCopy` reads the 12 titles and slide 1's notes.
  - **No notes master.** With a template that has no notes master (fixture option), a notes master is added and listed in `notesMasterIdLst`.
- [ ] **Step 2: Run** to confirm FAIL.
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Run** `npx vitest run`. Expected: PASS, with no snapshot change.
- [ ] **Step 5: Commit** "Build exported decks inside the template".

### Task 4: Preview and controls

**Files:**
- `src/components/SlideCanvas.tsx` (`art` prop and `ArtLayer`) and `slide-canvas.css`
- `src/components/DeckGenerator.tsx`
- create `src/presentation/template-store.ts` (IndexedDB `saveTemplate(name, bytes)` and `loadTemplate()`, which resolves `undefined` without IndexedDB)
- `tests/slide-canvas.test.tsx` and `tests/deck-template.test.tsx`

- [ ] **Step 1: Failing tests.**
  - **Canvas.** `SceneCanvas` with `art` draws an `img` with the logo data inside an `aria-hidden` art layer before the slide text, and uses the picture background.
  - **DeckGenerator.**
    - Choosing the art fixture shows the **带入徽标和背景** checkbox, checked.
    - The page-size select is disabled, with `使用模板版式时页面尺寸与模板一致`.
    - After generating, the preview contains the logo image.
    - Unchecking hides the logo and enables the size select.
    - The download passes `art` to `renderDeck` (spy).
- [ ] **Step 2: Run** to confirm FAIL.
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Run** `npx vitest run` and `npx tsc -b`. Expected: PASS.
- [ ] **Step 5: Commit** "Show and include a template's logos and backgrounds".

### Task 5: e2e, docs, verification

- [ ] **Step 1: e2e.**
  - Upload the art fixture, generate, and check the preview shows the logo image and the cover background picture.
  - Reload, click **使用上次的模板：公司模板**, and the logo is back.
  - Download, unzip, and check the slides point to the template's layouts.
- [ ] **Step 2: Manual check.** Open the built fixture deck in LibreOffice, convert it to PDF, and check by eye that the art is visible and nothing overlaps.
- [ ] **Step 3: Docs.** `docs/POWERPOINT.md`, `CHANGELOG.md` (EN and ZH) and `DESIGN.md`.
- [ ] **Step 4: Full verification.** Run `npx tsc -b && npm test && npm run build && npx playwright test --trace off && npm run test:pages && npm run format:check`. Expected: all green.
- [ ] **Step 5: Commit** "Document template art".
