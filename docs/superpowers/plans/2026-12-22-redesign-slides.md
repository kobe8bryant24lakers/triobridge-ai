# Redesign a Crowded Slide Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Make a crowded slide again with cards, native charts and the deck's layouts, in the presentation's own look, right after the original.

**Architecture:** The selected slides are read as for a slide change, sent once with the positions of their text boxes, and the reply is read as a small deck. The deck card draws it, takes replies and inserts it after the original. A new pure module holds what is sent, read back and checked; another works out the look. The dashboard is one more layout in the shared scene.

**Tech Stack:** TypeScript, React 19, Vitest, Testing Library, Playwright, JXA and C# helpers.

**Spec:** `docs/superpowers/specs/2026-12-22-redesign-slides-design.md`

## Global Constraints

- The original slide is never changed or deleted. Every write is an insert.
- Nothing is read before Send, and nothing is written without a click.
- What is sent for a deck, a chart and a slide change stays as it is, byte for byte.
- The figure check runs on this computer and never blocks.
- `details` is optional everywhere: when it is missing or fails, the redesign goes on and names what it couldn't read.
- Every string through `t(zh, en)`. AA contrast, 320px, keyboard, both themes. Colours only from tokens.
- No new dependency. `es2020`, no `:has()`, no lookbehind. No Prettier on `docs/*.md`, `DESIGN.md`, `CHANGELOG.md` or `offline/`.
- Commit messages and docs name no model identifier.

## Review Focus

1. **Words that name another job** (重做一份 PPT, 重做图表, 重做这页的标题, "redo the chart"): not a redesign. → Task 1.
2. **A figure dropped, or moved to the notes, when a slide is condensed**: named on the card. → Task 4, 5.
3. **The original deleted, or the deck switched, before the insert**: nothing is written, and the card says what to do. → Task 5.
4. **A slide in light text on a dark master**: the new slide isn't dark text on dark, nor white on white. → Task 3.
5. **A reply with more slides than asked, or a cover**: read or refused with a retry, never a broken card. → Task 4.
6. **A table PowerPoint won't hand over**: named as not carried over; nothing else stops. → Task 6, 7.

---

### Task 1: The words that ask for it

**Files:** `src/core/intent.ts`; test `tests/intent.test.ts`.

**Produces:**
- `choosePowerPointTask` returns `{ taskId: 'redesign', reason: 'redesign' }`.
- `slideNumbers(text: string): number[]`: the slides the words name, in order, without repeats; ranges and lists in both languages.
- `redesignCount(text: string): number | undefined`: how many slides to make of it.

- [ ] Tests first:
  - redesign: `重做这一页`, `把这页重做一下`, `重做第 4 页`, `重新设计选中的页`, `这页帮我重新排版`, `重做幻灯片`, `把这页拆成两页`, `这一页分成 3 页`, `这页换个版式`, `把这页做成数据看板`, `改成仪表盘`, `redesign this slide`, `Redo slide 4`, `rebuild the selected slides`, `split this slide into two`, `turn this slide into a dashboard`, and each with files attached.
  - not a redesign: `重做一份 PPT` and `重做一份 8 页的季度汇报` are `deck`; `重做图表`, `重做这页的图表`, `redo the chart on this slide` are `chart`; `重做这页的标题`, `把标题重新设计一下`, `美化这一页`, `redo the title of this slide` are `slides`; `怎么拆分预算？` is `ask`.
  - `slideNumbers`: `重做第 4 页` 4; `第3、5页` 3, 5; `第 2–4 页` and `第二到第四页` 2, 3, 4; `slides 2-4 and 6` 2, 3, 4, 6; `重做这一页`, `拆成 3 页`, `split into 3 slides` none.
  - `redesignCount`: `拆成两页` 2; `分成 3 页` 3; `重做成一页` 1; `split this slide into two slides` 2; `as one slide` 1; `重做第 4 页`, `重做这一页` undefined; `拆成 30 页` 10 at most.
- [ ] Run, fail, implement, run, commit.

### Task 2: The dashboard layout

**Files:** `src/presentation/types.ts`, `content.ts`, `plan.ts`, `slide-scene.ts`, `src/components/LayoutDrawing.tsx`, `SlideRefinement.tsx`, `DeckGenerator.tsx` (field limits); tests `tests/slide-types.test.ts`, `tests/slide-plan.test.ts`.

**Produces:**
- `SlideLayout` gains `'dashboard'`; `LAYOUT_LABELS.dashboard` 数据看板 / Dashboard.
- `fieldLimits(layout)` gains `metricDetail` (80, on a dashboard 40), and for `dashboard` 3 bullets of 60 characters and 30 em.
- `parseDeck` reads `metrics` (0–4), `chart` and `bullets` (0–3); refuses one without a chart, or without both metrics and bullets.
- A deck's prompts and a plan's choices don't mention it. A plan that answers with it is refused as an unknown layout is.

- [ ] Tests first: parsing, limits, the prompt pins still hold; the scene keeps every box inside the page and clear of the others at 16:9, 4:3 and a custom size, with one- and two-line titles, with cards only, takeaways only and both, in the three styles; no text under 14 design points; the export opens in the working copy with one native chart.
- [ ] Run, fail, implement, look at it drawn, run, commit.

### Task 3: The look of the slides it joins

**Files:** create `src/presentation/slide-look.ts`; modify `types.ts` (`PresentationTheme.footer`), `slide-scene.ts`, `render.ts`; test `tests/slide-look.test.ts`, `tests/slide-scene.test.ts`.

**Produces:**
- `interface ThemeColors { accents: string[]; light: string; dark: string }` in `types.ts`.
- `slideLook(slides: SlideState[], base: PresentationTheme, colors?: ThemeColors): PresentationTheme`.
- `isSlideFooter(shape: ShapeState, size: PageSize | null): boolean`; `slideFooter(slide, size): string | undefined`: a footer's own words, not a number, a date or TrioBridge's own line.
- `PresentationTheme.footer?: string`: with it, slides show these words and the sources they cite, and no page number; the notes leave out the line on sources when there are none.

- [ ] Tests first: fonts by how much text uses them, theme font references (`+mn-lt`) ignored, mixed fonts (`null`) ignored; the background from a solid fill, a gradient's first colour, the theme's light or dark by the ink, else white or near-black; the accent order in the spec, with TrioBridge's own slides; every pair readable (4.5:1); the footer kept, a page number and 请核对内容与数据 not.
- [ ] Run, fail, implement, run, commit.

### Task 4: What is sent, read back and checked

**Files:** create `src/presentation/redesign.ts`; modify `content.ts` (`deckSystem(count, most?)`), `text-data.ts` (export `plainTable`); test `tests/redesign.test.ts`.

**Produces:**
- `interface SlideDetails { tables: { slideId: string; shapeId: string; rows: string[][] }[]; colors?: ThemeColors }` in `types.ts`.
- `REDESIGN_LIMITS = { slides: 5, perSlide: 3, pages: 10 }`.
- `interface Redesign { source: Material; slides: OldSlide[]; after: { id: string; index: number }; numbers: number[]; left: LeftBehind; theme: PresentationTheme; size?: PageSize; count?: number; most: number }`.
- `redesignOf(snapshot, words, base, details?): Redesign`; `source` has id `slides`, the words for the check as `text`, and the tables.
- `redesignMessages(context, brief, redesign, said?)`, `parseRedesign(raw, context, redesign, said?): ParsedDeck`.
- `redesignCheck(deck, context, redesign, ...said): { kept: number; notes: string[]; missing: string[]; added: string[] }`.
- `leftNote(left): string | undefined`; `demoRedesign(): string`.

- [ ] Tests first: reading order by rows; footers left out; geometry rounded; a table's first row as headers, `10 万元` as 10 with the unit in the header; the count named, else `1–3 页`; the rule for figures in text is there only with figures; the slides' words are sent once; a cover becomes a statement and an agenda bullets; `slides` is never cited; four slides when three is the most are refused; the check tells kept, in the notes, missing and new apart, and counts a chart's cells; each host's names for a picture, a chart, a table, a group; the demo's reply parses.
- [ ] Run, fail, implement, run, commit.

### Task 5: The card

**Files:** `src/components/DeckGenerator.tsx`, `DeckReview.tsx`, create `src/components/RedesignNotes.tsx`; test `tests/redesign-card.test.tsx`.

**Consumes:** Tasks 3 and 4. **Produces:** `entry: { brief; count; redesign?: Redesign }`; `CardStatus.title` 重做的页 / Redesigned slides.

- [ ] Tests first: it asks once and shows slides, no plan; 沿用原页 look in the theme passed to the export; the notes; the footer's note, main button and menu; the insert goes after the original by its id, whatever is selected; the original gone: nothing written, and the message; a reply with 拆成两页 gives two; a failed run retries; 改回原页的样式; no source finding in 检查; the deck card is as before.
- [ ] Run, fail, implement, run, commit.

### Task 6: The pane

**Files:** `src/components/assistant/powerpoint/actions.ts`, `read.ts`, `PptCard.tsx`, `result-meta.ts`, `Assistant.tsx`, `src/core/conversation.ts`; tests `tests/assistant-powerpoint-redesign.test.tsx`, `tests/ppt-read.test.ts`, `tests/task-names.test.tsx`.

**Produces:** `cardTask('redesign')`; `readRedesign(access, words, base): Promise<{ redesign: Redesign; label: () => string }>`.

- [ ] Tests first: the action, its place and words; Auto; the message's label for selected and named slides; a slide that doesn't exist, six slides, a slide without words: said on the message with 重试, the model not asked; files and pasted text go along; the pane's deck design is untouched; the chip on a slide-change card for up to five selected slides, before and after it is applied, sends the same words.
- [ ] Run, fail, implement, run, commit.

### Task 7: Tables and theme colours in each host

**Files:** `src/office/presentation.ts`, `src/offline/office.ts`, `offline/app/office-session.mjs`, `offline/mac/office-mac.js`, `offline/windows/Office.cs`, `TaskPane.cs`; tests `tests/presentation-office.test.ts`, `tests/native-presentation.test.ts`, `tests/native-office-session.test.mjs`, `tests/native-powerpoint-mac.test.mjs`, `tests/native-office-windows.cs`.

**Produces:** `PresentationAccess.details?: (snapshot) => Promise<SlideDetails>`; the operation `presentationDetails` with `{ guard, ids }`.

- [ ] Tests first, each host with stand-ins: cells and colours; no table; an older PowerPoint gives none; a table that fails is left out and the rest kept; another presentation in front is refused; the read never changes anything.
- [ ] Run, fail, implement, run, commit.

### Task 8: In the browser, and in words

**Files:** create `tests/e2e/redesign.spec.ts`; `docs/POWERPOINT.md`, `README*.md`, `docs/TESTING.md`, `DESIGN.md`, `CHANGELOG.md`, `PRODUCT.md`, both guides, `docs/index.html` and `zh-CN.html` if they list actions.

- [ ] Browser tests: from the words to the insert in both languages; 320px, both themes, contrast; the keyboard alone; a two-slide result with a chart; the chip.
- [ ] Look at the card in the pane and on the desktop, and at the exported file, before writing about it.
- [ ] Documents and guides on the new names, `npm run check`, the browser suites, the pages suite, the offline build. Commit, push, open the pull request on `docs/porcelain-guides`.
