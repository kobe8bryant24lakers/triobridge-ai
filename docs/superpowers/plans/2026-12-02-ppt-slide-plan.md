# PowerPoint Slide Plan Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Add a 页面规划 (slide plan) step to 素材生成. The model proposes one card per slide (takeaway title, layout, data binding, points), the user edits it, and the deck is built exactly from it.

**Architecture:** A pure plan module, `src/presentation/plan.ts`, holds the types, prompts, parsing, validation, the deck-from-plan check and the demo data. A new `SlidePlan` editor component renders the cards. `DeckGenerator` wires planning and building through the existing `runtime.request` / `run` plumbing. The one-step path and all post-generation tools stay untouched.

**Tech Stack:** React 19, TypeScript 7, Vitest 4 + Testing Library, Playwright 1.65, lucide-react.

**Spec:** `docs/superpowers/specs/2026-12-02-ppt-slide-plan-design.md`

## Global Constraints

- Every UI and error string uses `t(zh, en)` with both halves.
- Keep these names exactly: `生成整套 PPT`, `重新生成整套 PPT`, `演示要求`, `生成页数`, and every post-generation tool and export button.
- Requests go through `runtime.request(messages, signal, demoResult, 'presentation-deck')`. Never call `complete` directly.
- Built deck limits come from `parseDeck`: slide title 1–64 characters, deck title 1–100. Plan limits are points 0–4 of at most 100 characters each, and 2–20 slides.
- User-entered plan text is never truncated or rewritten. Problems become build blockers.
- Nothing is sent before an explicit click. Plans live in component state only.

## Review Focus

- A file is deselected after planning, so a slide's bound table or image disappears. The build must be blocked with that slide named, not fail inside the model call. Pinned in Task 1 (`planProblems` binding test).
- A plan reply wrapped in a code fence, or carrying bindings on a text-only slide, should still parse: the fence is stripped and the stray binding dropped. Pinned in Task 1.
- Points with blank lines (typing a new line) must not count toward the 4-point limit or be sent. Pinned in Task 1 (`cleanPlan`) and Task 3.
- The 页数 field changes after planning. The plan is labeled as made from earlier inputs, and building uses the plan's own count. Pinned in Task 4.
- A build failure while an earlier deck exists keeps both the plan and that deck. Pinned in Task 4.

---

### Task 1: Plan model, `src/presentation/plan.ts`

**Files:**
- Create: `src/presentation/plan.ts`
- Modify: `src/presentation/content.ts`. Export `tableSlideFits(table: MaterialTable): boolean`, extracted from the table check in `parseDeck`, and use it there.
- Test: `tests/slide-plan.test.ts`

**Interfaces (produced):**
```ts
export interface PlanSlide { title: string; layout: SlideLayout; points: string[]; tableId?: string; imageId?: string; sources: string[] }
export interface DeckPlan { title: string; slides: PlanSlide[] }
export interface LayoutSupport { chart: MaterialTable[]; table: MaterialTable[]; image: Material[] }
export function chartColumns(table: MaterialTable): { category: number; series: number[] } | undefined
export function layoutSupport(context: MaterialContext): LayoutSupport
export function supportedLayouts(support: LayoutSupport): SlideLayout[]
export function parsePlan(raw: string, context: MaterialContext, count: number): DeckPlan
export function cleanPlan(plan: DeckPlan): DeckPlan
export function planProblems(plan: DeckPlan, context: MaterialContext): { index?: number; text: string }[]
export function applyPlan(deck: DeckContent, plan: DeckPlan): DeckContent
export function demoPlan(count: number): DeckPlan
export function demoDeckFromPlan(plan: DeckPlan, context: MaterialContext): DeckContent
```

- [ ] **Step 1: Write the failing tests in `tests/slide-plan.test.ts`.**
  - Fixtures: `context` with material `m1`, which has a chartable table `t1` (headers `['月份','收入']`, 3 numeric rows); a text-only table `t2` (headers `['团队','里程碑']`); and image material `img`.
  - `layoutSupport finds chartable tables, table-slide tables and images`:
    - `chart` holds `t1` only.
    - `table` holds `t1` and `t2`.
    - `image` holds `img`.
    - `supportedLayouts` includes `'chart'`, `'table'` and `'image'`.
    - For an empty context the list is exactly `['cover','bullets','twoColumn','metrics','process','closing']`.
  - `parsePlan accepts a valid plan, including a code fence`: a 3-slide fenced JSON (cover, chart `t1`, closing) gives `slides[1].tableId === 't1'`.
  - `parsePlan rejects…`. Each case throws:
    - a wrong count (2 slides when 3 are expected)
    - layout `'poster'`
    - a chart bound to `t2`
    - a table slide without `tableId`
    - an image slide without `imageId`
    - a 65-character title
    - 5 points
    - source `'m9'`
  - `parsePlan drops bindings on text-only slides`: a bullets slide carrying `tableId: 't1'` parses with `tableId` undefined.
  - `cleanPlan removes blank points`: `points: ['a', ' ', '']` becomes `['a']`, and titles are unchanged.
  - `planProblems names each blocker`:
    - an empty title on slide 2 gives `{ index: 1, text: contains '第 2 页' }`
    - 5 non-blank points
    - an image slide whose `imageId` is not in the current context gives the slide named
    - a 1-slide plan gives an unindexed count problem
    - a valid plan gives `[]`
  - `applyPlan keeps the plan's titles`: a deck with model titles `'A','B','C'` and plan titles `'甲','乙','丙'` gives deck slide titles `['甲','乙','丙']` and the deck title equal to `plan.title`.
  - `applyPlan names the slide that broke the plan`:
    - a layout mismatch on slide 2 throws an error containing `第 2 页`
    - a count mismatch throws
    - a chart on another table throws
  - `demoDeckFromPlan follows every layout`: for a plan using all 9 layouts with the bindings above, `parseDeck(JSON.stringify(deck), context, 9)` succeeds and `applyPlan` succeeds.

- [ ] **Step 2: Run** `npx vitest run tests/slide-plan.test.ts`. Expect it to FAIL because the module is missing.

- [ ] **Step 3: Implement `plan.ts`** with the signatures above.
  - `chartColumns` returns the first value column `v` and category column `c ≠ v` for which `chartData(table, c, [v], 'column')` does not throw.
  - `parsePlan` uses `json`, `object`, `fields`, `list` and `text` from `validation.ts`. Allowed fields are `title, layout, points, tableId, imageId, sources` on slides and `title, slides` at the top. Every error names the slide (`第 N 页` / `Slide N`).
  - `demoPlan(count)`:
    - slide 1 is `cover`
    - middle slides cycle `bullets, twoColumn, metrics, process`
    - the last slide is `closing`
    - titles are fixed demo copy
    - points are fixed demo copy
  - `demoDeckFromPlan` builds layout content from points: subtitle from the joined points, bullets, two columns split from the points (`待补充` when empty), metrics and steps truncated to their field limits (demo-only text), chart via `chartColumns`, table and image from bindings, and notes `t('固定演示内容。','Fixed demo content.')`.

- [ ] **Step 4: Run** `npx vitest run tests/slide-plan.test.ts tests/presentation.test.ts`. Expect PASS, which also confirms `tableSlideFits` didn't change `parseDeck`.

- [ ] **Step 5: Commit** "Add the slide plan model for PowerPoint deck planning".

### Task 2: Plan prompts

**Files:**
- Modify: `src/presentation/content.ts`. Export `deckSystem(count: number): string`, extracted verbatim from `deckMessages`. `deckMessages` keeps its behavior.
- Modify: `src/presentation/plan.ts`
- Test: `tests/slide-plan.test.ts`

**Interfaces (produced):**
```ts
export function planMessages(context: MaterialContext, brief: string, count: number): ChatMessage[]
export function planDeckMessages(context: MaterialContext, brief: string, plan: DeckPlan): ChatMessage[]
```

- [ ] **Step 1: Add failing tests.**
  - `planMessages asks for takeaway titles and lists supported bindings`:
    - The system message contains `一句话结论` and `layoutSupport`.
    - The request JSON in the user message has `pages: 3` and `layoutSupport.chartTables` equal to `['t1']`.
  - `planDeckMessages sends the confirmed plan`: the request JSON has `plan.slides[1].tableId === 't1'` and `pages === plan.slides.length`. The system message contains `deckSystem(3)` and `规划`.
  - `deckMessages is unchanged`: its system message equals `deckSystem(3)` for the same inputs.
  - English UI (`setUiLanguage('en')`, reset in `afterEach`): the planning system prompt contains `takeaway`.

- [ ] **Step 2: Run** to confirm the new tests FAIL.

- [ ] **Step 3: Implement.**
  - `planMessages` calls `materialMessages(context, PLAN_SYSTEM(count), { brief, pages: count, layoutSupport: { chartTables, tableTables, images } })` with IDs only. The `PLAN_SYSTEM` wording is the spec's planning prompt, in both languages.
  - `planDeckMessages` calls `materialMessages(context, deckSystem(n) + '\n' + PLAN_CLAUSE, { brief, pages: n, plan: cleanPlan(plan) })`. Validate `brief` the same way `deckMessages` does.

- [ ] **Step 4: Run** `npx vitest run tests/slide-plan.test.ts`. Expect PASS.

- [ ] **Step 5: Commit** "Add slide plan prompts".

### Task 3: `SlidePlan` editor component

**Files:**
- Create: `src/components/SlidePlan.tsx`
- Modify: `src/components/deck-generator.css` (card styles that reuse tokens)
- Test: `tests/slide-plan-editor.test.tsx`

**Interfaces (produced):**
```ts
export function SlidePlan(props: {
  plan: DeckPlan; context: MaterialContext; busy: boolean; outdated: boolean; canRestore: boolean;
  onChange: (next: DeckPlan) => void; onBuild: () => void; onReplan: () => void; onRestore: () => void;
  headingRef?: React.Ref<HTMLHeadingElement>;
}): JSX.Element
```
- Accessible names (Chinese):
  - heading `页面规划`
  - inputs `演示稿标题`, `第 N 页结论`, `第 N 页版式`, `第 N 页数据` (chart or table) / `第 N 页图片`, `第 N 页要点（每行一条）`
  - buttons `第 N 页上移`, `第 N 页下移`, `删除第 N 页`, `在第 N 页后添加一页`, `按规划生成整套 PPT`, `重新规划`, `恢复上一版规划`
- Blockers render in `#slide-plan-problems`, which the build button references with `aria-describedby`.

- [ ] **Step 1: Write failing tests in `tests/slide-plan-editor.test.tsx`.** Render with a controlled wrapper that holds the plan in state.
  - `edits titles, points and the deck title`: type into `第 2 页结论` and check that `onChange` received the new title. Points are split per line and blank lines are kept while editing.
  - `offers only supported layouts`: with an empty context, `第 2 页版式` has no `数据图表` option. With the fixture context it has one. Choosing chart auto-binds `t1`, and choosing bullets clears the binding.
  - `moves, removes and adds slides`:
    - After `第 2 页下移`, slide 2's title is on slide 3, and focus is on `第 3 页上移` or `第 3 页下移`.
    - `删除第 1 页` is disabled at 2 slides.
    - `在第 1 页后添加一页` inserts an empty bullets slide.
    - Adding is disabled at 20 slides.
  - `blocks building with reasons`: an empty title disables `按规划生成整套 PPT`, and its description contains `第 2 页`.
  - `shows the outdated label and restore`: `outdated` shows text containing `规划后素材或要求有变化`, `canRestore` shows `恢复上一版规划`, and clicking it calls `onRestore`.

- [ ] **Step 2: Run** to confirm they FAIL.

- [ ] **Step 3: Implement the component.**
  - Use the `planProblems(cleanPlan(plan), context)` problems for blockers.
  - After a move, focus the button with id `slide-plan-${dir}-${newIndex}` via `requestAnimationFrame`.
  - Controls are disabled while `busy`.

- [ ] **Step 4: Run** `npx vitest run tests/slide-plan-editor.test.tsx`. Expect PASS.

- [ ] **Step 5: Commit** "Add the slide plan editor".

### Task 4: Wire planning and building into `DeckGenerator`

**Files:**
- Modify: `src/components/DeckGenerator.tsx`
- Test: `tests/slide-plan-flow.test.tsx`

**Interfaces:**
- Consumes everything from Tasks 1–3.
- Produces a compose button named `规划页面` (primary). The existing `生成整套 PPT` becomes secondary.
- The existing `#deck-generate-blocker` describes both buttons.

- [ ] **Step 1: Write failing tests in `tests/slide-plan-flow.test.tsx`.** Use the runtime pattern from `tests/presentation-draft-flow.test.tsx`. The request mock returns the plan JSON first and the deck JSON second. `run` catches errors into `notify`.
  - `plans, edits and builds exactly from the plan`:
    - Fill `演示要求`, set `生成页数` to 3 and click `规划页面`.
    - `页面规划` has focus.
    - Change `第 2 页结论` to `我的结论` and click `按规划生成整套 PPT`.
    - The second request's user message contains `"plan"`.
    - The preview picker's second option contains `我的结论`.
  - `building uses the plan's slide count after the count field changes`:
    - After planning 3 slides, set `生成页数` to 5.
    - The outdated label shows, and build stays enabled.
    - The deck JSON with 3 slides builds, and the picker has 3 options.
  - `keeps the plan and the earlier deck when a build breaks the plan`:
    - Build once successfully.
    - The next build's mock returns a deck whose slide 2 layout differs.
    - `notify` or the error mentions `第 2 页`.
    - The earlier preview title stays, and the plan cards stay.
  - `plan again and restore`: the second plan replaces the first, and `恢复上一版规划` brings back the first plan's titles.
  - `the one-step path is unchanged`: `生成整套 PPT` with one request builds the deck, and no plan section appears.
  - `after building, the plan sits in a collapsed section`: a `<details>` summary contains `页面规划（3 页）`.

- [ ] **Step 2: Run** to confirm they FAIL.

- [ ] **Step 3: Implement.**
  - State: `plan`, `planStamp`, `previousPlan`.
  - Extract today's post-success block of `generate()` into `acceptDeck(result: DeckContent)` and reuse it for building from the plan.
  - `makePlan()`:
    - Call `run(t('规划页面','Planning slides'), …, true)` with `parsePlan(raw, context, count)`.
    - On replace, set `previousPlan` to the old plan.
    - Store the fingerprint.
    - Focus the plan heading.
    - Notify `t(\`已规划 ${n} 页。检查每页结论、版式和要点，再按规划生成。\`, …)`.
  - `buildFromPlan()` calls `run(…)`, then `planDeckMessages(context, brief, plan)`, then `parseDeck(raw, context, plan.slides.length)`, then `applyPlan`, then `acceptDeck`.
  - Rendering:
    - With no draft, the `SlidePlan` renders after the compose section.
    - With a draft, it renders inside `<details className="slide-plan-details"><summary>{t(\`页面规划（${n} 页）\`, …)}</summary>`.
  - Add help text under the buttons: `t('规划和生成都会发送所选素材。','Planning and building both send the selected sources.')`.

- [ ] **Step 4: Run** `npx vitest run`. Expect all to PASS, including the existing deck suites.

- [ ] **Step 5: Commit** "Plan slides before building the deck".

### Task 5: End-to-end, docs, full verification

**Files:**
- Create: `tests/e2e/slide-plan.spec.ts`
- Modify: `docs/POWERPOINT.md` (a short 页面规划 section), `CHANGELOG.md` (`Unreleased`, EN and 简体中文)

- [ ] **Step 1: Write the e2e test.**
  - Demo at 1280×900, on `?demo-host=powerpoint`.
  - Fill `演示要求` and click `规划页面`.
  - Change `第 2 页结论` to `我们用三步把复盘落到行动`.
  - Click `按规划生成整套 PPT`.
  - The `预览页面` combobox has an option containing that title.
  - Repeat at 320×720 and check `scrollWidth <= innerWidth`.
- [ ] **Step 2: Run** `npx playwright test tests/e2e/slide-plan.spec.ts --trace off`. Expect PASS on Chromium and WebKit.
- [ ] **Step 3: Update docs and the changelog.** They must not claim that decks are better.
- [ ] **Step 4: Full verification.** Run `npx tsc -b && npm test && npm run build && npx playwright test --trace off && npm run test:pages && npm run format:check`. Expect everything to be green. Record the counts.
- [ ] **Step 5: Commit** "Document the slide plan and cover it end to end".
