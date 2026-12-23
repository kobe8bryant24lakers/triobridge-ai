# Charts and Tables from Text Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Make a chart or a table in PowerPoint from the figures in plain text: the request, pasted text, a document, or the selected slide, on a card of its own and inside a deck.

**Architecture:** The model arranges the text into a table, and that table goes through the code that already draws, checks and inserts a supplied one. One module, `src/presentation/text-data.ts`, holds the prompt, the parser and the check of the figures against the text. The chart card and the deck both use it.

**Tech Stack:** TypeScript, React 19, Vitest, Testing Library, Playwright.

**Spec:** `docs/superpowers/specs/2026-12-22-charts-from-text-design.md`

## Global Constraints

- A supplied table comes first, and its numbers are never written by the model. What a supplied table sends to the model changes only by `table` joining the list of types.
- A deck whose texts hold no figures is planned and built with today's prompts, byte for byte.
- Nothing is read before Send. The selected slides are read only when there is no table and no figures in the request, the pasted text or the files.
- The figure check runs on this computer and never blocks.
- Every string through `t(zh, en)`. AA contrast, 320px, keyboard, both themes. Colours only from tokens.
- No new dependency. `es2020`, no `:has()`, no lookbehind.
- Commit messages and docs name no model identifier.

## Review Focus

1. **Text with numbers that are not data** ("做一份 5 页的 PPT", "第 3 页", "2026 年"): not taken for figures. → Task 1.
2. **Two equal values** ("Q1 10, Q2 10"): still two figures. → Task 1.
3. **A converted or added-up number from the model**: listed as not in the text. → Task 1, 2.
4. **The slide a chart came from is deleted before the insert**: the chart goes to the end and the footer says so. → Task 2.
5. **A reply after the data was changed by hand**: works on the data as it stands. → Task 2.
6. **A plan reply that leaves `tables` out**: the slides keep the data they had. → Task 3.

---

### Task 1: Tables out of text

**Files:**
- Create: `src/presentation/text-data.ts`
- Modify: `src/core/figures.ts`, `src/presentation/charts.ts`
- Test: `tests/text-data.test.ts`, `tests/figures.test.ts`

**Interfaces:**
- Produces, in `figures.ts`: `countFigures(text: string): number`, every figure, repeats included.
- Produces, in `charts.ts`: `type ChartForm = ChartKind | 'table'`; `FORM_LABELS: Record<ChartForm, string>` (表格 / Table for `table`); `tableText(table: MaterialTable): string`, tab-separated, read back unchanged by `tableFromText`.
- Produces, in `text-data.ts`:
  - `hasFigures(text: string): boolean`: at least two, page references, counts of slides, years and dates aside;
  - `TEXT_DATA = 'text-data'`; `withTextTables(context, tables: MaterialTable[] | undefined): MaterialContext` adds a material named 文字中的数据 / Figures in the text, replacing an earlier one's tables of the same id;
  - `sourceText(context: MaterialContext, ...said: string[]): string`: the words and the text of every source except `TEXT_DATA`;
  - `parseTextTable(value, id, label): MaterialTable`; `parseTextTables(value, taken: MaterialTable[]): { tables: MaterialTable[]; ids: Map<string, string> }`, up to 4;
  - `strayFigures(table: MaterialTable, text: string): string[]`: the figures after the first column that the text doesn't hold;
  - `textChartMessages(context, words): ChatMessage[]`; `interface TextChart { form: ChartForm; title: string; reason: string; unit: string; table: MaterialTable }`; `parseTextChart(raw: string): TextChart`;
  - `textTablesRule(): string`, for a plan or a deck.

- [ ] **Step 1: Write the failing tests** in `tests/text-data.test.ts`:
  - `hasFigures`: true for `把 Q1–Q3 营收 10、12、15 万元做成柱形图`, `Q1 10, Q2 10`, `Revenue was 10 in Q1 and 12 in Q2`; false for `把第 3 页和第 5 页做成 2 个图`, `做一份 5 页的 PPT`, `2025 年和 2026 年的对比`, `12 月 22 日开会`, `make 3 slides about slide 4`, `一条数据`.
  - `tableText` then `tableFromText` gives the same headers and rows as text, for cells with a tab, a quote and a line break too.
  - `parseTextChart`: takes `{"type":"column","title":"前三季度营收","reason":"比较","unit":"万元","headers":["季度","营收"],"rows":[["Q1",10],["Q2",12],["Q3",15]]}`; a cell `"12 万元"` becomes 12 when the unit is 万元 and is refused when it is another unit; rows of the wrong length, 31 rows, 8 columns, an empty category and an unknown field are refused; `{"none":"只有一个数字"}` throws a message that contains that text and says what to do; `type: "table"` takes text cells.
  - `strayFigures`: `[]` for 10, 12, 15 in `Q1 10 万、Q2 12 万、Q3 15 万`; `['0.8']` for a converted 8000 万; ignores the first column; `1,200` matches 1200 and `96%` matches 96.
  - `parseTextTables`: keeps `text-1`; renames `t1` to a free `text-N` and maps it; refuses a fifth.
  - `withTextTables`: the new material's tables show up in `allTables`; the given context isn't changed; `undefined` returns the same context.
  - `textChartMessages`: the words go as `instruction`, the texts as materials; both languages forbid conversion.
- [ ] **Step 2:** `npx vitest run tests/text-data.test.ts tests/figures.test.ts`. Expected: FAIL, the module does not exist.
- [ ] **Step 3:** Implement. A string cell in a value column is a number when it is one once the table's own unit is taken off its end; `chartData` judges the rest.
- [ ] **Step 4:** Run again. Expected: PASS. `npx tsc -b`. Expected: no output.
- [ ] **Step 5: Commit** "Read a table out of plain text, and check its figures against it".

### Task 2: A chart card from text

**Files:**
- Modify: `src/components/assistant/powerpoint/read.ts`, `src/components/assistant/Assistant.tsx`, `src/components/DataChart.tsx`, `src/core/intent.ts`, `src/components/assistant/powerpoint/actions.ts`, `src/i18n-errors.ts`, the chart card's styles
- Test: `tests/assistant-powerpoint-chart.test.tsx`, `tests/intent.test.ts`, `tests/ppt-cards.test.tsx`

**Interfaces:**
- Consumes: everything Task 1 produces.
- Produces, in `read.ts`: `interface TextSource { context: MaterialContext; name: () => string; slide?: { id: string; index: number } }`; `ChartSource` gains `text?: TextSource`, and its `label` becomes optional (figures typed in the request were not read from anywhere); `chartSource(pasted, files)` as before but `undefined` for text that isn't a table; `writtenSource(words, pasted, files): ChartSource | undefined`; `slideSource(snapshot): ChartSource | undefined`.
- Produces, in `DataChart`: `entry.text?: TextSource`.

- [ ] **Step 1: Write the failing tests**, in the assistant's chart tests:
  - `makes a chart from figures in the request`: say `把 Q1–Q3 营收 10、12、15 万元做成柱形图`; the message has no "read" line; the model gets the words; the card shows 前三季度营收 with 柱形图, `数据从你的要求中整理，3 个数字都能在原文中找到。`, and the rows open; the inserted deck has that table and `unit: '万元'`.
  - `reads the selected slide when the request has no figures`: say `把这一页的数据做成图表`; the message says 选中的第 1 页; the slide's text is what is sent; the button inserts after that slide and the footer says 已在第 1 页后插入图表.
  - `puts the chart at the end when its slide is gone`.
  - `takes figures from pasted prose`, and `from a document without a table`.
  - `lists figures the text doesn't have`: a reply of 0.8 shows `请核对：0.8 没有在原文中找到。` and the insert button still works.
  - `says what to do when there is nothing to chart`: no slide selected and no figures, the message reads the new `NO_CHART_DATA`, and the model isn't asked.
  - `changes the data by reply` ("再加上 Q4 18"), and `follows data corrected by hand`, then a reply to that sends the corrected rows.
  - `makes a table instead`: `type: "table"` inserts a slide with `layout: 'table'`.
  - A supplied table: today's tests, unchanged but for the message when pasted text isn't a table.
  - `chooseTask`: `把 Q1 10、Q2 12 画成图`, `把这些做成表格`, `make a table of the three plans` choose `chart`; `把表格的字放大` and `这页做得更紧凑` stay `slides`; `做一份带图表的 5 页 PPT` stays `deck`.
- [ ] **Step 2:** Run them. Expected: FAIL.
- [ ] **Step 3:** Implement. Text goes model → `parseTextChart` → `tableText` → the card's own pasted table, so the settings, preview, fingerprint and insert below it are the same for both. A reply no longer stops when the data was changed by hand: it sends the data as it stands.
- [ ] **Step 4:** Run them, then `npx vitest run`. Expected: PASS.
- [ ] **Step 5:** Look at the card at 320 and 360px, both languages and themes: from the request, from a slide, with a stray figure, as a table, while editing.
- [ ] **Step 6: Commit** "Make a chart or a table from figures in plain text".

### Task 3: Figures from text in a deck

**Files:**
- Modify: `src/presentation/plan.ts`, `src/presentation/content.ts`, `src/presentation/types.ts` (`DeckContent.tables?`), `src/components/DeckGenerator.tsx`, `src/components/SlidePlan.tsx`
- Test: `tests/slide-plan.test.ts`, `tests/presentation.test.ts`, `tests/slide-plan-editor.test.tsx`, `tests/assistant-powerpoint-deck.test.tsx`

**Interfaces:**
- Consumes: `hasFigures`, `textTablesRule`, `parseTextTables`, `withTextTables`, `sourceText`, `strayFigures`.
- Produces: `DeckPlan.tables?: MaterialTable[]`; `planContext(plan: DeckPlan, context: MaterialContext): MaterialContext`; `planMessages(context, brief, count, said?)`, `deckMessages(context, brief, count, said?)`, where `said` is a reply's words; `SlidePlan` prop `text: string`, what the figures are checked against.

- [ ] **Step 1: Write the failing tests**:
  - `planMessages` for a brief without figures is today's message, byte for byte (a snapshot of the hash); with figures the system prompt ends in `textTablesRule()`.
  - `parsePlan` takes `tables` and a chart slide on one of them, keeps only the tables a slide uses, and maps their ids; a chart on an unknown table is still refused; a plan parsed against `planContext(previous, context)` keeps the earlier table when the reply leaves `tables` out.
  - `planDeckMessages` sends the plan's tables as a source, not twice.
  - `parseDeck` does the same for one-step decks and replies.
  - The plan's row shows the rows and names a stray figure; the note reads 数据图表 · 文字中的数据 · 前三季度营收.
  - End to end: a request with figures, a plan with a chart on them, 按规划生成, and the deck's chart slide has 10, 12, 15.
- [ ] **Step 2:** Run them. Expected: FAIL.
- [ ] **Step 3:** Implement. `planProblems`, the build and the rows take `planContext`; the stamp that marks a plan out of date keeps the files alone.
- [ ] **Step 4:** Run them, then `npx vitest run`. Expected: PASS.
- [ ] **Step 5:** Look at the plan's row and the deck's chart slide at 360 and 1280px.
- [ ] **Step 6: Commit** "Let a deck chart the figures in its request and sources".

### Task 4: One point, one bullet

**Files:**
- Modify: `src/presentation/content.ts`, `src/presentation/slide-scene.ts`
- Test: `tests/presentation.test.ts`, `tests/render-lists.test.ts`

- [ ] **Step 1: Write the failing test** `keeps a point that spans two lines as one bullet`: a deck reply with `"线上订单增长 35%\n主要来自会员复购"` gives one bullet, `线上订单增长 35%，主要来自会员复购`, in the preview and the file; `"Revenue rose 20%\ndriven by online orders"` gives `Revenue rose 20% driven by online orders`; `"Two causes:\n- price\n- volume"` gives `Two causes: price; volume`. Columns the same.
- [ ] **Step 2:** Run it. Expected: FAIL, two bullets.
- [ ] **Step 3:** Implement `onePoint(value: string): string` in `content.ts`, used where a deck's points are parsed. The slide editor's own rule, one line is one bullet, stays.
- [ ] **Step 4:** Run `npx vitest run`. Expected: PASS.
- [ ] **Step 5: Commit** "Keep a point that spans two lines as one bullet".

### Task 5: Docs, checks and the pull request

**Files:**
- Modify: `CHANGELOG.md`, `DESIGN.md`, `docs/POWERPOINT.md`, `src/components/GuidePage.tsx`, `src/core/conversation.ts`
- Test: whatever those files' tests pin; `tests/e2e/presentation-workflows.spec.ts` gets a chart from the request and one from a slide

- [ ] **Step 1:** Update the docs and the in-app guide, in both languages.
- [ ] **Step 2:** `npm run format:check`, `npm run check`, `npx playwright test --trace off`, `npm run test:pages`, `npx vite build --config offline/vite.config.mjs`. Expected: PASS.
- [ ] **Step 3:** Sweep the new states from 300 to 1280px.
- [ ] **Step 4:** Self-review against the spec's acceptance list and this plan's Review Focus.
- [ ] **Step 5: Commit**, scan for private details, push, and open the pull request on `feat/porcelain-states`.
