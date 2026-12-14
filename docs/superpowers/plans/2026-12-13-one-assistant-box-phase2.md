# One Assistant Box, Phase 2 (PowerPoint) Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** PowerPoint opens on the same box as Word and Excel. Its four modes and the header's PPT 工作模式 menu go. Decks, slide changes and charts arrive as cards in the thread, and today's tools live under 更多工具.

**Architecture:**
- `Assistant` serves all three apps.
- PowerPoint adds three card run kinds, `deck`, `slides` and `chart`. Each card wraps today's component: `DeckGenerator`, `PresentationEdit` or `DataChart`.
- Each component gets a `variant: 'card'` mode. In that mode it mounts fresh for each run (keyed by run id), seeds its inputs from an `entry` prop, starts from a mount effect, takes replies through a `handle` ref, and hides its own form.
- The `'page'` variant (the default) stays exactly as today and serves 更多工具.
- The text actions (`outline`, `rewrite`, `organize`) use phase 1's text path.
- PowerPoint glue lives in `src/components/assistant/powerpoint/`.

**Tech Stack:** TypeScript 7, React 19, Vite 8, Vitest 4 with Testing Library, Playwright 1.65 (Chromium and WebKit), Office.js.

**Spec:** `docs/superpowers/specs/2026-12-13-one-assistant-box-design.md` (section "Phase 2: PowerPoint")

## Global Constraints

- **Branch:** `feat/one-box-powerpoint`, based on `origin/main` (8a6abe1).
- **Language:**
  - every UI string goes through `t('中文', 'English')`;
  - Chinese is the default;
  - bridge error strings stay Chinese and are translated by `uiMessage()`.
- **Widths:** pane 320–480px with no horizontal scrolling at 320/360px; desktop window from 960px; the thread column is at most 760px.
- **Build target:** `es2020`, `safari15`. No new runtime dependencies. No regex lookbehind (`(?<=`, `(?<!`), `Array.prototype.at`, `Object.hasOwn` or `structuredClone`: Safari 15 lacks them.
- **Unchanged code:**
  - the prompts and parsers: `TASKS.powerpoint` instructions; `deckMessages`, `planMessages`, `planDeckMessages`, `parseDeck`, `parsePlan`, `applyPlan`, `editMessages`, `parseEdit` and `validateEdit`; the chart recommendation's system prompt;
  - `renderDeck` and the PPTX builder;
  - `PresentationAccess` and every Office write.
  - The one allowed addition is the chart card's first request, which carries the person's words (Task 2).
- **Page variant unchanged.** With `variant` omitted, `DeckGenerator`, `PresentationEdit` and `DataChart` render and behave as today, confirmations included. Their existing tests pass untouched, except tests of pages that Task 7 removes.
- **Reads and writes:**
  - nothing reads the presentation before Send;
  - the sent message shows what was read;
  - in cards, only an Apply that changes the deck's structure asks first (P2-2). Structure changes are `slideOrder` and the `insert` and `split` actions; `EditProposal` has no delete.
- **Pane-level state** (survives new runs, 放弃 and More tools): the deck design (theme, ratio, template, template art, include art), reference files, Pro, and the working copy.
- **Packaged-app check:** the work page keeps `<h1 id="page-title-work" class="sr-only">` named `PowerPoint 工作台` / `PowerPoint Workspace`. `tests/installer-ui-check.test.tsx` must pass.
- **Commits:** end every commit message with the Co-Authored-By trailer the session's attribution gives. No model identifiers in commits, docs or code.
- **Per-task gate:**
  - `npm test`, plus the Playwright specs the task names (run with `--trace off --project=chromium`);
  - the full Playwright run, both browsers, before the PR.

## Review Focus

- **Stale inputs on start.**
  - A deck built from a plan opens with its main insert button enabled and no "已变化" bar.
  - A slide change that read the whole deck opens with 应用 enabled.
  - Tests (Task 2): `builds from the plan with insert enabled and no outdated warning`, `a proposal from a whole-deck read can be applied`.
- **Edits misrouted to `deck`.**
  - These route to `slides`: "make all slides shorter", "make the slides consistent", "这页幻灯片做得更紧凑", "把所有幻灯片的字体统一".
  - Test (Task 1): `routes slide edits that mention slides to slides`.
- **Count versus scope.**
  - "第 3 页改短一点" keeps the default count of 8 and reads the whole deck.
  - "做 10 页" sets the count to 10.
  - Tests (Task 1): `reads the page count`, `reads the scope`.
- **Design across runs.**
  - A style chosen on one deck is still set on the next deck request, and after 放弃.
  - Test (Task 4): `keeps the deck design across requests and after discarding`.
- **Concurrency with More tools.**
  - While a box request runs, 更多工具… is disabled.
  - While a More tools operation runs, its ← back is disabled. There is never a second model call in flight.
  - Test (Task 3): `disables More tools while a request runs, and back while a tool runs`.

---

### Task 1: Auto for PowerPoint

**Files:**
- Modify: `src/core/intent.ts`
- Test: `tests/intent.test.ts`; `tests/safari-syntax.test.ts` (new)

**Interfaces:**
- Produces:
  - `chooseTask(host: 'word' | 'excel' | 'powerpoint', text: string, context: ReadContext): TaskChoice`. PowerPoint task ids: `'deck' | 'slides' | 'chart' | 'outline' | 'rewrite' | 'organize'`. Reasons: `'deck' | 'chart' | 'outline' | 'organize' | 'rewrite' | 'files' | 'default'`.
  - `slideCount(text: string): number`: the requested page count, clamped to 2–20, default 8.
  - `slideScope(text: string): 'selected' | 'all'`.

**Rules for PowerPoint (first match wins):**

0. **Outline nouns:** 大纲, 提纲, "outline" → `outline`. This rule comes before deck. The outline action is named 演示大纲, so under the spec's order its own name would route to deck. Ledger it as a ruling.
1. **Deck: creation phrasing only.**
   - Chinese: 做, 生成, 制作, 创建, 新建 or 准备, followed within 20 characters by PPT, 演示, 幻灯片, 汇报 or 课件. The verb must also be followed by a measure (一份, 一套, 一个, 一版, 个, 份, 套, a page count) or be directly before the noun.
   - English:
     - make, create, build, generate, draft or prepare, with optional "me" or "us", then a, an, one, another, a number or "N-slide", then within 40 characters deck, presentation, slides or slideshow;
     - or create, build, generate, draft or prepare, then "slides" or "a deck" and then about, for, on or from.
2. **Chart:** 图表, 柱状图, 条形图, 折线图, 饼图, 圆环图, chart, graph, plot.
3. **Agenda:** agenda, 议程 → `outline`. This comes after deck, so "make a deck with an agenda slide" stays a deck.
4. **Organize:** 整理成要点, 归纳, 要点, bullet points, organize, organise.
5. **Rewrite:** 改写, 润色, 文案, rewrite, polish. Only when no slide word appears (页, 幻灯片, slide, slides, deck).
6. **Files attached:** deck.
7. **Anything else:** slides.

**Page count:**
- Before 页 or 张: digits, or 二 to 二十 as numerals (两, 十, 十二, 二十).
- Before "slides": digits or the words two to twenty ("10 slides", "a 10-slide deck").
- A number after 第 is scope, not a count. So is a number after "slide" or "slides" ("slide 3", "slides 2–4"). Match 第 with an optional capture group and skip those matches: no lookbehind.

**Scope:**
- `all` for:
  - 整份, 整套, 全部, 所有页, 所有幻灯片, 每一页, 每页;
  - "whole deck", "entire deck", "all slides", "every slide";
  - 第 + a number + 页;
  - "slide N" or "slides N–M".
- Otherwise `selected`.

- [ ] **Step 1: Write the failing tests** in `tests/intent.test.ts`, under `describe('PowerPoint')`.
  - `routes deck requests to deck`:
    - 做一份季度经营汇报 PPT，10 页
    - 帮我做一套产品发布会演示
    - 生成 8 页幻灯片介绍新产品
    - 制作一个培训课件
    - make a 10-slide deck about Q3 results
    - Create a presentation for the board
    - build slides about our roadmap
    - make me a deck on hiring
  - `routes slide edits that mention slides to slides`:
    - make all slides shorter
    - make the slides consistent
    - 这页幻灯片做得更紧凑
    - 把所有幻灯片的字体统一
    - make slide 3 shorter
    - 更简洁
    - 背景换成深蓝
  - `routes charts, outlines, key points and text rewrites`:
    - 用柱状图展示各区域销售额 → `chart`
    - 生成一份项目复盘的演示大纲, 写一个提纲, "Outline a talk on onboarding" and "write an agenda for Monday" → `outline`
    - "make a deck with an agenda slide" → `deck`
    - 整理成要点 → `organize`
    - 润色这段文案 → `rewrite`
    - 润色第 2 页的文字 → `slides`
  - `routes to deck when files are attached`: 季度经营汇报 with `files: true` → `deck`, reason `'files'`.
  - `reads the page count`:
    - 做 10 页 → 10
    - 十二页 → 12
    - 两页 → 2
    - 二十页 → 20
    - a 10-slide deck → 10
    - five slides → 5
    - 第 3 页改短一点 → 8
    - make slides 2–4 shorter → 8
    - 30 页 → 20
    - 1 页 → 2
    - no number → 8
  - `reads the scope`:
    - 整份统一字体, every slide, 第 3 页改短一点, slides 2–4 → `all`
    - 更简洁, this slide → `selected`
  - Also in `tests/safari-syntax.test.ts`, `src code avoids syntax Safari 15 lacks`: read every `src/**/*.ts(x)` file and expect no match for `/\(\?<[=!]/`, `/\.at\(-?\d/`, `/Object\.hasOwn\(/` or `/structuredClone\(/`.
- [ ] **Step 2: Run the tests and watch them fail.**
  Run: `npx vitest run tests/intent.test.ts tests/safari-syntax.test.ts`
  Expected: the PowerPoint tests FAIL (no `slideCount` export, and the wrong task for 'powerpoint'). The syntax test PASSES; it is a guard.
- [ ] **Step 3: Implement** the rules, `slideCount` and `slideScope` in `src/core/intent.ts`. Widen `chooseTask`'s host type. Word and Excel behaviour is unchanged.
- [ ] **Step 4: Run the tests and watch them pass.**
  Run: `npx vitest run tests/intent.test.ts tests/safari-syntax.test.ts && npm run typecheck`
  Expected: PASS.
- [ ] **Step 5: Commit**: "Route PowerPoint requests in Auto and read page counts and scope".

### Task 2: Card variants of the deck, slide-change and chart components

**Files:**
- Modify:
  - `src/components/DeckGenerator.tsx`
  - `src/components/PresentationEdit.tsx`
  - `src/components/DataChart.tsx`
  - `src/components/presentation-runtime.ts` (shared card types)
- Test: `tests/ppt-cards.test.tsx` (new)

**Interfaces:**
- Produces, in `presentation-runtime.ts`:
  - `export type Variant = 'page' | 'card';`
  - `export interface CardHandle { reply(words: string): Promise<void>; }`
  - `export interface CardStatus { ready: boolean; written: boolean; title: string; count?: string; text: string; }`
    - `ready`: a plan, deck, proposal or chart is shown and can take a reply.
    - `text`: plain text for the frozen summary's Show and Copy.
- Produces, in `DeckGenerator.tsx`:
  - `export interface DeckDesign { theme: DeckTheme; ratio: 'wide' | 'standard' | 'template'; template?: { name: string; size?: PageSize }; templateArt?: TemplateArt; includeArt: boolean; }`
  - `export const DEFAULT_DESIGN: DeckDesign`
  - New optional props:
    - `variant?: Variant`
    - `entry?: { brief: string; count: number }`
    - `design?: DeckDesign`
    - `onDesignChange?: (update: (previous: DeckDesign) => DeckDesign) => void`
    - `handle?: Ref<CardHandle>`
    - `onStatus?: (status: CardStatus) => void`
    - `onEditCopy` (unchanged)
- Produces, in `PresentationEdit.tsx`, new optional props:
  - `variant?: Variant`
  - `entry?: { words: string; snapshot: PresentationSnapshot }`
  - `handle?: Ref<CardHandle>`
  - `onStatus?: (status: CardStatus) => void`
- Produces, in `DataChart.tsx`, new optional props:
  - `variant?: Variant`
  - `entry?: { words: string; source: string; pasted: string }` (`source` is `'paste'` or a material table id)
  - `handle?: Ref<CardHandle>`
  - `onStatus?: (status: CardStatus) => void`

**Behaviour in `variant: 'card'`:**

- **Seeding and starting.**
  - `entry` seeds state in `useState` initialisers:
    - `DeckGenerator`: brief and count;
    - `PresentationEdit`: snapshot, scope = `snapshot.scope`, brief, and `explicitlyRead`;
    - `DataChart`: source and pasted.
  - A mount effect, guarded by a ref, starts the run:
    - `DeckGenerator`: `makePlan()` (P2-1);
    - `PresentationEdit`: `generate()`;
    - `DataChart`: `recommend(entry.words)`.
- **Replies** go through `handle.reply(words)`:
  - `DeckGenerator` with a deck: `refine(words)`.
  - `DeckGenerator` with only a plan: `refinePlan(words)`, which runs `buildEditingFollowUp(planMessages(context, brief, count), planTurns, JSON.stringify(plan), words)` and then `parsePlan(raw, context, plan.slides.length)`. The demo result is the current plan. It keeps 恢复上一版.
  - `PresentationEdit`: `refine(words)`.
  - `DataChart`: `refine(words)`.
  - Each refine takes its words as a parameter, defaulting to `followUp`.
- **Status.** `onStatus` fires on every change of `ready`, `written`, the title or the count.
- **Hidden in cards:**
  - `DeckGenerator`: the `ppt-compose` section, `ppt-empty` and `deck-refine`.
  - `PresentationEdit`: the slide-tools toolbar and the compose section. The proposal review and the apply bar stay.
  - `DataChart`: the data source and paste inputs, 根据当前数据推荐图表, and its conversation. The chart settings and data checks stay.
- **`DeckGenerator`'s design** lives in one `DeckDesign` state. It is used as follows:
  - Controlled when `design` and `onDesignChange` are passed, otherwise internal.
  - Every setter is a functional update.
  - In cards, the three design panels sit under one 设计 tool panel with 模板, 样式 and 尺寸 groups.
  - The plan folds under the deck after a build (页面规划, collapsed).
  - The preview always uses the pane's single-column stage.
- **Writes in cards (P2-2):**
  - `DeckGenerator`: the main 插入当前演示稿末尾 and 插入到选中页后 insert at once, with no `ppt-confirm`. `exportTo('append', target)` takes the target directly, and 插入到选中页后 reads the selected slide and inserts in one run. 'check' after a failed insert works as today.
  - `PresentationEdit`: `confirmApply = changesStructure`.
  - `DataChart`: 插入可编辑图表 inserts at once.
- **Chart words.** In a card, the first recommendation sends `{ title, unit, data, request: words }` when the words are not empty. This is the one prompt addition; ledger it.

- [ ] **Step 1: Write the failing tests** in `tests/ppt-cards.test.tsx`. Use a stub runtime whose `run` awaits the work and whose `request` returns queued strings.
  - `starts a deck card with a plan from the entry`:
    - the first request's messages equal `planMessages(context, '季度经营汇报', 10)`;
    - the plan editor shows 10 slides;
    - no 演示要求 textbox exists.
  - `builds from the plan with insert enabled and no outdated warning`:
    - click 按规划生成;
    - the deck preview shows;
    - `插入当前演示稿末尾` is enabled;
    - no `role=alert` or warning bar contains 已变化;
    - `onStatus` was last called with `ready: true, written: false`.
  - `inserts the deck at once in a card`: one click on the main insert calls `access.insert` with no confirmation, and `onStatus` gets `written: true`.
  - `refines the deck and the plan through the handle`:
    - `handle.reply('更简洁')` on a deck sends `buildEditingFollowUp(...)`, whose last user message contains 更简洁;
    - on a plan-only card the reply sends a plan follow-up, and the plan shows the reply's result.
  - `keeps the design outside a card`:
    - changing the style calls `onDesignChange`, and the update maps `DEFAULT_DESIGN` to the new style;
    - a new card mounted with that design shows it checked.
  - `a proposal from a whole-deck read can be applied`:
    - the entry snapshot has `scope: 'all'`;
    - 应用 is enabled;
    - clicking it calls `access.apply` once with no dialog, even with changes on two slides.
  - `asks before an Apply that changes the slide order`: a proposal with `slideOrder` shows the confirmation before `access.apply`.
  - `sends the person's words with the first chart recommendation`:
    - entry `{ words: '用折线图看趋势', source: 'paste', pasted: 'Month,Sales\nJan,1\nFeb,2' }`;
    - the request payload contains `"request":"用折线图看趋势"`;
    - 插入可编辑图表 calls `access.insert` without a confirmation.
  - `leaves the page variant unchanged`: render `DeckGenerator` with no `variant`; the 演示要求 textbox and both 规划页面 and 生成整套 PPT buttons are present.
- [ ] **Step 2: Run the tests and watch them fail.**
  Run: `npx vitest run tests/ppt-cards.test.tsx`
  Expected: FAIL (the props don't exist).
- [ ] **Step 3: Implement** the props and behaviour above. Keep every page-variant path as it is.
- [ ] **Step 4: Run the tests and watch them pass.**
  Run: `npx vitest run tests/ppt-cards.test.tsx && npm test`
  Expected: PASS. The existing deck, edit, chart, insert, layout and conversation tests pass untouched.
- [ ] **Step 5: Commit**: "Let the deck, slide-change and chart components run as cards".

### Task 3: The box for PowerPoint, the text actions and More tools

**Files:**
- Create:
  - `src/components/assistant/powerpoint/actions.ts`
  - `src/components/assistant/powerpoint/MoreTools.tsx`
- Modify:
  - `src/components/assistant/Assistant.tsx`
  - `src/components/assistant/Starters.tsx`
  - `src/components/assistant/result-meta.ts` (placeholders)
  - `src/core/tasks.ts` (`assistantTasks(host: HostKind)`, which returns `TASKS.powerpoint` for PowerPoint)
  - `src/ui/MenuList.tsx` (a `checkbox` entry)
  - `src/components/PresentationWorkspace.tsx` (files, library and Pro become props)
  - `src/App.tsx`
  - `tests/e2e/shell-helpers.ts` and the PowerPoint e2e specs
- Test: `tests/assistant-powerpoint.test.tsx` (new); `tests/menu-list.test.tsx` (or the existing menu test file)

**Interfaces:**
- Consumes: `chooseTask('powerpoint', …)` and `slideCount` (Task 1).
- Produces:
  - `actions.ts`:
    - `export type CardKind = 'deck' | 'slides' | 'chart'`;
    - `export function cardTask(kind: CardKind): TaskSpec`, a label-and-description spec with `output: 'text'`, used only for tags and the pill;
    - `export function pptActions(): TaskSpec[]`, in the order deck, slides, outline, rewrite, organize, chart.
  - `MenuEntry` gains `{ kind: 'checkbox'; id; label; checked; description?; disabled?; onSelect }`. It renders as `menuitemcheckbox` with `aria-checked`, and the description sits under the label (`aria-describedby`).
  - `MoreTools({ … }: { context, library, onContextChange, onLibraryChange, usePro, bridge, model, demoModel, sharedUnavailable, onBack, onBusyChange, page, onPageChange })`. It is a page with a ← 返回对话 button and a page switch (`Segmented`), holding `PresentationWorkspace`.
  - `export type MoreToolsPage = 'generate' | 'edit' | 'chart'` for now; Task 7 renames these.

**Behaviour:**

- **App.** App renders `Assistant` for every host. `presentationMode` state and the `Workbench` import leave `App`.
- **Assistant.**
  - `host = bridge.host`.
  - Each `host === 'word'` branch is audited: reference files are offered for Word and PowerPoint; WordTextPreview stays Word-only.
  - For PowerPoint, the task is chosen from the words before anything is read, as in Excel, with `files: files.materials.length > 0`.
- **Starters.**
  - 做一份 PPT… sets `deck` and focuses the box.
  - 修改选中的页 sets `slides` and focuses the box.
  - The empty line reads 选中幻灯片后从这里开始，或直接输入要求 / *Select slides and start here, or just type a request*.
  - The Auto placeholder reads 例如：季度经营汇报，10 页，面向管理层 / *Example: a quarterly business review, 10 slides, for management*.
- **The "+" menu:**
  - 参考文件…;
  - 粘贴文字…;
  - 使用 GPT-6 Pro 推理, a checkbox with today's cost note as its description, shown only when `supportsPresentationPro(model…)`;
  - 更多工具….
  - Pro resets when the model changes (`proProfile === modelStamp`).
  - While Pro is on, every PowerPoint model call passes `'presentation-pro'`, the text actions included. A chip "GPT-6 Pro 推理" with a remove button shows beside the files chip.
- **Text actions.**
  - `outline` reads nothing, or pasted text.
  - `rewrite` and `organize` read the selection or pasted text.
  - The text card writes with phase 1's `writeOptions`: 创建幻灯片 for outlines, 替换选区 for text.
- **Card actions in this task.** Choosing `deck`, `slides` or `chart` opens 更多工具 on 素材生成, 编辑现有 or 数据图表, with the words placed in that page's input. This is temporary, and Tasks 4–6 replace it.
- **More tools.**
  - It replaces the thread and the box while open.
  - It stays mounted, hidden, after its first opening, so its state survives ← back.
  - 更多工具… is disabled while a box request runs. ← back is disabled while a More tools operation runs.
- **Busy.** `onBusyChange` reports box busy OR More tools busy.

- [ ] **Step 1: Write the failing tests** in `tests/assistant-powerpoint.test.tsx`. Render `Assistant` with `createDemoBridge('powerpoint', …)` and a stub model.
  - `shows the PowerPoint starters and placeholder`:
    - two starters, 做一份 PPT… and 修改选中的页;
    - the empty line;
    - the sr-only heading PowerPoint 工作台;
    - no PPT 工作模式 button.
  - `lists the PowerPoint actions in the pill`: 自动, then 做一份 PPT, 修改选中的页, 演示大纲, 改写文案, 整理要点 and 数据图表.
  - `writes an outline as slides`:
    - send 写一个 5 页提纲 (Auto → outline);
    - the card shows 大纲 · 5 页;
    - 创建幻灯片 writes at once, and the demo document shows the slides.
  - `rewrites the selected slide text`:
    - pin 改写文案 and send 更短;
    - the message shows the selection chip;
    - 替换选区 replaces it.
  - `offers Pro only for supporting models and sends it with every request`:
    - with a supporting model profile, the "+" menu shows a `menuitemcheckbox` 使用 GPT-6 Pro 推理 with the cost note;
    - checking it and sending an outline calls `complete` with purpose `'presentation-pro'`;
    - switching the model clears it;
    - with a non-supporting model there's no item.
  - `opens More tools and comes back with its state kept`:
    - "+" › 更多工具…;
    - the page switch shows 素材生成, 编辑现有 and 数据图表;
    - type in 演示要求, then ← 返回对话 and More tools again: the text is still there.
  - `disables More tools while a request runs, and back while a tool runs` (Review Focus).
  - `routes a deck request to More tools for now`: send 做一份 PPT 介绍新产品; More tools opens on 素材生成 with the brief filled.
  - `speaks English in PowerPoint`: after `setUiLanguage('en')`, the starters are Make a deck… and Change selected slides, and the pill lists the English action names.
  - `asks to connect a model first`: with no profile and an Office-mode bridge, the connect card shows and the starters don't.
  - In `tests/menu-list.test.tsx`, `renders a checkbox entry with its description`.
- [ ] **Step 2: Run the tests and watch them fail.**
  Run: `npx vitest run tests/assistant-powerpoint.test.tsx tests/menu-list.test.tsx`
  Expected: FAIL.
- [ ] **Step 3: Implement** the behaviour above.
  - Lift `context`, `library` and Pro out of `PresentationWorkspace` into props, and remove its Pro checkbox.
  - The Workbench tests keep rendering `Workbench` directly; Task 7 retires them.
- [ ] **Step 4: Port the e2e specs.**
  - Add `openMoreTools(page, name)` to `shell-helpers.ts`: "+" › 更多工具…, then the page switch.
  - Replace each PowerPoint `chooseTask(page, '<mode>')` with `openMoreTools`.
  - Specs that relied on PowerPoint opening on 素材生成 call `openMoreTools(page, '素材生成')` first.
  - Port the 文案与大纲 steps in `workflows`, `complex-workflows` and `workspace-language` to the box: `chooseAction` or `send`.
- [ ] **Step 5: Run the tests and watch them pass.**
  Run: `npm test && npx playwright test --trace off --project=chromium tests/e2e/workflows.spec.ts tests/e2e/complex-workflows.spec.ts tests/e2e/workspace-language.spec.ts tests/e2e/presentation-workflows.spec.ts tests/e2e/slide-plan.spec.ts tests/e2e/deck-generation-timeout.spec.ts tests/e2e/generated-working-copy.spec.ts tests/e2e/generated-slide-editing.spec.ts tests/e2e/ppt-layout.spec.ts tests/e2e/shell-layout.spec.ts tests/e2e/workbench-layout.spec.ts tests/e2e/dark-mode.spec.ts`
  Expected: PASS.
- [ ] **Step 6: Commit**: "Open PowerPoint on the assistant box, with the text actions and More tools".

### Task 4: Deck runs

**Files:**
- Create:
  - `src/components/assistant/powerpoint/runtime.ts`
  - `src/components/assistant/powerpoint/PptCard.tsx`
- Modify: `src/components/assistant/Assistant.tsx`, `src/components/assistant/run.ts`
- Test: `tests/assistant-powerpoint-deck.test.tsx` (new); e2e `tests/e2e/slide-plan.spec.ts`, `tests/e2e/deck-generation-timeout.spec.ts`

**Interfaces:**
- Consumes: Task 2's `DeckGenerator` card props, `CardHandle` and `CardStatus`, and Task 1's `slideCount`.
- Produces:
  - `run.ts`: `Run` gains `card?: { kind: CardKind; entry: unknown }`. `FrozenRun` text and title come from the last `CardStatus`.
  - `runtime.ts`: `usePresentationRuntime(options): { runtime: PresentationRuntime; state: CardRunState; stop(): void }`, where `CardRunState = { label?: string; cancellable: boolean; error?: { text: string; stopped: boolean; retry?: () => void }; notice?: string }`.
    - `run` holds Assistant's single-flight `operation` ref and sets Assistant `busy` (`'generating'` when cancellable, otherwise `'writing'`). Stop aborts it.
    - Errors and stops become `state.error`. Cancellable work gets `retry`, which re-runs the same `work` closure; writes don't.
    - `request` applies Assistant's model checks, returns `demoResult` for the demo model, and sends `'presentation-pro'` while Pro is on.
  - `PptCard({ title, count, status, generating, error, notice, headerExtra, children, panelRef })`: the card shell. Its header, generating line, error with 重试 and notice match `ResultPanel`.

**Behaviour:**
- **Send with `deck`:**
  - the message shows 参考文件 · N and N 页;
  - a `DeckGenerator` card mounts with `key={run.id}`, `entry = { brief: words, count: slideCount(words) }`, the pane's `design` and `onDesignChange`, and `onEditCopy`.
- **Replies.** While the card's status is `ready` and not written, the default action is 修改结果. Send then calls `handle.reply(words)` and adds a refine message.
- **在工作副本中继续编辑.** Opens More tools on 编辑现有 with the generated copy, using today's `editGenerated` logic, which moves into `MoreTools`.
- **放弃** freezes the run. The design stays.
- Task 3's temporary routing for `deck` is removed.

- [ ] **Step 1: Write the failing tests** in `tests/assistant-powerpoint-deck.test.tsx`.
  - `plans, builds and inserts a deck from the box`:
    - send 做一份 10 页的季度汇报;
    - the message shows 10 页;
    - the plan card shows 页面规划 · 10 页;
    - 按规划生成 → the deck card shows 演示稿 · 10 页;
    - 插入当前演示稿末尾 → the demo deck has 10 more slides, and the card shows 已写入.
  - `refines the deck by reply`: after the build, send 更简洁 (default 修改结果); a refine message appears and the deck updates.
  - `stops and retries a plan`:
    - hold the model;
    - Stop shows 已停止 with 重试;
    - 重试 sends the same plan request again;
    - a second Send while generating is ignored.
  - `keeps the deck design across requests and after discarding` (Review Focus): choose 风格 › a non-default style, 放弃, send another deck request; the style is still checked.
  - `continues editing in a working copy`: the write bar's 在工作副本中继续编辑 opens More tools on 编辑现有, showing 编辑生成稿工作副本.
- [ ] **Step 2: Run the tests and watch them fail.**
  Run: `npx vitest run tests/assistant-powerpoint-deck.test.tsx`
  Expected: FAIL.
- [ ] **Step 3: Implement** the behaviour above.
- [ ] **Step 4: Port the e2e specs** `slide-plan` and `deck-generation-timeout` to the box: send a deck request, then plan, build and stop.
- [ ] **Step 5: Run the tests and watch them pass.**
  Run: `npm test && npx playwright test --trace off --project=chromium tests/e2e/slide-plan.spec.ts tests/e2e/deck-generation-timeout.spec.ts tests/e2e/ppt-layout.spec.ts`
  Expected: PASS.
- [ ] **Step 6: Commit**: "Make decks from the box: a plan card, then the deck".

### Task 5: Slide-change runs

**Files:**
- Create: `src/components/assistant/powerpoint/read.ts`
- Modify: `src/components/assistant/Assistant.tsx`, `src/components/assistant/run.ts`
- Test: `tests/assistant-powerpoint-slides.test.tsx` (new); e2e `tests/e2e/presentation-workflows.spec.ts` (one new box test)

**Interfaces:**
- Consumes: `slideScope` (Task 1); `PresentationEdit` card props (Task 2); `usePresentationRuntime` and `PptCard` (Task 4).
- Produces, in `read.ts`:
  - `slidesLabel(snapshot: PresentationSnapshot): string`. Examples: 选中的 2 页 · 14 个对象 / *2 selected slides · 14 objects*, and 整份 12 页 · 60 个对象 / *Whole deck, 12 slides · 60 objects*.
  - `isTextReadError(error: unknown): boolean`: `NO_SELECTION`, or Office's 无法读取选区 error.

**Behaviour:**
- **Send with `slides`:**
  - reads with `bridge.presentation.read(slideScope(words))`;
  - the chip is `slidesLabel`;
  - a failed or empty read shows the error on the message with 重试;
  - otherwise a `PresentationEdit` card mounts with `entry = { words, snapshot }`.
- **Replies** go to the handle, as for decks.
- **After 应用:** the status reports `written`; the next request reads again.
- **Mismatch.** `rewrite` or `organize` with no paste, whose read throws `isTextReadError`, shows the error and 改为修改选中的页. That re-sends the same words as `slides`.

- [ ] **Step 1: Write the failing tests** in `tests/assistant-powerpoint-slides.test.tsx`.
  - `reads the selected slides on Send and applies at once`:
    - send 更简洁;
    - the chip reads 选中的 1 页 · N 个对象;
    - the proposal card lists the change;
    - 应用 writes without a dialog, and the card shows 已写入.
  - `reads the whole deck when the words ask`: 第 2 页标题改短 → `read` was called with `'all'`, and the chip starts with 整份.
  - `asks before reordering slides`: a stub proposal with `slideOrder` → the confirmation appears before `apply`.
  - `offers the slide change when no text is selected`:
    - `readSelection` rejects with 无法读取选区。请进入文本编辑状态，选中文字后重试。;
    - pin 改写文案 and send 更短;
    - the message shows the error and 改为修改选中的页;
    - clicking it sends 更短 as 修改选中的页.
  - `shows a failed slide read with retry`: `read` rejects → the error is on the message, 重试 reads again, and the model was never called.
- [ ] **Step 2: Run the tests and watch them fail.**
  Run: `npx vitest run tests/assistant-powerpoint-slides.test.tsx`
  Expected: FAIL.
- [ ] **Step 3: Implement** the behaviour above. Remove Task 3's temporary routing for `slides`.
- [ ] **Step 4: Add** a Playwright test in `presentation-workflows.spec.ts`: `changes the selected slides from the box`, which sends a request, applies it, and checks the demo deck.
- [ ] **Step 5: Run the tests and watch them pass.**
  Run: `npm test && npx playwright test --trace off --project=chromium tests/e2e/presentation-workflows.spec.ts`
  Expected: PASS.
- [ ] **Step 6: Commit**: "Change selected slides from the box: read on Send, review, apply".

### Task 6: Chart runs

**Files:**
- Modify:
  - `src/components/assistant/powerpoint/read.ts` (`chartSource`)
  - `src/components/assistant/Assistant.tsx`
- Test: `tests/assistant-powerpoint-chart.test.tsx` (new)

**Interfaces:**
- Consumes: `DataChart` card props (Task 2); runtime and card (Task 4).
- Produces: `chartSource(pasted: string, files: MaterialContext): { source: string; pasted: string; label: string } | undefined`.
  - Pasted text first, then the first table in the files.
  - The label is 粘贴的数据 · N 行 / *Pasted data · N rows*, or the table's name.

**Behaviour:**
- **Send with `chart`:**
  - with no data, the message says 图表需要数据：用 + 粘贴文字… 或 参考文件… 添加表格。 / *A chart needs data: add a table with + Paste text… or Reference files…*, with 重试, and there is no model call;
  - otherwise a `DataChart` card mounts with `entry = { words, ...chartSource }`.
- The chart action may send with no words.

- [ ] **Step 1: Write the failing tests.**
  - `recommends and inserts a chart from pasted data`:
    - paste `Month,Sales\nJan,120\nFeb,150`;
    - send 用折线图看趋势;
    - the chip reads 粘贴的数据 · 2 行;
    - the card shows the chart;
    - 插入可编辑图表 inserts at once.
  - `uses the first table in the reference files`.
  - `stops before the model when there is no data`.
  - `revises the chart by reply`.
- [ ] **Step 2: Run the tests and watch them fail.**
  Run: `npx vitest run tests/assistant-powerpoint-chart.test.tsx`
  Expected: FAIL.
- [ ] **Step 3: Implement** the behaviour above. Remove the last of Task 3's temporary routing.
- [ ] **Step 4: Run the tests and watch them pass.**
  Run: `npm test && npx playwright test --trace off --project=chromium tests/e2e/presentation-workflows.spec.ts`
  Expected: PASS.
- [ ] **Step 5: Commit**: "Make charts from the box with the model's recommendation".

### Task 7: More tools in its final shape; remove the Workbench

**Files:**
- Modify:
  - `src/components/assistant/powerpoint/MoreTools.tsx`
  - `src/components/PresentationWorkspace.tsx` (it becomes More tools' body, or is folded into `MoreTools` and deleted)
  - the e2e specs that still open 素材生成
- Delete:
  - `src/components/Workbench.tsx`
  - `src/components/WorkbenchHeader.tsx`
  - `src/components/workbench/Instructions.tsx`
  - `src/components/workbench/SourceRow.tsx`
  - their CSS rules (if they are used nowhere else)
- Keep: `ActionFooter`, `MarkupView`, `ResultPanel`, `chips`, `figure-notes` and `workbench.css`.
- Test: the 14 test files that import `Workbench`.

**Behaviour:**
- **More tools pages:**
  - 页面工具 (*Slide tools*): `PresentationEdit` on the open presentation;
  - 工作副本 (*Working copy*): `PresentationEdit` on a .pptx or the generated deck, with today's switch between copies, and keep or replace;
  - 图表工具 (*Chart builder*): `DataChart`.
- 素材生成 leaves.
- The deck card's 在工作副本中继续编辑 opens 工作副本.

- [ ] **Step 1: Write the failing test** in `tests/assistant-powerpoint.test.tsx`, `More tools holds slide tools, the working copy and the chart builder`:
  - the page switch has exactly those three;
  - 工作副本 shows 打开 PPTX 工作副本 before any copy exists.
  - Update `continues editing in a working copy` (Task 4) to expect 工作副本.
- [ ] **Step 2: Run the test and watch it fail.**
  Run: `npx vitest run tests/assistant-powerpoint.test.tsx tests/assistant-powerpoint-deck.test.tsx`
  Expected: FAIL.
- [ ] **Step 3: Implement** the pages, delete the files, and port or retire the tests. Write one ledger line per Workbench test file: retire (covered by `assistant-*.test` from phase 1), move (a shared helper's test goes to that helper's file), or delete (the behaviour is gone).
- [ ] **Step 4: Port the remaining e2e specs** that open 素材生成 (`generated-working-copy`, `generated-slide-editing`, `ppt-layout`, `dark-mode`, `shell-layout`, `workbench-layout`). They make the deck in the box first, then use More tools.
  - Check: `grep -rn "素材生成\|Create from files" tests src` returns only CHANGELOG-history matches.
- [ ] **Step 5: Run the tests and watch them pass.**
  Run: `npm run check && npx playwright test --trace off --project=chromium`
  Expected: PASS (the full Chromium suite).
- [ ] **Step 6: Commit**: "Settle More tools on slide tools, working copy and charts; remove the Workbench".

### Task 8: Docs

**Files:**
- Modify:
  - the Chat guidance (the module `tests/conversation.test.ts` checks, which today says "Workbench, Chat, Settings, and Guide");
  - `src/components/GuidePage.tsx`;
  - `PRODUCT.md`;
  - `CHANGELOG.md` (Unreleased).
- Test: `tests/conversation.test.ts`, `tests/guide-page.test.tsx`

- [ ] **Step 1: Write the failing tests.**
  - Chat guidance and the guide page describe PowerPoint's box: 做一份 PPT, 修改选中的页 and 更多工具. Neither says PPT 工作模式 or 素材生成.
- [ ] **Step 2: Run the tests and watch them fail.**
  Run: `npx vitest run tests/conversation.test.ts tests/guide-page.test.tsx`
  Expected: FAIL.
- [ ] **Step 3: Update** the guidance, the guide page, `PRODUCT.md` and the changelog.
- [ ] **Step 4: Run the gates.**
  Run: `npm run check && npm run format:check && npx playwright test --trace off && npm run test:pages`
  Expected: PASS: both browsers, with the known WebKit skips only.
- [ ] **Step 5: Commit**: "Describe PowerPoint's assistant box in Chat, the guide and the changelog".
