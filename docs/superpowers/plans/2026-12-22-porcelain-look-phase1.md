# Refined porcelain, phase 1: Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Give the workbench the approved porcelain look, keep the request box in view from the first screen, and call every action by one name.

**Architecture:** The look comes from `src/ui/tokens.css`: a new `--ground` behind everything lets `--bg` mean "what sits on it", and three radii replace one. The work page becomes a full-height column with the box stuck to its bottom. Labels change in `src/core/tasks.ts`, with the name the model receives kept beside them in `promptName`.

**Tech Stack:** React 19, TypeScript, plain CSS custom properties, Fluent System Icons (headless), Vitest + Testing Library, Playwright (Chromium and WebKit).

**Spec:** [2026-12-22-porcelain-look-design.md](../specs/2026-12-22-porcelain-look-design.md), sections "The look" and "Phase 1".

## Global Constraints

- Build target `es2020`, `safari15`; no `:has()`, no new dependency, no remote font or image.
- Colours only in `src/ui/tokens.css`; every text pair at least 4.5:1 and every field edge 3:1, in light and dark, on `--ground` and `--bg`.
- Corners: `--radius` 6px, `--radius-card` 10px, `--radius-small` 4px, `0`, `50%`. Weights 400 and 600. No text under 12px outside drawings of slides.
- Every string through `t(zh, en)`; both languages fit at 320px; nothing scrolls sideways from 300px.
- Task prompts are byte-for-byte those of v0.17.4 (`5b94521`).
- `offline/` is outside `format:check`: never run Prettier on it. No model names in commits.
- Commits end with `Co-Authored-By: Claude Code <noreply@anthropic.com>`; stage by path.

## Review Focus

1. **A very short pane (360×420) or a large pasted text**: the box must stay whole and usable, and the page must still scroll to the last starter. → Task 3.
2. **A long English sheet name in the write button beside the new Copy icon at 320px**: the label shortens; Copy and 放弃 stay whole. → Task 5.
3. **A long or multi-line formula, or one with no target cell** (the native window has none): the bar wraps, and shows no empty cell. → Task 5.
4. **A request sent without words, then switched to another language or task**: the bubble and the tag follow, and 换成… still works. → Task 4.
5. **Dark mode with a formatted answer** (headings, links, tables, code): readable on the dark card, not left with light-theme colours. → Task 5.

---

### Task 1: Tokens, corners, controls and the brand's files

**Files:**
- Modify: `src/ui/tokens.css`, `src/ui/controls.css`, `src/shell/shell.css`, `src/styles.css`, `src/components/**/*.css` (backgrounds and radii only), `index.html`, `public/icon.svg`, `public/icon-{16,32,80}.png`, `public/ASSETS.md`
- Test: `tests/design-tokens.test.ts`, `tests/e2e/dark-mode.spec.ts`

**Interfaces:**
- Produces: `--ground`, `--shadow-lift`, `--radius-card`, `--radius-small`; `--bg` now means the fill of what sits on the ground. Values are the spec's table; also `--surface-strong` `#E1E6F1`/`#303B58`, `--brand-hover` `#1B3786`/`#B6C6FA`, `--danger-tint` `#FDF1EE`/`#3A221F`, `--mark-1..3` `#8FA8F0 #4A66B5 #2447A8` / `#5A76C8 #9FB4F7 #CBD7FB`, `--shadow-lift` `0 1px 2px rgb(24 32 47 / 0.05), 0 6px 18px rgb(24 32 47 / 0.08)` / `0 1px 2px rgb(0 0 0 / 0.3), 0 8px 20px rgb(0 0 0 / 0.35)`.

- [ ] **Step 1: Write the failing tests** in `tests/design-tokens.test.ts`
  - `THEME_TOKENS` gains `'ground'` and `'shadow-lift'`.
  - The AA pairs gain `ink`, `muted`, `brand` and `danger` on `ground`, `muted` on `brand-tint`, `ink` on `brand-tint`; the strokes gain `control-stroke` on `ground`.
  - 'uses one corner radius and two weights' becomes 'uses the three corners and two weights', allowing `var(--radius)`, `var(--radius-card)`, `var(--radius-small)`, `0`, `50%`, `inherit`.
  - New 'keeps text at 12px or more': no `font-size` or `font` below 12px in `uiStylesheets()` unless its line is `token-exempt`.
  - New "the icon and the browser colour are the brand's": `public/icon.svg` and `index.html`'s `theme-color` contain the light `--brand`, compared without case.
  - The chevron test expects `%23a3adc4` in dark.
- [ ] **Step 2: Run** `npx vitest run tests/design-tokens.test.ts`. Expected: FAIL on the missing tokens, 10px/11px text and `#23408E`.
- [ ] **Step 3: Implement.** Set the tokens. `html`, `.app-shell`, `.app-header` and `.assistant-composer` take `--ground`. Menus, dialogs, the request box and result cards take `--radius-card`; options inside a segmented control `--radius-small`. `.ui-button` is 400, `--primary` 600, `--compact` 13px. Raise 10/11px text to 12px, marking theme samples `token-exempt`. Recolour `icon.svg` and rasterize the PNGs with `sips` as `public/ASSETS.md` says.
- [ ] **Step 4: Update** `tests/e2e/dark-mode.spec.ts`'s constants to the new dark values (`DARK_BG` is the card, add `DARK_GROUND`), then run `npx vitest run tests/design-tokens.test.ts tests/theme.test.ts tests/ui-controls.test.tsx tests/ui-controls-2.test.tsx`. Expected: PASS.
- [ ] **Step 5: Commit** "Set the porcelain tokens: a tinted ground, three corners and a brighter indigo".

### Task 2: One name per action

**Files:**
- Modify: `src/core/types.ts`, `src/core/tasks.ts`, `src/core/conversation.ts`, `src/components/assistant/powerpoint/actions.ts`, `src/components/assistant/Starters.tsx`, `src/components/assistant/Assistant.tsx` (the first editing turn), `src/components/GuidePage.tsx`, `src/components/PresentationEdit.tsx:472`
- Test: create `tests/task-names.test.ts`; update `assistant-shell`, `assistant-report`, `assistant-send`, `assistant-powerpoint`, `content-language`, `conversation`, `guide-page` and the e2e helpers and specs that name a changed label

**Interfaces:**
- Produces: `TaskSpec.promptName?: string` and `promptName(task: Pick<TaskSpec, 'label' | 'promptName'>): string` in `src/core/tasks.ts`, used by `buildMessages` and by `Assistant.generate`'s first editing turn. `starterLabel(task: TaskSpec, pinned: boolean): string` in `Starters.tsx` returns the label, with `…` when the starter waits for words.

- [ ] **Step 1: Write the failing test** `tests/task-names.test.ts`:
  - 'sends the model the names it always got': for each host and language, `JSON.parse(buildMessages(task, '原文', '要求', '英语')[1].content).task` equals the v0.17.4 name, written out in the test as a table (`report: ['结构化报告', 'Structured Report']`, `formula: ['生成公式', 'Generate Formula']`, `explain: ['解释公式', 'Explain a Formula']`, `analyze: ['分析建议', 'Analyze Data']`, `table: ['创建数据表', 'Create a Table']`, `translate: ['翻译文本', 'Translate']`, `outline: ['演示大纲', 'Presentation Outline']`, the two slide text tasks, and the unchanged ones).
  - 'every starter uses its task's name': render `<Starters>` per host and language; each button's name is the task's label, plus `…` when it pins; the translation starter names its direction.
  - 'English labels take sentence case': no label of any task matches `/ [A-Z][a-z]/`, `PPT` aside.
- [ ] **Step 2: Run** it. Expected: FAIL.
- [ ] **Step 3: Implement** the labels in the spec's table, `promptName` where a label changed, and the shorter notes below. In `generalInstruction`'s English, *Make a Deck* and *Change Selected Slides* become *Make a deck* and *Change selected slides*.

  | Task | Note (zh · en) |
  |---|---|
  | rewrite | 更清晰，保留原意 · Clearer, same meaning |
  | summarize | 整理成清楚的重点 · The key points |
  | translate | 保留术语与原文结构 · Keeps terms and structure |
  | generate | 从一个想法写出第一稿 · A first draft from an idea |
  | report | 分节正文、要点与表格 · Sections, bullets and tables |
  | formula | 描述计算，得到可检查的公式 · Describe it, check it, write it |
  | explain | 看懂计算过程与引用 · How it works, what it uses |
  | analyze | 找出趋势和下一步 · Trends and next questions |
  | table | 带公式，写入新工作表 · With formulas, on a new sheet |
  | deck | 先看规划，再生成整套 · A plan first, then the deck |
  | slides | 改文字、版式、背景或顺序 · Text, layout, background, order |
  | chat | 不读取文档，直接回答 · Doesn't read the document |

- [ ] **Step 4: Update** the tests that name a changed label, then run `npx vitest run`. Expected: PASS.
- [ ] **Step 5: Commit** "Call each action by one name, and keep what the model is told".

### Task 3: The work page: the box in view, starters as a list

**Files:**
- Modify: `src/App.tsx`, `src/shell/shell.css`, `src/components/assistant/{Assistant,Composer,Starters}.tsx`, `src/components/assistant/assistant.css`, `src/styles.css` (`.demo-note`, `.demo-scenario`), `src/ui/icons.tsx`
- Test: create `tests/e2e/first-screen.spec.ts`; update `tests/e2e/shell-layout.spec.ts` ('the box does not cover the starters…'), `tests/assistant-shell.test.tsx`, `tests/e2e/dark-mode.spec.ts`

**Interfaces:**
- Consumes: Task 1's tokens, Task 2's `starterLabel`.
- Produces: `.main-content[data-page]`; `.work-page` (the full-height column); `Composer`'s `pinned` prop becomes `started: boolean` (one line instead of two); `AssistantProps.after?: ReactNode`, shown at the end of the thread (the demo document); icons `Translate`, `BulletList`, `Formula`, `Trending`, `TableAdd`, `Search`.

- [ ] **Step 1: Write the failing test** `tests/e2e/first-screen.spec.ts`:
  - for `zh-CN`/`en` × the three apps × 340×600 and 360×560 × the Office fixture and the demo: 'the whole box is in the window at once': `.assistant-composer-box` has `y >= 48` and `y + height <= viewport height`; after `scrollTo(0, document.body.scrollHeight)`, the last `.assistant-starter`'s bottom is at or above the composer's top.
  - 'the box keeps its place when a conversation starts' (Word, 360×720): the bottom of `.assistant-composer-box` differs by at most 1px before and after a starter's result.
  - 'a very short pane keeps the box whole' (360×420) and 'pasted text leaves the box usable' (360×560, paste panel open with 30 lines: 发送 is inside the window).
  - 'a starter drops a note that does not fit': at 320px in English, no `.assistant-starter-description` is cut (`scrollWidth <= clientWidth` for each one whose top is inside its row).
- [ ] **Step 2: Run** `npx playwright test first-screen --trace off`. Expected: FAIL.
- [ ] **Step 3: Implement.** On the work page `.main-content` is a flex column without bottom padding; `.work-page` and `.assistant` grow; the composer has `margin-top: auto`, sticks to the bottom and fades what scrolls behind it over 12px. Starter rows are 44px, wrap, and hide their overflow, so a note that doesn't fit leaves whole. Send is a 32px submit button with `ArrowUp`, `aria-label` and `title` 发送; disabled, it is `--surface` with `--muted` at full opacity. The demo's note and sample picker share one strip; the sample's description shows for the complex sample only, and 切换示例会重置当前演示工作稿。 becomes the picker's `title`.
- [ ] **Step 4: Run** `npx playwright test first-screen shell-layout dark-mode --trace off` and `npx vitest run`. Expected: PASS.
- [ ] **Step 5: Commit** "Keep the request box in view from the first screen".

### Task 4: Messages

**Files:**
- Modify: `src/components/assistant/RunMessages.tsx`, `src/components/assistant/assistant.css`
- Test: create `tests/assistant-messages.test.tsx`; `tests/e2e/workspace-language.spec.ts` keeps passing unchanged but for Task 2's labels

**Interfaces:**
- Produces: `.assistant-message` > `.assistant-message-text` (the bubble) and `.assistant-message-meta` (the task's `.assistant-message-tag`, chips, 换成…). Without words, the bubble is the tag and carries both classes.

- [ ] **Step 1: Write the failing test**: 'a request with words shows them, and its task under them'; 'a request without words shows its task once, as the bubble', also after `setUiLanguage('en')`; 'what was read opens under the message' (the region 读取的内容 follows the meta row inside the same article); '换成… stays on a request without words'.
- [ ] **Step 2: Run** it. Expected: FAIL.
- [ ] **Step 3: Implement.** The bubble is `--brand-tint` with `--radius-card`; the meta row is 12px `--muted`, its chips borderless 24px buttons; the opened text and warnings take a full row after it.
- [ ] **Step 4: Run** `npx vitest run tests/assistant-*.test.tsx` and `npx playwright test workspace-language workflows --trace off`. Expected: PASS.
- [ ] **Step 5: Commit** "Show a request as your words, with what was read beneath".

### Task 5: Result cards

**Files:**
- Modify: `src/components/workbench/{ResultPanel,ActionFooter}.tsx`, `src/components/workbench/workbench.css`, `src/components/assistant/{ResultCard,Assistant}.tsx`, `src/components/assistant/powerpoint/PptCard.tsx`, `src/components/StructuredPreview.tsx`, `src/ui/SplitButton.tsx`, `src/styles.css`, `assistant.css`
- Test: create `tests/e2e/result-card.spec.ts` and `tests/result-card.test.tsx`; update `assistant-review`, `assistant-write`, `assistant-followup`, `assistant-powerpoint-deck`, `workbench-layout`, `dark-mode`

**Interfaces:**
- Produces: `SplitButtonProps.variant?: 'primary' | 'secondary'`; `ActionFooterProps.copy?: { disabled: boolean; onCopy: () => void }` (the icon beside the main write); `ActionFooterProps.primary.quiet?: boolean` (Copy as the main action of an answer); `.formula-bar`.

- [ ] **Step 1: Write the failing tests.**
  - `tests/result-card.test.tsx`: 'a write card has Copy beside its main button, and not in the menu'; 'an answer's main button is Copy, and quiet' (class `ui-button--secondary`); 'a formula shows its cell, and none without a target'; 'where a result came from follows its checks' (document order); 'the card is dismissed with 放弃'; 'Edit is an icon named 编辑'.
  - `tests/e2e/result-card.spec.ts`: 'a rewrite gets at least 84% of a 360px pane'; 'the header is one row, before and after writing' (both languages, `.result-header` at most 36px tall); 'spacing around the result is even' (16px at most above, 8px at least before the first check); 'a long sheet name leaves Copy and 放弃 whole at 320px'; 'a long formula wraps inside its bar'; 'in dark mode text, an answer and a formula are dark, and formatted answers meet AA' (the `lowContrast` helper, moved to `shell-helpers.ts`).
- [ ] **Step 2: Run** them. Expected: FAIL.
- [ ] **Step 3: Implement.** `.result-content` loses its frame, padding and `data-theme`, and `ReportPreview` its `data-theme`. The done status takes the count's place in the header. The markup reason and the model sit on their own lines. Earlier results are transparent with a hairline.
- [ ] **Step 4: Run** `npx vitest run` and `npx playwright test result-card workbench-layout dark-mode workflows complex-workflows --trace off`. Expected: PASS.
- [ ] **Step 5: Commit** "Give results one frame, dark text in dark mode and Copy one click away".

### Task 6: Fields, pages and tools

**Files:**
- Modify: `src/styles.css`, `src/components/presentation/presentation.css`, `src/components/deck-generator.css`, `src/components/assistant/powerpoint/MoreTools.tsx`, `src/components/ModelSettings.tsx` and `GuidePage.tsx` (class names only)
- Test: `tests/e2e/pages-layout.spec.ts`

**Interfaces:** none new.

- [ ] **Step 1: Write the failing test** 'fields are as tall as the buttons beside them, in one type size': on Settings with 自定义 chosen, at 360px and 1280px, every visible text field and select is 36px tall with 14px type; the same in the deck's plan card for inputs and selects.
- [ ] **Step 2: Run** it. Expected: FAIL with 42–45px and 16px.
- [ ] **Step 3: Implement.** Fields 36px with 14px type at every width, textareas 1.6; icon buttons 32px. Settings and guide sections, and the open tool in More tools, sit on cards. Align 新增 with its select.
- [ ] **Step 4: Run** `npx vitest run` and the whole `npx playwright test --trace off`. Expected: PASS (4 WebKit skips as before).
- [ ] **Step 5: Look** at every page and card at 320, 360, 420, 960 and 1280px in both languages and themes; fix what looks wrong; commit "Match fields to buttons and put pages and tools on cards".

### Task 7: Documentation, checks and the pull request

**Files:**
- Modify: `DESIGN.md`, `CHANGELOG.md` (Unreleased, both languages), the spec's status line
- Test: `tests/user-docs.test.mjs`

- [ ] **Step 1: Write the failing test** 'DESIGN.md quotes the tokens the app uses': the frontmatter's `ground`, `bg`, `surface`, `surface-strong`, `line`, `ink`, `muted`, `brand`, `brand-hover`, `brand-tint`, `danger` and the three radii equal `src/ui/tokens.css`'s light values, compared without case.
- [ ] **Step 2: Run** `node --test tests/user-docs.test.mjs`. Expected: FAIL.
- [ ] **Step 3: Rewrite** DESIGN.md's affected sections and the changelog.
- [ ] **Step 4: Run** `npm run format:check`, `npm run check`, `npx playwright test --trace off`, `npm run test:pages`, and the offline UI build `npx vite build --config offline/vite.config.mjs`. Expected: all pass.
- [ ] **Step 5: Review** the whole branch against the spec, add the before/after page to the canvas, scan for personal information, then push and open the pull request.
