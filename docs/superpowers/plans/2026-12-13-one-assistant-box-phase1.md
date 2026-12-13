# One Assistant Box, Phase 1 (Word and Excel) Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Replace the Word and Excel task workbench with one Copilot-style composer and thread, keeping today's prompts, parsers and Office writes underneath.

**Architecture:**
- A new `Assistant` component (under `src/components/assistant/`) is rendered by `App` for Word and Excel. `Workbench.tsx` keeps serving PowerPoint unchanged until phase 2.
- Requests are immutable once sent. The thread holds frozen runs plus one live run, which carries today's single-result state: result, markup decisions, editing turns, write plan.
- Routing is deterministic: starters, the action button, and `chooseTask()` in `src/core/intent.ts`.
- Writing follows `needsConfirmation()` in `src/core/write-policy.ts`.

**Tech Stack:** TypeScript 7, React 19, Vite 8, Vitest 4 with Testing Library, Playwright 1.65 (Chromium and WebKit), Office.js.

**Spec:** `docs/superpowers/specs/2026-12-13-one-assistant-box-design.md`

## Global Constraints

- **Branch:** `feat/ppt-gpt6-pro-reasoning`, based on `origin/main` (0aa0dae).
- **Language:**
  - every UI string goes through `t('中文', 'English')`;
  - Chinese is the default;
  - bridge error strings stay Chinese and are translated by `uiMessage()`.
- **Widths:** pane 320–480px with no horizontal scrolling at 320/360px; desktop window from 960px; the thread column is at most 760px.
- **Build target:** `es2020`, `safari15`. No new runtime dependencies.
- **Limits** (unchanged): source 30,000 characters (`MAX_SOURCE_LENGTH`), typed text 4,000 (`MAX_INSTRUCTION_LENGTH` / `MAX_EDITING_FOLLOW_UP_LENGTH`), result 100,000 (`MAX_RESULT_LENGTH`).
- **Reads:**
  - nothing reads the document before Send;
  - every read shows on the sent message (label, plus a read-only view of the exact text).
- **Writes:**
  - nothing is written without a click;
  - only a formula into a filled cell, and 填充到下方…, open `ConfirmWrite`.
- **Packaged-app check:** the work page keeps `<h1 id="page-title-work" class="sr-only">` named `Word 工作台` / `Excel 工作台` (`Word Workspace` / `Excel Workspace`). `tests/installer-ui-check.test.tsx` must pass.
- **Unchanged code:** no edits to `TASKS` instructions, the parsers in `src/core/structured-output.ts` and `src/core/output.ts`, `src/core/report-plan.ts`, or PowerPoint code.
- **Commits:** end every commit message with `Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>`.

## Review Focus

- **Chinese IME.** Enter while composing (`isComposing`, keyCode 229) must not send. Task 4 test `does not send while an IME is composing`.
- **Target changed before Apply.** If the Word text changed between Send and 替换选区, `replace` throws `CHANGED`. The card shows the error and stays live, and nothing else changes. Task 6 test `keeps the card live when the selection changed`.
- **Double send.** A second Enter or starter click while a request runs is ignored, so there's one model call. Task 5 test `ignores a second send while generating`.
- **Over-long text.** Typing more than 4,000 characters blocks Send with the error, and the text stays intact. Task 4 test `blocks sending over 4,000 characters`.
- **Navigating away and back.** Settings, then Back, keeps the thread and live run: `App` keeps the work page mounted, so `Assistant` mustn't reset. Task 9 test `keeps the conversation across Settings`.

---

### Task 1: Auto routing and the Word 提问 task

**Files:**
- Create: `src/core/intent.ts`
- Modify: `src/core/tasks.ts` (add `wordAskTask()` and `assistantTasks()`, append-only), `src/office/demo.ts` (`demoComplete` gets an optional `host`)
- Test: `tests/intent.test.ts`

**Interfaces:**
- Produces:
  - `chooseTask(host: 'word' | 'excel', text: string, context: { selection: boolean; files: boolean; source?: string }): { taskId: string; language?: string; reason: string }`
    - `language` is a key from `TRANSLATION_LANGUAGES` (the Chinese name, such as `'英语'`).
  - `targetLanguage(text: string, source: string): string`
  - `isQuestion(text: string): boolean`
  - `wordAskTask(): TaskSpec` — id `'ask'`, label `t('提问', 'Ask')`, `needsSource: false`, `needsInstruction: true`, `output: 'text'`
  - `assistantTasks(host: 'word' | 'excel'): TaskSpec[]` — `[...TASKS.word, wordAskTask()]` or `TASKS.excel`
  - `demoComplete(task, source, instruction, signal, scenario?, host?: HostKind)`
- Moves: `TRANSLATION_LANGUAGES` moves from `Workbench.tsx` to `src/core/intent.ts` and is exported; `Workbench.tsx` imports it.

- [ ] **Step 1: Write the failing table test** in `tests/intent.test.ts`. `it.each` over rows of `[host, text, selection, files, expectedTaskId, expectedLanguage?]`, including at least:
  - Word, with or without a selection:

    | Text | Selection | Files | Task | Language |
    |---|---|---|---|---|
    | `'更正式一些'` | true | | `'rewrite'` | |
    | `'写一封项目进度邮件'` | false | | `'generate'` | |
    | `'翻译成日文'` | true | | `'translate'` | `'日语'` |
    | `'Translate into English'` | true | | `'translate'` | `'英语'` |
    | `'总结一下'` | true | | `'summarize'` | |
    | `'Summarize the key points'` | true | | `'summarize'` | |
    | `'这段在说什么？'` | true | | `'ask'` | |
    | `'What does this mean'` | true | | `'ask'` | |
    | `'写一份项目验收报告'` | false | | `'report'` | |
    | `'整理成文档'` | false | true | `'report'` | |
  - Excel:

    | Text | Task |
    |---|---|
    | `'这个公式是什么意思'` | `'explain'` |
    | `'用公式算毛利率'` | `'formula'` |
    | `'做一个项目进度表'` | `'table'` |
    | `'Create a tracker for tasks'` | `'table'` |
    | `'分析一下趋势'` | `'analyze'` |
    | `'哪个区域合计最高？'` | `'ask'` |
    | `'计算每个区域的合计'` | `'formula'` |
    | `'Which region grew fastest'` | `'ask'` |
    | `'看看'` | `'ask'` |
  - `targetLanguage('翻译一下', '本季度团队')` → `'英语'`; `targetLanguage('translate', 'This quarter')` → `'简体中文'`; `targetLanguage('译成繁体', 'x')` → `'繁体中文'`.
  - `assistantTasks('word').map(t => t.id)` equals `['rewrite','summarize','translate','generate','report','ask']`.
  - `demoComplete(wordAskTask(), DEMO_SOURCES.word, '重点是什么？', signal, 'basic', 'word')` resolves to text containing `24` and `8`, and not `华东`.
- [ ] **Step 2: Run** `npx vitest run tests/intent.test.ts`. Expected: FAIL, because `intent.ts` doesn't exist.
- [ ] **Step 3: Implement.**
  - Rule order exactly as the spec's Auto section.
  - The regexes are case-insensitive.
  - A question is text that ends in `[?？]\s*$`, or starts (after trimming) with one of the question words.
  - The Word ask prompt:
    - zh: `回答用户的问题。提供了文档内容时，只根据文档内容回答，引用相关原文，区分事实和推断；文档中没有的信息要明确说明。没有提供文档内容时，直接回答问题，不要声称读取了文档。回答简洁，可使用 Markdown。`
    - en: `Answer the user's question. When document content is supplied, answer only from it, quote the relevant text, and distinguish facts from inferences; say plainly when the document doesn't cover something. When no document content is supplied, answer directly and never claim to have read the document. Be concise; Markdown is fine.`
  - The demo Word answer is a fixed two-line summary of the sample paragraph (24 → 8 hours, the onboarding guide), ending with `这是固定演示回答，未调用 AI。` / `This is a fixed demo answer. No model was called.`
- [ ] **Step 4: Run** `npx vitest run tests/intent.test.ts tests/core.test.ts tests/structured-output.test.ts`. Expected: PASS.
- [ ] **Step 5: Commit** `Choose a task from the request without a model call`.

### Task 2: The write policy and an overwrite flag on write plans

**Files:**
- Create: `src/core/write-policy.ts`
- Modify:
  - `src/core/types.ts` (`WritePlan.overwrites?: boolean`);
  - `src/office/bridge.ts` (`prepareExcelFormula` sets `overwrites`; export `NO_SELECTION` and `EMPTY_RANGE` for the two empty-selection messages);
  - `src/offline/office.ts` (formula targets with non-empty `target.text` set `overwrites`);
  - `src/components/ConfirmWrite.tsx` (`initialChoice?: string`).
- Test: `tests/write-policy.test.ts`, `tests/confirm-write.test.tsx` (add one case), `tests/office.test.ts` (add overwrite cases next to its existing `prepareExcelFormula` mocks)

**Interfaces:**
- Produces:
  - `needsConfirmation(kind: WriteKind, plan: WritePlan, choice?: string): boolean` — true iff `kind === 'formula' && (plan.overwrites || choice === 'column')`
  - `NO_SELECTION: string`
  - `EMPTY_RANGE: string`
  - `ConfirmWrite` prop `initialChoice?: string`, used as `useState(initialChoice ?? plan.choices?.[0]?.id)`

- [ ] **Step 1: Write the failing tests.**
  - `needsConfirmation`:
    - `('replace', {…})` → false
    - `('formula', { overwrites: true })` → true
    - `('formula', {}, 'column')` → true
    - `('formula', {}, 'cell')` → false
    - `('table', { overwrites: true })` → false
  - `tests/office.test.ts`:
    - the plan for a target whose `formulas[0][0]` is `'=A1'` has `overwrites: true`;
    - an empty target has `overwrites` undefined or false.
  - `confirm-write.test.tsx`: with `initialChoice="column"`, the radio named `/填充/` is checked.
- [ ] **Step 2: Run** `npx vitest run tests/write-policy.test.ts tests/office.test.ts tests/confirm-write.test.tsx`. Expected: FAIL.
- [ ] **Step 3: Implement** as described. `overwrites` is `String(range.formulas[0][0] ?? '') !== '' || String(range.values[0][0] ?? '') !== ''`.
- [ ] **Step 4: Run the same command.** Expected: PASS.
- [ ] **Step 5: Commit** `Mark formula writes that would overwrite a cell`.

### Task 3: Shared result helpers

**Files:**
- Create: `src/components/assistant/result-meta.ts`
- Modify: `src/components/Workbench.tsx` (import `formulaSource` and `copyText` from the new module instead of defining them)
- Test: `tests/result-meta.test.ts`

**Interfaces:**
- Produces:
  - `formulaSource(target: FormulaTarget, source: string): string` — moved verbatim.
  - `copyText(text: string): Promise<void>` — moved verbatim.
  - `resultTitle(task: TaskSpec, host: HostKind): string` — today's titles: 公式, 报告, 新工作表, 大纲, 回答 (Excel text and Word `ask`), 摘要 (`summarize`), 译文 (`translate`), else 草稿.
  - `resultCount(task, parsed: { slides?; report?; table? }, text: string): string | undefined` — today's count strings, moved from `Workbench`'s `resultCount`.
  - `writeOptions(task, bridge, snapshot, formulaTarget?)`, returning:
    - `primary?: { kind: WriteKind; label: string }`
    - `insert: boolean`
    - `fill: boolean`
    - `copyPrimary: boolean`

    Today's `mainWrite` order (replace, insert, document, table, formula, slides), except:
    - Word `ask` never offers replace, and its primary is Copy, with insert as an alternative;
    - `fill` is true iff `task.output === 'formula' && Boolean(bridge.formulaTarget)`.

- [ ] **Step 1: Write the failing tests.**
  - `resultTitle` for each Word and Excel task (Chinese).
  - `writeOptions`:
    - Word `rewrite` with a replace snapshot → primary `替换选区`, `insert: true`.
    - Word `ask` → no primary, `copyPrimary: true`, `insert: true`.
    - Excel `formula` with a target `销售汇总!B6` → primary `写入 销售汇总!B6`, `fill: true`.
    - Excel `ask` → `copyPrimary: true`.
  - `formulaSource` keeps today's three cases (see the existing `workbench-formulas` assertions).
- [ ] **Step 2: Run** `npx vitest run tests/result-meta.test.ts`. Expected: FAIL.
- [ ] **Step 3: Implement.** Move the two functions and point `Workbench.tsx` at them.
- [ ] **Step 4: Run** `npx vitest run tests/result-meta.test.ts tests/workbench-formulas.test.tsx tests/workbench-footer.test.tsx`. Expected: PASS.
- [ ] **Step 5: Commit** `Share result titles, counts and write options`.

### Task 4: Assistant shell (header, starters, no-model card and composer)

**Files:**
- Create:
  - `src/components/assistant/Assistant.tsx`
  - `src/components/assistant/Composer.tsx`
  - `src/components/assistant/Starters.tsx`
  - `src/components/assistant/assistant.css`
- Modify: `src/App.tsx` (render `Assistant` for `word` and `excel`, `Workbench` for `powerpoint`, with the same props and `key`)
- Test: `tests/assistant-shell.test.tsx`

**Interfaces:**
- Produces:
  - `Assistant` props: today's `Workbench` props minus the presentation ones:

    ```ts
    {
      bridge: HostBridge;
      profiles: ProfileState;
      onChooseModel;
      onSettings;
      onBusyChange;
      demoScenario?;
      onDemoScenarioChange?;
      header?: HeaderSlots | null;
    }
    ```
  - `Composer` props:

    ```ts
    {
      value: string;
      onChange(v: string): void;
      action: ActionChoice;
      actions: ActionChoice[];
      onAction(id: string): void;
      onSend(): void;
      onStop(): void;
      generating: boolean;
      disabled: boolean;
      placeholder: string;
      plusEntries: MenuEntry[];
      panels?: ReactNode;
      extra?: ReactNode;
      inputRef: Ref<HTMLTextAreaElement>;
    }
    ```

    `type ActionChoice = { id: string; label: string }`, where the id is `'auto'`, `'refine'` or a task id.
  - `Starters` props:

    ```ts
    {
      host: 'word' | 'excel';
      language: UiLanguage;
      onStart(start: { taskId: string; send: boolean; language?: string }): void;
      disabled: boolean;
    }
    ```
- Header:
  - the start slot gets `<span class="assistant-title">三桥 AI</span>`;
  - the end slot gets the `新对话` icon button (`IconButton`, label `新对话` / `New conversation`, rendered only when the thread is non-empty, disabled while active) and today's `ModelMenu`, with the demo model entry in demo mode.
- No model: a card with `连接你的模型后即可开始。` / `Connect your model to get started.` and `Button` `添加模型` / `Add a model` → `onSettings`. Shared loading or unavailable uses today's two strings. The composer is disabled.
- Starters: the spec's table. Each button's accessible name is its label, and its description comes from `TaskSpec.description` via `aria-describedby`.
- Composer:
  - textarea labelled `输入要求` / `Your request`;
  - an `IconButton` "+" labelled `添加内容` / `Add content`, a `MenuButton` with `plusEntries`;
  - the action `MenuButton` with accessible label `操作：<label>` / `Action: <label>`, radio entries;
  - a primary `发送` / `Send` button, or `停止` / `Stop` while generating.
  - Enter sends, Shift+Enter makes a new line, and IME composition is ignored. Copy the guard in `Conversation.tsx`.
  - Over 4,000 characters shows `要求超过 4,000 字符。内容已保留，请缩短后发送。` / `Your request exceeds 4,000 characters. Your text is intact; shorten it before sending.` and disables Send.
  - The placeholder follows the action:
    - Auto uses `选中内容后输入要求，例如：更正式一些` / `Select something, then say what you want, e.g. make it more formal` in Word, and `选中数据后提问，例如：哪个区域增长最快？` / `Select data and ask, e.g. which region grew fastest?` in Excel.
    - A task uses today's `instructionPlaceholder` example for that task.
    - Refine uses `要怎么改？例如：再短一点` / `How should it change? For example: shorter`.

- [ ] **Step 1: Write the failing tests** (`renders starters per host`, `shows the connect card without a model`, `does not send while an IME is composing`, `blocks sending over 4,000 characters`, `App renders the assistant for Word and Excel and the workbench for PowerPoint`).
  - Word demo shows the buttons 改写润色, 提炼摘要, 翻译成英文, 起草内容…, 写一份报告…; Excel demo shows 写公式…, 解释公式, 分析数据, 新建表格….
  - An office-mode bridge with no profiles shows `添加模型`, and clicking it calls `onSettings`. The textbox `输入要求` is disabled.
  - The action button is named `操作：自动`.
  - IME: `fireEvent.keyDown(textarea, { key: 'Enter', isComposing: true })` and keyCode 229 don't call send. Spy on the demo bridge's `readSelection`: it isn't called.
  - `App` with a PowerPoint bridge still shows 素材生成 in the task menu.
- [ ] **Step 2: Run** `npx vitest run tests/assistant-shell.test.tsx`. Expected: FAIL.
- [ ] **Step 3: Implement** the shell, with sending stubbed for Task 5.
  - Keep the demo note and sample picker from `Workbench`, without the 文案任务 part.
  - Keep the sr-only h1.
- [ ] **Step 4: Run** `npx vitest run tests/assistant-shell.test.tsx tests/installer-ui-check.test.tsx tests/app.test.tsx`. Expected: PASS. Update `app.test.tsx` only where it asserts Word or Excel task tabs.
- [ ] **Step 5: Commit** `Open Word and Excel on one composer with starters`.

### Task 5: Sending: read on Send, route, generate, show the run

**Files:**
- Modify: `src/components/assistant/Assistant.tsx`
- Create:
  - `src/components/assistant/run.ts` (types and pure helpers)
  - `src/components/assistant/RunMessages.tsx` (sent messages and context chips)
  - `src/components/assistant/ResultCard.tsx` (the live card; this task covers body, pending, error and retry)
- Test: `tests/assistant-send.test.tsx`

**Interfaces:**
- Produces, in `run.ts`:
  - `interface SentContext { label: string; text: string; warning?: string }`
  - `interface RunMessage { id: number; kind: 'request' | 'refine'; text: string; tag: string; context?: SentContext; files?: number; error?: string }`
  - `interface Run { id; task: TaskSpec; language: string; instruction: string; source: string; snapshot?: SelectionSnapshot; formulaTarget?: FormulaTarget; files: MaterialContext; messages: RunMessage[] }`
  - `contextLabel(snapshot: SelectionSnapshot, host): string`, using the spec's labels:
    - Word: `选区 · 240 字` / `Selection · 240 characters`;
    - Excel: the snapshot label;
    - target: `目标 <label>` / `Target <label>`;
    - pasted: `粘贴的文字 · N 字` / `Pasted text · N characters`.
  - `isEmptySelection(error: unknown): boolean` — message is `NO_SELECTION` or `EMPTY_RANGE`.
- The live run state in `Assistant` mirrors `Workbench`: `result`, `resultModel`, `editingTurns`, `generatedFrom`, `decisions`, `markupView`, `generationError`, `busy`, `written`, `notice`. `outdated` and `sourceStatus` are dropped. Port `generate()` from `Workbench`, minus input invalidation.
- `send(options?: { taskId?: string; language?: string })`:
  1. Lock with `operation.current`.
  2. Resolve the action: pinned, else the action button, else `chooseTask` after reading.
  3. Read the context per the spec.
  4. Build the run.
  5. Freeze the previous live run, if any.
  6. Call `generate`.
- Starters with `send: true` call `send({ taskId, language })`.
- Retry reruns the same `Run`, without reading again.

- [ ] **Step 1: Write the failing tests.** Use `createDemoBridge` with `mode: 'demo'`, and the demo model unless the test needs a stub.
  - Clicking `改写润色` shows a message tagged `改写润色` with the chip `演示 · 示例选区`. The chip opens a read-only view containing the sample text. A card titled `草稿` then appears.
  - Typing `哪个区域合计最高？` + Enter in Excel → the tag reads `表格问答`, and the card `回答` contains `华东`.
  - A bridge whose `readSelection` rejects with `NO_SELECTION`:
    - `改写润色` → the message shows `没有读取到内容…` and the model is not called (spy on `complete`);
    - `写一封邮件` → `起草内容` runs with no chip.
  - Pasting via "+ 粘贴文字" then `更正式` → `readSelection` isn't called, and the chip reads `粘贴的文字 · N 字`.
  - Stop during generation → the card shows `已取消生成。` with `重试`. Retry calls the model again without reading.
  - `ignores a second send while generating`: double Enter → one `readSelection` call.
  - Translate: Word `翻译成日文` → tag `翻译 → 日语`. The request's `targetLanguage` is `日语` (check the `complete` spy's messages).
- [ ] **Step 2: Run** `npx vitest run tests/assistant-send.test.tsx`. Expected: FAIL.
- [ ] **Step 3: Implement.**
  - The paste panel (`参考内容` / `Source text`) shows its count only from 25,000 characters, and today's over-limit error past 30,000.
  - Snapshot warnings and soft read errors show under the chip.
  - Focus stays in the composer. A new card scrolls into view above it, with `scrollIntoView({ block: 'nearest' })`. Focus moves to the card only if it was lost, as in `Workbench`'s `focusIsLost`.
  - `onBusyChange(active)` as in `Workbench`.
  - Results render as in `Workbench`: `WordTextPreview` for Word text, `<pre class="formula-text">` for formulas, `ReportPreview`, `TablePreview`, `<pre class="result-text">` otherwise.
  - Wrap the card in `ResultPanel`.
  - The thread is `<div role="log" aria-live="polite" aria-label="对话记录 / Conversation">`.
- [ ] **Step 4: Run** `npx vitest run tests/assistant-send.test.tsx tests/assistant-shell.test.tsx`. Expected: PASS.
- [ ] **Step 5: Commit** `Read the selection on Send and show each request and result`.

### Task 6: Applying results, frozen runs, New conversation and Redo as

**Files:**
- Modify:
  - `src/components/assistant/Assistant.tsx`
  - `src/components/assistant/ResultCard.tsx` (actions via `ActionFooter`)
  - `src/components/assistant/RunMessages.tsx` (frozen summary; Redo as menu)
- Test: `tests/assistant-write.test.tsx`

**Interfaces:**
- Consumes:
  - `needsConfirmation` (Task 2)
  - `writeOptions` (Task 3)
  - `ConfirmWrite` with `initialChoice`
- Produces:
  - `apply(kind: WriteKind, trigger: HTMLElement, choice?: 'column')`: prepare, then either commit immediately or open `ConfirmWrite`.
  - `freeze(outcome: 'written' | 'copied' | 'unused')`
  - `interface FrozenRun { id; messages: RunMessage[]; title: string; outcome; text: string; output: OutputKind; result: string }`
- The frozen summary card reads `<title> · 已写入 / 已复制 / 未使用` (`Written` / `Copied` / `Not used`) and has 展开 / 收起 (`Show` / `Hide`) and 复制 (`Copy`).
- After writing:
  - the card shows 已写入;
  - the footer notice shows the outcome or the plan's informational `warning`;
  - write buttons disable;
  - the action button returns to `auto`;
  - the snapshot is released.
- Redo as lists this app's other tasks as menu items named `换成 <label>` / `Redo as <label>`.

- [ ] **Step 1: Write the failing tests.**
  - `starter rewrite writes in two clicks`: 改写润色 → 替换选区. No dialog appears, the demo `onWrite` receives the text, and 已写入 shows.
  - Formula, empty cell (demo `B6`): 写入 销售汇总!B6 writes with no dialog.
  - A bridge stub whose formula plan has `overwrites: true` → a `dialog` named `写入公式？` appears, and 确认写入 commits.
  - 填充到下方… opens the dialog with the column choice checked.
  - Excel `table` → 创建新工作表 writes with no dialog.
  - `keeps the card live when the selection changed`: a `replace` that throws the `CHANGED` message → an alert with `目标内容或选区已经变化`, and 替换选区 is still enabled.
  - Discard → the summary `草稿 · 未使用`; 展开 shows the text.
  - A new request while a run is live freezes it (`… · 未使用`).
  - 新对话 clears the log, and the starters return.
  - Redo as: from a `rewrite` run, `换成 提炼摘要` produces a new message tagged `提炼摘要`.
- [ ] **Step 2: Run** `npx vitest run tests/assistant-write.test.tsx`. Expected: FAIL.
- [ ] **Step 3: Implement**, porting `prepare`, `commit`, `copy`, `download`, `dismissPlan` and `discard` from `Workbench`.
- [ ] **Step 4: Run** `npx vitest run tests/assistant-write.test.tsx tests/assistant-send.test.tsx`. Expected: PASS.
- [ ] **Step 5: Commit** `Apply a result in one click and keep earlier results in the thread`.

### Task 7: Review and refine (markup, editing, checks, Refine and chips)

**Files:**
- Modify: `src/components/assistant/ResultCard.tsx`, `src/components/assistant/Assistant.tsx`
- Test: `tests/assistant-review.test.tsx`, ported from `workbench-markup`, `workbench-conversation` and `workbench-result`

**Interfaces:**
- Consumes:
  - `markupOf` and `mergeMarkup` (`src/core/markup.ts`)
  - `checkFigures` (`src/core/figures.ts`)
  - `buildEditingFollowUp` and `appendEditingTurn` (`src/core/editing-conversation.ts`)
  - `chipsFor` (`src/components/workbench/chips.ts`)
  - `MarkupView`, `ReportEditor`, `TableEditor`
- Produces: the `'refine'` action. It is the default once a live result exists and isn't written, and it sends `buildEditingFollowUp(baseMessages, editingTurns, finalText, text)`. Refine chips call `send` with the action pinned to `'refine'` and the chip's `text`.

- [ ] **Step 1: Write the failing tests.**
  - A rewrite shows 修订 | 最终稿 and `N 处修改`. Rejecting a change makes 替换选区 write the merged text.
  - Figure check: `原文中的 2 个数字都已保留` for the demo rewrite.
  - After a result, the action button reads `操作：修改结果`. Typing `再短一点` sends a request whose last user message contains the current draft and `再短一点`. A new message tagged `修改结果` appears with no chip.
  - The chip `更简短` sends a refine.
  - Demo refine keeps the preview and shows `演示模型已保留当前预览…`.
  - 编辑 → editing a table cell updates the result. 可视化编辑 / 编辑 JSON toggle as in `workbench-result`.
  - After 替换选区, the action button returns to `操作：自动`.
- [ ] **Step 2: Run** `npx vitest run tests/assistant-review.test.tsx`. Expected: FAIL.
- [ ] **Step 3: Implement** by porting the markup, figure-check, edit-controls and `resultChecks` blocks from `Workbench`, minus the `outdated` lines.
- [ ] **Step 4: Run** `npx vitest run tests/assistant-*.test.tsx`. Expected: PASS.
- [ ] **Step 5: Commit** `Review tracked changes and refine a result from the composer`.

### Task 8: Word reports (files and Outline first)

**Files:**
- Modify: `src/components/assistant/Assistant.tsx`, `src/components/assistant/Composer.tsx`, `src/components/assistant/ResultCard.tsx`
- Test: `tests/assistant-report.test.tsx`, ported from `workbench-report-plan`

**Interfaces:**
- Consumes:
  - `MaterialsPicker` (`purpose="report"`)
  - `ReportPlan`
  - the `report-plan.ts` helpers (`reportPlanMessages`, `parseReportPlan`, `reportFromPlanMessages`, `applyReportPlan`, `citeReportSources`, `reportMessages`, `demoReportPlan`, `demoReportFromPlan`, `dropReportSources`)
- Produces:
  - "+" entry `参考文件…` / `Reference files…` (Word only), which shows the picker panel above the composer.
  - The chip `参考文件 · N` / `Reference files · N` is shown in the composer and on sent messages.
  - When the action is `report`, the composer `extra` slot shows a toggle button `先列提纲` / `Outline first` with `aria-pressed`.
  - The outline renders in the live card via `ResultPanel`'s `placeholder`, and `按提纲生成报告` builds into the same run.

- [ ] **Step 1: Write the failing tests.**
  - Attach files (stub `readMaterials` as `workbench-report-plan` does) → Auto routes `整理成文档` to `report`.
  - Outline first → the outline cards appear, with the heading `报告提纲`. 按提纲生成报告 → the report preview cites the files, and 插入报告 writes with no dialog.
  - A report without files shows no sources (`dropReportSources`).
- [ ] **Step 2: Run** `npx vitest run tests/assistant-report.test.tsx`. Expected: FAIL.
- [ ] **Step 3: Implement**, porting `makeReportPlan` and the `usesFiles` branch of `generate`. Drop the fingerprint-outdated logic, because a sent request is fixed.
- [ ] **Step 4: Run** `npx vitest run tests/assistant-*.test.tsx`. Expected: PASS.
- [ ] **Step 5: Commit** `Write Word reports from files, with an optional outline, in the thread`.

### Task 9: Layout, end-to-end tests and the packaged-app check

**Files:**
- Modify:
  - `src/components/assistant/assistant.css`
  - `src/styles.css` (import)
  - the e2e specs: `tests/e2e/workflows.spec.ts`, `complex-workflows.spec.ts`, `workbench-layout.spec.ts`, `shell-layout.spec.ts`, `dark-mode.spec.ts`, `workspace-language.spec.ts`
  - `tests/e2e/shell-helpers.ts` (add `send(page, text)` and `startWith(page, label)`)
  - `offline/verify-ui.mjs`, only if a selector it uses changed
- Test: the e2e specs above, plus `tests/assistant-shell.test.tsx` (`keeps the conversation across Settings`)

**Layout:**
- Pane: the thread fills the width with 12px side padding. Sent messages are right-aligned bubbles (`--surface`, max-width 85%). Cards are full width with 1px `--line` and 4px radius.
- The composer is sticky at the bottom (`position: sticky; bottom: 0`, `--bg`, top border), as `.conversation-composer.pinned` does. Before the first request it follows the starters.
- From 960px, `.assistant` is centred with `max-width: 760px`.
- Dark mode uses the tokens only. Previews keep `data-theme="light"` as today.

- [ ] **Step 1: Write the failing tests.**
  - Vitest `keeps the conversation across Settings`: after a result, open 模型设置 and go back; the card is still there.
  - Update the e2e flows:
    - Word: `改写润色` → `替换选区` → the demo document shows the text.
    - Excel: type a question → the answer; then the formula `计算 B2:B4 合计` with action `生成公式` → `写入 销售汇总!B6` with no dialog.
    - The 360px no-overflow check on the work page and Settings.
    - Dark mode screenshots of the assistant.
    - The language switch keeps the thread.
- [ ] **Step 2: Run** `npx playwright test --trace off tests/e2e/workflows.spec.ts`. Expected: FAIL before the layout and selector updates.
- [ ] **Step 3: Implement** the CSS and update the specs and helpers.
- [ ] **Step 4: Run** `npm run check && npx playwright test --trace off`. Expected: everything passes in Chromium and WebKit.
- [ ] **Step 5: Commit** `Lay out the assistant for panes and windows and update the end-to-end tests`.

### Task 10: Copy and docs touch-ups

**Files:**
- Modify:
  - `src/core/conversation.ts`: the "Verified plugin guidance" Workbench lines for Word and Excel, in both languages, now describe starters, Send reading the selection, and Apply on the card;
  - `tests/conversation.test.ts`, if it pins those lines;
  - `CHANGELOG.md` (Unreleased, both languages, following the existing entry style);
  - `PRODUCT.md` (Product Purpose: the flow sentence);
  - `src/components/GuidePage.tsx`, only if it describes Word or Excel steps that no longer exist.
- Test: `tests/conversation.test.ts`, `tests/guide-page.test.tsx`

- [ ] **Step 1: Update the tests that pin the changed copy, then the copy.**
- [ ] **Step 2: Run** `npx vitest run tests/conversation.test.ts tests/guide-page.test.tsx`. Expected: PASS.
- [ ] **Step 3: Commit** `Describe the new Word and Excel flow in Chat, the guide page and the changelog`.

### After the tasks

- [ ] Before/after gallery Artifact: Chinese and English, 360px and 1280px, light and dark. Shared with the user privately before the PR.
- [ ] Full verification: `npm run check`, `npm run format:check`, `npx playwright test --trace off`.
- [ ] Code review of the branch against the spec, then fix the findings.
- [ ] Push `feat/ppt-gpt6-pro-reasoning` and open the PR (base `main`). The body has a summary, the test plan, the pending real-Office checks, and the deferred items. Mention the gallery as "shared privately in the session".
