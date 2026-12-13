# One assistant box: a Copilot-style pane for Word, Excel and PowerPoint

Status: approved 2026-12-13 ("go, 1, yes") · phase 1 detailed below, phases 2–4 outlined

## Why

The user finds the add-in "too complex and difficult to use" and asked to learn from ChatGPT for Office and Microsoft 365 Copilot.

What those two do, from their own documentation (2026):

- **One sidebar, one prompt box.** ChatGPT uses one add-in for Word, Excel and PowerPoint. You type a request about the open file, "+" adds skills and apps, and "@" picks sheets in Excel. Copilot works the same way and has a model picker that defaults to Auto.
- **No separate "read" step.** You select text and say what to change.
- **Modes stay small.** Copilot in Excel has edit, plan and chat, with edit as the default. Copilot asks about audience, length and template before it builds a deck.
- **They edit the file directly.** OpenAI advises you to "duplicate the file first". Microsoft lists "preview changes, understand what was changed" as still to come. Our tracked-changes preview with per-change accept/reject is something neither has, so it stays.

Where ours is heavy today (the real Office pane at 360px, with a model set up):

- **You choose a tool before you can type.** Word has 5 tasks and Excel has 5. PowerPoint has 4 modes, with a second task switcher inside "Text". Chat is a separate page that can't see the document.
- **Too many clicks.** Rewriting a paragraph takes 4: 读取选区 → 生成预览 → 替换选区 → 确认写入. Translating takes 6. A question about selected Excel data takes 4, plus typing.
- **Word and Excel open on a form.** The form has a 30,000-character source box, a character counter, an instructions box, chips and a notes line about what gets sent.
- **Making a deck means filling in seven things first:** template, style, size, files, a brief and a page count, then a choice between Plan and Generate.

## Goals

1. **Type what you want.** Each app opens on one input box with a few starters. There's no task picker in the way.
2. **The selection is read when you press Send, never before.** The message you sent shows exactly what was read and sent.
3. **Results are cards in one conversation.** Replying refines the latest card. One click applies it, and the review stays: tracked changes and the figure check.
4. **Fewer clicks.** Rewrite 4 → 2, translate 6 → 2, an Excel question 4 → 0 (just type).
5. **Nothing lost.** Every current task, safety check, language and entry point keeps working. Rarely used controls move behind "+", a menu or the card's "⋯".
6. **Same quality.** The tuned prompts in `src/core/tasks.ts`, the parsers, the report-plan prompts and all Office write code stay as they are.

## Non-goals

- No agent that edits through tool calls or function calling.
- No change to model calls, the model settings page, the PPTX builder, file parsing or slide layout.
- No new model capabilities beyond one new Word task, 提问 (Ask), which the box needs so that a question isn't treated as a rewrite.

## Anti-goals (failures even if everything works)

- **Writing to the document without a click.** PRODUCT.md promises user-triggered reads and writes.
- **Reading the document before Send.**
- **A hidden action.** The user must always be able to see what Send will do.
- **A feature that's now harder to reach** than in v0.16.2 with no stated reason.
- **Horizontal scrolling or cut-off Chinese text** at 320–360px.
- **Breaking local or weaker models.** That rules out an extra model call to classify the request, and any dependence on JSON tool calling.

## Constraints

- **Hosts and widths.**
  - Office task pane: 320–480px wide, rendered by WebView2 or WKWebView.
  - Desktop window: 960px and wider.
  - Build target stays `es2020`, `safari15`.
- **Office versions.** Works with Office 2016 and later perpetual licences, via capability detection (`bridge.capabilities`, `supports()`).
- **Bridges.** The box must work with all three: the Office.js bridge (`src/office/bridge.ts`), the native standalone-window bridge (`src/offline/office.ts`, which has no `formulaTarget`) and the demo bridge (`src/office/demo.ts`).
- **Language and theme.** Chinese is the default and English is the other language. Every label goes through `t()`. Light and dark (`data-theme`).
- **Packaged app.** `offline/verify-ui.mjs` drives the packaged window in CI, and `tests/installer-ui-check.test.tsx` keeps its selectors honest. The work page keeps its sr-only h1, `Word 工作台` / `Excel 工作台` (`Word Workspace` / `Excel Workspace`), and the Settings, Back and language buttons.

## Approaches considered

1. **One assistant box (chosen).** A new composer-and-thread UI per app, on top of today's task engine. Starters and an action button choose among the existing task ids, deterministically. Chat folds in later.
   - Delivers the Copilot feel without changing what the model is asked.
2. **Declutter in place.** Keep the task tabs and trim the steps.
   - Smaller, but you'd still pick a tool first, so it misses the point.
3. **Full agent.** The model decides what to do and edits through tool calls.
   - Closest to Copilot, but many local and custom models can't call tools reliably, and it breaks the review-before-write promise.

## Decisions made with the user

- **Applying writes immediately ("1").** The result card *is* the preview, so clicking its primary button writes. The confirmation dialog appears only when the target cell already has content, or when the user chooses to fill a formula down a column (which can replace existing formulas).
  - A target that changed after reading is caught when writing, as today, and reported on the card.
  - This is not Copilot-style auto-writing: nothing is written until the user clicks.
- **Branches ("yes").** Phase 1 goes on `feat/ppt-gpt6-pro-reasoning`: its PR #23 is merged, and the branch was fast-forwarded to main. Phases 2–4 use new branches.

## Phase 1: Word and Excel

### Layout

```
┌ ◫ 三桥 AI ──────────── [✎] [DeepSeek ▾] [⋯] ┐   48px pane header
│                                              │
│  选中文字后从这里开始，或直接输入要求          │   empty state
│  [改写润色    让表达更清晰，保留原意        ]  │   starters
│  [提炼摘要    把长内容整理成重点            ]  │
│  [翻译成英文  保留术语与原文结构            ]  │
│  [起草内容…   从一个想法写出第一稿          ]  │
│  [写一份报告… 分节正文、要点与表格          ]  │
│                                              │
│ ┌──────────────────────────────────────────┐ │   composer, pinned
│ │ 输入要求，例如：更正式一些                 │ │
│ │ [+] [自动 ▾]                      [发送 ↑] │ │
│ └──────────────────────────────────────────┘ │
└──────────────────────────────────────────────┘
```

With a conversation, the thread replaces the starters:

```
│                      ┌ 改写润色 · 选区 240 字 ┐ │   your message (right)
│                      │ 更正式一些              │ │
│                      └─────────────────────────┘ │
│ ┌ 草稿 · 5 处修改          修订 | 最终稿   ✎ ⋯ ┐ │   result card
│ │ 本季度，~~我们的~~团队……                     │ │
│ │ ✓ 原文中的 2 个数字都已保留                   │ │
│ │ [替换选区 ▾]                        放弃      │ │
│ └──────────────────────────────────────────────┘ │
│  [更简短] [更正式] [通俗易懂] [保留术语]           │   refine chips
│ ┌──────────────────────────────────────────┐   │
│ │ 要怎么改？例如：再短一点                   │   │
│ │ [+] [修改结果 ▾]                  [发送 ↑] │   │
│ └──────────────────────────────────────────┘   │
```

- **Pane header.** The task switcher is removed. The header shows:
  - the mark;
  - the title 三桥 AI;
  - a New conversation icon button (`新对话`, shown once the thread has content);
  - the model menu;
  - the ⋯ overflow menu: Chat, Settings, Guide, language, and the demo's app switcher, all as today.
- **Desktop window (≥ 960px).** The top bar loses the task tabs. The thread and composer sit in one centred column, at most 760px wide.
- **Starters.** Full-width buttons, each with a label and one line of description (from `TaskSpec.description`). Shown only while the thread is empty.
- **Composer.** Pinned to the bottom of the pane, like Chat's. In a short pane it follows the starters until a conversation exists.

### Starters

| App | Starter | What it does |
|---|---|---|
| Word | 改写润色 Rewrite | Sends at once: `rewrite`, with the selection |
| Word | 提炼摘要 Summarize | Sends at once: `summarize`, with the selection |
| Word | 翻译成英文 Translate to English (Chinese UI) · Translate to Chinese (English UI) | Sends at once: `translate`, with that target language |
| Word | 起草内容… Draft… | Sets the action to `generate` and focuses the box with an example placeholder |
| Word | 写一份报告… Report… | Sets the action to `report` and focuses the box. The "+" menu offers reference files |
| Excel | 写公式… Formula… | Sets the action to `formula` and focuses the box |
| Excel | 解释公式 Explain a formula | Sends at once: `explain`, with the selection |
| Excel | 分析数据 Analyze data | Sends at once: `analyze`, with the selection |
| Excel | 新建表格… Create a table… | Sets the action to `table` and focuses the box |

Asking questions works by typing. Excel's `ask` and Word's new `ask` are chosen automatically (see Auto).

### The action button (the "pill")

A menu button at the left of the composer row. Its label is the action Send will run.

- **自动 Auto** is the default for a new request.
- **修改结果 Refine this result** becomes the default once a result card is live and hasn't been applied. It reverts to Auto when the result is applied, discarded or replaced by a new request.
- **The menu lists:**
  - 自动;
  - 修改结果, only while a result is live;
  - every task of the app: Word adds 提问; Excel's tasks are listed as they are.
- **Choosing a task pins it** for the next Send only; after sending, the button returns to its default.
- **Starters set the button the same way.**

The placeholder follows the action: today's per-task examples from `instructionPlaceholder`, plus 要怎么改？例如：再短一点 / *How should it change? For example: shorter* for Refine.

### Auto: choosing a task without a model call

`src/core/intent.ts` exports `chooseTask(host, text, context)`. `context` holds what was read on Send: whether there is a selection, whether it has formulas, and whether files are attached. It returns a task id plus extras: the translation target language, and a `reason` used in tests. The rules run in order, and the first match wins.

**Word**

1. Files attached → `report`.
2. 翻译 / 译成 / 译为 / translate → `translate`.
   - The target language comes from the text: 英文/英语/English → 英语; 中文/汉语/简体/Chinese → 简体中文; 繁体 → 繁体中文; 日文/日语/Japanese → 日语; 韩文/韩语/Korean → 韩语; 法文/法语/French → 法语; 德文/德语/German → 德语; 西班牙/Spanish → 西班牙语.
   - With no language named: CJK source → 英语, otherwise → 简体中文.
3. 摘要 / 总结 / 概括 / 提炼 / 要点 / summar / key points / tl;dr → `summarize`.
4. 报告 / report → `report`.
5. A question → `ask`. A question is text that ends in ？ or ?, or starts with 什么 / 为什么 / 怎么 / 如何 / 是否 / 哪 / 谁 / 能否 / what / why / how / which / who / when / where / does / is / are / can / should.
6. A selection → `rewrite`, with the text as the instruction.
7. Otherwise → `generate`, a draft inserted at the cursor.

**Excel**

1. 解释 / 什么意思 / explain → `explain`.
2. 公式 / 函数 / formula / function → `formula`.
3. A verb for making a table → `table`. The verb is 创建 / 新建 / 生成 / 做 / 建 / 制作 / create / make / build / generate, followed within 12 characters by 表 / 表格 / 清单 / 台账 / table / tracker / sheet.
4. 分析 / 趋势 / 异常 / 洞察 / analy / trend / insight / anomal → `analyze`.
5. A question (as for Word) → `ask`.
6. 计算 / 求和 / 合计 / 平均 / 占比 / calculate / sum / total / average / percent → `formula`.
7. Otherwise → `ask`.

**How the choice shows**

- The sent message is tagged with the chosen task, for example 改写润色, or 翻译 → 英语 for a translation.
- Its "⋯" offers **换成…** (*Redo as…*), on the live run only. It sends the same text again with the chosen task pinned, reading the context as Send does. It is not offered for Refine.

### Reading the context on Send

On Send, the box reads the context, then runs:

- **`formula`** captures the target with `bridge.formulaTarget()`, as today. Without `formulaTarget`, in the native window, it falls back to a read selection.
- **Every other task** calls `bridge.readSelection()`:
  - **A task that needs a source** (`needsSource`) can't run without a selection. With no selection, the sent message shows the bridge's error, for example 没有读取到内容。请先在文档中选中文字或单元格。, and nothing is sent to the model.
  - **Any other task** treats an empty selection as no selection. Other read errors are shown under the message, and the request runs without a source.
  - "Empty" means the two bridge messages for an empty selection, `NO_SELECTION` and `EMPTY_RANGE`, which `bridge.ts` exports.
- **"+ 粘贴文字" (*Paste text*)** opens a source panel above the box. When it has text, that text is the source and the selection isn't read. The panel keeps today's 30,000-character limit and error, and shows the count only within 5,000 characters of the limit.
- **"+ 参考文件…" (*Reference files…*, Word)** opens the `MaterialsPicker` panel above the box. Its chip reads `参考文件 · 3`. A file panel stays attached across requests until removed.
- **Sent messages show what was read** as a chip, for example 选区 · 240 字, 销售汇总!A1:D5 · 5 行 × 4 列, 目标 销售汇总!B6 · 表格 A1:D5, 粘贴的文字 · 1,240 字 or 参考文件 · 3.
  - The chip opens a read-only view of exactly that text.
  - Snapshot warnings, such as the native bridge's note about tables and fields in a Word selection, show under the chip.
- **Refine reads nothing.** It sends the current draft, recent turns and the new words through `buildEditingFollowUp`, as today.

### Runs and the thread

- **A run** is one task request plus its refinements. It is today's `Workbench` state for a single result:
  - the task, the source snapshot, the formula target, files, the report outline;
  - the result, the model label, `generatedFrom`, markup decisions, editing turns;
  - written, error and notice.
- **The thread** holds finished runs, which are frozen, and at most one live run.
  - A frozen run shows its messages and a one-line summary card: title, then 已写入 / 已复制 / 未使用 (*Written*, *Copied*, *Not used*).
  - The summary card expands to the read-only result with Copy.
  - A frozen run disposes its selection snapshot.
- **新对话 (New conversation)** clears the thread. It is disabled while a request is running.
- **Only the latest run is interactive.** A new request freezes the live run first.

### The result card

- **Header**
  - Title and count, from today's `resultTitle` and `resultCount`.
  - For a rewrite, the 修订 | 最终稿 switch and the reason when markup isn't available.
  - A small provenance line: the model name, or 固定演示样例 · 未调用 AI.
  - An **编辑** toggle. Editing works as today, including 可视化编辑 / 编辑 JSON for structured results.
- **Body.** As today: `MarkupView` with per-change accept/reject, `WordTextPreview`, the formula, `ReportPreview`, `TablePreview`, and the editors.
- **Checks.** As today: figures kept, missing or added, the format error and the dense-slide note.
- **Actions**
  - **Primary:** the write, using today's `mainWrite` labels: 替换选区, 插入到光标处, 插入报告, 创建新工作表, 写入 B6.
  - **Alternatives** in the split menu, as in today's footer: insert, copy, download.
  - **Excel formulas:** the menu adds **填充到下方…** (*Fill down…*) when the bridge has `formulaTarget`.
  - **No write available:** Excel answers and Word 提问 make Copy the primary. Word 提问 adds 插入到光标处 in its menu and never offers 替换选区.
  - **放弃 (Discard)** freezes the run as 未使用.
- **Refine chips** under the live card: today's `chipsFor(task)`. Each sends a Refine with the chip's text.
- **Generating** shows a pending card: 正在生成… · <model>. The composer's Send becomes **停止 (Stop)**.
- **Errors and stopped runs** show on the card with **重试 (Retry)**, which re-runs the same request.
- **Notices** after a write go in the card footer, as today.
  - The undo hint is 已写入 Office。需要恢复时，请使用 Office 撤销。
  - For a new sheet, the delete-the-sheet hint.
  - The write plan's informational warning, for example the Word formatting note.

### Writing (decision 1)

`src/core/write-policy.ts` exports `needsConfirmation(kind, plan, choice)`:

- `formula` into a target that already holds content (`plan.overwrites`) → confirm.
- The **填充到下方…** choice → confirm. The dialog shows `plan.choices` with the column choice preselected, plus its replace warning.
- Everything else → commit right after `prepareWrite`: replace, insert, report, new sheet, and a formula into an empty cell.

Other parts:

- **`WritePlan` gains `overwrites?: boolean`.**
  - `prepareExcelFormula` sets it when the target's formula or value is non-empty.
  - The native bridge sets it for `formula` when the target text is non-empty.
- **`ConfirmWrite` gains `initialChoice?: string`.**
- **Write failures** show on the card as today's `writeError`, and the card stays live. That includes `CHANGED`, a target that changed since reading.
- **After writing:**
  - the card shows 已写入;
  - its write buttons disable;
  - the source snapshot is released;
  - the action button returns to Auto.

### No model, demo and busy states

- **No model (Office or native).** The starters are replaced by a card:
  - 连接你的模型后即可开始。 / *Connect your model to get started.*
  - A **添加模型** (*Add a model*) button that opens Settings.
  - The composer is disabled.
- **Shared settings loading or unavailable.** The same card shows today's text: 正在读取共享模型设置… or 本机模型服务未就绪… / *Loading shared model settings…* or *The local model service isn't ready…*.
- **Demo.** The demo note and the sample-document picker stay above the thread, and change nothing else.
  - The demo model's fixed results work for every task, as today.
  - A demo refine keeps the preview and shows today's note.
- **Busy.** `onBusyChange(active)` is unchanged, so navigation is still locked while a request or write is running.

### Report outline

- When the action is `report`, the composer row shows a toggle chip, **先列提纲** (*Outline first*).
- With it on, Send makes an outline with `reportPlanMessages`. The card shows today's `ReportPlan` editor, and **按提纲生成报告** builds the report into the same card.
- Re-plan and restore behave as today. An outline is no longer marked outdated by edits to the source, because a sent request is fixed.

### Accessibility and language

- The thread is `role="log"` with `aria-live="polite"`, like Chat's.
- Each card is a `region` named by its title.
- The composer has a label: 输入要求 / *Your request*.
- Enter sends and Shift+Enter adds a line. IME composition is respected, as in `Conversation.tsx`.
- After Send, focus stays in the composer.
- When a result arrives, it scrolls into view above the pinned composer. Focus moves only if it was lost, for example from a disabled Stop.
- The action button's accessible name is 操作：自动 / *Action: Auto*.
- Every new string goes through `t()`. Chinese labels are checked at 320px.

### What stays where

- **PowerPoint.** `Workbench.tsx` keeps serving PowerPoint unchanged until phase 2 replaces it. `App` renders the new `Assistant` for Word and Excel.
- **Shared helpers.** Pure helpers move out of `Workbench.tsx` so both use them: `formulaSource`, `copyText`, result title and count, figure-check view, and `mainWrite` labels.
- **Chat.** The Chat page stays until phase 3.

## Phase 2: PowerPoint (outline)

- **Two starters replace the 4 modes:** 做一份 PPT (*Make a deck*) and 修改选中的页 (*Change selected slides*). Text tasks (outline, rewrite slide text, organise points) and charts become actions in the box.
- **Making a deck**
  - Attach files with "+", then describe the deck.
  - The page count comes from the description, default 8, and stays editable on the plan.
  - The slide plan appears in the thread, then you build, preview the whole deck, and insert or download it.
  - Template, style and size sit behind one 设计 (*Design*) button, with today's defaults.
- **Changing slides.** Select slides, describe the change, review the proposals, then apply.
  - Reading the slides happens on Send. There is no separate "Read slides and objects" step.
- **More tools.** The working-copy editor, backgrounds, themes and the chart builder stay under 更多工具 (*More tools*).
- **Cleanup.** The old `Workbench` text layout and its tests are deleted.

## Phase 3: Chat in the thread (outline)

- **Questions are answered in the same conversation.**
  - If there's a selection, they are answered with it.
  - Without one, they are answered generally, as Chat does today.
- **The separate Chat page and its navigation entry go away.**
- **The no-document guarantee is retired.** Chat's "receives no bridge" guarantee is replaced by the box's rule: reads only on Send, shown on the message.

## Phase 4: Guides and release (outline)

- Retake the English and Chinese illustrated guides (45 and 49 slides), the README and the Pages screenshots.
- Update the CHANGELOG.
- Release v0.17.0 when the user says.

## Testing (phase 1)

- **Unit tests**
  - `chooseTask` against a table of Chinese and English requests, for both hosts, with and without a selection.
  - Target-language parsing.
  - `needsConfirmation`.
- **Component tests (Testing Library) on `Assistant`**, ported from today's `workbench-*` tests where the behaviour carries over:
  - starter rewrite → 替换选区 in two clicks, with tracked changes and accept/reject;
  - translate;
  - an Excel question by typing;
  - a formula into an empty cell written without a dialog;
  - a formula into a filled cell asking first;
  - fill down;
  - a new sheet;
  - a report from files with the outline;
  - Refine;
  - Redo as;
  - Stop and Retry;
  - no model;
  - pasted text;
  - New conversation;
  - frozen runs;
  - an empty selection for a task that needs one.
- **End-to-end (Playwright, Chromium and WebKit)**
  - Update `workflows.spec.ts`, `complex-workflows.spec.ts`, `workbench-layout.spec.ts`, `shell-layout.spec.ts`, `dark-mode.spec.ts` and `workspace-language.spec.ts` for the new flows.
  - Keep the 360px no-overflow and dark-mode checks.
- **Packaged-app checks.** `tests/installer-ui-check.test.tsx` and `offline/verify-ui.mjs` keep passing.
- **Gallery.** A private before/after gallery Artifact (Chinese and English, 360px and wide, light and dark) goes to the user before the PR.

## Risks

- **Auto misfiles a request.** Mitigations:
  - the chosen task is always visible;
  - 换成… re-runs it as another task in one click;
  - the rules are covered by a table of real phrasings.
- **The guides and Pages screenshots go stale until phase 4.**
- **Real Office checks are still pending**, as for earlier phases:
  - the selection read on Send in Word and Excel;
  - the immediate write;
  - the overwrite confirmation.
