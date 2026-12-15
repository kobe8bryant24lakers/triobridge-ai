# One assistant box: a Copilot-style pane for Word, Excel and PowerPoint

Status: approved 2026-12-13 ("go, 1, yes") · phase 1 detailed below and shipped in #46 · phase 2 detailed below, approved 2026-12-13 ("go": the defaults) and shipped in #49 · phase 3 detailed below, approved 2026-12-14 ("go": the defaults) and shipped in #50 · phase 4 detailed below and approved 2026-12-14 ("go": the defaults)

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

## Phase 2: PowerPoint

Approved 2026-12-13: the user answered "go", which accepts the default for each decision below.

### What changes

PowerPoint opens on the same box as Word and Excel. Its four modes go away, along with the header's PPT 工作模式 (*PowerPoint mode*) menu:

- 素材生成 (*Create from files*);
- 编辑现有 (*Edit slides*);
- 数据图表 (*Charts*);
- 文案与大纲 (*Text*).

Everything they did keeps a home (see "Nothing lost").

```
┌ ◫ 三桥 AI ──────────── [✎] [DeepSeek ▾] [⋯] ┐
│                                              │
│  选中幻灯片后从这里开始，或直接输入要求        │
│  [做一份 PPT…   从想法和资料生成整套演示   ]   │
│  [修改选中的页   改文字、版式、背景或顺序   ]   │
│                                              │
│ ┌──────────────────────────────────────────┐ │
│ │ 例如：季度经营汇报，10 页，面向管理层      │ │
│ │ [+] [自动 ▾]                      [发送 ↑] │ │
│ └──────────────────────────────────────────┘ │
└──────────────────────────────────────────────┘
```

A deck in the thread, first as a plan:

```
│              ┌ 做一份 PPT · 参考文件 2 · 10 页 ┐ │   your message
│              │ 季度经营汇报，面向管理层         │ │
│              └──────────────────────────────────┘ │
│ ┌ 页面规划 · 10 页                     设计 ▾  ⋯ ┐ │   plan card
│ │ 1 封面  季度经营汇报                           │ │
│ │ 2 结论  收入同比增长 18% · 3 条要点             │ │
│ │ …                                              │ │
│ │ [按规划生成]                重新规划 · 恢复上一版 │ │
│ └────────────────────────────────────────────────┘ │
```

then, after 按规划生成 (*Build from the plan*), as the deck:

```
│ ┌ 演示稿 · 10 页                       设计 ▾  ⋯ ┐ │   deck card
│ │ [▣][▣][▣][▣] …                                 │ │
│ │ ┌─────────────── 第 2 页 ───────────────┐       │ │
│ │ └───────────────────────────────────────┘       │ │
│ │ [插入当前演示稿末尾 ▾]                    放弃   │ │
│ └────────────────────────────────────────────────┘ │
```

### Starters

| Starter | What it does |
|---|---|
| 做一份 PPT… *Make a deck…* | Sets the action to `deck` and focuses the box with an example placeholder. "+" offers reference files. |
| 修改选中的页 *Change selected slides* | Sets the action to `slides` and focuses the box. It needs words, so it doesn't send at once. |

The empty state's line reads 选中幻灯片后从这里开始，或直接输入要求 / *Select slides and start here, or just type a request*.

### Actions and Auto

The pill lists:

- 自动 (*Auto*);
- 修改结果 (*Refine*), while a result is live;
- the six actions below.

| Action | Reads on Send | Card |
|---|---|---|
| `deck` 做一份 PPT *Make a deck* | Nothing from the presentation; the attached files | The plan, then the deck |
| `slides` 修改选中的页 *Change selected slides* | The selected slides, or the whole deck (see Scope) | The proposal |
| `outline` 演示大纲 *Presentation outline* | Nothing; pasted text if there is any | Text card with 创建幻灯片 (*Create slides*) |
| `rewrite` 改写文案 *Rewrite slide text* | The text selected inside a slide, or pasted text | Text card with 替换选区 (*Replace selection*) |
| `organize` 整理要点 *Organize key points* | The same as `rewrite` | Text card with 替换选区 |
| `chart` 数据图表 *Chart* | Nothing from the presentation; data from attached files or pasted text | The chart |

Where the prompts come from:

- `outline`, `rewrite` and `organize` keep today's prompts from `TASKS.powerpoint`.
- `deck`, `slides` and `chart` keep the prompts and parsers of `DeckGenerator`, `PresentationEdit` and `DataChart`.

`chooseTask('powerpoint', text, context)` picks an action from the words, before anything is read. The first matching rule wins:

1. **Deck words** → `deck`. In Chinese: 做, 生成, 制作 or 创建 together with PPT, 演示, 幻灯片 or 汇报 ("做一份", "一套"). In English: "make", "create" or "build" together with "deck", "presentation" or "slides".
2. **Chart words** → `chart`: 图表, 柱状图, 折线图, 饼图, chart, graph, plot.
3. **Outline words** → `outline`: 大纲, 提纲, outline, agenda.
4. **Organize words** → `organize`: 整理成要点, 归纳, 要点, bullet points, organize.
5. **Text-only words** → `rewrite`: 改写, 润色, rewrite or polish, with no word that names slides.
6. **Files attached** → `deck`.
7. **Anything else** → `slides`. Examples: 更简洁, 统一字体, 背景换成深蓝, "make slide 3 shorter".

**Page count.** Read from the words: "10 页", "十页", "10 slides", "a 10-slide deck". The default is 8, within the plan's 2–20.

**Scope.** `slides` reads the selected slides by default. It reads the whole deck in two cases:

- the words say 整份, 整套, 全部, 所有页, 每一页, "whole deck", "all slides" or "every slide";
- the words name slide numbers: 第 3 页, "slides 2–4".

### Reading on Send

- **`slides`** reads with `presentation.read(scope)`. The message shows what was read, for example 选中的 2 页 · 14 个对象 (*2 selected slides · 14 objects*) or 整份 12 页 · 60 个对象 (*Whole deck, 12 slides · 60 objects*).
  - Today's local background commands keep their rule. A cross-slide background preview may read the whole deck locally, but only what the message shows is sent to the model.
- **`rewrite` and `organize`** read with `readSelection`, which needs text selected inside a slide. If there is no text selection (for example, slides are selected in the thumbnail pane), the message shows the read error and one button, 改为修改选中的页 (*Change the selected slides instead*). It sends the same words as `slides`.
- **Nothing to read.** If `slides` finds nothing to read, or Office can't read slides, the message shows the error with 重试 (*Try again*), as in phase 1.

### The plan card (`deck`)

- **Send makes a plan** with today's `planMessages`. The card shows today's `SlidePlan` editor: for each slide, its takeaway, layout and points. Slides can be added, removed and reordered, and the page count changed.
- **按规划生成 (*Build from the plan*)** builds into the same card with `planDeckMessages`. The plan then folds under the deck (页面规划, collapsed), as today.
- **重新规划 (*Plan again*) and 恢复上一版 (*Restore previous plan*)** work as today.
- **Plan first.** Decision P2-1 covers whether the plan comes first.

### The deck card

The inside is today's preview, unchanged:

- the thumbnails;
- the current slide, with arrow-key navigation;
- the inspector with each slide's fields;
- a local picture for one slide;
- themes, layout and review.

Around it:

- **设计 ▾ (*Design*)** opens today's three panels:
  - 模板 (*Template*): a file, the last template, or the open presentation;
  - 风格 (*Style*);
  - 尺寸 (*Size*).

  The panels include 带入徽标和背景 (*Include logos and backgrounds*), and the defaults are today's. A change re-renders the preview; nothing goes to the model. The button is on the plan card too, so the design can be set before building.
- **The write bar.** 插入当前演示稿末尾 (*Append to current deck*) is the main button. Behind its arrow:
  - 插入到选中页后 (*Insert after selected slide*);
  - 在 PowerPoint 中打开 (*Open in PowerPoint*);
  - 下载完整 PPT (*Download full deck*);
  - 在工作副本中继续编辑 (*Continue editing in a working copy*), which opens More tools › 工作副本.
- **A reply refines the deck** with today's `buildEditingFollowUp`.
- **Changing the files after a build** marks the deck outdated, and export waits for a rebuild, as today.

### The proposal card (`slides`)

- **Today's proposal review**, showing:
  - the summary;
  - each change with its before and after and a checkbox;
  - a slide-order change with its own checkbox;
  - structure actions;
  - the page previews.
- **应用 (*Apply*)** writes the checked changes (see Writing). Afterwards the card says what was applied, and the next request reads again.
- **A reply refines the proposal.** Refinements build on the original read, as today.

### The chart card (`chart`)

- **Send asks the model for a chart recommendation** from the data, as 根据当前数据推荐图表 does today. The card shows the chart with its settings and today's data checks: zero, negative and missing values, and the pie rules.
- **插入可编辑图表 (*Insert editable chart*)** appends an editable chart. 下载图表 PPT (*Download chart slide*) is behind its arrow.
- **A reply revises the recommendation**, as today. The manual builder stays in More tools (decision P2-3).

### Text cards

`outline`, `rewrite` and `organize` use phase 1's text card:

- 创建幻灯片 appends the outline's slides;
- 替换选区 replaces the selected text;
- 复制 (*Copy*) is always there.

Rewrite keeps phase 1's quick chips.

### Writing in PowerPoint (decision 1, applied)

- **Writes at once,** reversible with Office Undo:
  - inserting the deck, at the end or after the selected slide;
  - opening it as a new presentation;
  - 创建幻灯片 (*Create slides*);
  - 替换选区 (*Replace selection*);
  - 插入可编辑图表 (*Insert editable chart*);
  - 应用 (*Apply*) for text and object changes.
- **Asks first:** 应用 that changes the deck's structure, by reordering slides or adding, splitting or deleting slides (decision P2-2).
- **A write that fails** keeps the card and shows the error. If an insert may have written some slides before failing, the card asks you to check, as today.

### The "+" menu

- **参考文件… (*Reference files…*)** opens today's picker above the box, with its pictures option. Files stay attached across requests until removed, as in Word.
- **粘贴文字… (*Paste text…*)**, as in Word and Excel.
- **使用 GPT-6 Pro 推理 (*Use GPT-6 Pro reasoning*)** is a checkable item with today's note on cost, shown only for models that support it. While it's on, it applies to every PowerPoint request.
- **更多工具… (*More tools…*)**.

### More tools

A page inside the pane, with ← back to the conversation. It holds today's components unchanged:

- **页面工具 (*Slide tools*).** Today's Edit slides page on the open presentation. It covers:
  - reading slides and editing their text directly;
  - layout;
  - find and replace;
  - fonts and accent;
  - comments;
  - saved recipes;
  - themes and backgrounds.
- **工作副本 (*Working copy*).** Open a .pptx, or the generated deck, and edit it as today. That includes the choice between keeping my copy and starting a new copy from the preview, and downloading.
- **图表工具 (*Chart builder*).** Today's Charts page.

### Nothing lost

| Today | New home |
|---|---|
| Mode menu and tabs | Gone; the actions are in the pill |
| 演示要求 brief; page count (default 8) | The words; the count comes from them (default 8) and can be changed on the plan |
| Sources picker, shared across modes | "+" 参考文件…, shared across requests |
| 规划页面 / 生成整套 PPT | Send makes the plan; 按规划生成 builds (P2-1) |
| Plan again, restore the previous plan, plan folded after a build | Plan card, as today |
| Template, style, size, logos and backgrounds, last template, the open presentation as template, the size-mismatch message | 设计 ▾ on the plan and deck cards |
| Preview, inspector, a local picture on one slide, themes, layout, review | Deck card |
| Refining the deck by conversation | Replies (修改结果) |
| Append, insert after the selected slide, open, download, working copy | The deck card's write bar |
| Export blocked after the files change | Deck card |
| Edit slides: the scope choice and the read button | Scope from the words; Send reads |
| Proposal, per-change choice, order, structure, previews, follow-ups, local background commands, protection against a changed presentation | Proposal card |
| Slide tools: text editor, layout, find and replace, fonts, accent, comments, recipes, findings, themes and backgrounds on the open deck | More tools › 页面工具 |
| Working copy: open a file, the generated copy, switching between copies, keeping or replacing a copy, downloading | More tools › 工作副本 |
| Charts: data, recommendation, manual settings, validation, insert and download | Chart card for the recommendation; More tools › 图表工具 for the manual builder |
| 文案与大纲: outline, rewrite and organize; reading the selection; 创建幻灯片; 替换选区 | Actions and the text card |
| GPT-6 Pro reasoning | The "+" menu, when the model supports it |
| Progress line with 停止 | The box's busy state and Stop |
| Notices | On the card or the message |
| Demo examples | As in Word and Excel |

### What's removed

- **The PowerPoint mode menu,** and `PresentationWorkspace`'s pages for 素材生成 and 文案与大纲. Their contents move to cards.
- **`Workbench.tsx`,** which is then unused, together with `WorkbenchHeader`, `workbench/SourceRow` and `workbench/Instructions`.
  - Tests of behaviour that is gone are deleted.
  - Tests of shared helpers move to the helpers' own test files.

### How it's built

- **One pane for all three apps.** `Assistant` serves all three. PowerPoint adds three run kinds, `deck`, `slides` and `chart`, whose cards wrap today's components.
  - Each component gets a controlled entry: it starts from a sent request and takes replies, with its own input form hidden.
  - Its prompts, parsers, the PPTX builder and every Office write stay unchanged.
- **PowerPoint code in its own folder.** The PowerPoint send paths and cards live in `src/components/assistant/powerpoint/`, so `Assistant.tsx` grows little.
- **Some state belongs to the pane, not a card:** the design settings, the files, the Pro setting and the working copy.

### Decisions made with the user (approved defaults in bold)

1. **P2-1 Plan first.** **Send on a deck request shows the slide plan, and 按规划生成 builds.** The alternative: Send builds at once, with a 先规划页面 (*Plan first*) toggle like reports' 先列提纲.
2. **P2-2 Asking before a write.** **Only 应用 that reorders, adds, splits or deletes slides asks first.** Inserting a deck, 创建幻灯片, inserting a chart, and text or object changes write at once. Today, inserting a deck and an edit that touches several slides also ask.
3. **P2-3 Charts.** **The 数据图表 action makes a chart from your data with the model's recommendation, and the manual builder is in More tools.** The alternative: charts only in More tools.

### Testing (phase 2)

- **Unit.** `chooseTask` for PowerPoint against a table of Chinese and English phrasings, plus the page count and scope read from the words.
- **Component tests on `Assistant` for PowerPoint:**
  - a deck from Send: plan, build, and an insert that writes at once;
  - a slide change: read on Send with the scope on the message, applied at once, with structure changes asking first;
  - the text actions;
  - a chart;
  - a text request when slides, not text, are selected;
  - Stop and Retry;
  - the "+" menu: files and Pro;
  - More tools;
  - a language switch;
  - no model.
- **Existing component tests.** The tests of `DeckGenerator`, `PresentationEdit`, `DataChart` and their parts keep running against those components.
- **End-to-end.** Port the PowerPoint specs to the box and More tools: `slide-plan`, `presentation-workflows`, `generated-working-copy`, `generated-slide-editing`, `deck-generation-timeout` and `ppt-layout`, and the PowerPoint parts of `workflows`, `complex-workflows`, `shell-layout`, `workbench-layout`, `dark-mode` and `workspace-language`. Keep the 360px no-overflow and dark-mode checks.
- **Packaged app.** The pane keeps its sr-only heading, PowerPoint 工作台.
- **Gallery.** It goes to the user before the PR.

### Task order

Each task leaves the whole suite green.

1. **Auto for PowerPoint:** the actions, page count and scope. Pure code with unit tests.
2. **Controlled entry points** on `DeckGenerator`, `PresentationEdit` and `DataChart`, with today's pages unchanged.
3. **The box for PowerPoint:**
   - starters, the pill, the "+" menu with Pro and More tools, and the text actions;
   - More tools holds today's four pages for now;
   - App switches PowerPoint to the box, and the header's mode menu goes.
4. **Deck runs:** the plan card, the deck card, 设计, replies and writes.
5. **Slide-change runs:** scope, the proposal card, Apply, replies, and the text-or-slides mismatch.
6. **Chart runs.**
7. **More tools in its final shape:**
   - 页面工具, 工作副本 and 图表工具 remain;
   - the Create from files and Text pages leave;
   - the Workbench is deleted, and its tests are ported or retired.
8. **Docs:** Chat's guidance, the guide page, PRODUCT.md and the changelog.

## Phase 3: Chat in the thread

Approved 2026-12-14: the user answered "go", which accepts the default for each decision below.

The approved outline:

- **Questions are answered in the same conversation.**
  - If there's a selection, they are answered with it.
  - Without one, they are answered generally, as Chat does today.
- **The separate Chat page and its navigation entry go away.**
- **The no-document guarantee is retired.** Chat's "receives no bridge" guarantee is replaced by the box's rule: reads only on Send, shown on the message.

### What changes

The Chat page and its 对话 (*Chat*) entry go away. The pane's menu and the top bar from 960px keep 设置 (*Settings*) and 指南 (*Guide*). Questions are answered in the box's thread instead, in all three apps:

- **A question reads on Send, like any request.** With something selected, the answer comes from it, and the message shows what was read. With nothing read, the question is answered generally, with the guidance Chat has today (P3-2).
- **对话 (*Chat*) never reads.** It's a new action for asking without the document. It's a starter in each app, and an entry in the action menu and in 换成… (P3-3).
- **Follow-ups keep the conversation.** After an answer, the box shows 追问 (*Follow up*). Send asks with the earlier questions and answers, and earlier answers stay readable (P3-1).
- **PowerPoint answers questions.** Today a question there goes to 修改选中的页 (P3-4).

```
┌ ◫ 三桥 AI ──────────── [✎] [DeepSeek ▾] [⋯] ┐
│                ┌ 提问 · 选区 · 86 字 ┐        │   your message
│                │ 这段的重点是什么？   │        │
│ ┌ 回答 ──────────────────────── [复制] ┐     │   an earlier answer, open
│ │ 1. 第一阶段已完成……                  │     │
│ └──────────────────────────────────────┘     │
│                ┌ 追问 · 含前 1 轮问答 ┐       │   a follow-up
│                │ 第二点展开说说       │       │
│ ┌ 回答 · 980 字符 ─────────── [复制 ▾] ┐     │   the live answer card
│ │ ……                                    │     │
│ └──────────────────────────────────────┘     │
│ ┌──────────────────────────────────────────┐ │
│ │ 继续提问，例如：举个例子                  │ │
│ │ [+] [追问 ▾]                      [发送 ↑] │ │
│ └──────────────────────────────────────────┘ │
└──────────────────────────────────────────────┘
```

### Nothing lost

What Chat has today, and where it is in the box:

- **Model menu** → the box's model menu.
- **清空对话 (*Clear chat*)** → 新对话 (*New conversation*).
- **Its three suggestions** (插件怎么用, 梳理 PPT 思路, 聊聊其他问题) → the 对话… starter.
  - The box's example under it: 这个插件怎么用？ in Word and Excel, 帮我梳理一份 PPT 的思路 in PowerPoint.
- **Recent history,** 7 question-and-answer pairs within 150,000 characters → follow-ups (P3-1).
- **Its guidance** (how the plugin works, help planning a deck) → the general path (P3-2), rewritten for the box.
- **Stop and Retry** → the box's Stop, and Retry on a failed card.
- **The 4,000-character limit** → the box's, also 4,000.
- **The 100,000-character limit on an answer** → kept for answers.
- **Formatted answers** → answer cards use the same renderer, `WordTextPreview`.
- **Every answer stays on screen** → earlier answers stay open (P3-1).
- **The boundary note and the retention note** → P3-5.

### How it's built

- **The general path.** `src/core/conversation.ts` keeps Chat's guidance and its history trimming, rewritten for the box.
  - The guidance describes the box, Settings and Guide. The Chat page, the "Workbench" and "separate histories" leave it.
  - It says that nothing from the document was read for this question, and that nothing is written until a write button is clicked.
  - `replyToConversation` and Chat's "conversation mode" framing go.
- **One prompt per Send.**
  - Something read: the app's ask prompt from `tasks.ts`, unchanged (Goal 6).
  - Nothing read, or 对话: the general path's prompt.
- **Ask in all three apps.**
  - Word: 提问 as today.
  - Excel: 表格问答 becomes 提问 (*Ask*), as in Word, and no longer blocks without a selection. Its prompt for a read range is unchanged.
  - PowerPoint: gains 提问, with Word's prompt.
- **An answer's buttons.** Copy is the main action for every answer, in every app, and Word keeps 插入到光标处 (*Insert at cursor*) beside it.
  - An answer never offers 替换选区 (*Replace selection*).
  - Today only Word's answers are kept from it. A PowerPoint answer about selected slide text would offer to replace that text.
- **A run carries its chain.** A follow-up's run holds the earlier questions and answers as text, trimmed when sent.
  - Earlier reads aren't sent again. Each Send reads afresh, or, in a 对话 chain, not at all.
- **The Chat page goes:** `Conversation.tsx` and its styles. `'conversation'` leaves `Page`, and App drops `conversationBusy`.
- **Demo:** the demo model gives a sample answer on the general path and to follow-ups, labelled as a sample.

### Routing (my calls)

- **PowerPoint:** a question takes only what used to fall through to 修改选中的页.
  - Outline, deck, chart, agenda, organize, rewrite, and files → deck keep their order, and each wins over a question. "能帮我做一份季度汇报 PPT 吗？" still plans a deck.
  - "这页讲清楚了吗？" is answered.
- **Word and Excel:** unchanged.
- **Chat's three suggestions** go into the intent table for all three apps, as typed.
  - Auto doesn't take them all as questions. For example, "这个插件怎么用？请介绍主要功能和操作步骤。" makes a draft in Word.
  - That's why they live behind the 对话… starter.

### Decisions made with the user (approved defaults in bold)

1. **P3-1 Follow-ups.** **After an answer, Send asks a follow-up (追问) with up to 7 earlier question-and-answer pairs within 150,000 characters, as Chat does. It reads on Send like any request. Earlier answers stay open in the thread.**
   - This is a deliberate exception to Goal 3, for answers only. Drafts, reports, tables, decks and charts are still refined by a reply.
   - Once an answer is inserted, the default goes back to 自动 (*Auto*), as for a written draft.
   - The alternative: a reply refines the answer like any card, and each question starts fresh.
2. **P3-2 Questions with nothing read.** **They're answered on the general path with Chat's guidance, in all three apps. Excel stops asking for a selection first.**
   - The alternative: Word answers without the guidance, as today, and Excel still asks for a selection.
3. **P3-3 Asking without the document.** **A 对话 (*Chat*) action never reads.** It's a 对话… starter in each app, and an entry in the action menu and in 换成…. Its follow-ups don't read either.
   - The alternative: no such action. To keep the document out, select nothing first.
   - That's hard in PowerPoint, where the current slide usually counts as selected, and Excel always has an active cell.
4. **P3-4 What a PowerPoint question reads.** **The selected text. With no text selected, the text of the selected slides: titles and text boxes, shown as 选中的 N 页. With neither, nothing.**
   - The alternative: selected text only, as 改写 does, so a question about a slide needs its text selected.
5. **P3-5 Chat's two notes.** **Both go. The message shows what each Send read, and a follow-up's message also says how many earlier pairs went with it (含前 2 轮问答).**
   - The alternative: keep the retention note under the box: 发送时会将问题及近期对话发送给所选模型。记录仅保留在当前窗口，刷新后清空。

### Risks (phase 3)

- **Excel answers a question about something else from the selected data**, because Excel always reads its selection. 对话 asks without it.
- **A question misfiled by Auto**, as in phase 1. The tag on the message shows the task, and 换成… re-runs it as 提问 or 对话.

### What's removed

- **The Chat page:** `src/components/Conversation.tsx`, its styles, its navigation entry, and `replyToConversation`.
- **Tests:**
  - `tests/conversation-ui.test.tsx` is retired. What carries over is ported to `assistant-*` tests: the suggestions as a starter, Stop, Retry, the limit, the history and New conversation.
  - `tests/assistant-chat-visit.test.tsx` is ported to a visit to Settings.
  - `tests/conversation.test.ts` is rewritten for the general path. Its no-bridge assertions become box tests: a general question sends no document text, and 对话 never calls a read.
  - `tests/shell.test.tsx`, `tests/page-focus.test.tsx` and `tests/app.test.tsx` drop Chat from their page lists.
  - `tests/e2e/pages-layout.spec.ts` moves Chat's 320px, long-answer and language checks to answers in the box. `tests/e2e/shell-layout.spec.ts` drops the Chat entry.
- **Unchanged:** `offline/verify-ui.mjs` and `tests/installer-ui-check.test.tsx` use only 模型设置 and 返回工作台, which Settings and the Guide keep.

### Testing (phase 3)

- **Unit.**
  - The intent table: PowerPoint questions in both languages, and Chat's three suggestions in all three apps.
  - The general path's messages: the guidance and the app's name, history trimmed to 7 pairs and 150,000 characters, and no document text.
  - An answer's buttons in all three apps.
- **Component tests on `Assistant`:**
  - a question with a selection in each app, with the message showing what was read;
  - a question with nothing read: no document text sent, and the guidance sent; Excel without a selection;
  - 对话 never reads, in each app, and neither do its follow-ups;
  - follow-ups: the history sent, the 含前 N 轮问答 chip, earlier answers open, Stop and Retry, New conversation clearing the chain, 换成… on a follow-up, and an insert turning the default back to 自动;
  - PowerPoint: the selected text, then the slides, then nothing. An answer never replaces slide text;
  - the demo model, a language switch, and no model.
- **Shell.** The menu and the top bar list Settings and Guide; focus lands on page titles; a visit to Settings keeps the thread.
- **End-to-end.** Answers in the box at 320px and 360px in both languages, a long answer, dark mode, and the navigation without Chat.
- **Packaged app.** The unchanged checks keep passing.
- **Gallery.** It goes to the user before the PR.

### Task order

Each task leaves the whole suite green.

1. **Routing:** PowerPoint questions, and the suggestion rows.
2. **The general path:** `conversation.ts` for the box, with its tests.
3. **Ask in all three apps:** PowerPoint's read, Excel without a selection, an answer's buttons, and the general path when nothing was read.
4. **对话:** the action, the starter and 换成….
5. **Follow-ups:** 追问, the chain, the chip, and earlier answers left open.
6. **The Chat page goes:** AppHeader, App and `Conversation.tsx`, with their tests ported or retired.
7. **Docs:** the in-app guide, PRODUCT.md and the changelog (Unreleased, both languages). The README, the illustrated guides and the Pages screenshots wait for phase 4.

## Phase 4: Guides, README, Pages and release

Phases 1–3 changed every screen that the guides, the README and the homepage show. Phase 4 retakes and rewrites them, then prepares v0.17.0. The release ships only on the user's word.

### What's stale today

- **The illustrated guides** (v0.16.0): English, 45 slides with 27 screenshots; Chinese, 49 slides with 29. They teach:
  - task menus and the four PowerPoint modes (素材生成, 编辑现有, 数据图表, 文案与大纲);
  - preview-then-confirm writing;
  - the Chat page.
- **The README**, in both languages. "Working with documents" and the guide line describe previews, confirmed writes and 编辑现有.
- **The homepage** (`docs/index.html`, `docs/zh-CN.html`):
  - `workbench.png`, which both homepages share, shows the old workbench. The three app previews (`office-word.webp`, `office-excel.webp`, `office-powerpoint.webp`) are drawings of a book, a sheet and a deck, with no interface in them;
  - the features list 表格问答 and material folders;
  - the four steps end with "Review the preview" and "Confirm the destination".
- **`docs/POWERPOINT.md`**, the Chinese PowerPoint guide, is written for 素材生成 and 编辑现有.
- **`docs/TESTING.md`** keeps dated records, which stay as written. Its 跨版本 Office 验收清单 predates the box.

### Decisions made with the user (approved defaults in bold)

The user answered "go" on 2026-12-14, accepting all five defaults. One correction followed the same day: the three app previews turned out to be drawings with no interface, so P4-2 retakes `workbench.png` only.

1. **P4-1 The illustrated guides.** **Rebuild both around the box, in the current deck design, at about 30–34 slides per language.**
   - Each slide covers one job, with a fresh screenshot and notes (steps and sample prompts).
   - Kept, with updated text: the workshop sample data, the linked Contents slide, installation, model settings and troubleshooting.
   - Removed: the slides for screens that are gone. These are the task and workflow choosers, the four modes, preview-then-confirm and the Chat page.
   - The alternative: keep the 45- and 49-slide structure, retake each screenshot and rewrite slide by slide, turning each removed screen into a slide on its replacement.
2. **P4-2 The homepage.** **Retake the workbench screenshot to show the box, and rewrite both homepages' text.** (Corrected after approval: the three app previews are drawings with no interface, and they stay.)
   - The features are rewritten around what you ask for in each app, plus "Ask and follow up".
   - The four steps become: Connect a model, Select and send, Check the card, Write. Undo reverses a write. A formula over a filled cell, Fill down and slide reorders ask first.
   - The alternative: retake the images only and keep the text.
3. **P4-3 The README and `docs/POWERPOINT.md`.** **Rewrite both READMEs' "Working with documents" around the box, and update the guide lines' slide counts. Rewrite `docs/POWERPOINT.md` for the box:**
   - the two starters;
   - the plan and deck cards;
   - Change selected slides;
   - Chart;
   - More tools.

   The alternative: the README only, with `POWERPOINT.md` left for later.
4. **P4-4 `docs/TESTING.md`.** **Keep the dated records. Replace the 跨版本 Office 验收清单 with the box's checks from phases 1–3, for the pending real-Office runs on Mac and Windows.** The alternative: leave TESTING.md as it is.
5. **P4-5 The release.** **v0.17.0 is a separate release PR after phase 4 merges, following the release convention:**
   - versions in `package.json`, `package-lock.json` (two fields) and `offline/app/package.json`;
   - the download links in both READMEs and on both homepages;
   - the CHANGELOG heading, in both languages.

   **Each of these waits for its own word from the user: merging the release PR, tagging, and publishing the four installers. Running the TESTING.md checklist on one Mac and one Windows machine first is recommended.** The alternative: release without the real-Office run, as for v0.16.x.

### Proposed guide outline (P4-1)

English numbering; the Chinese guide keeps its extra slides where they still apply.

- **Getting started:**
  - cover and contents;
  - your first request (select a sentence in Word, 改写润色, 替换选区);
  - opening the pane or window on Windows, and on Mac;
  - what happens at each step: Send reads, the card shows the result, the write button writes, Undo reverses.
- **Model settings:** connect a model; match the protocol; share settings across apps.
- **The box:**
  - starters and Auto;
  - the action button and 换成…;
  - + for pasted text and files;
  - the thread and New conversation.
- **Word:**
  - a rewrite as tracked changes;
  - summarize, translate or draft;
  - a report from files, outline first;
  - insert or replace.
- **Excel:** a formula into its cell; Fill down; explain a formula; analyze; a new sheet.
- **PowerPoint:**
  - make a deck: the plan card, then build, then append or insert;
  - template and style;
  - change selected slides, and what asks first;
  - a chart from data;
  - outline, slide text and key points;
  - More tools.
- **Ask and follow up:**
  - asking with or without a selection;
  - 对话;
  - 追问 and 含前 N 轮问答;
  - PowerPoint questions.
- **Troubleshooting:** a response cut short; a failed write; connection and installation; before sharing.

### How it's built (my calls)

- **Screenshots** come from the app with an office-mode harness, as for v0.16.0. It renders `App` with a bridge that holds the workshop data and routes the model to canned replies. It runs in both languages at the guides' pane width, and the harness is never committed.
- **The decks** are rebuilt from the git copies of the v0.16.0 decks. They reuse those decks' masters, layouts, slide designs and fonts. The editing is done with python-pptx in a scratch environment.
- **Checks:**
  - every slide is rendered to PNG (LibreOffice, with the CJK fonts configured) and reviewed as a contact sheet;
  - every quoted UI label in the slides and notes must exist in the app's current strings, in its language;
  - English slides keep 文A out of their text.
- **`workbench.png`** keeps its name and size (1440×877), and both homepages keep sharing it, in Chinese as today. `tests/pages.test.mjs` and `tests/pages-e2e` keep checking it.

### Testing (phase 4)

- `npm run test:pages`, and `tests/pages.test.mjs` with any homepage text it pins updated.
- The label check and the contact sheets above.
- Both decks opened in desktop PowerPoint for Mac, which is installed here, to check that no repair prompt appears. This has been unverified since v0.15.0.
- A private before/after gallery: the old and new slides, homepages and README sections.

### Task order (phase 4)

1. The screenshot harness and the captures, in both languages.
2. The English guide.
3. The Chinese guide.
4. The homepage, in both languages, with its previews.
5. The READMEs, `docs/POWERPOINT.md`, TESTING.md's checklist and a changelog line.
6. Gallery, gates and PR.

The release PR follows on the user's word.

### Risks (phase 4)

- **Two decks of about 30 slides is a large rewrite.** Any UI change before the release makes their screenshots stale again.
- **The guides describe flows checked only in tests and the browser demo** until the real-Office runs are done.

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
