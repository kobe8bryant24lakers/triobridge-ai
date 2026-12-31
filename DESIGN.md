---
name: TrioBridge AI / 三桥 AI
description: One Office-native request box for Word, Excel, and PowerPoint, in porcelain indigo.
colors:
  ground: "#f4f6fb"
  bg: "#ffffff"
  surface: "#edf0f7"
  surface-strong: "#e1e6f1"
  line: "#e1e6f0"
  ink: "#18202f"
  muted: "#586178"
  brand: "#2447a8"
  brand-hover: "#1b3786"
  brand-tint: "#e9eefb"
  on-brand: "#ffffff"
  danger: "#b83a27"
  danger-tint: "#fdf1ee"
  warning: "#8a5a00"
  warning-bg: "#fff4e0"
  control-stroke: "#7a8399"
  mark-1: "#8fa8f0"
  mark-2: "#4a66b5"
  mark-3: "#2447a8"
  host-word: "#185abd"
  host-excel: "#107c41"
  host-powerpoint: "#c43e1c"
  document-ink: "#000"
  document-border: "#d9d9d9"
  document-table-header: "#e8eef2"
typography:
  dialog-title:
    fontFamily: "'Segoe UI Variable Text', 'Segoe UI', -apple-system, BlinkMacSystemFont, 'PingFang SC', 'Microsoft YaHei UI', 'Microsoft YaHei', sans-serif"
    fontSize: "20px"
    fontWeight: 600
    lineHeight: 1.3
  pane-title:
    fontSize: "16px"
    fontWeight: 600
    lineHeight: 1.45
  preview:
    fontSize: "15px"
    fontWeight: 400
    lineHeight: 1.7
  body:
    fontFamily: "'Segoe UI Variable Text', 'Segoe UI', -apple-system, BlinkMacSystemFont, 'PingFang SC', 'Microsoft YaHei UI', 'Microsoft YaHei', sans-serif"
    fontSize: "14px"
    fontWeight: 400
    lineHeight: 1.45
  secondary:
    fontSize: "13px"
    fontWeight: 400
    lineHeight: 1.45
  caption:
    fontSize: "12px"
    fontWeight: 400
    lineHeight: 1.45
  formula:
    fontFamily: "ui-monospace, SFMono-Regular, Consolas, monospace"
    fontSize: "15px"
    lineHeight: 1.35
rounded:
  radius: "6px"
  radius-card: "10px"
  radius-small: "4px"
  circle: "50%"
spacing:
  "4": "4px"
  "8": "8px"
  "12": "12px"
  "16": "16px"
  "20": "20px"
  "24": "24px"
  "32": "32px"
components:
  button-primary:
    backgroundColor: "{colors.brand}"
    textColor: "{colors.on-brand}"
    typography: "{typography.body}"
    rounded: "{rounded.radius}"
    height: "36px"
  button-primary-hover:
    backgroundColor: "{colors.brand-hover}"
  button-secondary:
    backgroundColor: "{colors.bg}"
    textColor: "{colors.ink}"
    typography: "{typography.body}"
    rounded: "{rounded.radius}"
    height: "36px"
  button-secondary-hover:
    backgroundColor: "{colors.surface}"
  button-subtle:
    backgroundColor: "transparent"
    textColor: "{colors.ink}"
    rounded: "{rounded.radius}"
    height: "36px"
  button-subtle-hover:
    backgroundColor: "{colors.surface}"
  button-danger:
    backgroundColor: "{colors.danger}"
    textColor: "{colors.on-brand}"
    rounded: "{rounded.radius}"
  input:
    backgroundColor: "{colors.bg}"
    textColor: "{colors.ink}"
    rounded: "{rounded.radius}"
  input-disabled:
    backgroundColor: "{colors.surface}"
    textColor: "{colors.muted}"
  menu:
    backgroundColor: "{colors.bg}"
    textColor: "{colors.ink}"
    rounded: "{rounded.radius-card}"
  message:
    backgroundColor: "{colors.surface}"
    textColor: "{colors.ink}"
    rounded: "{rounded.radius}"
  card:
    backgroundColor: "{colors.bg}"
    textColor: "{colors.ink}"
    rounded: "{rounded.radius-card}"
  segmented:
    backgroundColor: "{colors.surface-strong}"
    rounded: "{rounded.radius}"
  segmented-checked:
    backgroundColor: "{colors.bg}"
    rounded: "{rounded.radius-small}"
---

# Design System: TrioBridge AI / 三桥 AI

## Overview

**Creative North Star: "A first-party Office pane"**

The pane should look at home next to Word's own panes: Office-sized controls, system fonts, Fluent System Icons and no decorative chrome. One calm brand indigo is shared by Word, Excel and PowerPoint, like blue-and-white porcelain; vermilion marks only deletions and errors. White cards sit on a softly tinted ground, so depth comes from tone, and colour is kept for the next step. The user chose the direction and the indigo on 2026-12-04 ([visual design](docs/superpowers/specs/2026-12-04-workbench-redesign-design.md)) and this calmer look, "refined porcelain", on 2026-12-22 ([design and phases](docs/superpowers/specs/2026-12-22-porcelain-look-design.md)).

Each app opens on one request box, as Microsoft 365 Copilot and ChatGPT for Office do. You type what you want or pick a starter. Send reads the selection, and the result comes back as a card in the conversation, where one click writes it. The user asked for this to make the add-in simpler to use. Its design and phases are in [docs/superpowers/specs/2026-12-13-one-assistant-box-design.md](docs/superpowers/specs/2026-12-13-one-assistant-box-design.md).

The confirmed identity is TrioBridge AI / 三桥 AI with Chinese as the primary interface language. The user confirmed Mac and Windows, including perpetual Office; that requirement is not evidence of host compatibility testing. Visual source of truth: [src/ui/tokens.css](src/ui/tokens.css), [src/styles.css](src/styles.css), [App.tsx](src/App.tsx), and [components](src/components).

**Key Characteristics:**

- System typography in six sizes and two weights.
- Three layers: a tinted `ground`, white `bg` cards on it, and what floats over both.
- One frame per thing: a result sits on its card, never in a box inside it.
- One solid indigo button per card, for the write.
- One request box, always in view at the bottom of the window: starters above it, then a conversation of requests and result cards.
- Nothing in a file is read before Send, and nothing is written before a click. Only which file is open is looked up, for its conversation to be there. Each sent message shows what was read.
- Explicit read, written, error and focus states.
- One centred column, at most 760px wide, in the pane and the desktop window. PowerPoint's More tools uses columns from 960px.
- Light and dark, following Office; slides and charts keep their output colours.

The frontmatter records the light theme. Every colour is a CSS custom property in `src/ui/tokens.css`, and `tests/design-tokens.test.ts` keeps colour literals out of every other stylesheet (slide and preview content lines are marked `token-exempt`).

## Colors

### Brand

`brand` (#2447A8) carries primary buttons, links, the focus ring, insertions and "kept" checks; `brand-hover` darkens it, and `brand-tint` fills your messages, the starters' icon tiles, insertions and success notes. Text and icons on a brand fill use `on-brand`. There is no green in the UI: success uses the brand indigo. Office's own host colours (`host-word`, `host-excel`, `host-powerpoint`) appear only in host glyphs. The mark uses the ramp `mark-1` → `mark-3`.

### Neutral

`ground` lies behind everything: the page, the header and the strip the request box sits on. `bg` fills what sits on it: cards, the request box, fields, menus and dialogs. `ink` carries text and `muted` secondary text, both AA on every fill. Quiet fills and hover use `surface`, pressed and segmented backgrounds `surface-strong`. `line` draws hairlines and borders; inputs and selects add a `control-stroke` bottom edge, which meets 3:1 on `ground` and `bg`.

### States

Errors and deletions use `danger` (on `danger-tint` for message bars); warnings use `warning` on `warning-bg`. Every pair passes WCAG AA, checked by the token test in light and dark.

### Decks

What the app makes has its own palette, `DEFAULT_THEME` in `src/presentation/design-themes.ts`, until someone picks a theme, a template or a color. It is the brand's: accent #2447A8 and ink #18202F, on a page of #FAFBFE. Everything quiet on a slide is mixed from its ink and its page, in any theme: chart grids, axes, table lines, footers and supporting text. No theme writes its greys down.

A chart takes the accent, then #3796C2 sky, #BC7F22 ochre, #A8475C brick, #739140 sage and #B070B5 mauve, in that order. One series is one color. The order is what keeps neighbors apart for readers with red-green color blindness, so a new color or a new order has to pass `tests/default-look.test.ts`.

A slide that joins others takes their look instead: a slide made again, and a chart taken from a slide. Decks made up to v0.18.0 started in green, and slides added to them stay green.

### Dark theme

Each token has a dark value under `:root[data-theme='dark']` (ground `#131825`, cards `#1B2233`, brand `#9FB4F7`, text on brand `#131825`), which `src/shell/theme.ts` sets before the first render. Inside Office the pane follows Office's theme: `officeTheme.isDarkTheme`, else the luminance of its body colour, else light; Word, Excel and PowerPoint raise no theme-change event, so the theme is read again when the pane regains focus. The pane never falls back to the system's theme, which can disagree with Office's. The browser demo and the standalone window follow `prefers-color-scheme` as it changes. Text results follow the theme: rewrites, answers, formulas, reports and new sheets. Pictures of the output keep its colours: an element marked `data-theme="light"` (slides and their thumbnails, the chart, slide maps, the theme sample and the demo document) takes the light tokens, its own text colour and `color-scheme: light` inside a dark page. Formatted text comes from the converter that also writes to Word, with Word's colours inline; on screen `.word-rich-text` overrides them with the theme's, and what goes into Word is unchanged. The select chevron is a token with a stroke for each theme.

**The Visible State Rule.** Retain the text and icon cues accompanying color:
- the action button names what Send runs, and its menu checks the current action;
- a card says what it is waiting for, why it is stuck, what it wrote, or 待修正 when its result can't be used as it is;
- a finished run says 已写入, 已复制 or 未使用.

## Typography

The stack is `"Segoe UI Variable Text", "Segoe UI", -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei UI", "Microsoft YaHei", sans-serif`; nothing is downloaded.

- Sizes: 12 captions, notes and what goes with a message; 13 compact controls and secondary text; 14 body, controls, fields and card titles; 15 results; 16 the starters' heading and the header's page title; 20 dialog titles and the working copy's heading. Nothing is smaller than 12, except inside a drawing of a slide.
- Weights 400 and 600 only: 600 for titles, field labels and the primary button. Line height 1.45; results 1.7.
- `formula` uses a monospace stack. General document previews keep the system face even inside a `pre` element.

## Layout

Below 960px (the task pane, 320–480px wide) a sticky 48px header holds the mark, the title 三桥 AI, 新对话 once there is a conversation, the model button and an overflow menu, over one column with 12px gutters (16px from 480px). From 960px (the desktop window) the header is a 44px top bar: the mark, the app switcher in the browser demo, the title, then 新对话 and the model button, which share at most 220px, then Settings, Guide and the language on the right. Page labels collapse to icons below 1200px, or below 1400px when the bar also holds the demo's app switcher. Page content is at most 1260px wide with 24px by 32px padding. Message bars sit in the flow under the header and never cover content. The CSS body minimum is 280px; nothing scrolls sideways from 300px. Settings is a single column at most 760px wide.

The work page is one column, centred and at most 760px wide (1080px while its live card is a deck), with 12px gaps: a message bar when there is a notice, the demo note and sample picker in the browser demo, the starters or the conversation, then the request box. The column is as tall as the window, and the box is at its bottom from the first screen on, at every size the pane opens at; what scrolls behind it fades over 12px. In a pane too short for both, the starters scroll and the box doesn't. A card's footer sticks just above the box while the card scrolls, so its main action is always in the window: the box publishes its height as `--composer-height`, and the footer moves up with a growing box or an open panel. The footer lies under the box, and over it only while it holds the focus, so either one's menu opens in full. In a window under 440px tall it scrolls with its card. A new result shows whole between the header and the box, with its write buttons and quick refinements; one too tall for that shows from its title. A field that takes focus in a card moves clear of the footer. A row, tool or fold that opens in a card scrolls into view above the footer, and the slide it changes stays in view (`src/ui/reveal.ts`).

A deck card has two columns from 960px. On the left are the slide, its filmstrip and the folded plan, which stay under the header while the right column scrolls. On the right, 320px wide, are the open tool, if any, and the slide's fields.

PowerPoint's More tools uses the page's full width. In the pane each tool reads top to bottom: its toolbar once there is something to act on, the inputs, then the result. From 960px each is a 240px input column (300px from 1200px) beside its result, divided by a 1px line, under a toolbar that spans both. Grid rows are `auto 1fr` aligned to the start, so a tall result never stretches the inputs. Each result there ends with a pinned bar (see More tools).

Long result text and target labels wrap. Confirmation comparisons stack at 600px; each text region scrolls independently and remains keyboard-focusable. The modal itself is bounded by the viewport and can scroll.

## Elevation & Depth

Depth comes from tone: white cards on the ground, each with a hairline and no shadow. Only what floats over the page casts one: the request box (`--shadow-lift`), menus and popovers (`--shadow-menu`), and dialogs (`--shadow-dialog` over `--overlay`). Finished results are flat on the ground, so the live card is the one that stands out. Motion is limited to 120ms fades and slides (`--motion`), and to what is under way: the mark draws itself every 2.4 seconds on a card that waits, over grey lines that breathe, and a button that waits holds a spinner of one second per turn. All of it is off under `prefers-reduced-motion`, which leaves the whole mark and still lines.

## Shapes

Three corners: `--radius` (6px) for controls, `--radius-card` (10px) for cards, the request box, menus and dialogs, and `--radius-small` (4px) for what sits inside a control, such as a segmented option. Only circles use 50%. Buttons, text fields and selects are 36px tall, compact controls 32px, and those on a line of text 24–28px. The focus ring is 2px `brand` with a 1px offset. Borders, not lift or scale effects, define control edges.

## Components

### Buttons

The shell, the request box and the cards use the Office-sized controls in `src/ui`: primary (`brand` fill), secondary (a `line` border) and subtle (no border until hover) buttons, 36px tall or 32px compact, and icon buttons with a tooltip name. A split button pairs the main action with a chevron that opens the other choices as a menu; a long main label, such as a sheet name, ends in an ellipsis before anything wraps, and the menu opens above the button when there is no room below. A split button is quiet, with a border instead of the fill, where its main action changes nothing, as an answer's 复制 does. Quick refinements (such as 更简短 or 求和) are 28px chips under the live card; each sends 修改结果 with its words at once. A primary button that can't be used yet is a `surface-strong` fill with `muted` text, and its split arrow turns secondary; other disabled buttons use opacity 0.48. All take a not-allowed cursor. Every page's `.primary`, `.secondary` and `.danger` buttons are 36px, and PowerPoint's icon buttons 32px; a file picker drawn as a button is a label around a hidden file input and centres its text like a button.

### Inputs / Fields

Inputs and selects are 36px tall, like the buttons beside them, with 14px type at every width, a `line` border with a `control-stroke` bottom edge, and a `bg` fill. Native select behavior is retained with a standard chevron and normalized appearance so WebKit respects the control height. Textareas resize vertically and use a 1.6 line height, except the request box and its pasted-text panel, which grow with their text instead of resizing: the request from two lines (one once there is a conversation) to eight, or as many as its example needs, the pasted text from three to eight. Checkboxes and radio buttons are 16px. A field inside its label reads at weight 400 under the label's 600. Disabled fields use muted text on `surface`; invalid fields have an error border plus an associated message. Over a length limit (4,000 characters for a request, 30,000 for pasted text), the text stays whole and a message says so.

### Setting up a model

Settings asks 你用哪家的模型？ over a list named 模型服务, one 44px row per service: a radio button, the name, and its address in muted words at the far end, which leave the row whole when they don't fit. In order: DeepSeek, 通义千问（北京）, OpenAI, Claude, OpenRouter, 本机模型 and 其他兼容服务. Nothing is chosen for you. The chosen row opens under itself, and stays where it was on screen as the last one closes; a click goes on to its first field, and the arrow keys stay on the rows.

- **A known service** needs its key only. Under the field, a line says where keys are made, as a link where links open and as plain text in the native window. 显示密钥 is an icon inside the field, and the key is covered again once emptied.
- **本机模型** and **其他兼容服务** need an address and a model ID; the key may stay empty. 本机模型 starts at Ollama's address, with Ollama and LM Studio one click each. The line under the address shows where requests will go.
- **高级设置** beside the main button holds what most people never change: the model ID with 改用推荐的 …, the name (after the address unless typed), the timeout, the API format for the last two services, and 仅保存配置. Open, it sits above the main button, so the button always ends what it sends.
- **The main button** says where it leads. The first model's is 连接并开始 and opens the workspace with the focus in the box; from a stuck card it is 连接并返回 and leads back to 重试; otherwise it is 连接并保存 and the page stays. Each sends one short test message, which the line under it says, and saves only when that works. A warning from the test keeps the page open. What is missing, or a key the service refused, gets the focus.
- **A saved model** shows its own service as one line, with 换一家 for the others. Choosing its service again brings its settings back, and 其他兼容服务 starts from them, so an address can be edited.

A service is recognised by its address and format, whatever the model (`serviceOf` in `src/core/model-presets.ts`). A key belongs to one address and format: changing either clears it, and another service starts without one. In the shared edition a model with a saved key also has 密钥操作 (keep, replace or remove), because the page never sees the key. The default models follow the providers' own documentation and retirement notices, with the date checked beside them.

### Navigation

The header owns navigation. On the work page it holds the title 三桥 AI, 新对话 (New conversation) once the thread has content, and the model button, which names the current model and opens a menu of models plus 模型设置… (Model settings…). In the pane, the overflow menu ⋯ holds 历史对话 (Conversation history, where conversations are kept), 模型设置 and 使用指南, the language item (named in the language it switches to, so a reader of either language can find it) and, in the browser demo, the app choice. From 960px the pages are buttons in the top bar (历史, 设置, 指南) beside the language. Other pages show a back button (返回工作台) and their title. Inside Office the app is fixed, so it isn't shown. Menus follow the ARIA menu-button pattern. While a request or write runs, 新对话, the model menu, the app choice, the page items and Back are disabled.

After navigating, focus moves to the new page's h1 without scrolling, so the page is announced and its remembered scroll position kept; it never moves on first load. Each page's h1 is visually hidden, because the header shows the title, and Back focuses the work page's. Visiting Settings or the Guide keeps the conversation as it was.

In a PowerPoint card or tool, the toolbar holds tools, not navigation. Each toggle opens its panel under the row of toggles, or in a deck card's right column on desktop; Escape on 设计 or inside its panel closes it and returns focus to the toggle. The filmstrip is one Tab stop: the arrow keys, Home and End select a slide, and the selected thumbnail carries `aria-current`.

### The request box

**Starters.** While the conversation is empty, a 16px heading says how to begin (Word: 要对这份文档做什么？; Excel: 要对这个工作簿做什么？; PowerPoint: 要怎么改这份演示稿？). Under it, one card holds a 44px row per starter: a Fluent icon in `brand` on a 28px `brand-tint` tile, the action's name, and a few muted words on what it does at the far end. Words that don't fit beside the name leave the row whole rather than being cut; they still describe the button to a screen reader.
- Word: 校对全文, 在开头加摘要, 统一标题和格式, 写一篇新内容… and 这份文档有什么问题？.
- Excel: 整理这张表, 汇总并画图…, 新建一张表… and 这些数据说明什么？.
- PowerPoint: 改进整份演示稿, 改进选中的页, 做一份新的… and 检查演示稿. Each is a request in plain words, which the message then shows; one with … puts its beginning into the box to be finished.
- 常用要求 (Saved requests), when there are any: up to six on a card of their own under these, the latest first, with a star on the tile. One with … in it goes into the box with that selected; the others are sent.

**One name per action.** A starter, the action menu, the sent message and 换成… all use the task's `label` (`src/core/tasks.ts`), in sentence case in English; … marks a starter that waits for words. The tuned prompts were written with some older names, which stay in `promptName`: changing a label never changes a prompt, and `tests/task-names.test.tsx` holds both.

An older Word or Excel, without the conversation, keeps its former starters: 改写润色, 提炼摘要 and 翻译成英文 send at once with the selection, the others set the action and wait for words, with an example as the placeholder, and 对话… (Chat…) answers without reading the document.

**The box.** A `bg` card with `--shadow-lift`, a 1px `line` border and a `brand` border while focused. It holds the attachments, the words, and a row of controls: "+" (添加内容), the action button, 先列提纲 (Outline first) for a report, and Send at the end, a 32px button with an arrow, named 发送: a quiet `surface` fill until there is something to send, then `brand`. While a request runs, it becomes 停止 (Stop), with its label, and the empty box says 可以先输入下一条要求. Enter sends and Shift+Enter adds a line; input-method composition is respected. A mouse click on Send or Stop leaves the caret in the box. Its label is 输入要求 (Your request).

**The action button** of such an older Word or Excel names what Send runs:
- 自动 (Auto) by default: the words choose the action, with no model call;
- 修改结果 (Refine) while a result card is live and not yet written;
- 追问 (Follow up) after an answer.

Its menu lists those and every action of the app. A chosen action applies to the next Send only; then the button returns to its default. Its accessible name is 操作：自动 (Action: Auto), and the placeholder follows it: for Refine, an example that fits the result, such as 要怎么改？例如：再短一点 for text and 要怎么改？例如：改成求平均 for a formula. After a write it asks for the next thing, such as 选中下一段，继续输入要求 in Word. The conversation needs WordApi 1.6 or ExcelApi 1.9 in the pane on a Mac, and nothing anywhere else.

**With the conversation nobody chooses an action.** What is said goes to the assistant, which decides (see The assistant). In the action button's place is how changes are made: 先问我 (Ask first), which a new installation starts with, or 自动编辑 (Auto-edit). Its menu says each in a line, and the choice stays, in every window. The tools for one purpose are in "+". A chosen tool shows as a chip above the words with a ×, for the next Send only. While a tool's card takes replies, a chip says 修改上面的结果 (Refine the result above); its × sends the next words to the assistant instead.

**"+"** offers 粘贴文字 (Paste text) and 参考文件… (Reference files…) in every app. Word adds two check items, 只看选中的文字 (Selected text only), which shows as a chip with a × while it is on, and 用修订标出改动 (Track changes), which is on until it is turned off, and its tool 写报告…. Excel adds 只看选中的单元格 (Selected cells only), a check item that shows as a chip with a × while it is on, and its two tools, 写公式… and 新建表格…. PowerPoint adds its four, 做一份 PPT…, 修改选中的页…, 重做选中的页 and 数据图表, 使用 GPT-6 Pro 推理, a check item for models that support it, and 更多工具… (More tools…). Pasted text and reference files open as cards above the box, with a 600 label and a remove button; together they scroll within the room above the box, so it stays whole. While the pasted text has words, the selection isn't read. Attachments show in the box as chips, such as 参考文件 · 3, or GPT-6 Pro 推理 with its off button. Files stay attached across requests until removed.

**No model.** The starters give way to a card with one sentence and one button: 连接你的模型后即可开始。 and 添加模型 (Add a model). While shared settings load, or when the local model service isn't ready, the sentence says so and the button opens 模型设置. The request box is disabled until a model is ready.

### The conversation

**Your message** sits on the right: your words in a `brand-tint` bubble, at most 88% wide, over one muted 12px line of what went with them:
- the action that ran, such as 改写润色, 翻译 → 英语 or 追问. A request sent without words shows it as the bubble instead, once;
- what was read, such as 选区 · 240 字 or 销售汇总!A1:D5 · 5 行 × 4 列, which opens a read-only view of exactly that text under the message;
- attached files and, on a follow-up, the earlier questions sent with it (含前 2 轮问答);
- where conversations are kept, a star in `muted`: 存为常用要求 (Save this request). Saved, it is filled and in `brand`, and pressing it again takes the request out;
- on the live request, ⋯.

A read error shows under the message in `danger` with an icon, and 重试 (Try again) reads again. In an older Word or Excel, ⋯ offers 换成… (Redo as…): the same words as another action, read afresh.

**The thread** is a log (`role="log"`, `aria-live="polite"`) of runs, 16px apart. Only the latest run is live; a new request freezes it first. A finished run keeps its messages and folds its result to one line on the ground, inside a hairline: its title and what became of it (已写入, 已复制 or 未使用), with 展开 (Show) and 复制 (Copy). Earlier answers stay open in full, formatted as their card showed them, with Copy. 新对话 clears the thread. Nothing in the conversation is saved to browser storage.

**An earlier conversation** comes back by itself with its file, for a week, and scrolls to its end, above the box. Its answers look as they did, without anything to press: no 撤销, no places to go to. The last four requests are shown, and 显示更早的 N 次要求 above them shows the others. It ends in one `muted` 12px line across: 上次对话 and its day, and the file when it isn't the open one, with a note under it on what is different from here on.

### The assistant

An answer is on the ground, without a card: what the assistant says at 15px, then what it did. It is a region named 回答 (Answer), and earlier ones stay open.

- **What was done** is one line per slide, or per change to the document or the workbook, with a check in `brand`: 第 3 页：2 个对象的文字、字号, 销售汇总!E1:E5：新增一列“合计”，=SUM(B2:D2), 第三条 费用：“及时” → “15 天内”. In Word the heading above says where; changes that are alike share a line. 查看改动 opens each value as it was and as it is, as in slide changes; of a range, its first cells. New slides are drawn as they will look: one alone up to 320px wide, several in a grid; pressing one shows it as wide as the answer. A new sheet or a summary shows its first rows as a small table, which scrolls in its own place. In Word it shows the words as they will be marked, what goes struck through in `danger` and what comes underlined in `brand`, with some of the words around them, and new paragraphs, lists and tables as they will look. 去这一页 (Go to slide), 去看单元格 (Go to cells) or 在文档中显示 (Show in Word) at the end of a line selects what it is about.
- **Ask first** puts the same lines on a card titled 准备这样改 (Proposed changes), each with a tick box, over 应用 N 项改动, 应用，以后不再问 (Apply, and don’t ask again), which switches to Auto-edit, and 放弃. Like a card's footer, the buttons stay above the box while a long list scrolls. While changes wait, the box says 回复“好”就应用，也可以说要改哪里 (Reply “yes” to apply, or say what to change): a yes in words applies what is ticked, a no is 放弃, and both stay as messages above the answer. The changes of a later message take the place of those that still wait.
- **思考过程** (Thought process) is above everything else in the answer: what was read, how the model decided in its own words, what went back to it, and what a look at the result found. While the assistant works it is open, a step a line at 13px, `muted`, with the model's words in `ink` under theirs. Afterwards it folds into one quiet line, 思考过程 · 14 秒, that opens with a click, and it stays as the person leaves it.
- **While it works** the waiting row under it says which step it is at: 正在读取演示稿, 正在思考怎么做, 正在重做第 5 页, 正在检查结果. A request can take several steps; what it said at each stays above, muted.
- **Where it asks, in Auto-edit too.** A question, or a request to check something, changes nothing: what the model would change comes on the same card, titled 要这样改吗？ (Change it like this?), with a sentence that says why it asks. So do changes that would delete slides nobody asked to delete, or leave less than half of them when nobody asked for fewer (这样改后，9 页会只剩 2 页，所以还没有改。), changes that still miss the request after the model was told so (这样改可能不是你要的：页数和要求的不一样。), and a chart or a table with figures that nothing accounts for.
- **What isn't right** comes under the lines with a `warning` icon, five at most: a text that may not fit, objects that overlap, changes that couldn't be made, or, with objects selected, changes to anything else that were left out. So do figures and statements that the assistant added and nothing accounts for (这些说法原来没有，请核对：“低于行业平均水平”。).
- **撤销** (Undo) is on the latest answer whose changes are still there. Afterwards the lines are struck through, and a muted sentence says that the slides are as they were, or how many values stay because they were changed since.
- **A whole new deck** goes on as the plan card under the same message in Ask first; Auto-edit plans, writes and adds it.
- **接受修订** (Accept changes) stands beside it in Word, where the changes are tracked ones: it takes over those of this request, and a muted sentence says so.
- **Cells and paragraphs that an answer names,** such as 销售汇总!B5 and ¶12, are buttons in the text, `brand` on `brand-tint`: pressing one selects them. Cells within a formula aren't.
- **In Excel it also asks first** before it deletes a sheet or a chart, which can't be undone, before formulas become plain values, and before numbers go in that are in no cell, file or message. On a new sheet such numbers are allowed, and a note says that they are examples. In Word it asks before it takes over or rejects tracked changes of others that the request doesn't speak of, and before new text goes in in another language.

The line under a message says what was read: 12 页 · 选中第 3 页的 2 个对象, 2 个工作表 · 选中 A1:D5, or how many paragraphs and words of a document, and which are selected.

### Result cards

**The card.** A result card of Word or Excel, and of PowerPoint's tools, is a region named by its title: a `bg` fill, a 1px `line` border, 10px corners and 14px padding. Its header, one row in a 360px pane, holds the title (草稿, 摘要, 译文, 回答, 公式, 报告, 新工作表, 大纲) in 14px 600, the count in muted 12px (“7 处修改”, “2 节 · 1 张表”), then the view switch for a rewrite and 编辑 (Edit) as an icon. 待修正 on `warning-bg` follows the count when the result can't be used as it is. Editing works through 完成编辑, which is the same button so the keyboard keeps its place, 取消本轮编辑 and, for structured results, 可视化编辑 / 编辑 JSON.

**Waiting.** Before there is anything to show, the card is the wait and nothing else: a 32px row with the mark drawing itself at 24px, what is under way in 14px 600 (正在改写, 正在写公式, 正在规划页面), and at the far end the model and the time so far in muted 12px, over four grey lines. Once a card has a result, an outline, a plan or a deck, that stays, and the same row takes the place of its footer's buttons after 250ms, so a quick step never flashes. A long model name gives way before the seconds do. After 20 seconds, one more line says that a model that thinks first can take a minute or two. The seconds are `aria-hidden`: a screen reader hears what is happening once. A request sent from further up the conversation brings its card into view, and when the pressed button gives way, the footer holds the focus.

**Stuck.** A card that can't go on says what went wrong in a few words, what to do, and has the button that does it (`describeFailure` in `src/components/workbench/failure.ts`):
- 更新密钥 for a key the service refused; it opens Settings in that model's key;
- 模型设置 for a wrong address or model ID, a key without access, or a fault in the shared service on this computer; second to 重试 when the model was slow or couldn't be reached;
- 重试 always, with the same words and the text already read. It comes first when trying again is the likelier cure. An account out of credit has only this, with a line that says to add credit first.

With nothing else on the card, that is the card: a 20px `danger` icon, a 14px 600 title, muted text and a solid first button. Over a result that still works, it is a `danger-tint` note at the top of the footer with outlined buttons, so the card keeps one solid button. Once the model's settings have changed, or another model is chosen, it says 模型设置已更新 and only 重试 is left. An error the model had no part in is its message alone. A stopped request is one quiet line, 已停止。, with 重试.

**The result** sits on the card with no box of its own: 15px text at 1.7, with at least 84% of a 360px pane. It is at most 560px tall and scrolls inside the card, except tracked changes, which flow with it so a change's menu is never cut off. Under it, evenly spaced, come the figure checks and then where it came from: the model, or 固定演示样例 · 未调用 AI in the demo. Its keyboard-visible outline is the 2px `brand` focus ring, as on every other control.

**Tracked changes.** A plain-text rewrite opens as tracked changes against the text it was made from, like Word's Review tab: deletions struck through in `danger`, insertions underlined in `brand` on `brand-tint`, each change a button that offers 接受 / 拒绝 (all start accepted; the header then counts “接受 3 / 4 处修改”). A 修订 | 最终稿 switch shows the merged text; formatted results and rewrites with too many changes show the final version only, with the reason under the header. Copy, download, the write and refining all use the merged text, so a rejected change stays rejected in the next round, and rejecting every change disables writing. Under the result, a local figure check says whether the source's figures survived, or which figures are missing or new; it never calls the model.

**Formulas.** A formula reads as in Excel's formula bar: its cell on `surface`, *fx*, then the formula in `brand` monospace, which wraps inside the bar. The cell is the target captured on Send, and the write goes there: the message names it with the table around it (目标 Sheet1!E2 · 表格 A1:D13) and the write button in full (写入 Sheet1!E2). The standalone window reads no target, so its bar shows no cell.

**The footer** ends the card, and stays above the request box while the card scrolls (see Layout): a group named 写入 (Write).
- Why the last request failed, or the last action's message bar (copied, a warning about a write, an error), sits at its top, beside the actions it reports on.
- A split button holds the main write: 替换选区, 插入到光标处, 插入报告, 创建新工作表, 写入 Sheet1!E2 or 创建幻灯片. It keeps its whole name from 320px, giving up its icon first; only a long sheet name is shortened. An answer's main action is a quiet 复制, and an answer never replaces the selection.
- 复制 (Copy) is an icon beside a main write.
- The other ways to use the result sit behind the arrow, 更多写入方式: 插入到光标处, 填充到下方…, and 下载文本 or 下载 JSON.
- A muted 放弃 (Discard) on the right folds the run into the thread, as 未使用 unless it was copied, and returns focus to the box.
- A muted note under the row says what a write does where the button alone doesn't, such as where 创建幻灯片 puts its slides.

**Writing.** The card is the preview, so the main write writes at once. Only a formula over a filled cell, or 填充到下方…, asks first (see Write confirmation). A write that fails keeps the card live and shows why.

**Written.** The footer then says what happened and how to undo it, where the button was: a check, 已替换选区 in 600 `brand`, and 可用 Office 撤销 in muted 12px, which goes under it when they don't fit side by side. The words follow the write: 已插入到光标处, 已插入报告, 已新建工作表「…」 with the name Excel gave it (undone by deleting the sheet), 已在 E2:E5 写入公式 with the range it filled, 已在末尾添加 5 页. Copy stays beside it, and ⋯ (更多操作) holds what still works, such as 下载文本. Nothing on a written card is disabled, and 放弃 goes, since it sounded like an undo. Editing or refining the result brings the write back. The action returns to 自动.

**Quick refinements** sit under the live card as chips, such as 更简短, 更正式 or 求和. Each sends 修改结果 with its words.

### Structured document editing

Report previews use native heading, paragraph, list and table semantics. Tables scroll within their own region. Reports, tables and outlines show section/row/page counts before the content.

A new sheet's preview ends with its totals row (bold, over a heavier rule). Dropdown columns carry a brand ▾ in the header, and their values are listed under the table. The table editor's column inspector holds the column total and dropdown values beside the display format. Reports cite their files. A section's sources render as a small muted line under it (9pt #595959 in Word), and a references list closes the report. Both labels follow the report's language, not the interface's. With 先列提纲 on, a report starts as an outline in its card. The outline lists each section with its heading, points, files and table, and buttons to move, add and remove it. It ends in the footer every card has, with 按提纲生成报告, 重新列提纲 and 放弃 in reach; what is missing is named there one thing at a time, as in a slide plan, and leads to its field. 按提纲生成报告 builds the report into the same card, and the outline folds under it as 报告提纲（N 节）, with its two buttons in a plain row. Visual editors retain the existing labeled-control vocabulary. Report sections expose titles, paragraphs, bullets and table cells. Slides expose title, one-bullet-per-line editing and page order controls. Excel tables use a grid with one keyboard tab stop and arrow-key cell navigation, followed by a typed cell editor; unapplied changes block completion and writing. “取消本轮编辑” restores the result from the start of that editing session. JSON editing remains an explicit alternative; downloads state their actual JSON/text format.

Warnings use the documented amber foreground/background and always include explanatory text. What goes into Word deliberately uses neutral black headings, gray table borders and light blue table headers: document formatting is separate from the indigo application shell. On screen the same text takes the theme's colours.

Slide preview numbers reserve two nonshrinking characters so narrow Office panes keep `01` on one line. Template themes are read locally from a `.pptx` or `.potx`: the colour scheme through the master's colour map, the master background and title colour, the heading and body fonts, and the slide size. Because pptxgenjs writes one typeface per text run, each text box, list or table uses the template's East Asian font when its text contains CJK characters, and the Latin font otherwise. A template with master art (shapes outside placeholders, or a picture or gradient background) is also kept, without its own slides, in IndexedDB, and exported decks are built inside it: the rendered slides, notes, charts and media move into the template package with their relationship ids, and each slide points to the template's Title Only layout, or its Title Slide layout for covers and closing slides. Content is laid out on a virtual page the size of the union of the content layout's title and body placeholders and then moved into place, so it stays clear of the art; covers use the Title Slide's title and subtitle placeholders and the text colours they show there (the placeholder's own, else the master's text style through the layout's colour map). PowerPoint draws the art in the export; the preview approximates it from pictures, preset-shape fills, lines, text and groups, and skips what browsers cannot draw, such as EMF. Without art, the export is unchanged. Statement, agenda, section and comparison slides reuse the title, subtitle, bullets and columns fields (a comparison adds a recommended index), so parsing, planning, editing and the working copy handle them like the other slide types. Agenda items and comparison headings and points are limited by width rather than characters (30, 20 and 30 em, measured with the layout's own estimate, so about 30 Chinese or 50 English characters for items and points): the longest allowed content fits at readable sizes under a two-line title in either language, and the layout-overflow test checks that none of their text shrinks at those limits. Deck styles (classic, bold, minimal) are a theme field the layout reads: on content slides they change only decoration (the title rule or bar, card tints), never where text goes, so the fit checks hold in every style; bold and minimal covers, closing and section slides use the large-type block of statements and sections (with an accent fill in bold), which the layout-overflow test checks at the parse limits; inside a template frame nothing is filled, because the template's own layouts draw covers and section slides. Section numbers are computed from the deck at layout time, and inside a template section slides go on its Section Header layout, with the number before the name in its title placeholder. Native PowerPoint output estimates font sizes from the text and the space available before Office auto-fit, because PowerPoint does not reliably recompute auto-fit when a file opens; this also avoids the line-spacing compression observed with dense Chinese text. Lines are estimated word by word for Latin text and per character for CJK text. Lists, metric cards and process steps take the largest size in their range that fits with a margin, then without it, and only then rely on auto-fit. Each list is one text box of bullet paragraphs, so it edits as a list. A two-line title gets the narrowest box that keeps it on two lines, so the lines come out about equally long. Dense-content guidance remains visible because font metrics and templates differ. Structured Word reports start in a new paragraph so their heading styles do not affect existing text.

### PowerPoint cards

PowerPoint's deck, slide changes and chart come back as cards like a text result: the same frame, header, footer and states (waiting, stuck, written). Each run has a card of its own. 重试 asks the model in use now.

**The plan card.** 做一份 PPT sends for a slide plan, titled 页面规划 with its page count and, in the header, 设计 (Design). The plan is an outline that fits one screen:
- The deck's title, with a pencil that turns it into a field. Enter or leaving it keeps the text; Escape puts back what was there.
- A 44px row per slide: its number, a 32 by 20px drawing of its layout, its takeaway, and a muted note: the layout with its count (要点 · 2 条) or its data (数据图表 · 经营数据.xlsx · 收入), or in `warning` the figures its data has and the text it came from doesn't. A takeaway that doesn't fit ends in an ellipsis. From 560px the note sits at the far end of the row.
- A row opens in place to its takeaway, layout, data or picture, and points, with the rows of data taken from text under its choice, then 上移, 下移, 加一页 and 删除. One row is open at a time. A moved slide stays open and keeps the focus, a new one opens at its takeaway, and removing one moves the focus to the row in its place.
- A slide that stops the build says why in `danger` in place of its note. The footer repeats the first reason as a link to the field that holds it.

设计 is one panel with three sections, 模板, 样式 and 尺寸. A change there redraws the preview and calls no model.

**The deck card.** 按规划生成 N 页 builds into the same card, headed by the deck's title, which is renamed the same way. From the top, in the pane:
- the slide, drawn large;
- the filmstrip, one sideways row that scrolls inside itself: four numbered thumbnails and the edge of a fifth;
- one row of tools: 设计, 换主题 (Themes), 布局 (Layout) and 检查 (Review); an open one takes the `surface-strong` fill;
- 修改第 N 页, folded under a 44px row that says what is inside. It holds the slide's layout (版式：…), its review findings (检查结果), the slide refine, every field, its sources, background and order, and how far the preview can be trusted. Choosing a finding in 检查 opens it;
- the plan, folded the same way as 页面规划（N 页）.

下载完整 PPT is an icon in the header. From 960px the tools are in the header instead, download is named in the footer, and the card has two columns (see Layout). A draft made from files, a brief or a model that has since changed says so above the slide. A reply in the box refines the whole draft.

**The slide-change card.** 修改选中的页 reads the selected slides on Send, or the whole deck when the words ask for it; the message shows which, such as 选中的 2 页 · 14 个对象. With objects selected on the slide it is about those alone, and the message says 选中的 3 个对象 · 第 4 页. Under the summary the card says 只改选中的 3 个对象, in `muted`, and how many changes to anything else it left out. A chip, 改整页, sends the same words for the whole slide; words that mean the whole slide (整页, 这页) do so by themselves, and a cursor in a text isn't a selection. The card, 幻灯片修改, shows the proposal:
- its summary, and closed under it 有 1 项改动做不到，已略过, with each change the reply asked for that can't be made and why;
- the slide drawn before and with what is ticked, when something changes place, size or color. The drawing has fills, outlines, straight lines and text, and is a sketch;
- each change with a checkbox. A short value takes one line, its name, what it was and what it becomes, with a dot of the color beside a color; a text has lines of its own;
- a slide-order change with its own checkbox, and structure actions.

How many there are is said twice, in the header and on the button. A deck too large for one request goes to the model in parts, and the wait says where it is: 正在处理第 9–16 页（共 40 页）.

应用 makes every change it can. Work done on the slides since Send doesn't stop it, but words edited since are never overwritten. After applying, the card keeps the summary, its footer counts what was made (已应用 N 项改动), and the next request reads again. The list stays, unticked and folded under 还有 N 项没有应用 or 再次应用…, with 已应用 on what was applied: ticking any of it brings the button back in the footer, for the rest of the changes, or for the same ones after an undo. What didn't go as proposed is under the summary:
- 没有应用 2 项, in `ink` with a `warning` icon: each object and why (发送后改过, 已删除, PowerPoint 没有接受), five at most and then how many;
- PowerPoint 调整了 3 处, quiet and closed: each value as it is now beside the one proposed, such as a text size PowerPoint shrank to fit its box. It opens by itself when words came out differently.

A card where nothing could be applied says so, and keeps its proposal when it was PowerPoint that refused. Under the card, for up to five selected slides, a chip offers what a change can't do: 用新版式重做 (Redesign with new layouts), with the same words.

**The redesign card.** 重做选中的页 makes crowded slides again with the deck's layouts, next to the originals, which nothing ever changes. It reads the selected slides on Send, or the ones the words name (重做第 4 页), needs no words, and shows the slides at once: one to three of them need no plan to approve. The card, 重做的页, is the deck card with these differences:
- the header has the card's name, since slides that join a presentation have no file title, and one slide has no filmstrip;
- under the slide, one quiet line on the figures (原文中的 8 个数字都已保留, or 草稿缺少, 只在备注里 and 原文中没有 with the figures) and one on what wasn't carried over (原页的 1 张图片没有带过来，需要时从原页复制。);
- the slides take the original's fonts, text and background colours, page size and footer words, and an accent from its title, its theme or its emphasis. They have no page number and no reminder to verify. 设计 starts from that look, has no 尺寸, and goes back with 改回原页的样式;
- a reply may change how many slides there are.

**The chart card.** 数据图表 makes a chart, or a table slide, from figures. A pasted table or a file's comes first, and the model only recommends how to show it. Otherwise it takes the figures from text: the request with any pasted text and documents, then the selected slides, which are read only when nothing else has figures. The card, 图表 or 表格, shows the chart with its data. Data from text is open under it, with one quiet line on where it came from and that its figures are all there, or in `ink` with a `warning` icon the ones to look at (请核对：0.8 没有在原文中找到). 修改数据 turns the rows into a field that the chart follows, and a reply can change them too. A chart from a selected slide goes in after it, and the note says so; it is drawn in that slide's look, on the slide's page color unless that is nearly white. Settings are under a 图表设置 disclosure; data that can't be drawn says why in the chart's place, and the settings stay. In a pane the preview's labels are twice the size a slide gives them, so they read.

**The footer** is a text result's, on one row: the main action, its other ways behind the arrow, one more button at most, and 放弃. Its group is named for what it does.
- 使用这份规划 (plan): 按规划生成 N 页, then 重新规划. 恢复上一版规划 is under the rows.
- 使用这份草稿 (deck): the first way that PowerPoint allows, in this order: 插入当前演示稿末尾, 插入到选中页后, 在 PowerPoint 中打开, 下载完整 PPT, 在工作副本中继续编辑. The rest sit behind 更多使用方式. Where slides can't be inserted, a note says so.
- 使用这份草稿 (redesign): 插入到第 N 页后, then 插入到选中页后, 插入当前演示稿末尾 and 在 PowerPoint 中打开 behind the arrow, with the note 原页保留，后面的页顺延。 It goes after the original wherever the selection is by then. If the original is gone or another presentation is in front, nothing is written and the card says where else it can go.
- 应用改动 (slide changes): 应用所选 N 项改动, with a note naming the slides it changes. 下载原稿备份 is behind the arrow where PowerPoint can export a backup.
- 使用这张图表 (chart): 插入可编辑图表, with 下载图表 PPT behind the arrow, or as the main action where a chart can't be inserted.

**Writing.** Inserting a deck or a chart, and applying changes to text and objects, write at once. The footer then says what was written, such as 已在末尾插入 8 页 or 已在原第 3 页后插入 8 页, and points to Office Undo; ⋯ keeps the ways to use a deck that aren't inserting it again. A chart changed after it was inserted can be inserted again. Applying a change that reorders, adds, splits or deletes slides asks first, inside the footer: one sentence on what will change, then 确认应用改动 and 返回检查, which returns focus to the button that opened it. While busy or out of date, the main action is disabled.

### More tools

PowerPoint's full tools are a page inside the pane, opened from + › 更多工具…. It has 返回对话 (Back to conversation), the title 更多工具 and a segmented switch: 页面工具 (Slide tools), 工作副本 (Working copy) and 图表工具 (Chart builder). The open tool sits on a card. It stays as it was when you go back, and uses the page's full width (see Layout).

**Toolbar.** 页面工具 shows 直接改文字, 换主题 and 布局 once slides are read; where the host can't apply a theme, a line under the toggles says so and how to get one.

**Inputs.** The sources picker comes first, and its files are the box's 参考文件. The tools have no page headings; only 编辑生成稿工作副本 keeps one, because it names the copy being edited. Fields read in regular weight under their 600 labels.

**Pinned bar.** Every result ends with one bar, a group named for what it does: 应用改动 or 使用这张图表. A muted note says where the main action puts the result; Download comes next, then the main action. Confirmations open inside the bar, as does 插在第几页之后 for a chart; 返回预览 and 返回检查 return focus to the button that opened them. The bar sticks to the bottom of the view while its result scrolls under it. A field that takes focus in the result moves clear of it, and its buttons wrap, right-aligned, before a label is cut short. While busy, out of date or after an insert attempt, inserting is disabled.

**Messages.** The last notice and the progress line sit above the tool as message bars, dismissed with 关闭; warnings about the inputs or a result appear where they apply.

### Settings and Guide

**Settings** reads as one card per section, each under its heading, in a column at most 760px wide: 模型 (the saved models, the one in use marked 当前使用, and 新增), 连接, which is 你用哪家的模型？ for a new model (see Setting up a model), 配置管理 (import, export and delete, with what each did beside it) and 关于 (the version). 模型 appears with the first model. From 960px labels sit in a 180px column beside their fields, with help lines and actions lined up under the fields; in the pane they stack. A help line sits close under its field without relying on `:has()`.

**历史对话** (Conversation history) reads the same way: a card for 这个文件 and one for 其他文件, a row per conversation with its first words over one muted line (the file, the day, how many requests, 正在进行 for the one in the pane) and a bin at its end; from eight on, a search field on the ground above them. Then 常用要求, whose pencil opens name and words in the row, and 保留对话, with the switch, what is kept in three sentences, and 删除全部对话…. Deleting asks in a dialog that begins on 保留. The first time something is kept, a message bar above the work page says so, once, with 查看或关闭, which leads here.

**Guide** has no hero: five numbered steps on one card (连接模型, 提供上下文, 提问, 检查后写入, 接着以前的对话), then a card for each short section (从桌面 Office 打开, 本地模型与隐私), ending with 图文指南, which links both illustrated PPTX guides on the Pages site and the README. The native window can't open web links, so it shows none.

**Empty states** are one sentence with the next action, such as 页面工具's 读取页面后，填写编辑要求并生成修改方案。

### A newer version

A message bar above the work page says that there is a newer version, in at most four short parts: its number beside the one in use, what is new, what becomes of the conversation, and 更新 with 以后再说 (a week, or until the next version). It lines up with the column, up to 760px wide. The same bar then follows the update: a 4px `brand` bar on `surface-strong` with the megabytes at its end, 正在安装, and on Windows what to close. What went wrong is an error bar with 重试. After an update one `brand-tint` bar says so, once. Settings has all of it under 关于, with 检查更新 and the choice to stop looking once a day, so nothing is ever only in a bar that was dismissed.

### Cards / Containers

The page itself has no card. On its ground sit the starters, the live result, the request box and the panels above it, the settings and guide sections and the open tool, each a `bg` card with a hairline and 10px corners. Finished results and earlier answers keep the hairline and lose the fill. Nothing inside a card gets a frame of its own unless it is a control, a picture or a table; the formula bar is a control.

### Write confirmation

In Excel's tools with a card, and in an older Word or Excel, only a formula asks before writing: when its target cell already holds a formula or value, and always for 填充到下方…. The native dialog is an Office dialog: its title asks the action as a question (写入公式？), and its buttons sit on the right, 返回检查 then 确认写入. It shows the named target and before/after content (目标当前内容, 即将写入的结果). Comparison regions have 100px minimum and 260px maximum heights, reduced to a 170px maximum in narrow panes. Their `tabIndex=0` and the `brand` focus ring make scrollable content reachable from the keyboard. The dialog initially focuses “返回检查”, cycles through its focus targets, and restores focus to what opened it on close: the main write button, or the split button's toggle when the write came from its menu, including WebKit where mouse clicks do not focus buttons. Busy and error states govern the action buttons. The ways to write (the formula's single cell or a column fill) appear as a 写入方式 radio group after the comparison, with the column fill chosen for 填充到下方…, each with its detail and warning beneath its label; the checked radio joins the focus cycle. PowerPoint's slide structure changes ask inside the card's footer instead (see PowerPoint cards).

## The website

The homepage ([docs/index.html](docs/index.html), [docs/zh-CN.html](docs/zh-CN.html), [docs/site.css](docs/site.css)) wears the same porcelain, with room to show it ([design](docs/superpowers/specs/2026-12-24-product-pages-design.md)). It is light only, has no script and loads nothing from other sites.

- **The arches** are its one ornament: the icon's three, as wide as the page, with one app's real result in each. A double line, 3px and 1px, runs around them and under them, and returns above the downloads and the footer.
- **Type.** Headings are in TrioBridge Display, cut from Source Serif 4 and Noto Serif SC. After changing a Chinese heading, run `scripts/cut-display-type.py`; a test says when a character is missing. Everything else is in the system font.
- **Colour** is the brand on `#fcfdff`, with the Excel chapter on solid brand and the downloads on a night of `#14205a`. No other hue, and none of the hosts' colours.
- **Pictures** show the real interface or slides from the app's own renderer, over the guides' fictional workshop, in the page's language. A caption says that they are fictional.
- **Motion** happens once: the arches draw themselves and the cards rise. With reduced motion everything is simply there.
- Both languages keep one structure, and `tests/pages.test.mjs` compares them.

## Do's and Don'ts

### Do:

- **Do** use the tokens in `src/ui/tokens.css`; never write a colour literal in another stylesheet.
- **Do** retain labels, icons, and focus outlines alongside color states.
- **Do** read nothing in a file before Send, and show on each sent message what was read.
- **Do** keep the whole request box in view from the first screen on, and never let it cover a focused field.
- **Do** give each action one name, and keep the name the model is sent in `promptName`.
- **Do** keep long confirmation content scrollable and keyboard-focusable.

### Don't:

- **Don't** add shadows to anything that doesn't float, or corners other than the three.
- **Don't** frame a result inside its card, or put a second solid indigo button on it.
- **Don't** replace document preview text with monospace unless it is a formula.
- **Don't** present pending output with the applied-state label before a write succeeds.
- **Don't** write without a click, and don't ask before every write: only a formula over a filled cell, 填充到下方… and slide structure changes ask first.
- **Don't** make people choose a tool before they can type: starters and the action button choose, and 自动 needs no model call.
- **Don't** infer Office host verification from the browser layout or screenshots.