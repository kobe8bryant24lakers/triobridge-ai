---
name: TrioBridge AI / 三桥 AI
description: An Office-native workbench for Word, Excel, and PowerPoint in porcelain indigo.
colors:
  bg: "#ffffff"
  surface: "#f3f5fa"
  surface-strong: "#e9edf4"
  line: "#dde3ee"
  ink: "#18202f"
  muted: "#586178"
  brand: "#23408e"
  brand-hover: "#1b3373"
  brand-tint: "#e8edf8"
  on-brand: "#ffffff"
  danger: "#c2412d"
  danger-tint: "#fdf1ee"
  warning: "#8a5a00"
  warning-bg: "#fff4e0"
  control-stroke: "#7a8399"
  mark-1: "#8fa8f0"
  mark-2: "#4a66b5"
  mark-3: "#23408e"
  host-word: "#185abd"
  host-excel: "#107c41"
  host-powerpoint: "#c43e1c"
  document-ink: "#000"
  document-border: "#d9d9d9"
  document-table-header: "#e8eef2"
typography:
  page-title:
    fontFamily: "'Segoe UI Variable Text', 'Segoe UI', -apple-system, BlinkMacSystemFont, 'PingFang SC', 'Microsoft YaHei UI', 'Microsoft YaHei', sans-serif"
    fontSize: "20px"
    fontWeight: 600
    lineHeight: 1.45
  pane-title:
    fontSize: "16px"
    fontWeight: 600
    lineHeight: 1.45
  preview:
    fontSize: "15px"
    fontWeight: 400
    lineHeight: 1.65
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
    fontSize: "16px"
    lineHeight: 1.65
rounded:
  radius: "4px"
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
    rounded: "{rounded.radius}"
  tab-selected:
    textColor: "{colors.ink}"
  segmented:
    backgroundColor: "{colors.surface-strong}"
    rounded: "{rounded.radius}"
  segmented-checked:
    backgroundColor: "{colors.bg}"
---

# Design System: TrioBridge AI / 三桥 AI

## Overview

**Creative North Star: "A first-party Office pane"**

The workbench should look at home next to Word's own panes: Office-sized controls, 1px lines, 4px corners, system fonts, Fluent System Icons and no decorative chrome. One calm brand indigo is shared by Word, Excel and PowerPoint, like blue-and-white porcelain; vermilion marks only deletions and errors. The user chose this direction and palette; the design and its phases are in [docs/superpowers/specs/2026-12-04-workbench-redesign-design.md](docs/superpowers/specs/2026-12-04-workbench-redesign-design.md).

The confirmed identity is TrioBridge AI / 三桥 AI with Chinese as the primary interface language. The user confirmed Mac and Windows, including perpetual Office; that requirement is not evidence of host compatibility testing. Visual source of truth: [src/ui/tokens.css](src/ui/tokens.css), [src/styles.css](src/styles.css), [App.tsx](src/App.tsx), and [components](src/components).

**Key Characteristics:**

- System typography in six sizes and two weights.
- White panes, quiet `surface` fills, 1px `line` dividers and indigo actions.
- Explicit selection, pending review, applied, error and focus states.
- One column in the task pane; columns from 960px.
- Light and dark, following Office; previews keep their output colours.

The frontmatter records the light theme. Every colour is a CSS custom property in `src/ui/tokens.css`, and `tests/design-tokens.test.ts` keeps colour literals out of every other stylesheet (slide and preview content lines are marked `token-exempt`).

## Colors

### Brand

`brand` (#23408E) carries primary buttons, links, the focus ring, insertions and "kept" checks; `brand-hover` darkens it, and `brand-tint` marks selection and checks. Text and icons on a brand fill use `on-brand`. There is no green in the UI: success uses the brand indigo. Office's own host colours (`host-word`, `host-excel`, `host-powerpoint`) appear only in host glyphs. The mark uses the ramp `mark-1` → `mark-3`.

### Neutral

`ink` carries text and `muted` secondary text (AA on `bg` and `surface`). The pane is `bg`; bars, selected rows and quiet fills use `surface`, and pressed or segmented backgrounds `surface-strong`. `line` draws 1px dividers and control borders; inputs and selects add a `control-stroke` bottom edge, which meets 3:1.

### States

Errors and deletions use `danger` (on `danger-tint` for message bars); warnings use `warning` on `warning-bg`. Every pair passes WCAG AA, checked by the token test in light and dark.

### Dark theme

Each token has a dark value under `:root[data-theme='dark']` (pane `#0F1524`, brand `#8FA8F0`, text on brand `#0F1524`), which `src/shell/theme.ts` sets before the first render. Inside Office the pane follows Office's theme: `officeTheme.isDarkTheme`, else the luminance of its body colour, else light; Word, Excel and PowerPoint raise no theme-change event, so the theme is read again when the pane regains focus. The pane never falls back to the system's theme, which can disagree with Office's. The browser demo and the standalone window follow `prefers-color-scheme` as it changes. Previews keep their output colours: an element marked `data-theme="light"` (the Word and Excel result box, slides and their thumbnails, the chart, the report, slide maps, the theme sample and the demo document) takes the light tokens, its own text colour and `color-scheme: light` inside a dark page. The select chevron is a token with a stroke for each theme.

**The Visible State Rule.** Retain the text and icon cues accompanying color: selected tasks have a check, and results say “待确认” or “已写入”.

## Typography

The stack is `"Segoe UI Variable Text", "Segoe UI", -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei UI", "Microsoft YaHei", sans-serif`; nothing is downloaded.

- Sizes: 12 captions and notes; 13 secondary text; 14 body and controls; 15 document previews; 16 pane titles; 20 desktop page titles.
- Weights 400 and 600 only. Line height 1.45; previews 1.65.
- `formula` uses a monospace stack. General document previews keep the system face even inside a `pre` element.

## Layout

Below 960px (the task pane, 320–480px wide) a sticky 48px header holds the mark, the task switcher, the model button and an overflow menu, over one column with 16px gutters. From 960px (the desktop window) the header is a 44px top bar: the mark, the app switcher in the browser demo, the task tabs, the model button, and Chat, Settings, Guide and the language on the right. Page labels collapse to icons below 1200px, and the tabs scroll sideways rather than the page. Page content is at most 1260px wide with 24px by 32px padding. Message bars sit in the flow under the header and never cover content. The CSS body minimum is 280px; nothing scrolls sideways from 300px. Settings remain a single column with a 620px maximum width.

The Word and Excel workbench (and PowerPoint's Text mode) reads top to bottom in one column with 16px gaps: the source row, instructions and Generate, then the result. From 960px it is a 400px input column beside a flexible result column, 32px apart. The result ends with its action footer, pinned to the bottom of the view while the result scrolls under it; a new result scrolls into view so the footer never covers its heading.

PowerPoint's other workflows (素材生成, 编辑现有, 数据图表) read the same way in the pane: their toolbar once there is something to act on, the inputs, then the result. From 960px each is a 240px input column (300px from 1200px) beside its result, divided by a 1px line, under a toolbar that spans both. A deck preview splits once more: the selected slide, its filmstrip and the whole-draft refine on the left, and that slide's inspector, 260px wide (300px from 1200px), on the right. Grid rows are `auto 1fr` aligned to the start, so a tall result never stretches the inputs. Each result ends with a pinned bar (see PowerPoint workflows).

Long result text and target labels wrap. Confirmation comparisons stack at 600px; each text region scrolls independently and remains keyboard-focusable. The modal itself is bounded by the viewport and can scroll.

## Elevation & Depth

Resting surfaces use 1px lines and tonal fills, never shadows. Menus and popovers use `--shadow-menu`; dialogs use `--shadow-dialog` over `--overlay`. Motion is limited to 120ms fades and slides (`--motion`) and is off under `prefers-reduced-motion`. Loading indicators rotate at one second per revolution.

## Shapes

Every corner is `--radius` (4px); only circles use 50%. Controls are 32px (compact) or 36px (default) tall on a 4px grid. The focus ring is 2px `brand` with a 1px offset. Borders, not lift or scale effects, define control edges.

## Components

### Buttons

The shell and the Word and Excel workbench use the Office-sized controls in `src/ui`: primary (`brand` fill), secondary (a `line` border) and subtle (no border until hover) buttons, 36px tall or 32px compact, and icon buttons with a tooltip name. A split button pairs the main action with a chevron that opens the other choices as a menu; a long main label, such as a sheet name, ends in an ellipsis before anything wraps, and the menu opens above the button when there is no room below. Chips (更简短, 求和…) are compact secondary buttons that add a common request to the instructions. Disabled buttons use opacity 0.48 and a not-allowed cursor. Every page's `.primary`, `.secondary` and `.danger` buttons are 36px, and PowerPoint's icon buttons 32px; a file picker drawn as a button is a label around a hidden file input and centres its text like a button.

### Inputs / Fields

Inputs and selects have a 44px minimum height, a `line` border with a `control-stroke` bottom edge, and a `bg` fill. Native select behavior is retained with a standard chevron and normalized appearance so WebKit respects the control height. Textareas resize vertically and use a 1.85 line height, except in the workbench: the source text is 13px at 1.65 with a 120px minimum height, and the instructions and the refine line grow from one line to four instead of resizing. Ctrl+Enter (⌘↵ on a Mac) in the instructions generates, but not while an input method is composing. Narrow document inputs use 16px type. A field inside its label reads at weight 400 under the label's 600. Disabled fields use muted text on `surface`; invalid fields have an error border plus an associated message. Length limits report the excess without truncating pasted content.

Model connection starts with a provider selector and API key. Presets fill the service name, endpoint and model without sending a request; the destination remains visible as wrapping help text. A single “连接并保存” action tests before saving. Advanced settings disclose editable names, endpoints, model IDs, timeouts and an offline save action. Custom profiles open these fields immediately; existing saved values remain intact. The saved-profile toolbar appears only after at least one profile exists. Changing the provider or endpoint clears its credential and remember-key choice.

### Navigation

The header owns navigation. The task switcher (current task and a chevron) opens a menu of this app's tasks, or of PowerPoint's four workflows; PowerPoint's three text tasks then sit in a segmented control. The model button names the current model and opens a menu of models plus "Model settings…". The overflow menu holds Chat, Model settings and User guide, the language item (named in the language it switches to, so a reader of either language can find it) and, in the browser demo, the app choice. From 960px the tasks are pivot tabs and the pages are buttons. Other pages show a back button (返回工作台) and their title. Inside Office the app is fixed, so it isn't shown. Menus follow the ARIA menu-button pattern; tabs use manual activation, because switching a task clears its result. Busy work disables the switchers, the page items and back, as before.

After navigating, focus moves to the new page's h1 without scrolling, so the page is announced and its remembered scroll position kept; it never moves on first load. Each page's h1 is visually hidden, because the header shows the title, and Back focuses the work page's.

Within a PowerPoint workflow, the toolbar holds tools, not navigation. Each toggle opens its panel under the row of toggles; Escape on the toggle or inside the panel closes it and returns focus to the toggle. The filmstrip selects slides with the arrow keys, Home and End, and the selected thumbnail carries `aria-current`.

### Task choices and status

Task choices use outlined rectangular buttons, a `brand-tint` selected fill, a `brand` border, stronger text weight, and a check icon. A pending result label becomes an applied label only after writing. Connection and result badges are informational, not clickable filters.

The result's header names its kind (草稿, 回答, 公式, 报告, 新工作表, 大纲) and its size (“7 处修改”, “2 节 · 1 张表”), with a status: 已写入, or 旧预览 when the input changed. A plain-text rewrite opens as tracked changes against the text it was made from, like Word's Review tab: deletions struck through in `danger`, insertions underlined in `brand`, each change a button that offers 接受 / 拒绝 (all start accepted; the header then counts “接受 3 / 4 处修改”). A 修订 | 最终稿 switch shows the merged text; formatted results and rewrites with too many changes show the final version only, with the reason beside the switch. Copy, download, the dialog, the write and refining all use the merged text, so a rejected change stays rejected in the next round, and rejecting every change disables writing. Under the result, a local figure check says whether the source's figures survived, or which figures are missing or new; it never calls the model.

A generated formula names its target (公式目标) in the brand colour just above the formula; the target is the cell selected when generating, kept only with the result it was made for, and the write goes there: the write button names it (写入 Sheet1!E2) and the footer's note says so. Changing input preserves the previous result and labels it “旧预览”; writing stays disabled until a fresh result is generated. Failed or cancelled regeneration preserves the previous result and offers 重试 in the result area. Entering settings/help preserves the mounted workbench and tracked source. Drafts are not persisted to browser storage.

### Action footer

The result ends with one footer, a group named 写入. Its row holds a split button for the main write (替换选区, 插入报告, 写入 {cell}, 创建新工作表, 创建幻灯片, or 复制 for answers) with the other ways to use the result behind 更多写入方式, and a subtle 放弃草稿 on the right, which clears the draft and returns focus to Generate. Under the row, a muted line says what the write does where the button alone doesn't, and, with a real model, that refining sends the current draft and recent conversation. The last action's message bar (copied, written, an error) sits at the top of the footer, beside the actions it reports on; with no result in view, messages sit under the header.

### Structured document editing

Report previews use native heading, paragraph, list and table semantics. Tables scroll within their own region. Reports, tables and outlines show section/row/page counts before the content. Result content has a 560px maximum height and scrolls inside it, except tracked changes, which flow with the page so a change's menu is never cut off; the pinned footer keeps the write actions in reach either way.

A new sheet's preview ends with its totals row (bold, over a heavier rule). Dropdown columns carry a brand ▾ in the header, and their values are listed under the table. The table editor's column inspector holds the column total and dropdown values beside the display format. Reports cite their files. A section's sources render as a small muted line under it (9pt #595959 in Word), and a references list closes the report. Both labels follow the report's language, not the interface's. A report outline reuses the slide plan's card pattern: heading, points, files, table, and move, add and remove. It sits in the result area until a report exists, then folds under the generate row. Visual editors retain the existing labeled-control vocabulary. Report sections expose titles, paragraphs, bullets and table cells. Slides expose title, one-bullet-per-line editing and page order controls. Excel tables use a grid with one keyboard tab stop and arrow-key cell navigation, followed by a typed cell editor; unapplied changes block completion and writing. “取消本轮编辑” restores the result from the start of that editing session. JSON editing remains an explicit alternative; downloads state their actual JSON/text format.

Warnings use the documented amber foreground/background and always include explanatory text. Word document HTML deliberately uses neutral black headings, gray table borders and light blue table headers: document formatting is separate from the indigo application shell. These colors are intentional output styles, not UI drift.

Slide preview numbers reserve two nonshrinking characters so narrow Office panes keep `01` on one line. Template themes are read locally from a `.pptx` or `.potx`: the colour scheme through the master's colour map, the master background and title colour, the heading and body fonts, and the slide size. Because pptxgenjs writes one typeface per text run, each text box, list or table uses the template's East Asian font when its text contains CJK characters, and the Latin font otherwise. A template with master art (shapes outside placeholders, or a picture or gradient background) is also kept, without its own slides, in IndexedDB, and exported decks are built inside it: the rendered slides, notes, charts and media move into the template package with their relationship ids, and each slide points to the template's Title Only layout, or its Title Slide layout for covers and closing slides. Content is laid out on a virtual page the size of the union of the content layout's title and body placeholders and then moved into place, so it stays clear of the art; covers use the Title Slide's title and subtitle placeholders and the text colours they show there (the placeholder's own, else the master's text style through the layout's colour map). PowerPoint draws the art in the export; the preview approximates it from pictures, preset-shape fills, lines, text and groups, and skips what browsers cannot draw, such as EMF. Without art, the export is unchanged. Statement, agenda, section and comparison slides reuse the title, subtitle, bullets and columns fields (a comparison adds a recommended index), so parsing, planning, editing and the working copy handle them like the other slide types. Agenda items and comparison headings and points are limited by width rather than characters (30, 20 and 30 em, measured with the layout's own estimate, so about 30 Chinese or 50 English characters for items and points): the longest allowed content fits at readable sizes under a two-line title in either language, and the layout-overflow test checks that none of their text shrinks at those limits. Deck styles (classic, bold, minimal) are a theme field the layout reads: on content slides they change only decoration (the title rule or bar, card tints), never where text goes, so the fit checks hold in every style; bold and minimal covers, closing and section slides use the large-type block of statements and sections (with an accent fill in bold), which the layout-overflow test checks at the parse limits; inside a template frame nothing is filled, because the template's own layouts draw covers and section slides. Section numbers are computed from the deck at layout time, and inside a template section slides go on its Section Header layout, with the number before the name in its title placeholder. Native PowerPoint output estimates font sizes from the text and the space available before Office auto-fit, because PowerPoint does not reliably recompute auto-fit when a file opens; this also avoids the line-spacing compression observed with dense Chinese text. Lines are estimated word by word for Latin text and per character for CJK text. Lists, metric cards and process steps take the largest size in their range that fits with a margin, then without it, and only then rely on auto-fit. Each list is one text box of bullet paragraphs, so it edits as a list. A two-line title gets the narrowest box that keeps it on two lines, so the lines come out about equally long. Dense-content guidance remains visible because font metrics and templates differ. Structured Word reports start in a new paragraph so their heading styles do not affect existing text.

### PowerPoint workflows

**Toolbar.** 素材生成 opens with a toolbar named 整稿工具: 模板, 样式 and 尺寸 toggles whose panels hold the deck settings (fields at most 640px wide), joined by 检查成稿, 快速换主题 and 优化布局 once a draft exists. 编辑现有 shows 页面工具 (直接改文字, 快速换主题, 优化布局) once slides are read; where the host can't apply a theme, a line under the toggles says so and how to get one. The toggles are subtle buttons; the open one takes the `surface-strong` fill.

**Inputs.** The sources picker comes first and is shared: each workflow shows the same parsed files and choices. The workflows have no page headings; only 编辑生成稿工作副本 keeps one, because it names the copy being edited. Under Plan slides and Generate deck one muted line, with a shield icon, says what gets sent. Fields read in regular weight under their 600 labels.

**Slide plan.** Each slide is a compact row: its number, the takeaway, the layout (with its data and picture choices), the points and the row's actions. From 760px of plan width a row is one line under column headers (结论 · 版式 · 要点); narrower, the number and actions share the first line and the fields stack under it at full width.

**Deck preview.** The heading carries the page count, a warning message bar when the draft is out of date, and the file title. The selected slide is drawn large, with the filmstrip as one sideways row that scrolls inside itself (above the slide in the pane, below it on desktop). The inspector, 修改第 N 页, holds the slide's layout (版式：…), its review findings (检查结果), the slide refine, every field, its sources, background and order; on desktop it is a column, in the pane a disclosure that starts open. 调整整份草稿 refines the whole draft under the slide.

**Pinned bar.** Every result ends with one bar, a group named for what it does: 使用这份草稿, 应用改动 or 使用这张图表. A muted note says where the main action puts the result; Download comes next, then the main action. A deck's main action is the first one PowerPoint allows (insert after the selected slide, append, open in PowerPoint, edit a working copy), and the others sit behind 更多使用方式. Confirmations open inside the bar, as does 插在第几页之后 for a chart; 返回预览 and 返回检查 return focus to the button or toggle that opened them. The bar sticks to the bottom of the view while its result scrolls under it. A field that takes focus in the result moves clear of it, and its buttons wrap, right-aligned, before a label is cut short. While busy, out of date or after an insert attempt, inserting is disabled, as before.

**Messages.** The last notice and the progress line sit above the workflow as message bars, dismissed with 关闭; warnings about the inputs or a result appear where they apply.

### Settings, Chat and Guide

**Settings** reads as sections under headings, each under a 1px line, in a column at most 760px wide: 模型 (the saved models, the one in use marked 当前使用, and 新增), 连接 (the service, the key, Advanced as a disclosure, and 连接并保存), 配置管理 (import, export and delete) and 关于 (the version). From 960px labels sit in a 180px column beside their fields, with help lines and actions lined up under the fields; in the pane they stack. A help line sits close under its field without relying on `:has()`.

**Chat** has the workbench's model menu (src/shell/ModelMenu.tsx) and 清空对话 in one row, then a plain list: your messages on `surface`, answers on the page, with no avatars or bubbles. Once a conversation starts the input is pinned to the bottom of the view, and a new exchange is revealed above it; before that it follows the suggestions, so a short pane never hides them. The menu is disabled while a reply runs; when the shared service is unavailable only its models are, so 模型设置… stays reachable.

**Guide** has no hero: the three steps, then short sections under 1px lines, ending with 图文指南, which links both illustrated PPTX guides on the Pages site and the README. The native window can't open web links, so it shows none.

**Empty states** are one sentence with the next action, such as Edit slides' 读取页面后，填写编辑要求并生成修改方案。

### Cards / Containers

There is no card around the workbench or the result: 1px lines and spacing separate the parts. The document preview is the one box, a `bg` fill with a 1px `line` border, 4px corners and 12px by 16px padding, holding 15px text at 1.65. While editing, the box steps back and the editors bring their own fields. Before a result exists the result area shows one muted sentence. Its keyboard-visible outline is the 2px `brand` focus ring, as on every other control.

### Write confirmation

The native dialog is an Office dialog: its title asks the action as a question (替换选区？, 插入到光标处？, 写入公式？, 插入报告？, 创建新工作表？, 创建幻灯片？), and its buttons sit on the right, 返回检查 then 确认写入. It shows the named target and before/after content. Structured content is converted to readable text rather than raw JSON. Comparison regions have 100px minimum and 260px maximum heights, reduced to a 170px maximum in narrow panes. Their `tabIndex=0` and the `brand` focus ring make scrollable content reachable from the keyboard. The dialog initially focuses “返回检查”, cycles through its focus targets, and restores focus to what opened it on close: the main write button, or the split button's toggle when the write came from its menu, including WebKit where mouse clicks do not focus buttons. Busy and error states govern the action buttons. When a plan offers ways to write (a formula's single cell or column fill), they appear as a 写入方式 radio group after the comparison, first choice selected, each with its detail and warning beneath its label; the checked radio joins the focus cycle.

## Do's and Don'ts

### Do:

- **Do** use the tokens in `src/ui/tokens.css`; never write a colour literal in another stylesheet.
- **Do** retain labels, icons, and focus outlines alongside color states.
- **Do** preserve the input-to-preview order when the workspace stacks.
- **Do** keep long confirmation content scrollable and keyboard-focusable.

### Don't:

- **Don't** add shadows to resting surfaces or corners other than 4px.
- **Don't** replace document preview text with monospace unless it is a formula.
- **Don't** present pending output with the applied-state label before a write succeeds.
- **Don't** infer Office host verification from the browser layout or screenshots.