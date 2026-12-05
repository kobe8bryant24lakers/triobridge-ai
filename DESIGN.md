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

The frontmatter records the light theme. Every colour is a CSS custom property in `src/ui/tokens.css`, and `tests/design-tokens.test.ts` keeps colour literals out of every other stylesheet (slide and preview content lines are marked `token-exempt`).

## Colors

### Brand

`brand` (#23408E) carries primary buttons, links, the focus ring, insertions and "kept" checks; `brand-hover` darkens it, and `brand-tint` marks selection and checks. Text and icons on a brand fill use `on-brand`. There is no green in the UI: success uses the brand indigo. Office's own host colours (`host-word`, `host-excel`, `host-powerpoint`) appear only in host glyphs. The mark uses the ramp `mark-1` → `mark-3`.

### Neutral

`ink` carries text and `muted` secondary text (AA on `bg` and `surface`). The pane is `bg`; bars, selected rows and quiet fills use `surface`, and pressed or segmented backgrounds `surface-strong`. `line` draws 1px dividers and control borders; inputs and selects add a `control-stroke` bottom edge, which meets 3:1.

### States

Errors and deletions use `danger` (on `danger-tint` for message bars); warnings use `warning` on `warning-bg`. Every pair passes WCAG AA, checked by the token test in light and dark.

### Dark theme

Each token has a dark value under `:root[data-theme='dark']` (pane `#0F1524`, brand `#8FA8F0`, text on brand `#0F1524`). The workbench follows Office's theme from Phase 4. Previews keep their output colours: a slide or a Word paragraph doesn't turn dark.

**The Visible State Rule.** Retain the text and icon cues accompanying color: selected tasks have a check, and results say “待确认” or “已写入”.

## Typography

The stack is `"Segoe UI Variable Text", "Segoe UI", -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei UI", "Microsoft YaHei", sans-serif`; nothing is downloaded.

- Sizes: 12 captions and notes; 13 secondary text; 14 body and controls; 15 document previews; 16 pane titles; 20 desktop page titles.
- Weights 400 and 600 only. Line height 1.45; previews 1.65.
- `formula` uses a monospace stack. General document previews keep the system face even inside a `pre` element.

## Layout

The desktop shell has a maximum width of 1260px, a 212px navigation column, and 32px vertical outer margins. At widths of at least 1100px, horizontal margins are at least 24px. Main content uses 33px by 34px padding. The work area splits input and preview into `1fr / 0.96fr` columns with a 28px gap.

At 1099px and below the shell fills the viewport, loses its outer border and rounding, and uses a 180px navigation column; content gutters become 24px. At 850px and below the workspace stacks input above preview. At 600px and below navigation moves above the content as one row of text-only underlined tabs that never wraps; below roughly 300px it scrolls sideways inside its own box. Inside Office (`.office-shell`) the whole header is that single row, followed by the language toggle (≤ 64px tall). The brand is hidden there because the Office title bar already names the add-in. The browser demo keeps a brand row and a row of host buttons above the tabs (≤ 160px). Content gutters become 18px. The CSS body minimum is 280px. Settings remain a single column with a 620px maximum width.

Task options stay in two columns. Long result text and target labels wrap. Confirmation comparisons stack at 600px; each text region scrolls independently and remains keyboard-focusable. The modal itself is bounded by the viewport and can scroll.

## Elevation & Depth

Resting surfaces use 1px lines and tonal fills, never shadows. Menus and popovers use `--shadow-menu`; dialogs use `--shadow-dialog` over `--overlay`. Motion is limited to 120ms fades and slides (`--motion`) and is off under `prefers-reduced-motion`. Loading indicators rotate at one second per revolution.

## Shapes

Every corner is `--radius` (4px); only circles use 50%. Controls are 32px (compact) or 36px (default) tall on a 4px grid. The focus ring is 2px `brand` with a 1px offset. Borders, not lift or scale effects, define control edges.

## Components

### Buttons

Primary, secondary, and danger actions share a minimum height of 44px, the `button` type role, and the frontmatter padding. Secondary actions keep a thin `line` border. Text actions use a 36px minimum height and underline on hover; icon buttons are 40px squares. Disabled buttons use opacity 0.48 and a not-allowed cursor. The CSS has no separate pressed animation.

### Inputs / Fields

Inputs and selects have a 44px minimum height, a `line` border with a `control-stroke` bottom edge, and a `bg` fill. Native select behavior is retained with a standard chevron and normalized appearance so WebKit respects the control height. Textareas resize vertically and use a 1.85 line height. The source textarea has 14px padding and a 187px minimum height, reduced to 165px in narrow panes. Narrow document inputs use 16px type. Disabled fields use muted text on `surface`; invalid fields have an error border plus an associated message. Length limits report the excess without truncating pasted content.

Model connection starts with a provider selector and API key. Presets fill the service name, endpoint and model without sending a request; the destination remains visible as wrapping help text. A single “连接并保存” action tests before saving. Advanced settings disclose editable names, endpoints, model IDs, timeouts and an offline save action. Custom profiles open these fields immediately; existing saved values remain intact. The saved-profile toolbar appears only after at least one profile exists. Changing the provider or endpoint clears its credential and remember-key choice.

### Navigation

In the browser demo, host buttons pair an icon with a name. The active host uses deep green with white content and a trailing chevron on desktop. Inside Office the host is fixed, so a non-interactive current-app label (accent-soft fill, icon and name) replaces the buttons. Utility navigation shows short labels (工作台 / 对话 / 设置 / 指南; Workbench / Chat / Settings / Guide). Each button's accessible name keeps the full page name, which contains the visible label. It uses a pale green active fill on desktop and an accent underline in narrow panes. The language control is a toggle with the 文A icon that names the target language (English / 中文), so a reader of either language can find it. Existing disabled and hover treatments remain distinct from selection.

### Task choices and status

Task choices use outlined rectangular buttons, a `brand-tint` selected fill, a `brand` border, stronger text weight, and a check icon. A pending result label becomes an applied label only after writing. Connection and result badges are informational, not clickable filters.

A generated formula names its target (公式目标) in the brand colour just above the formula; the target is the cell selected when generating, kept only with the result it was made for, and the write goes there, as the hint under the write button says. Changing input preserves the previous result and labels it “旧预览”; writing stays disabled until a fresh result is generated. Failed or cancelled regeneration preserves the previous result. Entering settings/help preserves the mounted workbench and tracked source. Drafts are not persisted to browser storage.

### Structured document editing

Report previews use native heading, paragraph, list and table semantics. Tables scroll within their own region. Reports, tables and outlines show section/row/page counts before the content. Result content has a 560px maximum height so review and write actions remain reachable.

A new sheet's preview ends with its totals row (bold, over a heavier rule). Dropdown columns carry a brand ▾ in the header, and their values are listed under the table. The table editor's column inspector holds the column total and dropdown values beside the display format. Reports cite their files. A section's sources render as a small muted line under it (9pt #595959 in Word), and a references list closes the report. Both labels follow the report's language, not the interface's. A report outline reuses the slide plan's card pattern: heading, points, files, table, and move, add and remove. It sits in the result area until a report exists, then folds under the generate row. Visual editors retain the existing labeled-control vocabulary. Report sections expose titles, paragraphs, bullets and table cells. Slides expose title, one-bullet-per-line editing and page order controls. Excel tables use a grid with one keyboard tab stop and arrow-key cell navigation, followed by a typed cell editor; unapplied changes block completion and writing. “取消本轮编辑” restores the result from the start of that editing session. JSON editing remains an explicit alternative; downloads state their actual JSON/text format.

Warnings use the documented amber foreground/background and always include explanatory text. Word document HTML deliberately uses neutral black headings, gray table borders and light blue table headers: document formatting is separate from the indigo application shell. These colors are intentional output styles, not UI drift.

Slide preview numbers reserve two nonshrinking characters so narrow Office panes keep `01` on one line. Template themes are read locally from a `.pptx` or `.potx`: the colour scheme through the master's colour map, the master background and title colour, the heading and body fonts, and the slide size. Because pptxgenjs writes one typeface per text run, each text box, list or table uses the template's East Asian font when its text contains CJK characters, and the Latin font otherwise. A template with master art (shapes outside placeholders, or a picture or gradient background) is also kept, without its own slides, in IndexedDB, and exported decks are built inside it: the rendered slides, notes, charts and media move into the template package with their relationship ids, and each slide points to the template's Title Only layout, or its Title Slide layout for covers and closing slides. Content is laid out on a virtual page the size of the union of the content layout's title and body placeholders and then moved into place, so it stays clear of the art; covers use the Title Slide's title and subtitle placeholders and the text colours they show there (the placeholder's own, else the master's text style through the layout's colour map). PowerPoint draws the art in the export; the preview approximates it from pictures, preset-shape fills, lines, text and groups, and skips what browsers cannot draw, such as EMF. Without art, the export is unchanged. Statement, agenda, section and comparison slides reuse the title, subtitle, bullets and columns fields (a comparison adds a recommended index), so parsing, planning, editing and the working copy handle them like the other slide types. Agenda items and comparison headings and points are limited by width rather than characters (30, 20 and 30 em, measured with the layout's own estimate, so about 30 Chinese or 50 English characters for items and points): the longest allowed content fits at readable sizes under a two-line title in either language, and the layout-overflow test checks that none of their text shrinks at those limits. Deck styles (classic, bold, minimal) are a theme field the layout reads: on content slides they change only decoration (the title rule or bar, card tints), never where text goes, so the fit checks hold in every style; bold and minimal covers, closing and section slides use the large-type block of statements and sections (with an accent fill in bold), which the layout-overflow test checks at the parse limits; inside a template frame nothing is filled, because the template's own layouts draw covers and section slides. Section numbers are computed from the deck at layout time, and inside a template section slides go on its Section Header layout, with the number before the name in its title placeholder. Native PowerPoint output estimates font sizes from the text and the space available before Office auto-fit, because PowerPoint does not reliably recompute auto-fit when a file opens; this also avoids the line-spacing compression observed with dense Chinese text. Lines are estimated word by word for Latin text and per character for CJK text. Lists, metric cards and process steps take the largest size in their range that fits with a margin, then without it, and only then rely on auto-fit. Each list is one text box of bullet paragraphs, so it edits as a list. A two-line title gets the narrowest box that keeps it on two lines, so the lines come out about equally long. Dense-content guidance remains visible because font metrics and templates differ. Structured Word reports start in a new paragraph so their heading styles do not affect existing text.

### Cards / Containers

The preview is a bordered container using `--radius`. It changes from the empty to the ready surface when content exists and from centered empty guidance to document text and actions. Its keyboard-visible outline is the 2px `brand` focus ring, as on every other control.

### Write confirmation

The native dialog shows the named target and before/after content before the action row. Structured content is converted to readable text rather than raw JSON. Comparison regions have 100px minimum and 260px maximum heights, reduced to a 170px maximum in narrow panes. Their `tabIndex=0` and the `brand` focus ring make scrollable content reachable from the keyboard. The dialog initially focuses “返回检查”, cycles through its focus targets, and restores focus to the explicit triggering button on close, including WebKit where mouse clicks do not focus buttons. Busy and error states govern the action buttons. When a plan offers ways to write (a formula's single cell or column fill), they appear as a 写入方式 radio group after the comparison, first choice selected, each with its detail and warning beneath its label; the checked radio joins the focus cycle.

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