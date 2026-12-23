# Refined porcelain: a calmer look and an easier flow

Status: look A approved 2026-12-22 ("go with the refined porcelain look"), with the four-phase order below · phase 1 built as PR #62 · phase 2 as PR #63 · phase 3 as PR #64 · charts from text, in a design of its own, as PR #65 · the Mac Services entry as PR #66 · phase 4 built on it, detailed here

## Why

The user asked to "do overall function and UI optimize, check the overall UI style and color, and then optimize to make the tool more beautiful and easier to use".

An audit of v0.17.4 in the browser build, in the real pane at 360px unless noted, found:

- **Boxes inside boxes.** A rewrite's text sits in a bordered box inside a bordered card, and gets 268 of the pane's 360 pixels (74%). One deck card shows six control heights: 32, 36, 40, 42, 44 and 45px. Selects are 16px type among 14px fields.
- **Uneven rhythm.** There are 19px above a result and none between it and its figure check.
- **Dark mode glares.** Text results and formulas sit in white boxes on a dark pane.
- **The request box can be out of sight.** In a 340×600 pane it is cut off in Chinese Word (it ends at 619px) and almost wholly below the fold in English Word (it starts at 582px).
- **PowerPoint's main buttons are far away.** An 8-slide plan is 25 fields, with its build button 2,626px down, 4.5 screens. The deck's insert button is 1,402px down.
- **Waiting looks frozen.** A running request shows one still line of text.
- **Two names for one action.** 写一份报告/结构化报告, 写公式/生成公式, 分析数据/分析建议, 新建表格/创建数据表.
- **Two brand colours.** The homepage and its icon are green; the app is indigo.

## Goals

1. **Calmer.** One frame per thing, depth from tone rather than outlines, colour kept for the next step.
2. **The request box is always in view**, from the first screen on, at every size the pane opens at.
3. **The main action is always in reach**, in every app.
4. **One name per action**, wherever it appears.
5. **The tool says what it is doing**, and what to do when something fails.
6. **One brand**, from the homepage to the pane.
7. **Nothing lost.** Every task, safety check, language, entry point and keyboard path keeps working.

## Non-goals

- No change to task prompts, model requests, file reading, the PPTX builder or what is written to Office.
- No word-by-word replies. Every request is sent with `stream: false`, and a reply crosses four transports (direct, the development proxy, the local service, the native window), so that is a project of its own.
- No new icon artwork beyond recolouring, no illustrations, no remote fonts.

## Anti-goals (failures even if everything works)

- Gradients, glows, pill badges, sparkles, greetings or taglines. The user called an earlier version "too AI-generated"; the pane still belongs next to Office's own.
- A prompt that changes because a label did.
- Contrast below WCAG AA in either theme, or text cut off in Chinese or English at 320px.
- Sideways scrolling from 300px.

## Constraints

As in the [one-box spec](2026-12-13-one-assistant-box-design.md): panes 320–480px wide and a desktop window from 960px, `es2020`/`safari15`, three bridges, two languages, two themes, and the packaged window checked by `offline/verify-ui.mjs`.

## Approaches

Three looks were mocked up on the same screens, with the same layout fixes in each.

1. **A. Porcelain, refined (chosen).** The indigo the user picked on 2026-12-04, one step brighter; white cards on a softly tinted ground; softer corners.
   - It relaxes two rules approved then: 4px corners with no resting shadow, and results that keep light colours in dark mode.
2. **B. Each app in its own colour.** Word blue, Excel green, PowerPoint orange.
   - The most colourful, but PowerPoint's orange is nearly the red of deletions and errors, and it means three palettes in two themes.
3. **C. Today's look, tidied.** White ground, outlines, 4px corners.
   - The smallest change, and still the plainest.

## The look

### Colour

| Token | Light | Dark | Use |
|---|---|---|---|
| `--ground` (new) | `#F4F6FB` | `#131825` | the pane, behind everything |
| `--bg` | `#FFFFFF` | `#1B2233` | what sits on the ground: cards, the request box, fields, menus, dialogs |
| `--surface` | `#EDF0F7` | `#252E45` | quiet fills and hover |
| `--surface-strong` | `#E1E6F1` | `#303B58` | pressed, segmented background |
| `--line` | `#E1E6F0` | `#2B3550` | hairlines |
| `--ink` | `#18202F` | `#E8ECF5` | text |
| `--muted` | `#586178` | `#A3ADC4` | secondary text |
| `--brand` | `#2447A8` | `#9FB4F7` | the next step, links, focus, insertions, "kept" |
| `--brand-hover` | `#1B3786` | `#B6C6FA` | hover |
| `--brand-tint` | `#E9EEFB` | `#29345A` | your messages, selection, icon tiles |
| `--danger` | `#B83A27` | `#F28A74` | deletions, errors |

Every text pair keeps AA on both `--ground` and `--bg`. Field edges keep a 3:1 stroke on both.

### Depth and shape

- Three layers: the ground, what sits on it, and what floats over it. Only the request box and menus cast a shadow (`--shadow-lift`, `--shadow-menu`).
- Corners: `--radius` 6px for controls, `--radius-card` 10px for cards, the request box, menus and dialogs, `--radius-small` 4px inside a control.
- One solid indigo button per card. Send is quiet until there is something to send.

### Type and controls

- Sizes 12, 13, 14, 15 and 16, plus 20 on desktop pages. Nothing below 12, except a slide's own drawing and its theme samples.
- Weight 600 for titles and the primary button only; secondary buttons and chips are 400.
- Fields are 36px tall like the buttons beside them, compact controls 32px, inline ones 24–28px. Fields use 14px type at every width.

## Phase 1: the look, the request box and the names

### The request box is always in view

- The work page fills the window: the conversation, or the starters, above; the box at the bottom, from the first screen on. Content scrolls behind it.
- In a pane too short for both, the starters scroll. The box never does.
- The box is a white card with the lift shadow. It opens two lines tall and is one line once there is a conversation; it still grows to eight.
- Send is a 32px icon button named 发送. It is a quiet fill until it can send, then indigo. While a request runs it is 停止, with its label.

### Starters

- One card with a row per starter, 44px each: an icon on a tinted tile, the name, and a short note at the far end. A row whose note doesn't fit drops the note, never part of it; it stays the row's accessible description.
- The heading says how to begin: 选中文字，然后输入要求 / *Select text, then say what you want*; 选中数据，然后提问或输入要求; 选中幻灯片，或直接说要做什么.
- The browser demo's note and sample picker become one short strip.

### One name per action

The starter, the action menu, the message and 换成… all use the task's label; a starter that needs words adds "…".

| Task | Was | Now |
|---|---|---|
| Word `report` | 写一份报告… / 结构化报告 · *Report… / Structured Report* | 写报告 · *Report* |
| Word `translate` | 翻译成英文 / 翻译文本 · *Translate to Chinese / Translate* | 翻译 · *Translate*; the starter keeps naming its direction |
| Excel `formula` | 写公式… / 生成公式 · *Formula… / Generate Formula* | 写公式 · *Formula* |
| Excel `analyze` | 分析数据 / 分析建议 · *Analyze data / Analyze Data* | 分析数据 · *Analyze data* |
| Excel `table` | 新建表格… / 创建数据表 · *Create a table… / Create a Table* | 新建表格 · *Create a table* |

English labels take sentence case throughout: *Explain a formula*, *Make a deck*, *Change selected slides*, *Presentation outline*, *Rewrite slide text*, *Organize key points*.

**The model still gets the old names.** `buildMessages` sends the label as `task`. Each task keeps that name in `promptName`, so no task's prompt changes; a test pins every one of them in both languages.

One prompt does follow the screen: the guidance behind questions about the add-in (`generalInstruction`) quotes button names, so its English says *Make a deck* and *Change selected slides*.

### Messages

- Your words sit in a tinted bubble. Under it, one muted line: the task, what was read (opens the read-only view, as now), files, and ⋯ for 换成….
- A request sent without words shows its task as the bubble.

### Result cards

- One frame: text sits on the card, with no box around it, and gets at least 84% of a 360px pane.
- The header holds the kind, the size and state, 修订 | 最终稿, and Edit as an icon. It stays on one row at 360px in both languages, before and after writing.
- Under the result, with even spacing: the figure checks, then where it came from (the model, or 固定演示样例 · 未调用 AI).
- The footer: the main write and its other ways, Copy as an icon beside it, and 放弃 (was 放弃草稿, which was wrong for an answer).
- A formula reads like Excel's formula bar: the cell, *fx*, the formula.
- Reports and tables scroll inside the card at 560px, as today.
- Earlier results are flat on the ground, so the live card is the one that stands out.

### Dark mode

Text, answers, formulas, reports and tables follow the theme. Slides, charts, slide maps, theme samples and the demo document keep their output colours.

### Pages and tools

- Settings and Guide sections, and each tool in More tools, sit on cards. Their content and order don't change in this phase.

### Acceptance

1. At 340×600 and 360×560, in both languages and all three apps, inside Office and in the demo, the whole request box is in the window on the first screen, and no starter is hidden behind it once scrolled to.
2. The box keeps its place when a conversation starts.
3. A rewrite's text gets at least 84% of a 360px pane.
4. The result header is one row at 360px in both languages, before and after writing.
5. Every task has one label. Every task's prompt is byte-for-byte what v0.17.4 sent, and the guidance changes only in the two button names it quotes.
6. AA holds in both themes on the work page, Settings, the guide, answers and the deck. Nothing scrolls sideways from 300px.
7. In dark mode a text result, an answer and a formula have a dark background and a slide keeps its own.
8. All existing keyboard, focus, write and refine tests pass, changed only where a label or a structure above changed.

## Phase 2: PowerPoint

### One footer for every card, always in reach

- A PowerPoint card ends in the same footer as a text result, on one row: the main action with its other ways behind the arrow, at most one more button, and 放弃. Today these take up to three rows.
- The footer sticks just above the request box while its card scrolls, for every card in all three apps. The box's height is measured, so the footer moves up with a growing box or an open panel. In a window under 440px tall it scrolls with its card.
- Behind the arrow: 下载原稿备份 for slide changes, 下载图表 PPT for a chart.
- The last action's message shows in the footer. In cards, 已规划 N 页 and 已生成 N 页 go, since the header says so.

### The plan is an outline

- Under the header, the deck's title with a pencil that renames it, then one 44px row per slide: its number, a drawing of its layout, its takeaway, and the layout with its size, such as 要点 · 2 条, or its data, such as 数据图表 · 经营数据.xlsx · 收入.
- A row opens in place to its fields and 上移, 下移, 加一页 and 删除. One is open at a time. A moved slide stays open and keeps the focus; a new one opens with the caret in its takeaway; removing one moves the focus to the row that takes its place.
- A slide that can't be built says why on its row, in place of its layout. The footer repeats the first reason as a link that opens that row.
- The footer: 按规划生成 8 页 / *Build 8 slides* (was 按规划生成整套 PPT / *Build deck from plan*, too long for one row in English), 重新规划, 放弃. The in-app guide and the guidance behind questions about the add-in follow the new name.

### The deck shows its slide first

In the pane, from the top:

1. The deck's title, renamed the same way, its page count, and download.
2. The slide, then the thumbnails: four to a row in a 360px pane, numbered underneath.
3. One row of tools: 设计, 换主题, 布局, 检查 / *Design, Themes, Layout, Review* (were 快速换主题, 优化布局 and 检查成稿).
4. 修改第 N 页, closed. Choosing a finding in 检查 opens it.
5. 页面规划, closed, as now.

- The page picker and its two arrows go. The thumbnails select a slide by click or arrow key, and are one Tab stop instead of one per slide.
- The note on how exact the preview is moves into 修改第 N 页. The note beside 插入 shows only where slides can't be inserted.

### On the desktop window

- From 960px a deck gets up to 1080px. The tools sit in the card's header, 修改第 N 页 is open beside the slide, and the slide stays in view while the fields scroll.
- Download shows its name, in the footer.

### Acceptance

1. An 8-slide plan in a 360px pane is at most 580px tall (2,750px in v0.17.4). At 340×600 and 360×720, in both languages, the build button is whole in the window as soon as the plan shows and stays there while the card scrolls.
2. At 360×720 the slide, the thumbnails, the tools and the insert button are in the window at once.
3. A rewrite, report or table taller than the window keeps its write button in the window.
4. The menu of a pinned footer is whole in the window, and every item takes a click.
5. A focused field is never left under the footer or the box.
6. Every field, tool and way to use a deck is still there. What the model is asked and what is written don't change.
7. At 320px, in both languages, no label is cut and nothing scrolls sideways.
8. At 1280px the slide is at least 640px wide, with its fields beside it.

## Phase 3: states and setup

A card is doing one of four things: waiting, showing a result, written, or stuck. Each state has one form, the same for a text result, Word's report outline and a PowerPoint card.

### Waiting

- With nothing to show yet, the card is the wait itself: the three-arch mark drawing itself, what is happening (正在改写, 正在翻译, 正在规划页面), the model and the seconds so far, over four grey lines where the text will be. No heading, no buttons: 停止 is in the box, as now.
- With a result, plan or deck already on the card, that stays, and the same line takes the place of the footer's buttons, where the click was. It waits 250ms first, so a quick local step doesn't flash.
- After 20 seconds one more line says that a model that thinks first can take a minute or two.
- Seconds are drawn, not announced. Under `prefers-reduced-motion` the mark and the lines are still.
- The box says 可以先输入下一条要求 while it waits.

### Written

- The footer says what happened and how to undo it: ✓ 已替换选区 · 可用 Office 撤销. Copy stays beside it, and ⋯ holds what still works, such as 下载文本. The write button and 放弃 go: one was disabled, and the other sounded like an undo.
- The words follow the write:

| Write | Says | Undo |
|---|---|---|
| Replace, insert, report | 已替换选区 · 已插入到光标处 · 已插入报告 | 可用 Office 撤销 |
| New sheet | 已新建工作表「项目跟踪」 | 删除该工作表即可撤销 |
| Formula | 已在 E2:E5 写入公式 (the range it filled) | 可用 Office 撤销 |
| Outline, deck, chart | 已在末尾添加 5 页 · 已在第 3 页后插入 8 页 · 已插入图表 | 可用 Office 撤销 |
| Slide changes | 已应用 3 项改动 | 可用 Office 撤销 |
| Any, in the browser demo | the same words | 演示文档，真实文件未动 |

- A warning about the write stays above that line. The header keeps the result's size; the 已写入 chip goes.
- Changing a written result, or refining it, brings the write button back, as now.
- The box says 选中下一段，继续输入要求, for the app it is in.

### Stuck

- What went wrong in a few words, what to do, and the button that does it:

| What happened | Title | Buttons, the first one solid |
|---|---|---|
| The service refused the key (401) | API Key 无效或已过期 | 更新密钥, 重试 |
| The key can't use the model (403) | 这个密钥不能使用该模型 | 模型设置, 重试 |
| No model, wrong address or model ID (400, 404) | 模型设置需要检查 | 模型设置, 重试 |
| Too many requests or no credit (429) | 请求太频繁，或额度已用完 | 重试 |
| No credit left (402: DeepSeek, OpenRouter, Claude) | 模型服务的余额不足 | 重试 |
| No reply in time | 模型没有及时回复 | 重试, 模型设置 |
| Can't connect | 连不上模型服务 | 重试, 模型设置 |
| A reply that can't be used | 模型的回复不能用 | 重试 |
| Anything else | the message alone | 重试 |

- Today's messages stay as the second line, except for 401 and 429, whose title already says it: those lines say what to do next.
- With nothing else on the card, that is the card. With a result on it, it sits above the footer's buttons, which still work on the earlier result, and its buttons are outlined: one solid button per card.
- 更新密钥 opens Settings on that model with the caret in its key; 模型设置 opens it with the advanced settings open. The button there is 连接并返回, and a connection that works returns to the card, with the focus on 重试.
- Once that model's settings have changed, or another model is chosen, the card says 模型设置已更新 and 重试 leads.
- A stopped request stays one quiet line with 重试.
- Word's report outline ends in the same footer as every other card, so its build button is always in reach.

### Setting up a model

- The page asks 你用哪家的模型？ over one row per service: a radio button, the name, and the address at the far end. Nothing is chosen for you. The chosen row opens under itself: the key, where to create one, 连接并开始, 高级设置, and one line on what connecting sends.

| Service | Address | Format | Model to start with |
|---|---|---|---|
| DeepSeek | `api.deepseek.com` | OpenAI | DeepSeek Flash, as before |
| 通义千问（北京） | `dashscope.aliyuncs.com` | OpenAI | Qwen3.7 Plus; Alibaba Cloud retires Qwen Plus, today's, on 2027-03-01 |
| OpenAI | `api.openai.com` | OpenAI | GPT-6 Luna, which OpenAI names as the replacement for GPT-4.1 mini, today's, shut down on 2027-01-14 |
| Claude | `api.anthropic.com` | Anthropic | the one Anthropic's documentation says to start with |
| OpenRouter | `openrouter.ai` | OpenAI | its Auto Router |
| 本机模型 | Ollama or LM Studio at one click, or any local address | either | typed |
| 其他兼容服务 | typed | either | typed |

  Checked against each provider's own documentation on 2026-12-22, and each address with a request that carried no real key.

- **A saved model shows its own service only**, with 换一家 for the others. A service is recognised by its address, whatever its model, so changing the model no longer turns DeepSeek into 自定义.
- 本机模型 and 其他兼容服务 open to the address, the model ID and a key that may stay empty. The page shows where requests will go. The API format is in 高级设置.
- 高级设置 holds the model ID with the recommended one a click away, the name, the timeout and 仅保存配置. A service's address isn't editable there: another address is 其他兼容服务, which starts from what the row had.
- The first model's button is 连接并开始 and goes straight to the workspace; from a stuck card it is 连接并返回; otherwise 连接并保存, and the page stays. A warning from the connection test keeps the page open in every case.
- A key the service refuses puts the caret back in the key field.
- New models wait up to 180 seconds instead of 60, since the models above now think before they answer. Saved ones keep their setting.
- Claude is called straight from the page in the browser edition, which Anthropic allows only with its `anthropic-dangerous-direct-browser-access` header. The header goes only to `https://api.anthropic.com`, and only from a page: the desktop app and the local service call it from their own process.
- The security rules stay: a key never follows a change of address or format, is never shown once saved in the shared edition, and is never exported.

### Acceptance

1. While a request runs, the card names what is happening, the model and the seconds, in all three apps and both languages. Under reduced motion nothing moves.
2. After every kind of write, the footer says what was written and how to undo it, and no button is disabled.
3. From a 401 it takes three steps to be back on the same request: 更新密钥, paste and connect, 重试. The words and the selection's text are sent as they were.
4. Every failure offers 重试, and a settings button wherever the settings are the cure.
5. A new user reaches the workspace with a service, a key and one button.
6. Every service in the list sends its first request to the address, format and model shown.
7. Saved models of v0.17.4, custom and local ones included, open on the right service with nothing changed, and saving one untouched sends the same request.
8. A key never reaches another address; the tests that prove it still pass.
9. At 320px, in both languages and themes, nothing is cut, nothing scrolls sideways, and AA holds in every new state.
10. The packaged window's own check passes with the new page.

## Phase 4: one brand

The app, its icon, its homepage and its guides look and speak as one. The app itself changes only where the new screenshots show a flaw in it.

### The homepage

- **Colours.** The green palette of `docs/site.css` becomes the app's: `ink`, `muted`, `line`, `brand` and its deeper shade, the porcelain ground in place of the olive paper, and a deep indigo for the download section. The marks and drawings of Word, Excel and PowerPoint keep their own colours. Text stays at AA.
- **The icon** is the app's. A test keeps `docs/assets/icon.svg` and `public/icon.svg` the same file.
- **The workbench picture** is retaken in the new look, in each page's own language: `workbench-en.png` and `workbench.png`, at 1440 by 877.
- **What it says** follows the app: a model is set up from a list of services; PowerPoint makes charts and tables from the figures in your words, a slide, a file or a table; the first use on a Mac needs two approvals.

### The illustrated guides

- Same slides, sections and links: 34 in English, 38 in Chinese. The cover names v0.18.0, the version these screens ship in.
- Every screenshot is retaken: the same scenes and fictional workshop, a 460px pane at twice its size, light theme, each deck in its own language, with no demo notice in view.
- The decks take the app's colours too: indigo for the cover and the general sections, a porcelain ground, and their own colours for Word, Excel, PowerPoint, model settings and troubleshooting.
- Text and notes use today's names and describe today's screens. What changed: setting up a model (slides 7–9), the names of actions (11, 16–18, 20–21), Copy beside the write button, what a card says after a write and when it is stuck, the plan's outline and the deck's tools (22–23), charts from text (25), and the Mac approvals (5).

### The other documents

- `README.md`, `README.zh-CN.md`, `docs/POWERPOINT.md`, `docs/LOCAL-MODELS.md` and `PRODUCT.md` use today's names. The dated records in `docs/TESTING.md` stay as they were written; only its checklist follows.

### Acceptance

1. No green of the old brand is left in `docs/site.css`, the icon or the pages.
2. Every control named in the guides, the READMEs and the PowerPoint guide exists in the app, in that language. For both guides and the PowerPoint guide a test looks each name up in the app's source. Names retired in phases 1–3 join the list that the guides' test rejects.
3. In both decks nothing overflows its box and no picture is stretched, checked on a render of every slide.
4. The homepage reads at 320, 390, 768 and 1280px in both languages, and its own tests pass.
5. v0.18.0 itself waits for the user's word. Until then the homepage's downloads are v0.17.4, which has the old screens, so this pull request is best merged with the release.
