# Changelog

## 0.23.0 — 2026-12-31

- **Word: one conversation for the whole document.** Nothing has to be selected or chosen first. Say what the document needs, such as “proofread this”, “add a summary at the top”, “make the termination clause clearer”, “put the milestones into a table” or “what are the risks for the tenant?”. The assistant reads the whole document and sees what is selected, and decides by itself how to go about it: it answers, corrects mistakes, rewrites, adds, moves and takes out text, sets headings, lists, tables and looks, and writes comments. Go on from there with “shorter”, “also in the appendix” or “undo that”.
- **Word: changes are Word's own tracked changes,** word by word. What isn't touched keeps its formatting, links and footnotes. **Accept changes** under an answer takes over those of one request. **+ → Track changes** turns tracking off.
- **Word: slips are found on your computer in every paragraph,** whatever the model overlooks: words that come twice, stray spaces, wrong punctuation, headings that are only bold, numbers out of order, one term in several spellings.
- **Word: Ask first, Auto-edit and the thought process,** as in Excel and PowerPoint. **Ask first**, which a new installation starts with, lists the changes with the old and the new words. **Auto-edit** makes them at once, and still asks before it deletes something you didn't ask to delete, leaves less than half of a text that wasn't to be shortened, puts in figures that nothing accounts for, or accepts or rejects somebody else's tracked changes.
- **Word: Undo takes back a whole request,** tracked or not. Paragraphs you have changed since stay as you left them, and the answer says so.
- Word: questions are only answered. Paragraphs that an answer names can be clicked.
- Word: long documents are worked through in parts, without being asked again.
- **Word sends more to your model than before:** the text of the document and its comments with each request, and not only the selection. Headers, footers, footnotes and pictures aren't sent. **+ → Selected text only** sends just that.
- Word: rewriting, translating, summarizing and drafting are asked for in words, without choosing an action first. **Report…** stays in **+**.
- The task pane on a Mac needs Microsoft 365 or Office 2024 for this. Older versions keep the single actions for a selection.

### 简体中文

- **Word：一个对话处理整篇文档。** 不用先选中文字，也不用先选操作，直接说要做什么，例如“校对一遍”“在开头加一段摘要”“把解约条款写得更清楚”“把里程碑整理成表格”“这份合同对租户有哪些风险？”。助手会读整篇文档，也会看选中的内容，自己决定怎么做：回答问题，改正错误，改写，增加、移动和删除文字，设置标题、列表、表格和格式，写批注。可以接着说“再短一点”“附录也这样改”“改回去”。
- **Word：改动就是 Word 自己的修订，** 精确到词。没有改到的文字保留原来的格式、链接和脚注。回答下方的**接受修订**采用这一次要求的全部修订。在**“+” → 用修订标出改动**里可以关闭。
- **Word：每一段的小错都在本机找出来，** 不怕模型漏看：重复的字词、多余的空格、用错的标点、只是加粗的标题、乱掉的编号、同一个术语的几种写法。
- **Word：先问我、自动编辑和思考过程，** 与 Excel 和 PowerPoint 一样。初次使用时是**先问我**：列出改动，并标出原来的和新的文字。**自动编辑**直接修改，但在这几种情况下仍会先问你：会删掉你没有要求删的内容，会把没有要求缩短的文字删去一半以上，会写入找不到出处的数字，或者会接受或拒绝别人的修订。
- **Word：撤销可以还原整次要求，** 无论有没有用修订。你在这之后改过的段落保持原样，回答里会说明。
- Word：提问只得到回答。回答里提到的段落可以点。
- Word：长文档会分几部分处理完，不用再催。
- **Word 发送给模型的内容比以前多：** 每次发送文档的正文和批注，不再只是选中的文字。页眉、页脚、脚注和图片不发送。**“+” → 只看选中的文字**只发送这些文字。
- Word：改写、翻译、摘要和起草直接用话说，不用先选操作。**写报告…**仍在“+”里。
- Mac 上的侧边栏需要 Microsoft 365 或 Office 2024。较旧的版本保留针对选区的单项操作。

## 0.22.0 — 2026-12-30

- **Excel: one conversation for the whole workbook.** Nothing has to be selected or chosen first. Say what the workbook needs, such as “clean up this sheet”, “add a margin column and a chart”, “sum this up by department on a new sheet” or “why is there an error in B145?”. The assistant sees every sheet and what is selected, and decides by itself how to go about it: it answers, writes values and formulas, adds columns and rows, cleans up, sorts, filters, adds totals, formats, colors cells by rules, and makes summaries, charts, tables, dropdowns and new sheets. Go on from there with “as a line chart”, “only for March” or “undo that”.
- **Excel: questions are answered from all rows, and change nothing.** Sums and averages are worked out on your computer, also where amounts or dates are texts. Cells that an answer names can be clicked.
- **Excel: several sheets at once.** Compare sheets of the same kind, such as one for each year, put them into one list, or bring over values from another sheet, such as prices into orders. What the other sheet lacks is named under the answer.
- **Excel: Ask first, Auto-edit and the thought process,** as in PowerPoint. **Ask first**, which a new installation starts with, lists the changes with their old and new values. **Auto-edit** makes them at once, and still asks before it deletes something you didn't ask to delete, writes over formulas or a column you didn't speak of, fills empty cells, turns one label into another, or enters figures that nothing accounts for.
- **Excel: Undo takes back a whole request:** values, formulas, formats, rows, columns, the order of rows, charts, tables and new sheets. Cells you have changed since stay as you left them, and the answer says so. A deleted sheet can't be brought back, so deleting one always asks.
- Excel: a formula is worked out on your computer before it is written. A new error, or an answer that says something else than its changes come to, goes back to the model first.
- Excel: attach files with **+ → Reference files…**. **Formula…** and **Create a table…** are in the same menu.
- **Excel sends more to your model than before:** the contents of the workbook with each request, and not only the selected cells. Small tables go in whole, large ones with their header, their first and last rows, and what all rows have in common. **+ → Selected cells only** sends just those.
- The task pane on a Mac needs Excel 2021 or Microsoft 365 for this. Older versions keep the single actions for a selection.

### 简体中文

- **Excel：一个对话处理整个工作簿。** 不用先选中内容，也不用先选操作，直接说要做什么，例如“整理这张表”“加一列毛利率，并画一张柱形图”“按部门汇总，放到新工作表”“B145 为什么报错？”。助手会看所有工作表和选中的单元格，自己决定怎么做：回答问题，写数值和公式，加列加行，整理，排序，筛选，加合计，设置格式，按条件标颜色，做汇总、图表、表格、下拉选项和新工作表。可以接着说“改成折线图”“只看 3 月的”“改回去”。
- **Excel：问题按全部行计算后回答，不改动工作簿。** 求和与平均在本机算出，写成文本的金额和日期也算在内。回答里提到的单元格可以点。
- **Excel：可以同时处理几张工作表。** 例如把每年一张的工作表放在一起对比，合成一张清单，或者把价目表里的单价带到订单表。另一张表里没有的内容会列在回答下面。
- **Excel：先问我、自动编辑和思考过程，** 与 PowerPoint 一样。初次使用时是**先问我**：列出改动，并附上修改前后的内容。**自动编辑**直接修改，但在这几种情况下仍会先问你：会删掉你没有要求删的内容，会改写公式或你没有提到的列，会填上空格，会把一种写法并成另一种，或者会写入找不到出处的数字。
- **Excel：撤销可以还原整次要求：** 数值、公式、格式、行、列、行的顺序、图表、表格和新工作表。你在这之后改过的单元格保持原样，回答里会说明。删掉的工作表无法还原，所以删除工作表总会先问。
- Excel：公式先在本机算过再写入。会出现新的错误，或者回答说的和算出来的不一样，就先退回让模型改正。
- Excel：从**“+” → 参考文件…**可以添加文件，**写公式…**和**新建表格…**也在这里。
- **Excel 发送给模型的内容比以前多：** 每次发送工作簿的内容，不再只是选中的单元格。小表格完整发送，大表格发送表头、首尾几行和各列的概况。**“+” → 只看选中的单元格**只发送这些单元格。
- Mac 上的侧边栏需要 Excel 2021 或 Microsoft 365。较旧的版本保留针对选区的单项操作。

## 0.21.0 — 2026-12-28

- **PowerPoint: one conversation for the whole deck.** There is nothing to choose first. Say what the deck needs, such as “slide 3 is too full”, “turn all titles into conclusions”, “add next steps after slide 5” or “where is the story weak?”. The assistant reads the deck and what is selected, and decides by itself how to go about it: it answers, changes texts, colors and places, makes slides again with cards, charts or steps in the deck's own look, adds, copies, moves or deletes slides, or makes a whole deck. Go on from there with “a bit bigger”, “as a line chart” or “undo that”.
- **PowerPoint: Auto-edit makes changes without a click on Apply.** Choose it beside **+**, and it stays on. A long request is done step by step. It still asks when slides would go that you didn't ask to delete, when what would come out isn't what you asked for, and when a chart or a table would show figures that nothing accounts for. **Ask first**, which a new installation starts with, lists the changes to pick and apply.
- **PowerPoint: the thought process.** Above each answer you see what was read, how the assistant decided and why, what it reconsidered, and what it found when it looked at the result.
- **PowerPoint: Undo takes back a whole request.** Slides that were deleted or made again come back with their notes and animations, and what you have changed since stays. “Undo that” does the same.
- PowerPoint: put new texts on slides, such as page numbers or a phone number, take texts, pictures and charts off them, line objects up, and copy a slide with a change. Page numbers stay right when slides come, go or move here.
- PowerPoint: new figures and statements are looked up in the deck, your files and the conversation. What nothing accounts for goes back to the model once and is then named under the answer, so you can check it.
- **PowerPoint sends more to your model than before:** the text and layout of the whole deck with each request, and not only the selected slides. Pictures and the speaker notes you wrote aren't sent. **+ → Change selected slides** still sends only those.
- **Updates inside the app.** TrioBridge AI looks for a new version once a day and says so above the box; **Update** installs it. Every update is checked against our signature first. **Settings › About** shows the version, looks at once, or turns the daily look off. This version is the last one to install by hand.
- Fixed: slides that the separate window puts into a deck kept their texts but lost the color, gradient or picture behind them, so a dark deck arrived on a white page.
- Fixed: the speaker notes of new slides ran together into one line.

### 简体中文

- **PowerPoint：一个对话处理整份演示稿。** 不用先选操作，直接说要做什么，例如“第 3 页太挤了”“把所有标题改成结论句”“在第 5 页后面加一页下一步计划”“哪几页没有讲清楚？”。助手会看整份演示稿和选中的内容，自己决定怎么做：回答问题，修改文字、颜色和位置，用卡片、图表或流程按原稿的样式重做页面，增加、复制、移动或删除页面，或者做一份完整的演示稿。可以接着说“再大一点”“换成折线图”“改回去”。
- **PowerPoint：“自动编辑”直接修改，不用点应用。** 在“+”旁边选择，选好以后一直有效；内容多时会一步步做完。只有这几种情况仍会先问你：会删掉你没有要求删的页，改动和要求对不上，图表或表格里有找不到出处的数字。初次使用时是**先问我**：列出改动，由你勾选后应用。
- **PowerPoint：显示思考过程。** 每个回答上方可以看到读了哪几页、怎么判断、为什么这样做、哪些地方重新考虑过，以及改完检查的结果。
- **PowerPoint：撤销可以还原整次要求。** 删除和重做的页会连同备注和动画一起回来，你在这之后改过的内容保持原样。直接说“改回去”也一样。
- PowerPoint：可以在页面上加文字，例如页码或电话；可以去掉页面上的文字、图片和图表；可以把几个对象排整齐；可以复制一页并说明哪里不同。在这里加页、删页或移动页面以后，页码会自动更正。
- PowerPoint：新写的数字和说法会和演示稿、参考文件、对话逐一核对。找不到出处的先退回让模型改正，仍然保留的会列在回答下面，请你核对。
- **PowerPoint 发送给模型的内容比以前多：** 每次发送整份演示稿的文字和版面信息，不再只是选中的页。图片和你写的演讲者备注不发送。**“+” → 修改选中的页**仍然只发送选中的页。
- **应用内更新。** 三桥 AI 每天检查一次新版本，有新版本时显示在输入框上方，点**更新**即可安装；安装前会核对我们的签名。在**设置 › 关于**中可以查看版本、立即检查，或关闭每天的检查。这是最后一个需要手动安装的版本。
- 修复：独立窗口插入的页面保留了文字，但丢失了背后的颜色、渐变或图片，深色的演示稿插入后变成白底。
- 修复：新页的演讲者备注会连成一行。

## 0.20.0 — 2026-12-24

- **PowerPoint: change only the objects you select.** Select a few shapes or text boxes on a slide, then say what to change, such as “make these three blue with white text”. Only those change, and the rest of the slide is context. Your message shows what it is about (**3 selected objects · slide 4**), and **Change the whole slide** sends the same words for all of it. This used to be up to the model.
- **PowerPoint: fill and outline colors.** A change can now set or remove them, for the selected objects or a whole slide, and a picture shows the slide before and after.
- **PowerPoint: apply a card's changes as often as you like.** After Apply, the list stays in the card, folded under one line. Tick what you left out the first time and apply it, or apply the same changes again after an undo, without asking the model again.
- **PowerPoint: any number of changes, on a deck of any size up to 500 slides.** A request for a whole deck used to stop at about 20 slides, a read at 350 objects in the desktop windows, and a proposal at 600 changes. Slides that don't fit in one request now go to the model in parts, and the wait says which slides it is at. If a part fails, **Try again** goes on from there. A long reply that a model stops at its own length limit is no longer thrown away: the changes it had finished are kept, and the rest is asked for.
- PowerPoint: one change that can't be made, such as a box moved off the slide, no longer refuses the others. The card names it with the reason.
- PowerPoint: the list of changes is about a third as long. A short value takes one line, colors are shown beside their codes, and bold and alignment are in words.
- Mac: the separate window now knows which objects are selected in PowerPoint. It never did, so **More tools → Slide tools** couldn't align them there.
- Mac: when the workbench has been removed but its Services entry is still there, choosing the entry shows one message, which says what to do. macOS used to add one of its own.

### 简体中文

- **PowerPoint：可以只改选中的对象。** 在页面上选中几个形状或文本框，再说明要改什么，例如“把这三个改成蓝色，文字用白色”。只有它们会改动，页面其余内容只作参考。你的消息会显示范围（**选中的 3 个对象 · 第 4 页**），点**改整页**可以用同样的要求改整页。以前能否只改选中的对象，取决于模型。
- **PowerPoint：可以改填充和边框颜色。** 可以为选中的对象或整页设置、去掉填充和边框颜色，示意图会显示改动前后的样子。
- **PowerPoint：卡片里的改动可以多次应用。** 应用后，改动清单仍留在卡片里，收在一行下面。可以接着勾选上次没有应用的改动，也可以在撤销后再次应用同样的改动，不用重新请模型生成。
- **PowerPoint：改动数量不设上限，适用于最多 500 页的演示稿。** 以前涉及整份演示稿的要求大约到 20 页就会被拒绝，独立窗口一次最多读取 350 个对象，一份方案最多 600 项改动。现在一次放不下的页面会分几部分发送给模型，等待时显示正在处理第几页；某一部分失败时，点**重试**从那里继续。模型因输出长度上限中断回复时，不再整份作废：已写完的改动会保留，并继续要其余部分。
- PowerPoint：某一项改动做不到（例如会移出页面）时，不再影响其他改动，卡片会列出它和原因。
- PowerPoint：改动清单缩短到大约三分之一。较短的数值只占一行，颜色旁边显示色块，加粗和对齐用文字说明。
- Mac：独立窗口现在能识别 PowerPoint 里选中的对象。以前一直识别不到，所以**更多工具 → 页面工具**在那里不能对齐选中的对象。
- Mac：工作台已被移除、但服务入口还在时，选择该入口只会出现一条说明如何处理的提示。以前 macOS 还会同时弹出它自己的提示。

## 0.19.0 — 2026-12-24

- **Much smaller again: about 26 MB on a Mac and under 40 MB on Windows.** The separate window used to bring a whole browser, Electron. It now opens in the web view that macOS and Windows already have, as the pane inside Office does. What the workbench can do is the same.
- **On Windows the separate window now needs WebView2,** like the pane. Windows 11 and nearly every Windows 10 PC have it. Without it, the window has a button to Microsoft's download.
- **On a Mac the workbench needs macOS 13.5 or later.** It asked for 13.0 before.
- Saved deck themes, layout recipes and the last template's colors come along. Pick the template again once for its logos and backgrounds. The first use after updating, macOS asks once more for access to the saved keys and to Office. Choose **Always Allow** for the keys, and later updates shouldn't ask again.
- The app has TrioBridge's icon, a Mac menu in both languages, and zoom with ⌘ or Ctrl and +, − and 0.
- Two saves close together take turns. The second used to be refused as if another app had changed the settings, for example when you saved a model right after switching the language on Windows.

### 简体中文

- **安装包再次大幅缩小：Mac 约 26 MB，Windows 不到 40 MB。** 独立窗口以前自带一整套浏览器（Electron），现在改用 macOS 和 Windows 自带的网页组件，与 Office 内的窗格一样。工作台的功能不变。
- **在 Windows 上，独立窗口现在也需要 WebView2，** 与侧边栏一样。Windows 11 和绝大多数 Windows 10 电脑已经自带。如果缺少，窗口里有从微软下载的按钮。
- **在 Mac 上，工作台需要 macOS 13.5 或更高版本。** 以前要求 13.0。
- 已保存的演示稿主题、布局方案和上次所用模板的颜色会保留；模板的标志和背景需要重新选择一次模板。更新后首次使用时，macOS 会再次询问是否允许读取已保存的密钥和访问 Office。读取密钥时请选“始终允许”，以后更新应该不会再问。
- 应用换上了三桥自己的图标，Mac 有中英文菜单，可用 ⌘ 或 Ctrl 加 +、−、0 缩放。
- 相隔很近的两次保存会依次完成。以前第二次会被拒绝，并提示其他应用已更新配置，例如在 Windows 上切换语言后马上保存模型时。

## 0.18.2 — 2026-12-24

- **Smaller downloads.** The Windows packages go from about 450 MB to under 140. The Mac packages go from 162 MB to 108 on Apple silicon, and from 170 to 119 on Intel. What runs is the same.
- Windows: the package no longer carries Microsoft's 295 MB WebView2 installer, which nearly every PC has no use for. If WebView2 is missing, setup says so, and the pane has a button to Microsoft's download. It opens as soon as WebView2 is there, without closing Office. The separate window works without it.
- Mac: the installer unpacks the app itself, so macOS no longer takes the Services entry and the workbench for downloads, and first use should need fewer approvals. A damaged or incomplete download says so instead of installing.
- Both: Chromium's own texts in languages other than Chinese and English are left out, and on Windows a compiler for a graphics feature that nothing here uses. The Mac app now carries Chromium's licenses, as the Windows package does.
- **A new [homepage](https://kobe8bryant24lakers.github.io/triobridge-ai/), in English and Chinese.** It opens with the icon's three arches and a real result in each: a rewrite in Word, a formula in Excel, a redesigned slide in PowerPoint. Each app has its own chapter with the interface in the page's language, and the downloads are easier to tell apart. It loads nothing from other sites, and it works on a phone.

### 简体中文

- **安装包更小。** Windows 安装包由约 450 MB 减到 140 MB 以内。Mac 安装包在 Apple 芯片上由 162 MB 减到 108 MB，在 Intel 上由 170 MB 减到 119 MB。运行的程序没有变化。
- Windows：安装包不再附带 295 MB 的微软 WebView2 安装程序，绝大多数电脑用不到它。如果缺少 WebView2，安装程序会说明，侧边栏会提供从微软下载的按钮；装好后不用关闭 Office 即可打开。独立窗口不需要 WebView2。
- Mac：由安装程序解压应用，macOS 不再把服务入口和工作台当作下载的文件，首次使用需要放行的次数应该更少。下载不完整或已损坏时会直接说明，不会安装。
- 去掉了 Chromium 自带的中英文以外的语言，以及 Windows 上一个用不到的图形编译组件。Mac 应用现在也附带 Chromium 的许可证，与 Windows 安装包一致。
- **全新的[主页](https://kobe8bryant24lakers.github.io/triobridge-ai/zh-CN.html)，中英文各一版。** 开头是图标里的三座拱，每座拱里放着一个真实结果：Word 的改写、Excel 的公式、PowerPoint 重做的一页。每个应用都有自己的一章，界面截图与页面语言一致；安装包也更容易选对。页面不加载其他网站的内容，手机上也能看。

## 0.18.1 — 2026-12-23

- **New decks start in indigo.** A deck nobody has styled now takes the app's own indigo and ink on a nearly white page, instead of dark green. So does a chart card's slide. A theme, a template or a color you pick still comes first, and decks you already have don't change.
- **Chart colors that can be told apart.** The default deck's six chart colors now differ enough for readers with red-green color blindness, next to each other and around a pie. Two of the old six looked the same to them.
- **A chart taken from a slide looks like that slide.** It takes the slide's fonts, colors, background and footer, and the card shows it that way. It used to come in the default colors.
- Slides added to a deck made with an earlier version stay green with it: a redesigned slide, and a chart taken from a slide.
- In every theme, chart grids, table lines and footers take the deck's own ink. They were a greenish grey, table lines were nearly white on dark slides, and some footers were black.

### 简体中文

- **新演示稿默认使用靛蓝色。** 没有另外设置样式的演示稿，改用应用自身的靛蓝和深色文字，页面接近白色，不再是深绿色；图表卡片生成的页面也一样。你选择的主题、模板和颜色仍然优先，已有的演示稿不变。
- **图表颜色更容易分辨。** 默认演示稿的六种图表颜色，相邻摆放或用在饼图中，红绿色觉障碍的读者也能分清；以前有两种在他们看来几乎一样。
- **由某一页生成的图表，沿用这一页的样式。** 图表页使用原页的字体、颜色、背景和页脚，卡片中也这样显示；以前总是使用默认颜色。
- 旧版本生成的绿色演示稿仍保持绿色：重做的页面，以及由其中某一页生成的图表，都与原稿一致。
- 所有主题中，图表网格线、表格线和页脚都取自演示稿自己的文字颜色。以前是偏绿的灰色；深色页面上的表格线接近白色，有的页脚是黑色。

## 0.18.0 — 2026-12-23

- **A calmer look, in porcelain indigo.** White cards sit on a softly tinted ground, in a slightly brighter indigo with softer corners. Results lost the box inside their card, so text gets 85% of a 360-pixel pane instead of 74%. Fields are as tall as the buttons beside them, in one type size. The app's icon takes the same indigo.
- **The request box is always in view.** It stays whole at the bottom of the pane from the first screen on. In a pane 600 pixels tall, it used to start below the window in English Word. Suggestions are a compact list with icons, and in a very short pane they scroll instead of the box.
- **One name per action.** The suggestions, the action menu and your messages now agree: Report, Formula, Analyze data, Create a table and Translate. English names are in sentence case. What each action asks the model hasn't changed.
- **Dark mode is dark throughout.** Rewrites, answers, formulas, reports and new sheets follow the theme. Slides and charts keep their own colors.
- **Results.** Copy is a button beside the main one. A formula reads as in Excel's formula bar, with its cell. A request shows your words, with what was read on a quiet line beneath. **Discard** reads 放弃 in Chinese, on answers as well as drafts.
- **The main button is always in reach.** A card's buttons stay just above the request box while the card scrolls, in every app. PowerPoint's cards end in one row of buttons, like the others. A field, row or tool you open is never left behind them.
- **PowerPoint: the plan is an outline.** Each slide is one row with a drawing of its layout, its takeaway and its size, and opens to its fields. An eight-slide plan fits one screen instead of 4.5. A slide that stops the build says why on its row, and the footer leads to the field. The build button now counts its slides: **Build 8 slides** was Build deck from plan.
- **PowerPoint: the deck shows its slide first.** The slide, numbered thumbnails, tools and insert button share one screen. The tools are now **Themes**, **Layout** and **Review**. Download is one click away. In the desktop window a deck uses the window's width, and a tool or the slide's fields open beside the slide, so you see each change.
- **Setting up a model starts from a list.** Choose DeepSeek, Qwen, OpenAI, Claude, OpenRouter, a local model or another service and paste the key: **Connect and start** leads straight to the workspace. The known services have their address and model filled in and say where to create a key. Ollama and LM Studio are one click each. A saved model shows its own service, with the others behind **Change**, and stays on it when you change its model ID.
- **OpenAI and Qwen start on newer models.** OpenAI shuts down GPT-4.1 mini on January 14, 2027, and Alibaba Cloud retires Qwen Plus on March 1, 2027, so new setups use GPT-6 Luna and Qwen3.7 Plus. Models you already saved keep theirs. To move one, open it in **Model settings**, then **Advanced**, and choose **Use the recommended …**. New models get three minutes to reply instead of one, since many now think first.
- **A wait says what is happening.** The card shows what it is doing, the model and the seconds, while the three-arch mark draws itself. It used to be one still line. A request sent while you are scrolled up brings its card into view.
- **When something fails, the card has the way out.** It says what went wrong and what to do, with the button that does it. For a refused key, **Update the key** opens that key in Settings, and once it connects you are back at **Try again**, which sends the same request. On a PowerPoint card, Try again used to keep the old key. An account out of credit is told so; it used to read “HTTP 402, try again later”.
- **After a write, the card says what it did and how to undo it**, such as “Wrote the formula to E2:E5 · Undo in Office”. This replaces a disabled button and Discard. A new sheet goes by the name Excel gave it.
- **PowerPoint: charts and tables from plain text.** Write the figures in the request, such as “chart Q1–Q3 revenue: 10, 12, 15”, select a slide that has some, or add text or a document. A table still works and comes first. The card shows the data and checks every figure against the text on your computer, so a converted or made-up one is named. Correct the data on the card or by a reply. A chart from a slide goes in right after it.
- **PowerPoint: a deck can chart the figures in its request.** It used to say that a data source was needed. The plan shows the figures and checks them before you build, and the build can't change them.
- **PowerPoint: make a crowded slide again.** **Redesign selected slides** turns a slide that holds too much into one to three clean ones: key figures on cards, a native chart for the numbers, and a new dashboard layout that has both. Say “redesign this slide” or “split slide 4 into two”, or choose **Redesign with new layouts** under a slide change. The new slides take the original's fonts, colors, page size and footer, go in right after it and leave it alone. Every figure is checked on your computer, and the card names any that moved to the notes, are missing or are new, as well as pictures and charts that weren't carried over.
- **PowerPoint: applying many slide changes at once works.** Any edit to the slide after you sent the request, even moving one box by a point, used to refuse every change. The task pane also reported a failure when PowerPoint set one value its own way. Now every change that can be made is made. Words you edited since are kept, a change PowerPoint refuses is left out, and the card names both. It also lists the values PowerPoint set itself, with what was proposed. The desktop windows used to take back every change when one was refused.
- **Mac desktop window: slides are read in about a third of the time, and applying takes half.** On a slide of 30 objects, reading took 6.3 seconds and now takes 2.4.
- Mac desktop window: rewriting text of several paragraphs keeps them. PowerPoint used to run them together into one line.
- Mac desktop window: text colors are read as they are. They used to read as black, so a redesigned slide couldn't take the original's colors, and the model was told that all text was black.
- PowerPoint: a chart of one series is one color in the file, as in its preview. Each column used to get a color of its own. A slide's preview now draws a chart in its real shape on the slide's own background, so charts on dark slides can be read.
- PowerPoint: a point that runs over two lines keeps one bullet. Its second line used to get a bullet of its own.
- PowerPoint: on a chart card, clearing a number in **Chart settings** no longer takes the settings away, a reply works after you change a setting, and a table with words in its second column finds the numbers. Labels in the preview can be read in a narrow pane.
- **Mac: the Services entry opens the workbench in front of Word, Excel or PowerPoint, and says so when macOS stops it.** A start that macOS refused used to end without a word, and the window could open behind the Office app. The entry now also works on macOS 13 and 14; it was built for 15 and later. An upgrade replaces the running entry at once, instead of after the next login. The installer and the READMEs explain **Open Anyway**.
- Word's report outline keeps its build button in reach, like every other card.
- A slow click on a button partly under the request box works the first time. The page used to move while the button was still pressed, so the click could miss.
- The example in the box fits the result it would change: **average them instead** for a formula, **add an owner column** for a sheet, **add a section on risks** for a report. Each used to suggest “make it shorter”.
- DESIGN.md describes the request box, this look, the states of a card and setting up a model.
- **The homepage and the guides match the app.** The [homepage](https://kobe8bryant24lakers.github.io/triobridge-ai/) and its icon are in the app's indigo, and each language shows the workbench in that language. Both illustrated user guides are in the same colors, with every screenshot retaken and every name checked against the app. They cover setting up a model from the list, the plan's outline, redesigning a crowded slide, charts from text, and the two approvals macOS can ask for on first use. The READMEs, the PowerPoint guide and the assistant's own help use the same names.
- A message about a changed address no longer points to a No key choice that settings doesn't have.

### 简体中文

- **更沉静的瓷青界面。** 白色卡片置于浅色底面上，靛蓝略为明亮，圆角更柔和。结果不再在卡片里另加边框，360 像素宽的窗格中，正文宽度由 74% 增至 85%。输入框、下拉框与旁边的按钮等高，字号统一。应用图标同步使用新的靛蓝。
- **输入框始终可见。** 从打开窗格开始，输入框就完整显示在底部。以前在 600 像素高的窗格中，英文版 Word 的输入框会落在窗口之外。快捷建议改为带图标的紧凑列表，窗格很矮时滚动的是建议，不是输入框。
- **每个操作只有一个名称。** 建议、操作菜单和已发送的消息使用同一名称：写报告、写公式、分析数据、新建表格、翻译。英文名称统一为句首大写。各操作发给模型的要求没有变化。
- **深色模式全程深色。** 改写、回答、公式、报告和新工作表都跟随主题；幻灯片和图表保留自身颜色。
- **结果卡片。** 复制按钮就在主按钮旁边。公式按 Excel 编辑栏的样式显示所在单元格。消息显示你输入的要求，下方一行说明读取了什么。“放弃草稿”改为“放弃”，也适用于回答。
- **主按钮始终在手边。** 卡片滚动时，操作按钮一直停在输入框上方，三个应用都是如此。PowerPoint 的卡片也只用一行按钮收尾。打开的字段、行或工具不会被按钮遮住。
- **PowerPoint：页面规划改为大纲。** 每页一行，显示版式示意图、结论和要点数量，点开即可修改。8 页规划一屏就能看完，以前要翻 4.5 屏。有问题的页会在行内说明原因，底部按钮旁的提示可直接跳到对应字段。生成按钮会显示页数：“按规划生成 8 页”，原为“按规划生成整套 PPT”。
- **PowerPoint：演示稿先看到页面。** 当前页、带编号的缩略图、工具和插入按钮都在同一屏。工具更名为“换主题”“布局”“检查”，下载一键可达。桌面窗口中，演示稿使用整个窗口的宽度，工具和本页字段在页面旁边打开，改动立即可见。
- **设置模型从列表开始。** 选择 DeepSeek、通义千问、OpenAI、Claude、OpenRouter、本机模型或其他兼容服务，粘贴密钥，点“连接并开始”即可直接进入工作台。已知服务的地址和模型都已填好，并说明在哪里创建密钥。Ollama 和 LM Studio 一键填入。已保存的模型只显示自己的服务，点“换一家”可看到其他服务；修改模型 ID 后，仍归在原来的服务下。
- **OpenAI 和通义千问改用较新的默认模型。** OpenAI 将于 2027 年 1 月 14 日停用 GPT-4.1 mini，阿里云将于 2027 年 3 月 1 日下线 Qwen Plus，因此新配置分别使用 GPT-6 Luna 和 Qwen3.7 Plus。已保存的模型不变；如需更换，请在“模型设置”中打开该模型，在“高级设置”里点“改用推荐的 …”。很多模型现在会先思考再回答，新配置的等待时间由 1 分钟延长到 3 分钟。
- **等待时会说明正在做什么。** 卡片显示正在进行的操作、所用模型和已用秒数，三拱标志同时逐笔绘出；以前只有一行静止的文字。向上翻看时发送的要求，对应的卡片会自动进入视野。
- **出错时，卡片给出解决办法。** 卡片说明出了什么问题、该怎么做，并提供对应的按钮。密钥被拒绝时，“更新密钥”直接打开该密钥的设置；连接成功后回到“重试”，按原来的要求再发一次。以前 PowerPoint 卡片上的“重试”会一直使用旧密钥。模型服务余额不足时会直接说明；以前只提示“HTTP 402，请稍后重试”。
- **写入后，卡片说明写了什么、如何撤销**，例如“已在 E2:E5 写入公式 · 可用 Office 撤销”，取代停用的按钮和“放弃”。新工作表按 Excel 中的实际名称显示。
- **PowerPoint：用文字就能做图表和表格。** 在要求里直接写出数字，例如“把 Q1–Q3 营收 10、12、15 万元做成柱形图”，或选中有数字的页，也可以添加文字或文档。表格照常可用，并优先使用。卡片列出数据，并在本机逐个与原文核对，经过换算或原文没有的数字会标出。数据可以在卡片上直接改，也可以继续用文字修改。来自某一页的图表会插在这一页之后。
- **PowerPoint：整套演示稿也能用要求里的数字做图表。** 以前会提示需要数据来源。规划中先列出并核对这些数字，生成时不再改动。
- **PowerPoint：把拥挤的页面重做一遍。**“重做选中的页”把内容太多的一页变成一到三页清楚的页面：关键数字放在卡片上，可以比较的数字画成原生图表，新增的“数据看板”版式把两者放在一页。可以说“重做这一页”“把第 4 页拆成两页”，也可以在页面改动的卡片下方点“用新版式重做”。新页沿用原页的字体、颜色、页面尺寸和页脚，插在原页后面，不改动原页。所有数字在本机逐个核对，移到备注、缺少或新增的数字都会列出，没有带过来的图片和图表也会说明。
- **PowerPoint：一次应用多项改动不再失败。** 以前只要发送后页面有任何改动，哪怕只把一个文本框移动 1 磅，所有改动都会被拒绝；只要 PowerPoint 按自己的规则调整了一个数值，任务窗格也会提示失败。现在能改的都会改。发送后改过的文字会保留，PowerPoint 没有接受的改动会略过，卡片会逐一列出，并列出 PowerPoint 自行调整的数值和方案的值。桌面独立窗口以前遇到一项不能改，就会还原全部改动，现在也只略过那一项。
- **Mac 独立窗口：读取页面的时间减到约三分之一，应用改动的时间减半。** 有 30 个对象的页面，读取由 6.3 秒减到 2.4 秒。
- Mac 独立窗口：改写多段文字时保留分段。以前 PowerPoint 会把几段文字连成一行。
- Mac 独立窗口：按实际颜色读取文字。以前读出来都是黑色，重做的页面因此用不上原页的颜色，模型也会以为文字全是黑色。
- PowerPoint：只有一个系列的图表在文件中也只用一种颜色，与预览一致；以前每根柱子颜色不同。页面预览按图表的实际大小绘制，并使用页面自己的背景，深色页面上的图表也能看清。
- PowerPoint：一条要点分成两行时只有一个项目符号；以前第二行会多出一个。
- PowerPoint：在图表卡片的“图表设置”中清空数字时，设置不再消失；手动改过设置后，仍可继续用文字修改；第二列是文字的表格也能找到数值列。窄窗格中，图表预览的文字清晰可读。
- **Mac：“服务”菜单中的入口会在 Word、Excel 或 PowerPoint 前面打开工作台；被 macOS 拦截时会说明原因和处理办法。** 以前被拦截时没有任何提示，窗口也可能被 Office 挡住。入口现在也支持 macOS 13 和 14；以前按 macOS 15 及以上构建。升级后立即使用新的入口，不必重新登录。安装程序和说明文档加入了“仍要打开”的步骤。
- Word 的报告提纲也把生成按钮留在手边，与其他卡片一致。
- 按钮有一部分被输入框挡住时，慢一点点击也能一次点中；以前按住按钮时页面会先移动，可能点空。
- 输入框里的示例与当前结果相符：公式是“改成求平均”，新工作表是“加一列负责人”，报告是“加一节风险”；以前都是“再短一点”。
- DESIGN.md 已说明输入框、新的界面风格、卡片的各种状态和模型设置。
- **主页和使用指南与应用一致。**[主页](https://kobe8bryant24lakers.github.io/triobridge-ai/zh-CN.html)和图标改用应用的靛蓝，中英文页面各自展示对应语言的工作台。两份图解使用指南同步换色，截图全部重拍，其中的名称逐一与应用核对，并说明从列表设置模型、页面规划大纲、重做拥挤的页面、用文字做图表，以及 macOS 首次使用时可能需要的两次放行。README、PowerPoint 使用说明和助手自带的用法说明也使用相同名称。
- 更改服务地址后的提示不再指向设置中没有的“不使用密钥”选项。

## 0.17.4 — 2026-12-17

- PowerPoint’s task pane can now apply a two-color gradient to selected slides, including on a second request after a layout edit. The preview explains that the gradient is saved as a background picture. For editable gradient stops, use the desktop window or a PPTX working copy.
- If the task pane rejects an unsupported edit before writing, you can deselect it and apply the other changes. A changed slide or a possible partial write still requires a fresh read.
- PowerPoint’s task pane now verifies the edited slides even if the selection becomes unavailable after Apply. Clearing a text box also passes verification when PowerPoint reports an empty frame.
- A menu that opens over the request box stays under the pointer while you click, including when you download a PowerPoint deck after changing its background.

### 简体中文

- PowerPoint 任务窗格现在可以给选中页应用双色渐变，包括先调整布局、再发送第二条请求修改背景的情况。预览会说明渐变将作为背景图片写入。如需编辑渐变色标，请使用桌面独立窗口或 PPTX 工作副本。
- 如果任务窗格在写入前发现不支持的改动，可以取消勾选该项，再应用其余改动。页面已变化或可能发生部分写入时，仍需重新读取页面。
- PowerPoint 任务窗格在应用后会独立核对目标页面。此时即使无法读取选区，已核对成功的改动也不会误报失败。清空文本框后，PowerPoint 返回的空文本框也能通过核对。
- 菜单展开后即使与输入框重叠，点击时也不会移位。更换背景后点击“下载完整 PPT”时，不会再因此点空。

## 0.17.3 — 2026-12-17

- **In the request box, PowerPoint's messages no longer point to a Read step the box doesn't have.** When reading the slides on Send, Apply or **Create slides** after a **Presentation Outline** is refused because the slides or their content changed, a slide was deleted, the presentation changed or the insertion point expired, the message now says to select the slides or content again and send. So do the slide-change card's notes when the active presentation is switched, after Apply is refused and when a cross-slide background needs the whole deck, and the notice after an Apply that may have written only part of its changes. On Mac, slide text too long to send asks for a smaller selection, then Send. When the presentation or insertion point changes before a deck or chart card inserts its slides, the message says nothing was inserted, and to check the slides and try again. More tools still has a Read step, so it keeps its wording. This holds in the task pane, the Mac window and on Windows.
- In English, the message for selected slides that Mac or Windows can't identify no longer asks you to read them again, which the Chinese never said.
- docs/POWERPOINT.md says what happens when the slides change after you send.

### 简体中文

- **输入框中的 PowerPoint 提示不再指向输入框没有的读取步骤。** 发送时读取页面、“应用”或“演示大纲”的“创建幻灯片”因页面或内容已变化、页面已删除、演示稿已变化或写入位置已过期而无法进行时，提示改为请重新选中页面或内容后再发送。修改卡片在当前演示稿已切换、“应用”被拒绝后以及跨页背景需要整稿时的说明，和“应用”可能只写入部分改动时的提示，也都改为这一说法。在 Mac 上，页面文字过长无法发送时，提示缩小选区后再发送。演示稿卡片或图表卡片插入页面之前，演示稿或插入位置发生变化时，提示尚未插入，请检查页面后再试。“更多工具”仍有读取步骤，因此保留原提示。任务窗格、Mac 窗口和 Windows 均已更改。
- 英文界面中，Mac 或 Windows 无法识别选中页时，提示不再要求重新读取；中文提示本来就没有这一要求。
- docs/POWERPOINT.md 已说明发送后页面改变时会怎样。

## 0.17.2 — 2026-12-16

- **PowerPoint's Apply no longer refuses because you clicked elsewhere after sending.** Apply checks the slides the proposal was made from, by their IDs, and no longer reads what is selected at that moment. Before, clicking a shape, another slide or an empty part of the window while the model worked could stop Apply with a notice that the slides, selection or content changed. Edited text on those slides, a new slide order or size, and a deleted slide still stop Apply, and that notice no longer mentions the selection. This holds in the task pane, the Mac window and on Windows.
- **In Word and Excel, messages no longer point to the retired Read selection, Preview and Confirm steps.** They now say to select the content again and send: when the selection, document or content changes between Send and writing, when the insertion point has expired, when Word can't pin down the selected text, and in the demo. A selection too long to send asks for a smaller one, then Send. On Mac, several matching open copies or same-named documents ask you to close the duplicates and try again. PowerPoint's messages are shared with More tools, which still has a Read step, so they still ask you to read the slides again.
- The add-in's description in Office now says to ask in the request box, check the result, then write it, instead of generating a preview and confirming the write.
- PowerPoint's **Quick themes** calls the preview it updates the **Deck preview**, as the preview itself is named: in the scope menu, the note under the themes and the **Update deck preview** button.
- In English, PowerPoint's Classic, Bold and Minimal choice is now **Look**, so it no longer shares its name with the **Style** panel it sits in. **Optimize layout** says **Apply the layout to 1 slide** when one slide is chosen.
- In the request box, the file picker's note says checked files go to the model when you send. In More tools, it still names the tool's Generate button.
- The Chinese guide's quick-theme slide, the English guide's Design slide and docs/POWERPOINT.md show the new labels.
- For contributors: the docs tests pass on a Windows checkout with CRLF line endings, and the CI check job now times out after 30 minutes instead of 20, which a slow package mirror once exceeded.

### 简体中文

- **PowerPoint 的“应用”不再因为发送后点了别处而拒绝。** “应用”按页面 ID 核对生成方案所依据的页面，不再读取当时的选区。此前，在模型生成期间点击形状、其他页面或窗口空白处，可能使“应用”提示页面、选区或内容已变化并停止写入。这些页面的文字被编辑、页序或页面尺寸改变、页面被删除时，“应用”仍会停止，提示中不再提到选区。任务窗格、Mac 窗口和 Windows 均已修复。
- **Word 和 Excel 的提示不再指向已停用的“读取选区”、预览和确认写入步骤。** 发送后到写入前选区、文档或内容发生变化，写入位置已过期，Word 无法确定所选文字的范围，以及演示模式中，提示改为请重新选中内容后再发送。选区过长无法发送时，提示缩小选区后再发送。在 Mac 上有多个匹配的打开副本或同名文档时，提示关闭重复副本后重试。PowerPoint 的提示与“更多工具”共用，那里仍有读取步骤，因此仍提示重新读取。
- Office 中的加载项简介改为“在输入框提出要求，先看结果，再写入文档”，不再说“生成预览并确认写入”。
- PowerPoint 的“快速换主题”把它更新的预览称为“整稿预览”，与预览本身的名称一致：应用范围菜单、主题下方的说明和“更新整稿预览”按钮都已更改。
- 英文界面中，PowerPoint 的经典、醒目和简约选项组改名为 **Look**，不再与所在的 **Style** 面板同名。“优化布局”只选一页时，英文按钮显示 **Apply the layout to 1 slide**。
- 输入框的参考文件选择器说明改为：点发送时才把勾选的文件交给当前模型。在“更多工具”中，说明仍指该工具的“生成”按钮。
- 中文指南的快速换主题页、英文指南的 Design 页和 docs/POWERPOINT.md 已换上新标签。
- 面向贡献者：文档测试在使用 CRLF 换行的 Windows 检出中也能通过；CI 的 check 作业超时从 20 分钟放宽到 30 分钟，此前曾有一次因软件包镜像缓慢超过 20 分钟。

## 0.17.1 — 2026-12-15

- Word's embedded pane preserves a selection's East Asian font when replacing plain text on supported desktop versions. It leaves mixed fonts and formatted Markdown alone.
- PowerPoint now recognizes questions such as “当前页的标题是什么？请只回答标题。” in Auto mode. Quoted questions in replacement titles still work as slide edits.
- The optional Mac task pane adds **Open TrioBridge AI** to the Home tab in Word, Excel and PowerPoint. Run **Enable-Embedded-Taskpane.command** from the new package to update the local add-in. If the button is missing, the standalone workbench remains available from **Services**.
- The desktop workbench and local service close idle OpenRouter connections and retry once after a temporary connection failure only when the request has not been sent. HTTP errors, partial replies and uncertain delivery still require manual review.

### 简体中文

- 在支持的桌面版 Word 中，内嵌窗格替换纯文本时会保留选区的东亚字体。混合字体和 Markdown 排版内容沿用原有处理方式。
- PowerPoint 的“自动”模式可以识别“当前页的标题是什么？请只回答标题。”这类问题。改标题时，放在引号里的问句仍作为替换内容处理。
- Mac 可选内嵌窗格在 Word、Excel 和 PowerPoint 的“开始”选项卡增加“打开三桥 AI”命令。升级时请运行新安装包中的 **Enable-Embedded-Taskpane.command**。若未显示按钮，可从“服务”菜单打开独立工作台。
- 独立工作台和本机服务不再复用空闲的 OpenRouter 连接。遇到临时连接故障时，只有确认请求尚未发送才会自动重试一次。收到 HTTP 错误、部分回复或无法确定请求是否送达时不会自动重发。

## 0.17.0 — 2026-12-15

- **Word and Excel work in one request box, like a chat.** The work page is now a conversation, with the box pinned at the bottom.
  - Start from a suggestion (Rewrite, Summarize, Translate, Draft… or Report… in Word; Formula…, Explain a formula, Analyze data or Create a table… in Excel) or type what you want. Auto picks the task from your words and the selection, and the action button next to + pins one.
  - Nothing is read until you send. Send reads the selection, or text pasted from +, and your message shows what it read. The result appears under it as a card: Draft, Answer, Formula, Report, New sheet and so on.
  - The card's write button writes at once: Replace selection, Insert at cursor, Write to Sales Summary!B6, Create sheet. Office Undo reverses it. Writing a formula over a filled cell, and Fill down…, still ask first.
  - Refine a result by typing in the box or with the chips under it, such as Shorter or More formal. Tracked changes, the figure check and editing stay on the card. Earlier results stay in the thread with Show and Copy, and New conversation starts over.
  - Word reports take reference files from + and can outline first.
  - The current model is in the header. The conversation stays while you visit Settings or the Guide.
- **PowerPoint works in the same request box.** Start from Make a deck… or Change selected slides; the action button also holds Presentation Outline, Rewrite Slide Text, Organize Key Points and Chart.
  - Make a Deck: Send shows the slide plan as a card. Edit it, then Build deck from plan makes the deck in the thread, with its preview, slide-by-slide editing and design tools. Append to current deck writes it at once; Insert after selected slide, Open in PowerPoint, Download full deck and Continue editing in a working copy are behind the arrow. A reply revises the deck.
  - Change Selected Slides: Send reads the selected slides, or the whole deck when your words name it, and the card lists the proposed changes. Applying writes at once; only reordering, adding, splitting or deleting slides asks first. A reply refines the proposal.
  - Chart: Send takes the data from pasted text or the first table in your reference files, and the card shows the chart the model recommends. Insert editable chart adds it at once.
  - Reference files and pasted text come from +. More tools… there holds Slide tools, Working copy and the Chart builder; Create from files leaves, as decks are made in the box.
- **Chat moves into the request box.** The Chat page is gone: ask in the box, in any app.
  - With something selected, the answer comes from it, and your message shows what was read. With nothing selected, the box answers directly, including how to use this add-in. Excel no longer asks for a selection first.
  - Chat, from the Chat… suggestion or the action button, never reads the document. Redo as… turns a request into Chat.
  - Typing after an answer is a Follow up: it sends up to seven earlier questions and answers with it, and your message says how many. Earlier answers stay open in the thread, with Copy.
  - In PowerPoint, a question reads the selected text or, with none, the text on the selected slides.
- A field you move to with the keyboard in a card is no longer hidden behind the pinned request box.
- The last items of a card's More ways to write menu, Copy and Download text, are no longer hidden behind the request box when the card ends just above it.
- **The illustrated user guides, the README and the homepage teach the request box.** Both guides are rebuilt with fresh screenshots: 34 slides in English and 38 in Chinese. The homepage's features and four steps follow the box, with a new workbench screenshot.

### 简体中文

- **Word 和 Excel 改为一个输入框，像聊天一样使用。** 工作台现在是一段对话，输入框固定在底部。
  - 可以从建议开始（Word 有“改写润色”“提炼摘要”“翻译成英文”“起草内容…”“写一份报告…”，Excel 有“写公式…”“解释公式”“分析数据”“新建表格…”），也可以直接输入要求。“自动”会根据要求和选区选择任务，“+”旁边的操作按钮可以指定任务。
  - 发送前不会读取任何内容。点“发送”时才读取选区或从“+”粘贴的文字，你的消息上会显示读取了什么。结果以卡片显示在消息下方：草稿、回答、公式、报告、新工作表等。
  - 卡片上的写入按钮会直接写入：“替换选区”“插入到光标处”“写入 销售汇总!B6”“创建新工作表”，可用 Office 撤销。公式要覆盖有内容的单元格，以及“填充到下方…”，仍会先确认。
  - 可以在输入框中继续提要求，或点卡片下方的“更简短”“更正式”等快速修改来调整结果。修订视图、数字核对和编辑都保留在卡片上。之前的结果留在对话中，可以展开或复制；“新对话”会重新开始。
  - Word 报告可以从“+”添加参考文件，并可先列提纲。
  - 当前模型显示在顶部栏。打开设置或使用指南再返回，对话仍在。
- **PowerPoint 也改为同一个输入框。** 可以从“做一份 PPT…”或“修改选中的页”开始；操作按钮里还有“演示大纲”“改写文案”“整理要点”和“数据图表”。
  - 做一份 PPT：发送后先以卡片显示页面规划。修改后点“按规划生成整套 PPT”，演示稿在对话中生成，可以预览、逐页修改并使用设计工具。“插入当前演示稿末尾”会直接写入；“插入到选中页后”“在 PowerPoint 中打开”“下载完整 PPT”“在工作副本中继续编辑”在按钮旁的箭头里。继续发送要求会修改演示稿。
  - 修改选中的页：点“发送”时读取选中的页，要求中提到某几页或整份演示稿时读取对应内容，卡片列出改动。应用会直接写入；只有调整页序、增加、拆分或删除页面时会先确认。继续发送要求会修改方案。
  - 数据图表：发送时使用粘贴的数据，或参考文件中的第一张表，卡片显示模型推荐的图表。“插入可编辑图表”会直接写入。
  - 参考文件和粘贴文字从“+”添加。“+”中的“更多工具…”包含页面工具、工作副本和图表工具；“素材生成”已移除，整套 PPT 在输入框中生成。
- **对话模式并入输入框。** 不再有单独的对话页面，在任一应用的输入框里直接提问。
  - 选中内容后提问，回答就根据选中的内容，你的消息上会显示读取了什么；没有选中内容时直接回答，也能解答插件怎么用。Excel 提问不再要求先选中内容。
  - 从“对话…”建议或操作按钮选“对话”，不读取文档；“换成…”可以把一条要求改为对话。
  - 回答之后继续输入即为“追问”，会连同之前最多 7 轮问答一起发送，你的消息上会显示含前几轮问答。之前的回答在对话中保持展开，可以复制。
  - PowerPoint 中提问读取选中的文字；没有选中文字时，读取选中幻灯片上的文字。
- 用键盘移到卡片中的输入框时，不再被固定在底部的输入框遮住。
- 卡片紧贴输入框上方时，“更多写入方式”菜单最后的“复制”和“下载文本”不再被输入框遮住。
- **图解使用指南、README 和主页改为讲解输入框。** 两份指南重做并全部重拍截图：英文 34 页，中文 38 页。主页的功能介绍和四个步骤围绕输入框重写，并换上新的工作台截图。

## 0.16.2 — 2026-12-08

- **Generated decks: metric values and two-column headings.**
  - A big metric value (28 pt or more) keeps the heading font but is no longer named as the slide's title, so Edit slides and the other working-copy tools treat only the real title as one.
  - Two-column headings no longer shrink to fit. Both share one size, the largest from 24 down to 20 pt that keeps each within two lines, and one box tall enough for the longer; the lists move down to match. Headings that fit one line keep the layout they had.

### 简体中文

- **生成的整稿：指标数值与双栏标题。**
  - 28 磅及以上的大号指标数值仍使用标题字体，但不再被命名为页标题，“编辑现有”等工作副本工具只把真正的页标题当作标题。
  - 双栏页的栏标题不再缩小字号来塞进框内：两栏标题共用一个字号（从 24 磅起，最小 20 磅，取能让每个标题不超过两行的最大字号），并共用一个能容下较长标题的框，下方要点随之下移。一行放得下的标题保持原来的版式。

## 0.16.1 — 2026-12-08

- **The illustrated user guides and the Pages homepage show the v0.16.0 workbench.** Every screenshot is new and in the light theme: the redesigned task pane and window, the sectioned model settings, tracked changes with the figure check, the pinned write footer, and PowerPoint's toolbar, deck preview and insert bar, with the same fictional writing-workshop examples.
  - Steps and speaker notes use the new names (Replace selection, Insert report, Write to Sessions!B6, the Template, Style and Size toolbar, Edit slide N) and say where the language button and the model menu are now.
  - A new slide in each guide reviews a rewrite as tracked changes: accept or reject each change, and keep the figures with the check on this device.
  - The English guide now has 45 slides and the Chinese guide 49. The Pages homepage lists the v0.16.0 features and shows the new workbench, and the READMEs give the new counts.
- **Fixes.**
  - The figure check no longer counts list numbers ("1.", "2)" or "3、" at the start of a line) or a report's References list as figures, so a cited report or a numbered list no longer shows "Not in your source: 1, 2".
  - Word and Excel confirmations no longer say that adding slides may take more than one Undo. Only slide writes do.
  - While you confirm another way to use a deck, the PowerPoint insert bar no longer shows the note for its main action.
  - English counts in Edit slides use the singular for one: "1 selected edit on slide 1", "Apply to slide 1…" and "1 slide edit".
  - A Bold tile in Quick themes keeps its first data bar visible; it used to match the tile's fill.
  - In the browser demo's top bar, Word, Excel and PowerPoint are icons, named in their tooltips, and below 1400px so are Chat, Settings and Guide, so every task tab and the model name fit at 1280px. The model name is never cut short, and when the tabs still don't fit, the edge that hides some fades. Office windows keep their bar as it was.

### 简体中文

- **图文使用指南和 Pages 首页换成 v0.16.0 的工作台。** 截图全部重拍，均为浅色界面：新的侧边栏和窗口、分为几部分的模型设置、修订视图与数字核对、固定在底部的写入操作栏，以及 PowerPoint 的工具栏、整稿预览和插入栏，示例仍是虚构的写作工作坊。
  - 步骤和演讲备注改用新名称（“替换选区”“插入报告”“写入 场次统计!B6”、“模板”“样式”“尺寸”工具栏、“修改第 N 页”），并说明语言按钮和模型菜单的新位置。
  - 两份指南各新增一页，介绍如何像审阅修订一样检查改写：逐处接受或拒绝，并用本机数字核对守住数字。
  - 英文指南现为 45 页，中文指南为 49 页；Pages 首页列出 v0.16.0 的功能并换上新工作台截图，README 已更新页数。
- **问题修复。**
  - 数字核对不再把行首的列表序号（“1.”“2)”“3、”）和报告文末“参考资料”的编号当作数字，引用文件的报告或编号列表不会再提示“原文中没有：1、2”。
  - Word 和 Excel 的确认窗口不再提示“添加幻灯片可能需要多次撤销”，只有写入幻灯片时才显示。
  - 确认整稿的其他用法时，PowerPoint 插入栏不再显示主按钮的说明。
  - “编辑现有”的英文界面在数量为 1 时使用单数，如“1 selected edit on slide 1”。
  - 快速换主题中醒目风格的卡片，第一根数据条不再与卡片底色相同而看不见。
  - 浏览器演示的顶栏中，Word、Excel、PowerPoint 改为图标（名称见悬停提示），窗口窄于 1400px 时“对话”“设置”“指南”也只显示图标，因此窗口宽 1280px 时所有任务标签和模型名称都能完整显示；模型名称不再被截断，标签仍放不下时，被遮住的一侧会渐隐。Office 中的顶栏保持不变。

## 0.16.0 — 2026-12-06

- **A workbench that looks at home in Office.**
  - Porcelain indigo replaces teal, with Office-sized controls, 1px lines, 4px corners and Fluent icons. One header holds the task, the model and the pages: a 48px bar in the task pane and, from 960px wide, a 44px top bar with task tabs.
  - **Light and dark.** In Office the pane follows Office's theme; the standalone window and the browser demo follow the system. Previews keep their output colours, so a slide or a Word paragraph doesn't turn dark.
  - After you open a page, its heading takes focus, and every page fits a 320px pane without scrolling sideways.
- **Word and Excel: review a rewrite like Word's Review tab.**
  - A plain-text rewrite shows as tracked changes against the text it was made from. Accept or reject each change, or switch between 修订 and 最终稿; copying, writing and refining use the result as you left it.
  - A figure check under the result says whether the source's figures were kept, and which are missing or new. It runs on this device.
  - A source row says what the work starts from. Chips add common requests, and Ctrl+Enter (⌘↵ on a Mac) generates.
  - One footer, pinned to the bottom, holds the write as a split button, with the other ways to use the result behind its chevron, and 放弃草稿. The confirmation asks the action as a question, such as 替换选区？
  - From 960px the instructions sit in a 400px column beside the result.
  - Renamed: 替换已读取选区 → 替换选区, 插入排版报告 → 插入报告, and 写入选中单元格 → 写入 {cell} once a formula has a target.
- **PowerPoint: the slide large, its details beside it.**
  - A toolbar holds the deck tools: 模板, 样式 and 尺寸 (formerly 字体与主题), 检查成稿, 快速换主题 and 优化布局. In 编辑现有 it holds the slide tools.
  - From 960px the inputs sit in a column beside the result. A deck preview shows the selected slide large, with a filmstrip you can move through with the arrow keys and an inspector, 修改第 N 页, for the slide's fields, review findings and refinement.
  - The slide plan is compact rows, one line per slide on a wide plan.
  - Each result ends in one pinned bar: 使用这份草稿, with the other ways to use the deck behind 更多使用方式; 应用改动; or 使用这张图表.
- **Settings, Chat and the guide.**
  - Settings reads as sections, 模型, 连接, 配置管理 and 关于, with labels beside fields in wide windows and the model in use marked 当前使用.
  - Chat chooses its model from the same menu as the workbench and shows a plain message list.
  - The guide is short sections ending with links to both illustrated guides.
- **The illustrated user guides match v0.15.0.** Every screenshot is new: the current task pane with its tab row and 文A language button, the shared model settings, and the fictional writing-workshop examples.
  - Flows that changed are rewritten: formulas start from the cell they go in and name their target, single-slide edits apply at once, decks can be inserted after a selected slide, and new sheets get a totals row, a dropdown and a frozen header.
  - Four new slides in each guide: Word reports from files with an outline and cited sources, filling a formula down a column, planning slides before building, and company templates with a style.
  - The English guide now has 44 slides and the Chinese guide 48. The Pages homepage and the READMEs give the new counts.

### 简体中文

- **工作台全新设计，与 Office 风格一致。**
  - 青花蓝取代原来的青绿色；控件尺寸与 Office 一致，使用 1px 线条、4px 圆角和 Fluent 图标。标题栏集中放置任务、模型和页面：侧边栏中为 48px 标题栏，窗口宽度达到 960px 时为带任务标签的 44px 顶栏。
  - **浅色与深色。** 在 Office 中，侧边栏跟随 Office 主题；独立窗口和浏览器演示跟随系统设置。预览保持输出效果，幻灯片和 Word 段落不会变暗。
  - 打开页面后，焦点移到该页标题；每个页面在 320px 宽的侧边栏中都不必横向滚动。
- **Word 与 Excel：像 Word 审阅那样检查改写。**
  - 纯文本改写以修订形式显示与原文的差异，可逐处接受或拒绝，也可在“修订”与“最终稿”之间切换；复制、写入和继续调整都使用你确认后的结果。
  - 结果下方在本机核对原文中的数字是否保留，并列出缺少或新增的数字。
  - 来源行说明本次工作基于什么内容；常用要求可一键加入；Ctrl+Enter（Mac 上为 ⌘↵）即可生成。
  - 底部固定一条操作栏：拆分按钮执行主要写入，其他用法收在箭头之后，另有“放弃草稿”。确认对话框以问句说明操作，如“替换选区？”。
  - 窗口宽度达到 960px 时，要求输入区以 400px 宽的一列显示在结果旁。
  - 名称调整：“替换已读取选区”改为“替换选区”，“插入排版报告”改为“插入报告”，公式有目标后“写入选中单元格”改为“写入 {单元格}”。
- **PowerPoint：大图看当前页，详情放在旁边。**
  - 工具栏汇集整稿工具：模板、样式和尺寸（原“字体与主题”）、检查成稿、快速换主题、优化布局；“编辑现有”中为页面工具。
  - 窗口宽度达到 960px 时，输入区成列显示在结果旁。整稿预览以大图显示当前页，配有可用方向键切换的缩略图，旁边的“修改第 N 页”集中显示本页字段、检查结果和优化。
  - 页面规划改为紧凑的行，宽屏时每页一行。
  - 每个结果底部固定一条操作栏：“使用这份草稿”（其他用法收在“更多使用方式”中）、“应用改动”或“使用这张图表”。
- **设置、对话与指南。**
  - 模型设置分为“模型”“连接”“配置管理”“关于”几部分；宽窗口中标签与字段左右并排，正在使用的模型标为“当前使用”。
  - 对话模式与工作台使用同一个模型菜单，消息以简洁的列表显示。
  - 使用指南改为几个简短的部分，最后附两份图文指南的下载链接。
- **图文使用指南已与 v0.15.0 一致。** 截图全部更新：当前侧边栏的标签行与 文A 语言按钮、共享模型设置，以及虚构的写作工作坊示例。
  - 改写了流程有变化的页面：公式从要放公式的单元格开始并标出目标；单页改动一次应用；整稿可插入到选中页后；新建工作表带合计行、下拉选项并冻结表头。
  - 每份指南新增四页：依据文件先列提纲并注明来源的 Word 报告、把公式填充到整列、先规划页面再生成整稿、用公司模板和风格生成整稿。
  - 英文指南现为 44 页，中文指南为 48 页；Pages 首页和 README 已更新页数。

## 0.15.0 — 2026-12-04

- **New sheets you can use right away.**
  - **Create a Table** fits each column to its content and freezes the header row. Long text wraps at a sensible width instead of every column being the same width.
  - **Totals row, where totals make sense.** The model chooses each column's total (sum, average or count) and leaves prices and rates alone. In Excel it is the table's own totals row, so filtered-out rows aren't counted.
  - **Dropdowns for status-type columns.** The model lists the allowed values, such as 未开始 / 进行中 / 已完成, and the column gets an in-cell dropdown.
  - The preview shows the totals row and marks dropdown columns. The table editor can change each column's total and dropdown values. It refuses a cell outside its dropdown, and text in a summed column.
  - Freezing needs ExcelApi 1.7, the totals row 1.3 and dropdowns 1.8. Older Excel skips them, and the confirmation says so before writing.
- **Word reports from your files, with an outline.**
  - **Structured Report** has **Source files**, the same picker as PowerPoint's. Word, Excel, PowerPoint, PDF, text and image files are read on this device. Checked files go to the model with your requirements and any text read from Word.
  - **Outline first** proposes a title and up to 12 sections, each with the points it will cover, the files it uses and, optionally, a table from a file.
  - Edit the outline as cards: rename, reword, reorder, add or remove sections, and change files. Then **Build report from outline**. The report keeps the outline's sections, order and headings. **Generate Preview** still writes it in one go.
  - A section given a table in the outline copies that table from the file, cell for cell, instead of having the model retype it.
  - Sources are cited. Each section ends with a line such as 来源：季度数据.xlsx、会议纪要.docx, or "Sources: …" in an English report, and the report ends with 参考资料 / References.
  - Only checked files can be cited. The visual editor can remove a source.
  - Files over 60,000 characters in total are refused with a clear message. Nothing is truncated.
- **Formulas for the cell you selected.**
  - **Generate Formula** starts from the cell the formula goes in: select it in Excel, describe the calculation, and generate. The table around the cell is read for you, so the formula refers to your real headers and rows without reading a selection first. For a cell set apart by a blank row or column, such as a total under a gap, the sheet's data is read instead.
  - The result names its target, for example **Formula target: Sheet1!E2 · table A1:D13**. The formula is written there even if you have since selected another cell.
  - When the cells below the target, to the end of the table, are empty or hold formulas, **Confirm Write** offers **Write E2 only** or **Fill E2:E13 (12 rows)**. A fill adjusts each row's references, as dragging Excel's fill handle does, and names any formulas it replaces. It isn't offered when a cell below holds data or the table runs past 5,000 rows, and the dialog says why.
  - After writing, the results Excel calculates are checked. Errors such as #DIV/0! are listed by cell, and manual calculation mode is pointed out.
  - Source text you read or pasted goes to the model with the table. Wordy tables send fewer sample rows.
  - Excel that supports ExcelApi 1.2 or later is needed for targets and fills. Older versions write the formula into the selected cell, as before.
- **Deck styles: classic, bold and minimal.**
  - **Font and theme** offers **Style**:
    - **Classic** keeps today's look.
    - **Bold** fills covers, closing and section slides with the accent colour and puts a short thick bar under titles.
    - **Minimal** drops the bands and the title rule, with more white space.
  - Card tints follow the style.
  - On content slides, text sits in the same place in every style, so it fits the same way. Bold and minimal covers, closing and section slides set their text in a large-type block, which has its own fit check.
  - The quick themes carry a style each: Blue briefing classic, After dark bold, Paper and ink minimal. Themes the model suggests propose one too, and each theme card names its style.
  - Picking a company template keeps the chosen style. With the template's logos and backgrounds on, covers and section slides keep the template's own layouts, and the style marks titles and tints cards.
  - Footers on large-type slides (bold and minimal covers, statements and sections) now line up with their text.
- **Four new slide types for generated decks.**
  - **Statement:** one key message or a quote in large type, with its source beneath.
  - **Agenda:** the deck's parts as numbered rows, 2–6 items of up to about 30 Chinese or 50 English characters.
  - **Section divider:** opens a part of the deck with its number and name, and an optional line beneath. Numbers follow the deck order, so moving slides renumbers them.
  - **Comparison:** two or three options as cards of one height, each with up to three points. Headings take up to about 20 Chinese or 35 English characters, and points about 30 or 50. One option can be marked as recommended.
  - The model uses them where they fit. Decks of ten or more slides may open with an agenda and use section slides between parts. A statement carries the message to remember, and a comparison helps choose between options.
  - Agenda items and comparison text are measured by width, so the same limit fits Chinese and English text.
  - Slide plans offer them on every card. The slide editor gives statements and sections a subtitle, labels agenda items, and sets or clears the recommended option.
  - Inside a company template, section slides use its Section Header layout when it has one, and the other new types sit in its content area.
  - **Review deck** no longer asks for sources on agenda and section slides.
- **Decks built inside your company template.**
  - When a template has a logo, background pictures or other master art, **Font and theme** shows **Include logos and backgrounds (use the template layouts)**, on by default.
  - The deck you download, open or insert is then built inside the template: its masters, layouts, theme and pictures come along, and its own sample slides are left out.
  - Content slides use the template's Title Only layout (else Title and Content, else its first layout), and the cover and closing slides its Title Slide layout.
  - Content stays inside the template's title and body area, clear of its art. Covers put the title and subtitle where the Title Slide puts them, in its text colours.
  - The preview draws the template's backgrounds, pictures, shapes and lines. Art a browser cannot draw, such as EMF pictures, appears only in the exported file.
  - With the switch on, the slide size and deck background come from the template; a single slide can still get its own background. Turn it off for colours and fonts only, as before.
  - The template is remembered on this device with its art. If it cannot be stored, **Use last template** restores colours and fonts and asks for the file again.
  - Inserting into the open presentation keeps the source formatting, so PowerPoint may add the template's master as a second master. The open presentation must have the template's slide size; otherwise turn the switch off to insert, or download the deck.
- **Decks in your company template's colours and fonts.**
  - In 素材生成 → **Font and theme**, **Use a template file…** reads a `.pptx` or `.potx`. Inside PowerPoint, **Use the open presentation** reads the open deck.
  - The deck takes the template's background and text colours, title colour, accent and second colour, and chart colours (accents 3–6).
  - Heading and body fonts follow the template. Text with Chinese uses the template's Chinese font, and other text its Latin font.
  - The page size follows the template; sizes other than 16:9 or 4:3 appear as a template-size choice.
  - The template is read on this device and never sent to a model.
  - The last template is remembered on this device, and **Restore default theme** returns to the default.
- **Balanced PowerPoint slides.**
  - Bullets are real PowerPoint bullet lists: one text box per list, with accent-coloured bullets, sized to fit and centered. Paired lists and two-column slides are centered as a block, with their rows aligned.
  - Metrics sit on tinted cards of one height, centered as a row.
  - Process steps sit on a connector line, with each title and detail beneath its circle. Stacked steps size each row to its content.
  - A takeaway title that needs two lines gets two lines of about equal length, at 30 down to 24 pt, and the content moves down to make room. **Review deck** now flags only titles that would still run past two lines.
  - The cover no longer shows “01”, and the closing slide no longer shows “END”.
  - Text sizes come from estimates that wrap English at word boundaries. Cards and steps give up spacing before their text shrinks.
  - Charts, tables, image-only slides, speaker notes and embedded chart data are unchanged.
- **PowerPoint deck preview.**
  - The preview now draws slides from the same layout as the exported PPTX: text, shapes, charts, tables, images, footers and backgrounds. Fonts and automatic text shrinking still follow PowerPoint.
  - Every slide appears as a thumbnail you can select. Slides the export would refuse, such as a table too dense to read or a removed picture, are marked with the reason.
  - Download and insert buttons sit directly under the preview, and the per-slide tools are grouped under **Edit slide N**.
  - Layout optimization shows the actual reflowed slide.
  - The exported file is unchanged.
- PowerPoint 素材生成 can plan slides before writing the deck. **Plan slides** proposes one card per slide: the takeaway the audience should remember, a layout, the table or image it uses and up to four points.
  - Edit any card, reorder, add or remove slides. Layouts are limited to what your selected files support.
  - **Build deck from plan** follows the plan exactly, keeping your titles word for word. A reply that departs from the plan is rejected with the slide named, and your plan and earlier deck are kept.
  - If the files or brief change after planning, the plan is kept and marked. Planning again keeps one restorable version.
  - **Generate deck** still works in one step.
  - Planning and building each send the selected files.
- The Office task pane header is now a single row of tabs plus the language button. It is 47px tall at 320px, down from 212px, and stays visible while you scroll. Inside Office, the pane shows the current app instead of buttons for apps it cannot switch to. Navigation fits on one row in Chinese and English.
- The language control is a one-tap 文A button that names the language it switches to (English / 中文).
- In Word and Excel, the write buttons now appear directly under the result, ahead of the follow-up editing panel.
- A greyed-out Generate button now says what is missing: a source, required instructions, a model (with a link to Model Settings) or a shorter text. The PowerPoint deck button asks for a brief.
- Keyboard focus moves to Stop while generating and lands on the result when it is ready. After a failure or Stop, focus returns to Generate. Sending a chat message keeps focus in the input.
- The chat input stays pinned to the bottom while the conversation scrolls, and a long new answer opens at its start. Notices stay visible at the bottom of the pane.
- Each page keeps its own scroll position, and a page you have not opened yet starts at the top.
- The browser demo mentions demo mode once per screen.
- The Pages homepage lists this release's features, and its workbench screenshot shows the current interface. The illustrated user guides (`docs/assets/TrioBridge-AI-User-Guide-*.pptx`) still show the previous header and labels.

### 简体中文

- **新建的工作表可以直接使用。**
  - 「创建数据表」按内容调整各列宽度，长文本在合适宽度处换行，不再每列一样宽；表头行会冻结。
  - 合计行：由模型为每列选择求和、平均或计数，单价、比率等不合计。在 Excel 中使用表格自带的汇总行，筛选掉的行不计入。
  - 状态类列提供下拉选项：模型列出可选值（如 未开始 / 进行中 / 已完成），该列获得单元格下拉列表。
  - 预览显示合计行并标出下拉列。表格编辑中可修改每列的合计和下拉选项；填写下拉范围外的值，或在求和列填写文本，会被拒绝。
  - 冻结首行需要 ExcelApi 1.7，合计行需要 1.3，下拉选项需要 1.8；更早的 Excel 会跳过这些步骤，并在写入前的确认中说明。
- **Word 报告可依据文件生成，并先列提纲。**
  - 「结构化报告」新增「参考文件」，与 PPT 的素材选择相同。Word、Excel、PPT、PDF、文本和图片在本机读取，勾选的文件会连同要求和读取的 Word 文字一起发给模型。
  - 「先列提纲」给出报告标题和最多 12 节，每节包含要写的要点、依据的文件，并可选用文件中的表格。
  - 提纲以卡片编辑：改标题、改要点、调整顺序、增删章节、更换文件，再「按提纲生成报告」。报告沿用提纲的节数、顺序和标题；「生成预览」仍可一次生成。
  - 在提纲中选用表格的章节，表格从文件逐格复制，不由模型重新填写。
  - 注明来源：每节末尾标出「来源：季度数据.xlsx、会议纪要.docx」（英文报告为 Sources: …），报告末尾列出「参考资料」。
  - 只能引用已勾选的文件，可视化编辑中可移除来源。
  - 文件合计超过 60,000 字符时会明确提示，不会自动截断。
- **公式写到你选中的单元格。**
  - 「生成公式」从要放公式的单元格开始：先在 Excel 中选中它，描述计算要求，再生成。生成时会自动读取它周围的表格，公式按真实的表头和行来引用，不必先读取选区。与表格隔着空行或空列的单元格（如隔一行的合计）会改为读取整个工作表的数据。
  - 结果会标出公式目标，例如「公式目标：Sheet1!E2 · 表格 A1:D13」。即使之后选中了别的单元格，公式仍写入这个目标。
  - 目标下方直到表格末尾的单元格为空或都是公式时，「确认写入」提供「只写入 E2」和「填充 E2:E13（12 行）」两种方式。填充时每行的引用随行调整，与在 Excel 中拖动填充柄相同，并会列出将被替换的已有公式。下方有数据或表格超过 5,000 行时不提供填充，对话框会说明原因。
  - 写入后会检查 Excel 算出的结果：#DIV/0! 等错误按单元格列出，手动计算模式也会提示。
  - 已读取或粘贴的参考内容会和表格一起发送给模型；文字较多的表格会少发几行样本。
  - 公式目标和填充需要支持 ExcelApi 1.2 或更高版本的 Excel；更早的版本仍像以前一样写入选中的单元格。
- **整稿风格：经典、醒目、简约。**
  - 「字体与主题」新增「风格」：
    - 经典：保持现在的样子。
    - 醒目：封面、结束页和章节页铺满主题色，标题下加粗短条。
    - 简约：不用色带和标题线，留白更多。
  - 卡片底色深浅随风格变化。
  - 内容页的文字位置在各风格中不变，排版适配不受影响；醒目和简约的封面、结束页和章节页使用大字版块，另有单独的适配检查。
  - 快速换主题的三套主题各带一种风格：蓝色简报为经典，夜间讲堂为醒目，纸本阅读为简约。模型建议的主题也会给出风格，主题卡片会标出风格。
  - 选择公司模板时保留已选风格。带入徽标和背景时，封面和章节页仍使用模板自己的版式，风格只改变标题标记和卡片底色。
  - 大字页面（醒目和简约的封面、观点页、章节页）的页脚与正文左对齐。
- **整稿新增四种页面版式。**
  - **观点：**用大字展示一句最重要的结论或一段引语，下方可注明出处。
  - **目录：**把各部分列成编号行，2–6 项，每项约 30 个汉字或 50 个英文字符以内。
  - **章节页：**以章节编号和名称开启一个部分，下方可加一行说明。编号按页序排列，调整页序后会重新编号。
  - **方案对比：**把 2–3 个方案并排成等高卡片，每个方案最多 3 条要点；方案名约 20 个汉字或 35 个英文字符以内，要点约 30 个汉字或 50 个英文字符以内。可标出推荐方案。
  - 模型会按内容选用：10 页及以上的演示稿可以在封面后放目录、用章节页分隔各部分；观点页用于最需要记住的一句话；方案对比用于在几个方案中做选择。
  - 目录项和方案对比的文字按宽度计算长度，同一上限对中英文都适用。
  - 页面规划的每张卡片都可选用这些版式。逐页编辑可为观点页和章节页填写副标题，目录页标为「目录项」，方案对比可设置或取消推荐方案。
  - 在公司模板内生成时，章节页使用模板的「节标题」版式（没有时与内容页相同），其他新版式放在模板的内容区域内。
  - 「检查成稿」不再要求目录页和章节页补充来源。
- **在公司模板内生成整稿。**
  - 模板带有徽标、背景图片等母版图形时，「字体与主题」会显示「带入徽标和背景（使用模板版式）」，默认开启。
  - 开启后，下载、打开或插入的整稿都在模板内生成：带上模板的母版、版式、主题和图片，不含模板自带的示例页。
  - 内容页使用模板的「仅标题」版式（没有时用「标题和内容」，再没有时用第一个版式），封面和结束页使用「标题幻灯片」版式。
  - 内容放在模板的标题和正文区域内，避开模板图形。封面的标题和副标题放在标题幻灯片的对应位置，并使用其文字颜色。
  - 预览会绘制模板的背景、图片、形状和线条。浏览器无法绘制的图形（如 EMF 图片）只出现在导出文件中。
  - 开启时页面尺寸和整稿背景来自模板，单页仍可另选背景；关闭后只沿用颜色和字体，与之前相同。
  - 模板连同图形记在本机。无法保存时，「使用上次的模板」只恢复颜色和字体，并提示重新选择模板文件。
  - 插入当前演示稿时保留源格式，PowerPoint 可能会把模板的母版作为第二个母版加入。当前演示稿的页面尺寸须与模板一致，否则请关闭该选项后再插入，或下载整稿。
- **按公司模板的颜色和字体生成整稿。**
  - 在「素材生成」的「字体与主题」中，「使用模板文件…」读取 `.pptx` 或 `.potx` 模板；在 PowerPoint 中，「使用当前演示稿」读取当前稿。
  - 整稿使用模板的背景色、正文颜色、标题颜色、主强调色和第二颜色，图表依次使用模板的强调色 3–6。
  - 标题和正文字体沿用模板。含中文的文字使用模板的中文字体，其余文字使用西文字体。
  - 页面尺寸沿用模板；不是 16:9 或 4:3 时，「页面比例」会多出「模板尺寸」。
  - 模板只在本机读取，不发送给模型。
  - 上次使用的模板会记在本机，「改回默认主题」可恢复默认。
- **PPT 页面排版更均衡。**
  - 要点改为真正的 PowerPoint 项目符号列表：每组要点一个文本框，项目符号使用主题色，字号按内容自动选择，并在版面中居中。双栏要点和左右分栏页作为一个整体居中，两栏行首对齐。
  - 指标放在等高的浅色卡片上，整行居中。
  - 流程步骤由连接线串起编号圆点，每步的标题和说明紧贴圆点下方；纵向步骤按内容决定每行高度。
  - 需要两行的结论标题按 30 到 24 磅分成长度相近的两行，内容区随之下移。「检查成稿」只提示在 24 磅下仍超过两行的标题。
  - 封面不再显示「01」，结束页不再显示「END」。
  - 字号估算按英文单词换行；卡片和步骤会先收紧间距，再缩小文字。
  - 图表、表格、纯图片页、演讲备注和图表内嵌数据不变。
- **PPT 整稿预览。**
  - 预览改为按导出 PPTX 的同一版式绘制页面，包括文字、形状、图表、表格、图片、页脚和背景。字体和自动缩小仍以 PowerPoint 为准。
  - 所有页面以缩略图列出，点一下即可切换。导出会拒绝的页面（如表格过密、图片已移除）会标出原因。
  - 下载和插入按钮移到预览正下方，单页工具集中在「修改第 N 页」。
  - 「优化布局」直接显示重排后的页面。
  - 导出的文件不变。
- PPT「素材生成」可以先规划页面再生成整稿。「规划页面」为每页给出一张卡片：要让听众记住的一句话结论、版式、要用的表格或图片，以及最多 4 条要点。
  - 可以修改任意卡片，调整页序，添加或删除页面。版式只列出所选素材支持的选项。
  - 「按规划生成整套 PPT」严格按规划生成，页标题沿用你写的原文。模型偏离规划时会指出是哪一页，并保留规划和之前的初稿。
  - 规划后改了素材或要求，规划会保留并提示。重新规划后可恢复上一版。
  - 「生成整套 PPT」仍可一步生成。
  - 规划和生成都会发送所选素材。
- Office 侧边栏顶部改为一行：页面标签加语言按钮。在 320px 宽度下高 47px（原为 212px），滚动时保持可见。在 Office 中只显示当前应用，不再显示无法切换的其他应用按钮。中英文导航都能放在一行内。
- 语言切换改为一键的 文A 按钮，按钮上直接写目标语言（English / 中文）。
- Word 和 Excel 的写入按钮移到结果正下方，位于继续调整面板之前。
- 「生成预览」不可用时，按钮旁会说明缺少什么：参考内容、必填要求、模型（附模型设置入口）或需要缩短的文字。PPT 整稿按钮会提示先填写演示要求。
- 生成时键盘焦点移到「停止」，结果出来后落在结果上；失败或停止后回到「生成预览」。发送对话后焦点留在输入框。
- 对话输入框固定在底部，对话随页面滚动；较长的新回答从开头显示。提示信息固定显示在侧边栏底部。
- 每个页面记住各自的滚动位置，首次打开的页面从顶部开始。
- 浏览器演示每屏只提示一次演示模式。
- Pages 首页已列出本版功能，工作台截图换成当前界面；图文使用指南（`docs/assets/TrioBridge-AI-User-Guide-*.pptx`）仍是旧版顶部栏和标签。

## 0.14.0 — 2026-11-29

- Open the slide you are previewing in a PPTX working copy. Pick a text box, compare its original and revised text, apply the changes, and download the edited deck.
- Browse a generated deck with Previous and Next. Each slide keeps its AI instructions and checked suggestions as you move between slides. You can edit speaker notes, apply a layout to the current slide, and undo a slide removal.
- When editing an open presentation, apply reviewed single-slide text and style changes with one click, then continue from the updated content. The preview identifies the destination and affected slides. Multi-slide writes to the open deck and changes to slide order or structure ask for confirmation.
- Layout optimization uses the real slide dimensions on Mac and recognizes native text boxes across PowerPoint hosts. Preview fixes for misaligned text, uneven spacing, shallow overlaps, and objects extending beyond the slide.

### 简体中文

- 从生成预览直接进入 PPTX 工作副本，编辑器会定位到刚才查看的页面。选中文本框，比对原文和新文，应用后即可下载修改稿。
- 用「上一页」和「下一页」浏览初稿，切页时保留各页的 AI 修改要求和已勾选建议。可修改演讲备注，为当前页预览布局，并撤销移除页面的操作。
- 在已打开的演示稿中，核对目标页后，单页文字和样式预览可一次点击应用，接着修改更新后的内容。跨页写入当前稿，以及重排、插页、拆页会再次确认。
- 布局优化识别 PowerPoint 原生文本框，在 Mac 上按文稿实际尺寸计算。可预览文本框对齐、间距、轻微重叠和越界的修正效果。

## 0.13.0 — 2026-11-29

- Insert a group of generated slides after one selected thumbnail in preview order, including from the Mac standalone workbench. The confirmation shows the original page number. End insertion remains an explicit choice for empty or existing decks.
- Apply a theme directly to selected slides or the entire open presentation. The workbench changes slide backgrounds and text fonts and colors in place, preserving slide order, chart data and speaker notes. In a PPTX working copy, choose the previewed slide or the entire file.
- Verified insertion, selected-slide styling and whole-deck styling after saving and reopening in PowerPoint 16.114.4 on Mac. Windows coverage includes native bridge regression tests. Interactive validation in Windows PowerPoint is still pending.

### 简体中文

- 选中一张缩略图，核对原页码后，整组生成页会按预览顺序插入并顺延后面的原页。Mac 独立工作台也支持此操作。空稿或需要追加时，可以明确选择末尾插入。
- 在主题预览中选择目标，点「应用主题」即可原位修改选中页或整份现有演示稿的背景和文字样式，保留页序、图表数据和演讲者备注。PPTX 工作副本可选择仅修改示例页或修改整份文件。
- Mac PowerPoint 16.114.4 已通过插页、单页换主题、整稿换主题和保存重开验证。Windows 已有原生桥接回归，桌面 PowerPoint 的人工验收仍待完成。

## 0.12.0 — 2026-11-26

- Compare three themes on a slide from your own deck. Choose a built-in design, ask the current model for three custom options, or adjust fonts and colors. Apply a design to the full deck, save a favorite, or undo the change.
- Review a generated deck for missing sources and notes, long or repeated titles, and chart units. Refine one slide with a before-and-after text review and accept individual edits.
- Preview alternative layouts on generated slides. On existing PPTX working copies, compare layouts side by side, move a picture and its text column, and review alignment, overflow and minor overlaps before exporting.
- The illustrated Chinese guide adds four pages with fictional examples. This release was tested with a 12-slide editable presentation in PowerPoint on Apple silicon.

### 简体中文

- 在真实页面上比较三套主题，可按描述设计，或手动微调标题、正文和配色。一键应用整稿，也可收藏主题和撤销换色。
- 在初稿中检查标题、来源、图表单位与演讲备注。逐条比较并采用单页修改建议。
- 为图文、要点和步骤页预览新布局。对已有文件，可指定页码并排查看改前、改后布局，勾选图文换位、对齐、越界与轻微重叠修复，再导出工作副本。
- 中文图解指南增加四页虚构教学示例。

## 0.11.0 — 2026-11-26

- Set native slide backgrounds across a deck, on specific pages or on a range with exceptions. Choose a solid color, a two-color gradient, a picture with transparency, or the slide master. New decks support a default background and per-slide overrides.
- Preview batch changes individually, save editing recipes, match a reference slide, insert a slide after an anchor, or split a text box across two slides.
- Update a supported native chart and its embedded Excel workbook from a table. Review comments, text density, overflow, small type and contrast in a PPTX working copy.
- Recognized background instructions run locally. Model-assisted edits send the explicitly read slides and selected materials. A cross-slide background preview can be refined with the model after explicitly reading the full deck.

### 简体中文

- 支持整稿、单页、页码范围及例外页的原生背景。可选纯色、双色渐变、带透明度的图片或恢复母版。新稿支持默认背景与单页覆盖。
- 批量改动可逐项勾选，常用操作可保存为配方。可套用参考页样式、在指定位置插页，或把一个长文本框拆成两页。
- 可用表格刷新支持的原生图表及其内嵌 Excel 工作簿。PPTX 工作副本支持按批注修改，并检查文字过密、越界、字号和对比度。
- 可识别的背景指令在本机处理。模型辅助编辑使用明确读取的页面和选中素材。跨页背景预览后，明确读取整稿即可让模型继续调整。

## 0.10.0 — 2026-11-26

- Add **Conversation** for multi-turn questions about the add-in, presentation planning, and general topics. This mode does not read or change the current document.
- Refine Word and Excel results, PowerPoint decks, existing-slide proposals, and chart recommendations across multiple turns. Editing uses the current preview, including manual changes, and recent history. Conversation and editing keep separate histories; document writes still require confirmation.
- Keep the previous preview and pending request when a revision fails or is cancelled. Clear editing history without discarding the current preview.

### 简体中文

- 新增「对话模式」，支持连续询问插件用法、整理 PPT 思路及一般问题，不读取或修改当前文档。
- Word、Excel 结果及 PowerPoint 整稿、现有页面修改方案、图表建议均支持多轮调整，结合当前预览、手动修改和近期历史继续编辑。两种模式分别保留历史，写入文档仍需确认。
- 修改失败或取消时保留上一版预览与待发送要求；清空编辑记录会保留当前预览。

## 0.9.1 — 2026-11-26

- PowerPoint’s **Create from Files → Generate deck** can now wait beyond the model profile’s request timeout, which defaults to 60 seconds. Other tasks and connection tests continue to use the configured timeout. Choose **Stop** to cancel a generation and keep the previous preview.
- A regression test used the production workbench, a simulated Windows task-pane bridge in Chromium on macOS, and a local Claude-compatible service that waited 65 seconds to respond. The two-slide preview appeared after 65.314 seconds. Stopping a second generation closed the request and preserved the first preview. Testing in desktop PowerPoint on physical Windows x64 and ARM64 machines, in both the task pane and standalone window, is still pending.

## 0.9.0 — 2026-11-25

- Switch between English and Simplified Chinese below the TrioBridge AI logo in the standalone workbench and Office task pane. Simplified Chinese is the default. The installed workbench shares the interface preference across Word, Excel and PowerPoint.
- Read task instructions, model settings, previews and write confirmations in the selected language. PowerPoint also localizes the source picker, chart controls, object edits and export prompts.

## 0.8.0 — 2026-11-25

- Publish a 40-slide illustrated Chinese user guide with step-by-step instructions for Word, Excel and PowerPoint. [Download the PowerPoint guide](https://kobe8bryant24lakers.github.io/triobridge-ai/assets/TrioBridge-AI-User-Guide-zh-CN.pptx)

- Add a dockable Windows workbench to the Word, Excel, and PowerPoint ribbon alongside the standalone window. Each pane is bound to its Office window and uses the existing local model profiles. Windows packages include the offline WebView2 runtime installer.
- Include an optional Mac Office task pane and its enable, restart, and removal commands in the desktop package. The pane uses local HTTPS and loads Office.js from Microsoft.
- Fix formula writes to a single cell in Excel for Mac and preserve adjacent paragraph styles when writing Markdown from the Word task pane.
- Convert Markdown in Word results to editable headings, lists, tables, and emphasis when inserting or replacing text. The workbench previews the same formatting before confirmation.
- Remove the fixed 4,096-token budget from Claude-compatible requests. Services that require `max_tokens` use the maximum reported by the selected model. Word can preview and write complete long text replies, and reports when the model runs out of context.
- Save model connections when a valid test response reaches the server's output limit, with a warning to raise that limit before generating content. Incomplete document generation is still rejected.
- Fix Windows PowerPoint document identification using its supported window caption instead of the Word/Excel window handle property, which could incorrectly report a selection error.
- Append generated PowerPoint decks and chart pages without reading the current selection or existing shape contents. Insertion still verifies the target document, page order and dimensions.

## 0.7.1 — 2026-11-25

- Fix Windows ZIP extraction in WinRAR. Both Windows packages now store the installer files and the Workbench directory directly at the archive root.
- Check every archived path against the staged installer before running installation tests. Manually dispatched Windows acceptance runs use WinRAR to extract the package.

## 0.7.0 — 2026-11-25

- Custom and local model profiles can use OpenAI Chat Completions or Claude (Anthropic Messages). Word, Excel and PowerPoint share the selected format. Existing profiles default to OpenAI.
- Model settings show the request URL before connecting. Word rewrites now ask the model to preserve the source date precision.

## 0.6.0

- Ship a single desktop workbench for Word, Excel and PowerPoint. Windows uses an Office ribbon button and Mac uses an application Services menu.
- Open the packaged page directly from disk. Model calls use the selected endpoint and credentials shared across the current user's three applications.
- Distribute installers by OS and processor. The download site hosts the guide and links to release assets.


## 0.5.2 — 2026-11-24

Windows shared setup verifies existing private permissions before changing them. A temporary file lock can clear during startup. After an unreadable first catalog is corrected, the same service can read it again. UTF-8 BOM catalogs retain their original bytes on read. The installer records a specific storage reason and the standalone diagnostic checks file metadata.

Windows 本机共享版改进了第 3 步的模型配置读取。安装窗口和只读诊断能区分文件占用、访问权限、JSON 解析和配置结构错误。安装器保留原文件和系统凭据。

## 0.5.1 — 2026-11-23

Windows local setup reports the active startup check and elapsed time. The installer connects directly to loopback with the installation certificate, waits for a cold shared configuration read, and checks both endpoints on restart. The read-only diagnostic includes the last startup phase and scheduler status even after a failed upgrade rolls back.

Windows 本机共享版修复配置读取超过两秒就提前回退的问题。安装窗口显示当前等待项。若失败，可用包内或独立的 `Diagnose.cmd` 查看端口、登录任务及最近一次启动检查记录。

## 0.5.0 — 2026-11-23

PowerPoint now accepts a local material folder or selected files as context for a complete editable deck or targeted changes to an existing presentation. DOCX, XLSX, PPTX, selectable-text PDF, text and images are parsed locally. Users review the included sources before submitting a model request; optional image understanding is explicit.

Full decks support nine layouts, 2–20 pages, source references, speaker notes, editable tables, images and native data charts. Existing slides support object-level before/after review, selective application, backup, stale-target rejection and post-write verification. Deterministic tools add cross-page text replacement, style unification, alignment, spacing and page ordering. Chart values come from source tables, with zero, negative and missing values preserved in both chart caches and embedded workbooks.

Mac PowerPoint acceptance used the saved real model for a ten-page deck, source-based local edits and a chart recommendation: three requests returned 6,719 tokens. Native files, both aspect ratios, embedded chart data and stale-edit rejection were checked separately from browser demos. Font substitution and unsupported grouped content remain explicit limits. See [PowerPoint guide](docs/POWERPOINT.md) and [validation scope](docs/TESTING.md). The manifest retains version `1.1.0.0` and its existing identity so saved Mac sideloaded documents keep resolving their add-in reference; application version is `0.5.0`.

### 简体中文

- 选择本地素材目录，生成可编辑的整套 PPT；支持文字、图片、表格和原生图表，并保留来源及备注。
- 参考素材局部修改现有页面，逐项预览与确认；支持原稿备份、过期方案拒绝和应用后核验。
- 新增跨页替换、统一样式、对象对齐 / 等距和页面重排；图表保留真实零值、负数和空值。
- 已用保存的真实模型完成 Mac PowerPoint 端到端验收；Windows 原生 Office 仍由用户发布后人工验收。详见测试记录。

## 0.4.0 — 2026-11-23

Self-contained local shared installers are provided for Windows and macOS, each in x64 and ARM64 builds. They bundle a pinned Node.js runtime and the native credential-store binding, create a private localhost certificate and Office manifest on the target computer, and start the service at sign-in. No separate Node.js or npm setup is required. Upgrade, repair, restart, and uninstall preserve existing model profiles and OS-stored keys.

Local HTTP APIs such as `http://127.0.0.1:8001/v1` work through the shared service without requiring model API CORS. Connection diagnostics distinguish a stopped local service, refused API connection, DNS, timeout, and certificate failures. A missing shared installation credential does not silently fall back to per-app keys.

The English and Chinese website and README now prioritize local shared downloads and identify the hosted edition separately. Native Windows Office acceptance remains pending; installer automation and synthetic transport checks are distinct from real-model Office acceptance.

Windows packages check for running Office apps before changing the catalog and include a read-only `Diagnose.cmd` for per-app discovery problems. Reports contain application versions and catalog/manifest status, without document content or model credentials.

PowerPoint generation instructions now describe append-only behavior, so preserving existing slides does not request placeholder copies in the generated outline. Generated Excel percentage columns display two decimal places. Mac setup and model settings also explain first-use Keychain prompts.

The installed Mac build passed real configured-model generation, writing, saving and reopening in all three native Office apps. Saved outputs passed 337 field assertions, including 96 native Excel formula results and unchanged original PowerPoint slides; Word pages and new slides were visually reviewed. See [validation scope and remaining Windows work](docs/TESTING.md).

### 简体中文

- 新增 Windows / Mac、x64 / ARM64 本机共享安装包，自带运行环境，双击安装并按系统提示完成配置。
- 自动配置当前账号的证书、后台服务和三应用入口；升级、修复及卸载保留模型配置和系统密钥。
- 本地 HTTP API 通过本机服务调用；连接报错明确区分插件到本机服务、服务到模型 API 的故障。
- README 与 GitHub Pages 优先提供本机共享下载，在线版独立说明。Windows 原生 Office 验收仍由使用者后续完成。
- Windows 安装前检查三应用是否关闭，并提供只读 `Diagnose.cmd`，定位目录注册、可达性及宿主声明，不读取密钥或文档。
- 明确 PowerPoint 只生成待新增页面，避免把保留原页误生成为占位页；Excel 百分比列默认显示两位小数；Mac 安装及模型设置补充钥匙串访问提示。

## 0.3.0 — 2026-11-23

Word can now insert structured reports with sections and native tables, Excel can create formatted data tables with explicit formulas, and PowerPoint outlines can be edited and reordered before creating slides. Previews retain drafts through settings changes, identify outdated results, and protect write targets from intervening changes.

The local shared edition stores multiple model profiles in one catalog for Word, Excel, and PowerPoint on the same computer and OS account. It uses macOS Keychain or Windows Credential Manager, synchronizes model switching, detects conflicting edits, and preserves shared state while the local service is unavailable. Migration is explicit and transactional; profile exports exclude keys. Setup requires a running local HTTPS service and a private installation manifest.

The hosted ZIP installers continue to install the online edition with separate per-application model storage. The website and README explain both editions in English and Chinese. The Office manifest remains at `1.1.0.0`; existing hosted identity, URL, and permissions are unchanged.

Validation includes native Mac Word, Excel, and PowerPoint with real configured models; structured document generation, editing, writing, saving, reopening, and Excel recalculation; shared-model switching, conflict handling, and service recovery. The pre-release regression suite passed 284 checks, with 810 additional saved-file assertions. The complex Word and PowerPoint PDFs were reviewed on all 16 pages. See [test scope](docs/TESTING.md). Windows native acceptance, other Office versions, and protected or custom-template documents remain separate validation work.

### 简体中文

- Word 新增章节与原生表格报告；Excel 新增带类型、公式及列格式的数据表；PowerPoint 支持逐页编辑与调整顺序后建页。
- 本机共享版支持同一电脑、同一系统账号配置一次、多模型切换、三应用同步，密钥使用系统安全存储；迁移、并发冲突及服务离线均有明确处理。
- 中英文 README 与网站说明在线安装包和本机共享版的区别。在线 ZIP 仍使用各应用独立配置；共享版需运行本机服务并安装私有清单。
- 已完成真实模型的 Mac 原生复杂文档验收；284 项回归及 810 项保存文件检查通过，16 页复杂文档 PDF 全部逐页复核。Windows 原生验收仍待完成。

## 0.2.0

Provider presets, simplified connection setup, and hosted Mac/Windows sideloading packages.

## 0.1.0

Initial Word, Excel, and PowerPoint task-pane workflows and hosted installation guide.
