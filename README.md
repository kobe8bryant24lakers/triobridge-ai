# TrioBridge AI · 三桥 AI

**English** | [简体中文](README.zh-CN.md)

Use your own models in Word, Excel, and PowerPoint. Open the workbench in a separate desktop window or beside your document in an Office task pane.

Learn how to connect a model, ask in the request box, and write the result into Word, Excel, and PowerPoint. [Download the illustrated user guide in English (PowerPoint, 36 slides)](https://kobe8bryant24lakers.github.io/triobridge-ai/assets/TrioBridge-AI-User-Guide-en.pptx)

The workbench opens in Simplified Chinese by default. To switch to **English**, select the 文A language button at the right of the top bar, or choose English from the ⋯ menu in the Office task pane and other narrow windows. Do the same to return to **简体中文**. The installed workbench shares this preference across Word, Excel and PowerPoint.

## Download and install

| System and processor | Installer |
| --- | --- |
| Windows · Intel/AMD x64 | [TrioBridge-AI-Windows-x64.zip](https://github.com/kobe8bryant24lakers/triobridge-ai/releases/download/v0.23.0/TrioBridge-AI-Windows-x64.zip) |
| Windows · ARM64 | [TrioBridge-AI-Windows-arm64.zip](https://github.com/kobe8bryant24lakers/triobridge-ai/releases/download/v0.23.0/TrioBridge-AI-Windows-arm64.zip) |
| Mac · Apple silicon | [TrioBridge-AI-Mac-arm64.zip](https://github.com/kobe8bryant24lakers/triobridge-ai/releases/download/v0.23.0/TrioBridge-AI-Mac-arm64.zip) |
| Mac · Intel | [TrioBridge-AI-Mac-x64.zip](https://github.com/kobe8bryant24lakers/triobridge-ai/releases/download/v0.23.0/TrioBridge-AI-Mac-x64.zip) |

**Windows** Save your documents, close all three desktop Office apps, extract the ZIP, then double-click **Install.cmd**. Open Office normally under the same Windows account and choose **打开侧边栏** (task pane) or **打开独立窗口** (separate window) on the **三桥 AI** ribbon.

**Mac** Check your processor in About This Mac, extract the ZIP, and double-click **Install.command**. In Word, Excel, or PowerPoint, choose the application menu → **Services → 打开三桥 AI**. macOS may ask for access to the Office app, and whether **node** may use your saved keys. Node is the part of TrioBridge AI that talks to your model: choose **Always Allow**, and later updates shouldn’t ask again. The Mac needs macOS 13.5 or later.

The Mac package isn't notarized by Apple, so on first use macOS may stop the Services entry, and then the workbench. Each time, open **System Settings → Privacy & Security**, choose **Open Anyway**, and try the menu again. You can also open TrioBridge AI from the Applications folder in your home folder and pick the Office app you are using.

The Mac package uses an ad hoc signature. The Windows package has no Authenticode signature. Your system may show an unverified-publisher prompt. Managed machines follow your organization's installation policy.

### Using the task pane

On Windows, open **三桥 AI → 打开侧边栏** in Word, Excel, or PowerPoint to use the workbench beside the current document. Choose **打开独立窗口** to use a separate window at the same time. Both use the same model profiles. Both load their files from the installation and work offline with a local model. They need Microsoft Edge WebView2, which Windows 11 and nearly every Windows 10 PC already have. If yours doesn’t, they say so and have a button to Microsoft’s download. For a PC without internet, get the Evergreen Standalone Installer from [Microsoft](https://developer.microsoft.com/microsoft-edge/webview2) on another computer.

On Mac, quit Office and run **Enable-Embedded-Taskpane.command** to install the optional local HTTPS service, trust its certificate, and register the task pane. Select the local shared add-in under **My Add-ins**. When the **Open TrioBridge AI** button appears on the **Home** tab, use it to reopen a closed pane. This pane requires network access to load Office.js. The standalone workbench remains available offline from **Services**.

### Updating

When a newer version is out, the workbench and the pane say so. **Update** downloads it from GitHub, checks that it was signed for this project, and installs it. The conversation about a saved file is there again afterwards, and so are your models, keys, themes and templates.

- **Mac** The window opens again by itself. A pane inside Office loads again while Office stays open. Updating one updates the other as well, except a separate window that is open: it offers the update itself. macOS doesn't ask for **Open Anyway** again, but may ask once more whether TrioBridge AI may control the Office app.
- **Windows** Once the update is ready, save your documents and close Word, Excel, PowerPoint and TrioBridge AI. It then installs by itself and says when it is done.

TrioBridge AI looks for a newer version once a day. It reads one small file from GitHub and sends nothing about you or your documents. In **Model settings → About** you can turn that off or look right away.

v0.20.0 and earlier can't do this. To upgrade them, or to upgrade by hand, close the workbench and Office and install from the new ZIP. For the Mac pane, also run **Enable-Embedded-Taskpane.command** again.

**Uninstall** in the package removes the workbench and keeps your models, keys and conversations. To delete the conversations as well, do that under **Conversation history** first. To remove both Mac entry points, run **Disable-Embedded-Taskpane.command** before **Uninstall.command**.

## Model settings

In **Model settings**, choose whose model you use: DeepSeek, Qwen, OpenAI, Claude, OpenRouter, a **Local model** or **Another service**. For a service in the list, paste its key; the address and a recommended model are filled in, and the page says where to create a key. **Connect and start** tests the connection with a short message, saves the model and takes you to the box.

For a model on your computer, start its program first. Ollama and LM Studio fill in their usual address. For another server, enter its base URL (for example `http://127.0.0.1:8001/v1`) and model ID, and leave the key empty if it needs none. **Advanced** holds the **API format**: with this base URL, OpenAI (Chat Completions) calls `/v1/chat/completions` and Claude (Anthropic Messages) calls `/v1/messages`. It also has the request timeout and, when a service recommends a newer model than the one you saved, a button to use it.

Word, Excel and PowerPoint share the saved models and the active one. Keys are stored in macOS Keychain or Windows Credential Manager.

Cloud inference requires a connection to your provider. Local inference uses your existing model API. The installer contains the workbench and Office integration. Model weights are supplied by your inference runtime.

## Working with documents

Each app has one request box, pinned below the conversation. Start from a suggestion or type what you need: an assistant works on the whole document, workbook or deck, and nothing has to be chosen or selected first.

- **Nothing is read until you send.** **Send** reads the whole document in Word, the whole workbook in Excel and the whole deck in PowerPoint. Your message shows what it read. The answer appears under it.
- **Just keep going:** “shorter”, “as a table”, “only for March”, “undo that”.
- **Go on later:** a file that you open again within a week shows its last conversation, and the assistant knows what was said and changed. **Conversation history**, in the ⋯ menu or the top bar, has the others, to be searched, opened and deleted. Changes from before can’t be undone there any more.
- **Save what you ask often:** the star under a request puts it among the starters and into **+**. With “…” in it, it waits in the box for you to fill in.
- **When something goes wrong,** the card says why and has the way out: **Update the key** opens a refused key in Model settings, and **Try again** sends the same request.
- **Ask as well:** a question about the file, or about how to use this add-in, is answered from what is there, and changes nothing.

The assistant remembers what was said and changed, and decides by itself how to do what you ask:

- **Ask first** lists the changes for you to pick and apply, with a click or a plain “yes”. **Auto-edit** makes them at once and goes on by itself, step by step, until the request is done. The choice beside **+** stays until you change it.
- **Undo** under an answer, or saying “undo that”, takes back everything that request did, and leaves alone what you have changed since.
- The **thought process** shows as it works: what it read, how it decided and why, what it reconsidered, and what a look at the result found. Afterwards it folds into one line that you can open.
- A question is only answered, in Auto-edit too.

**Conversations are kept only on this computer,** in a folder that your account alone can open. When you go on with one, its latest requests and answers go to your model with the new one; nothing else is sent. They quote your files; files, attachments and pictures aren’t kept. Those you haven’t used for 90 days go by themselves. **Conversation history** has the switch to keep none, and **Delete all conversations…**.

In each app:

- **Word** Say what the document needs, such as “proofread this”, “add a summary at the top”, “make the termination clause clearer”, “put the milestones into a table” or “what are the risks for the tenant?”, and keep going: “shorter”, “also in the appendix”. The assistant answers, corrects mistakes, rewrites, adds, moves and takes out text, sets headings, lists, tables and looks, and writes and answers comments.
  - **Changes are tracked changes,** word by word: what isn’t touched keeps its formatting, links and footnotes. **Accept changes** under an answer takes over those of one request. **Track changes** in **+** turns this off.
  - **Slips are found on your computer in every paragraph,** whatever the model overlooks: words that come twice, stray spaces, wrong punctuation, headings that are only bold, numbers out of order, one term in several spellings.
  - After a change it looks at the result: figures that got lost, a term that is still there in its old form, headings out of order. It puts right what it can and names the rest.
  - **Undo** leaves alone what you have changed since. Long documents are worked through in parts. With text selected, only that changes, unless you ask for more.
  - Each request sends the text of the document and its comments to your model. Headers, footers, footnotes and pictures aren’t sent. **Selected text only** in **+** sends just that.
  - One tool in **+** has a card of its own: **Report…** writes from reference files (Word, Excel, PowerPoint, PDF, text) and cites the files each section used. **Outline first** lets you agree the sections before it is written.
  - It can’t set headers, footers, page numbers, footnotes or a table of contents, and says where Word has them. The separate window on a Mac can write and delete comments, but can’t answer or close them. The pane on a Mac needs Microsoft 365 or Office 2024 for this; older versions keep single actions for a selection.
- **Excel** Say what the workbook needs, such as “clean up this sheet”, “add a margin column and a chart”, “sum this up by department on a new sheet” or “why is there an error in B145?”, and keep going: “as a line chart”, “only for 2026”. Nothing has to be selected first. The assistant answers, writes values and formulas, adds columns and rows, brings over values from another sheet, cleans up, sorts, sums up one sheet or several, formats, colors cells by rules, and makes charts, tables, dropdowns and new sheets.
  - **Figures are worked out on your computer from all rows,** not in the model’s head: sums in an answer, what a cleanup changes, and what a formula will give. New columns and summaries are formulas that go on working. Cells that an answer names can be clicked.
  - Each change shows the old and new values of its first cells before you apply it. Afterwards the assistant looks at the result: new errors, formulas that lost their cells, texts where numbers should be. It puts right what it can and names the rest.
  - **Undo** brings back values, formulas, looks, rows, columns and the order of rows. A deleted sheet can’t be brought back, so deleting one always asks.
  - Each request sends the contents of the workbook to your model: small tables whole, of large ones the header, the first and last rows, and what all rows have in common. **Selected cells only** in **+** sends just those.
  - Two tools in **+** are for one purpose each: **Formula…** for the selected cell, with a card that can fill the column, and **Create a table…**, which you can edit before it becomes a new sheet.
  - It can’t make pivot tables or macros, protect sheets, or print. The pane on a Mac needs Excel 2021 or Microsoft 365 for this; older versions keep single actions for a selection.
- **PowerPoint** Say what the deck needs, such as “slide 3 is too full”, “turn all titles into conclusions”, “add next steps after slide 5” or “where is the story weak?”, and keep going: it remembers what was said and changed. Nothing has to be chosen first. The assistant looks at the deck and what you selected, and decides: it answers, changes texts, colors and places, makes slides again with cards, charts, dashboards, steps or comparisons in the deck’s own look, adds, copies, moves or deletes slides, or makes a whole deck.
  - New slides are drawn before you apply them. **Undo** brings back deleted and remade slides, too.
  - After a change it looks at the result: texts that don’t fit, objects that overlap, figures that got lost, figures and statements that come from nowhere. It puts right what it can and names the rest.
  - With objects selected on a slide, only those change, unless you ask for more.
  - Each request sends the text and layout of the whole deck to your model; a very long deck goes in short, except the slides it is about. Pictures, notes and comments aren’t sent. To send only the slides you select, use **Change selected slides** from **+**.
  - Four tools in **+** are for one purpose each: **Make a deck** with its plan, inside your company template if you like, **Change selected slides**, **Redesign selected slides**, which keeps the original, and **Chart**.

In PowerPoint, **More tools…** under **+** holds Slide tools, the Working copy, and the Chart builder. Find and replace across slides, set the background of the whole deck or selected slides, apply a theme to the open presentation, match another slide, insert or split slides, update a chart and its embedded workbook, or review comments and layout issues. [PowerPoint guide (Chinese)](docs/POWERPOINT.md)

The integration targets desktop Office for Windows and Mac. Interactive Windows Office acceptance is manual. [Verification notes](docs/TESTING.md) · [Download and installation guide](https://kobe8bryant24lakers.github.io/triobridge-ai/#install)

## Development and verification

```sh
npm ci
npm run check
npm run build:installer
npm run verify:installer
```

Build on the target OS and architecture. Installers are written to `dist-install/`. GitHub Pages publishes the bilingual guide and download links.

## License

[MIT License](LICENSE).
