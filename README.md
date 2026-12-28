# TrioBridge AI · 三桥 AI

**English** | [简体中文](README.zh-CN.md)

Use your own models in Word, Excel, and PowerPoint. Open the workbench in a separate desktop window or beside your document in an Office task pane.

Learn how to connect a model, ask in the request box, and write the result into Word, Excel, and PowerPoint. [Download the illustrated user guide in English (PowerPoint, 36 slides)](https://kobe8bryant24lakers.github.io/triobridge-ai/assets/TrioBridge-AI-User-Guide-en.pptx)

The workbench opens in Simplified Chinese by default. To switch to **English**, select the 文A language button at the right of the top bar, or choose English from the ⋯ menu in the Office task pane and other narrow windows. Do the same to return to **简体中文**. The installed workbench shares this preference across Word, Excel and PowerPoint.

## Download and install

| System and processor | Installer |
| --- | --- |
| Windows · Intel/AMD x64 | [TrioBridge-AI-Windows-x64.zip](https://github.com/kobe8bryant24lakers/triobridge-ai/releases/download/v0.20.0/TrioBridge-AI-Windows-x64.zip) |
| Windows · ARM64 | [TrioBridge-AI-Windows-arm64.zip](https://github.com/kobe8bryant24lakers/triobridge-ai/releases/download/v0.20.0/TrioBridge-AI-Windows-arm64.zip) |
| Mac · Apple silicon | [TrioBridge-AI-Mac-arm64.zip](https://github.com/kobe8bryant24lakers/triobridge-ai/releases/download/v0.20.0/TrioBridge-AI-Mac-arm64.zip) |
| Mac · Intel | [TrioBridge-AI-Mac-x64.zip](https://github.com/kobe8bryant24lakers/triobridge-ai/releases/download/v0.20.0/TrioBridge-AI-Mac-x64.zip) |

**Windows** Save your documents, close all three desktop Office apps, extract the ZIP, then double-click **Install.cmd**. Open Office normally under the same Windows account and choose **打开侧边栏** (task pane) or **打开独立窗口** (separate window) on the **三桥 AI** ribbon.

**Mac** Check your processor in About This Mac, extract the ZIP, and double-click **Install.command**. In Word, Excel, or PowerPoint, choose the application menu → **Services → 打开三桥 AI**. macOS may ask for access to the Office app, and whether **node** may use your saved keys. Node is the part of TrioBridge AI that talks to your model: choose **Always Allow**, and later updates shouldn’t ask again. The Mac needs macOS 13.5 or later.

The Mac package isn't notarized by Apple, so on first use macOS may stop the Services entry, and then the workbench. Each time, open **System Settings → Privacy & Security**, choose **Open Anyway**, and try the menu again. You can also open TrioBridge AI from the Applications folder in your home folder and pick the Office app you are using.

The Mac package uses an ad hoc signature. The Windows package has no Authenticode signature. Your system may show an unverified-publisher prompt. Managed machines follow your organization's installation policy.

### Using the task pane

On Windows, open **三桥 AI → 打开侧边栏** in Word, Excel, or PowerPoint to use the workbench beside the current document. Choose **打开独立窗口** to use a separate window at the same time. Both use the same model profiles. Both load their files from the installation and work offline with a local model. They need Microsoft Edge WebView2, which Windows 11 and nearly every Windows 10 PC already have. If yours doesn’t, they say so and have a button to Microsoft’s download. For a PC without internet, get the Evergreen Standalone Installer from [Microsoft](https://developer.microsoft.com/microsoft-edge/webview2) on another computer.

On Mac, quit Office and run **Enable-Embedded-Taskpane.command** to install the optional local HTTPS service, trust its certificate, and register the task pane. Select the local shared add-in under **My Add-ins**. When the **Open TrioBridge AI** button appears on the **Home** tab, use it to reopen a closed pane. This pane requires network access to load Office.js. The standalone workbench remains available offline from **Services**.

### Updating

When a newer version is out, the workbench and the pane say so. **Update** downloads it from GitHub, checks that it was signed for this project, and installs it. The conversation in that window isn't kept. Saved models, keys, themes and templates are.

- **Mac** The window opens again by itself. A pane inside Office loads again while Office stays open. Updating one updates the other as well, except a separate window that is open: it offers the update itself. macOS doesn't ask for **Open Anyway** again, but may ask once more whether TrioBridge AI may control the Office app.
- **Windows** Once the update is ready, save your documents and close Word, Excel, PowerPoint and TrioBridge AI. It then installs by itself and says when it is done.

TrioBridge AI looks for a newer version once a day. It reads one small file from GitHub and sends nothing about you or your documents. In **Model settings → About** you can turn that off or look right away.

v0.20.0 and earlier can't do this. To upgrade them, or to upgrade by hand, close the workbench and Office and install from the new ZIP. For the Mac pane, also run **Enable-Embedded-Taskpane.command** again.

**Uninstall** in the package removes the workbench and keeps your models and keys. To remove both Mac entry points, run **Disable-Embedded-Taskpane.command** before **Uninstall.command**.

## Model settings

In **Model settings**, choose whose model you use: DeepSeek, Qwen, OpenAI, Claude, OpenRouter, a **Local model** or **Another service**. For a service in the list, paste its key; the address and a recommended model are filled in, and the page says where to create a key. **Connect and start** tests the connection with a short message, saves the model and takes you to the box.

For a model on your computer, start its program first. Ollama and LM Studio fill in their usual address. For another server, enter its base URL (for example `http://127.0.0.1:8001/v1`) and model ID, and leave the key empty if it needs none. **Advanced** holds the **API format**: with this base URL, OpenAI (Chat Completions) calls `/v1/chat/completions` and Claude (Anthropic Messages) calls `/v1/messages`. It also has the request timeout and, when a service recommends a newer model than the one you saved, a button to use it.

Word, Excel and PowerPoint share the saved models and the active one. Keys are stored in macOS Keychain or Windows Credential Manager.

Cloud inference requires a connection to your provider. Local inference uses your existing model API. The installer contains the workbench and Office integration. Model weights are supplied by your inference runtime.

## Working with documents

Each app has one request box, pinned below the conversation. Start from a suggestion or type what you need. In Word and Excel, **Auto** picks the action from your words and your selection, and the action button next to **+** pins one. In PowerPoint an assistant works on the whole deck.

- **Nothing is read until you send.** **Send** reads the selection, or text you paste from **+**, and in PowerPoint the whole deck. Your message shows what it read. The result appears under it.
- **The card’s button writes at once,** the card says what it wrote, and Office Undo reverses it. A formula over a filled cell and **Fill down…** ask first.
- **Refine a result** by typing in the box, or with the chips under the card, such as **Shorter** or **More formal**.
- **When something goes wrong,** the card says why and has the way out: **Update the key** opens a refused key in Model settings, and **Try again** sends the same request.
- **Ask and follow up.** In Word and Excel, with something selected, the answer comes from it. With nothing selected, the box answers directly, including how to use this add-in. **Chat** never reads the document. Typing after an answer follows up, and sends up to seven earlier questions and answers with it.

In each app:

- **Word** Rewrite, summarize, or translate a selection, draft from an idea, or write a report. A rewrite shows tracked changes, and a check on this device lists any numbers it lost or added. **Replace selection** and **Insert at cursor** write editable Word headings, lists, tables, and emphasis. Reports take reference files (Word, Excel, PowerPoint, PDF, text) from **+** and cite the files each section used; with **Report** chosen, **Outline first** lets you agree the sections before it is written.
- **Excel** Send reads the values and formulas of a contiguous selection. Ask for a formula for the selected cell, built from the table around it, or explain a formula, analyze data, or describe a table to create. A formula card names the cell it writes to, and can fill the column. **Create sheet** adds a worksheet whose columns fit their content, with a frozen header, a totals row, and dropdowns for status columns.
- **PowerPoint** Say what the deck needs, such as “slide 3 is too full”, “turn all titles into conclusions”, “add next steps after slide 5” or “where is the story weak?”, and keep going: it remembers what was said and changed. Nothing has to be chosen first. The assistant looks at the deck and what you selected, and decides: it answers, changes texts, colors and places, makes slides again with cards, charts, dashboards, steps or comparisons in the deck’s own look, adds, copies, moves or deletes slides, or makes a whole deck.
  - **Ask first** lists the changes, with new slides drawn, for you to pick and apply, with a click or a plain “yes”. **Auto-edit** makes them at once and goes on by itself, step by step, until the request is done. The choice beside **+** stays until you change it.
  - **Undo** under an answer, or saying “undo that”, takes back everything that request did, deleted and remade slides included, and leaves alone what you have changed since.
  - The **thought process** shows as it works: what it read, how it decided and why, what it reconsidered, and what a look at the result found. Afterwards it folds into one line that you can open.
  - After a change it looks at the result: texts that don’t fit, objects that overlap, figures that got lost, figures and statements that come from nowhere. It puts right what it can and names the rest. A question is only answered, in Auto-edit too.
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
