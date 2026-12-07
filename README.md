# TrioBridge AI · 三桥 AI

**English** | [简体中文](README.zh-CN.md)

Use your own models in Word, Excel, and PowerPoint. Open the workbench in a separate desktop window or beside your document in an Office task pane.

Learn how to connect a model, generate content, and confirm changes in each Office app. [Download the illustrated user guide in English (PowerPoint, 45 slides)](https://kobe8bryant24lakers.github.io/triobridge-ai/assets/TrioBridge-AI-User-Guide-en.pptx)

The workbench opens in Simplified Chinese by default. To switch to **English**, select the 文A language button at the right of the top bar, or choose English from the ⋯ menu in the Office task pane and other narrow windows. Do the same to return to **简体中文**. The installed workbench shares this preference across Word, Excel and PowerPoint.

## Download and install

| System and processor | Installer |
| --- | --- |
| Windows · Intel/AMD x64 | [TrioBridge-AI-Windows-x64.zip](https://github.com/kobe8bryant24lakers/triobridge-ai/releases/download/v0.16.0/TrioBridge-AI-Windows-x64.zip) |
| Windows · ARM64 | [TrioBridge-AI-Windows-arm64.zip](https://github.com/kobe8bryant24lakers/triobridge-ai/releases/download/v0.16.0/TrioBridge-AI-Windows-arm64.zip) |
| Mac · Apple silicon | [TrioBridge-AI-Mac-arm64.zip](https://github.com/kobe8bryant24lakers/triobridge-ai/releases/download/v0.16.0/TrioBridge-AI-Mac-arm64.zip) |
| Mac · Intel | [TrioBridge-AI-Mac-x64.zip](https://github.com/kobe8bryant24lakers/triobridge-ai/releases/download/v0.16.0/TrioBridge-AI-Mac-x64.zip) |

**Windows** Save your documents, close all three desktop Office apps, extract the ZIP, then double-click **Install.cmd**. Open Office normally under the same Windows account and choose **打开侧边栏** (task pane) or **打开独立窗口** (separate window) on the **三桥 AI** ribbon.

**Mac** Check your processor in About This Mac, extract the ZIP, and double-click **Install.command**. In Word, Excel, or PowerPoint, choose the application menu → **Services → 打开三桥 AI**. macOS may ask for Automation or Keychain access.

Close the workbench and Office before installing an upgrade. Upgrading or uninstalling the desktop workbench preserves saved model profiles and keys.

The Mac package uses an ad hoc signature. The Windows package has no Authenticode signature. Your system may show an unverified-publisher prompt. Managed machines follow your organization's installation policy.

### Using the task pane

On Windows, open **三桥 AI → 打开侧边栏** in Word, Excel, or PowerPoint to use the workbench beside the current document. Choose **打开独立窗口** to use a separate window at the same time. Both use the same model profiles. The pane loads its files from the installation and works offline with a local model. If WebView2 is missing, close Office and run the Microsoft Edge WebView2 offline installer included at the root of the ZIP.

On Mac, quit Office and run **Enable-Embedded-Taskpane.command** to install the optional local HTTPS service, trust its certificate, and register the task pane. Open the local shared add-in under **My Add-ins**. This pane requires network access to load Office.js. The standalone workbench remains available offline from **Services**. When upgrading the Mac task pane, run **Enable-Embedded-Taskpane.command** from the new ZIP again. To remove both Mac entry points, run **Disable-Embedded-Taskpane.command** before **Uninstall.command**.

## Model settings

In model settings, add a **Local API** or **Custom** profile. Enter your server’s base URL (for example `http://127.0.0.1:8001/v1`) and model ID, then select the **API format** your server supports. With this base URL, OpenAI Chat Completions calls `/v1/chat/completions` and Claude (Anthropic Messages) calls `/v1/messages`. Existing profiles default to OpenAI.

Enter a key if your server requires one. **Connect and save** tests the connection with a real request. Word, Excel and PowerPoint share the saved profiles and the active selection. Keys are stored in macOS Keychain or Windows Credential Manager.

Cloud inference requires a connection to your provider. Local inference uses your existing model API. The installer contains the workbench and Office integration. Model weights are supplied by your inference runtime.

## Working with documents

- **Word** Rewrite, summarize, or translate a selection, or generate a structured report. Reports can draw on source files (Word, Excel, PowerPoint, PDF, text). Agree an outline first if you like, and each section cites the files it used. Preview Markdown results, then insert or replace text with editable Word headings, lists, tables, and emphasis.
- **Excel** Read values and formulas from a contiguous selection. Generate a formula for the selected cell from the table around it, and write that cell or fill the column. Create a new worksheet whose columns fit their content, with a frozen header, a totals row and dropdowns for status columns.
- **PowerPoint** Generate editable PPTX slides, charts, and tables from a local materials folder. Plan the slides first, preview the whole deck as drawn slides, build inside your company template with its colours, fonts, logos and backgrounds, and choose a classic, bold or minimal style. Read existing slides and review changes to text, styling, and positions. Insert generated slides after a selected slide or at the end, including from the Mac standalone workbench. Apply a theme to selected slides or the whole open presentation while preserving text, charts and speaker notes.

To edit a generated slide, choose **Continue editing in a working copy** from **More ways to use this deck** at the bottom of the preview. The editor opens on that slide. Choose a text box, review the original and revised text, apply the changes, then download the working copy. You can also edit a selected slide in the open presentation and continue with the next edit on the updated text.

Set a background for the entire deck or selected pages. Open a PPTX working copy to match another slide, insert or split slides, update a chart and its embedded workbook, or review comments and layout issues. [PowerPoint editing guide (Chinese)](docs/POWERPOINT.md)

The integration targets desktop Office for Windows and Mac. Interactive Windows Office acceptance is manual. [Verification notes](docs/TESTING.md) · [Download and installation guide](https://kobe8bryant24lakers.github.io/triobridge-ai/#install)

## Development and verification

```sh
npm ci
npm ci --prefix offline/tooling
npm run check
npm run build:installer
npm run verify:installer
```

Build on the target OS and architecture. Installers are written to `dist-install/`. GitHub Pages publishes the bilingual guide and download links.

## License

[MIT License](LICENSE).
