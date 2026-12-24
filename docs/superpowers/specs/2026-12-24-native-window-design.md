# The desktop window without Electron

Asked on 2026-12-24, after v0.18.2: "Current release package is very large, can we optimize the size?", and then "go" to replacing the built-in browser engine.

## Where the size is now

| MB | Windows x64 | Windows ARM64 | Mac, Apple silicon | Mac, Intel |
| --- | --- | --- | --- | --- |
| v0.18.1 | 456 | 443 | 162 | 170 |
| v0.18.2 | 139 | 137 | 108 | 119 |
| This design, measured in CI | 38 | 34 | 26 | 28 |

Nearly all that is left is Electron, a whole Chromium. macOS and Windows have a web view of their own, and TrioBridge's pane inside Office already uses it on both.

What the window does behind the page is plain Node code: models, keys, files, and driving Office. The Windows pane already runs that code in a separate process and talks to it over its standard input and output. So only the window itself has to be replaced.

## Acceptance

1. Packages are under 45 MB on Windows and 35 MB on a Mac, and the build fails above that.
2. Installing, the Services entry, the ribbon, and the names of the packages and commands stay as they are.
3. Models, keys, saved deck themes, layout recipes and the remembered template's colours survive the update.
4. The window does all it did: one window per Office app, a second start hands over to the first, downloads and file pickers, copy, light and dark, both languages.
5. The page still can't reach the network, open another page, or call anything but the bridge.
6. CI drives the packaged window on all four systems, as it did with Electron.

## What changes for people

- **On Windows the separate window needs WebView2 too.** Windows 11 has it, and so does nearly every Windows 10 PC. Without it, the window shows the button to Microsoft's download that the pane shows. Until now it worked without.
- **On a Mac the oldest version is macOS 13.5** instead of 13.0, as for the pane: Node asks for it.
- macOS asks once more for the keys and for controlling Office, since the program that asks is a new one. The keys are then read by Node under its maker's signature, which stays the same, so later updates shouldn't ask again.
- A company template has to be picked once more for its logos. Its colours and fonts are kept.

## Approaches

- **A thin window of each system, with the existing Node code behind it (chosen).** Swift with WKWebView, C# with WebView2. The JavaScript stays one codebase, and it is the code that the pane has used for months.
- **No Node either,** with models and keys written again in Swift and in C#. It would come to about 5 MB each, for two more copies of the code where a mistake costs keys or money. Not worth it.
- **Tauri.** Small too, but it brings Rust and its own way of packaging, for a window of a few hundred lines.

## Design

- **The worker.** `window-worker.mjs` is `pane-worker.mjs` for a window outside Office: the same lines of JSON, but it reaches Office through the helper, not through its host. It also answers `start` with the interface language and what the old window had saved.
- **Saved work.** `former-storage.mjs` reads the four keys from Electron's Local Storage, a LevelDB, without changing it. The page's first script puts back what the new window doesn't have. The old files stay, so going back to an older version loses nothing.
- **Mac.** `offline/mac/window`: an AppKit app that serves the page at `triobridge://app/` and passes its calls to the worker. Node lies in `Contents/Helpers` with its maker's signature. The pane's package holds the same file, and as a hard link in one shared archive, `TrioBridge.tar.xz`, it takes no space twice.
- **Windows.** What `TaskPane.cs` does around the web view moves into `WebPage.cs`, which the pane and the new `Window.cs` share. The program keeps its name, `Workbench\TrioBridge AI.exe`, so the ribbon and setup stay. The pane's worker runs on the package's `node.exe`.
- **The icon.** Both programs get TrioBridge's icon; they had Electron's. `offline/icons/make.mjs` draws both files from `public/icon.svg`.
- **Checks.** One script of steps runs inside the page. On Windows, Playwright runs it through WebView2's debugging port. WKWebView has no such port, so on a Mac a second program, built from the same sources and not shipped, opens the packaged files and runs the steps. The shipped one is started for real, twice, and its windows are counted.

## Found on the way

- **Curly quotes.** macOS turns `="x"` into `=“x”` in a web view as people type, which breaks a formula. The window switches that off, and the check types one.
- **Two saves close together.** A save that met another one's lock was refused at once, with the message that another app had changed the settings. On Windows a save takes about a second, so switching the language and then saving a model was enough. A save now waits up to five seconds for its turn (`scripts/shared-model-store.mjs`, for the pane too).
- **Small screens.** Electron fitted its window to the screen by itself. The two new programs do it too, since the request box is at the bottom.
