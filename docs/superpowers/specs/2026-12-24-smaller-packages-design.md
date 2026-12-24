# Smaller installers

Asked on 2026-12-24, after v0.18.1: "Current release package is very large, can we optimize the size?"

## What takes the space

Measured in the published v0.18.1 ZIPs, compressed.

| MB | Windows x64 | Windows ARM64 | Mac, Apple silicon | Mac, Intel |
| --- | --- | --- | --- | --- |
| Microsoft's WebView2 installer | 295.2 | 284.5 | | |
| Electron, with Chromium | 135.9 | 134.3 | 117.6 | 123.7 |
| Node, for the pane inside Office | | | 39.4 | 40.8 |
| Chromium's texts in other languages | 12.3 | 12.3 | 2.3 | 2.3 |
| Chromium's WebGPU compiler | 10.2 | 9.4 | | |
| TrioBridge itself | 2.6 | 2.5 | 2.8 | 3.0 |
| **Total** | **456** | **443** | **162** | **170** |
| **With this design** | **139** | **137** | **106** | **119** |

- **The WebView2 installer** is only for a PC that lacks WebView2, and it is never run for the person: the pane's message and the README say to find it in the ZIP. Windows 11 comes with WebView2. Microsoft says that "the vast majority of Windows 10 devices" have it, and Microsoft 365 installs it since version 2101. So nearly everyone downloads 295 MB that they never use.
- **The Mac ZIP** holds two runtimes, Electron for the window and Node for the pane's local service, and ZIP compresses programs badly.
- **The interface** is in Chinese and English. Chromium brings its own menus in 55 languages.
- **`dxcompiler.dll`** is for WebGPU, which nothing here uses. Electron itself left it out of some releases for that reason.

## Acceptance

1. Windows packages are under 150 MB and Mac packages under 125 MB. The build fails above that, so the size can't creep back.
2. Installing stays as it is: unzip, close Office, double-click **Install**. The names of the packages and of the commands in them stay.
3. On a PC without WebView2, setup says so, and the pane shows a button that opens Microsoft's download. It also says what to do without internet. The separate window works without it, as before.
4. Nothing is left out that some computer may need to show the window: software graphics stay, and so does DirectX's own shader compiler.
5. The licences of everything in the package stay in it.
6. CI installs the real package on all four systems, and on a Mac now with the real `Install.command`, twice, and then uninstalls it.

## Approaches

- **Leave out what isn't used, and pack the Mac programs with xz (chosen).** Windows loses 70%, the Mac about a third, and the code that runs is the same.
- **Pack the Windows programs harder too.** LZMA would bring 139 MB to 92, but Windows 10 can't unpack it by itself, so setup would have to. An unsigned setup program that unpacks another program is what virus scanners distrust most, and no real PC has been tried yet. Not now.
- **One runtime for the Mac's window and pane.** It would save another 25 MB. The pane would run on a private copy of the app, whose signature changes with every version, so macOS would ask for the Keychain again after each update. Installing also looks for a running "TrioBridge AI" and would find the service. Not worth it.
- **No Electron at all,** with the web view that macOS and Windows already have, as the Windows pane does. About 40 MB each, and a rewrite of the desktop window. A project of its own.

## Design

- `offline/trim-electron.mjs` removes the other languages and `dxcompiler.dll` right after Electron is unpacked, so before anything is signed. It keeps every English and Chinese variant. If a file it expects isn't there any more, the build says so instead of passing. On a Mac it also moves Chromium's and Electron's licenses into the app: they lay beside it, and only the app was packed, so v0.18.1 didn't have them.
- **Mac.** The ZIP holds the commands, a README, and two archives: `Workbench.tar.xz` (the app and the Services entry) and `Embedded-Taskpane.tar.xz` (the pane's package with its own Node). `Install.command` unpacks the first into its working folder in `~/Applications`, then checks and swaps as before. The three pane commands unpack the second into a temporary folder and delete it when they are done. The `tar` of macOS 13, the oldest one supported, unpacks xz. Nothing has to be installed for it.
- **Windows.** The WebView2 installer is gone. `TaskPane.cs` answers a missing runtime with a button to Microsoft's 2 MB web installer, and `Setup.cs` looks for the runtime where Microsoft says to look.
- `offline/verify-install.mjs` holds the size limits. For a hosted Mac it runs `Install.command` and `Uninstall.command`.

## One side effect

Files that `tar` unpacks don't carry the mark that macOS puts on downloads. The app and the Services entry had it, which is why macOS stopped each of them on first use until **Open Anyway** was chosen. Now only what is in the ZIP itself has it, so macOS should ask about the installer and then not again. The README keeps the steps, since a managed Mac may still ask.
