# Shared shell and core flow (piece 1 of the UI/UX/feature pass)

Date: 2026-12-02 · Status: approved by the user ("Go ahead") · Size: small change, short design

## Intent

The add-in ships to Word, Excel and PowerPoint and is used mostly in a narrow Office task pane
(about 320–420px) and in a separate desktop window. Every task goes through the same shell:
header and navigation, model strip, input, Generate, result, write. Today that shell spends a lot
of space on chrome, buries the write step and repeats demo status. The pane also shows controls that
can never be used inside Office. This piece makes the shared flow shorter and clearer for all
three apps. Later pieces (PowerPoint deck creation, slide design, Word/Excel features) build on it.

The user asked for UI, UX and functional optimization of all three plugins. They approved this order
and these acceptance criteria. They handed the "how" to the implementer.

## Goals (acceptance criteria)

| # | Criterion | Verified by |
|---|---|---|
| 1 | Inside Office (task pane and separate window), the host switcher buttons for the other two apps are not rendered. The current app appears as a non-interactive label (desktop sidebar) and in the page heading. | Vitest (App with an Office bridge) · real-Office check |
| 2 | At 320–360px in an Office pane, header + navigation take ≤ 64px before content (216px today). Navigation stays on one row in Chinese and English. The browser demo keeps one extra row for switching apps (≤ 160px). | Playwright e2e (Office-pane fixture + demo) · real-Office check |
| 3 | In Word and Excel, the write buttons sit directly under the result and its copy/edit/download row, above the follow-up editing panel. | Vitest DOM order · e2e |
| 4 | Demo mode is stated once per workbench screen, by the demo note. The browser-demo badge, the topbar "交互演示" label, the "生成演示预览" label and the demo privacy note go away. The result's provenance line ("固定演示样例 · 未调用 AI") stays, as PRODUCT.md requires. | Vitest · e2e |
| 5 | A greyed-out Generate button says what's missing next to it, linked with `aria-describedby`. The reasons, in priority order: cell edit in progress, no model, shared service not ready, missing source, missing required instruction, text too long. The PowerPoint deck Generate button explains a missing brief. | Vitest |
| 6 | The chat input stays pinned to the bottom of the view while the conversation scrolls, and the newest exchange scrolls into view above it. | e2e (layout) |
| 7 | Keyboard focus never drops to `<body>` while generating. Main Generate moves focus to Stop. A follow-up moves focus to the busy result region. Success focuses the result (as today). Failure or Stop returns focus to Generate. Sending a chat message keeps focus in the chat input. | Vitest · e2e |
| 8 | Switching pages opens a page you haven't visited at the top. Returning to a page you have visited restores its scroll position. Switching apps in the demo resets the workbench to the top. | e2e |
| 9 | The language switch is one tap away on every screen. It is a toggle with the 文A icon that names the target language (English / 中文), so it is recognizable without reading the current UI language. | Vitest · e2e |
| 10 | Notices (copied, errors, written) stay visible at the bottom of the viewport instead of rendering below the whole workbench. | e2e |
| 11 | Unchanged: confirm-before-write dialog, 旧预览 labeling, draft preservation on input changes, every string with both `t(zh, en)` halves, and no feature removed. | Existing suites |

## Non-goals

- No new visual identity: DESIGN.md tokens (colors, type, radii) stay.
- No PowerPoint deck-flow restructuring (piece 2), slide design (piece 3), or Word/Excel feature changes (piece 4).
- No refresh of the illustrated user guides or Pages screenshots. The PR lists which assets go stale.

## Anti-goals

- Removing information users need to trust a write: target labels, the confirmation dialog, and provenance.
- Hiding the language switch or making it unrecognizable to a non-Chinese reader.
- Breaking the 360px "no horizontal overflow" guarantees that existing e2e tests enforce.

## Constraints

- The user has 10 uncommitted files on `main`, including `PresentationWorkspace.tsx`, `core/types.ts` and `model-client.ts`. This work happens on branch `worktree-ui-shell-flow` and must not touch those files.
- Tests query nav buttons by their Chinese accessible names (`工作台`, `对话模式`, `模型设置`, `使用指南`), so those names stay.
- The build target includes Safari 15, so the CSS avoids `:has()`.
- Office-host behavior cannot be proven in a browser. Items 1 and 2 also need real-Office acceptance on Windows (WebView2) and Mac.

## Approaches considered

1. **Keep the visual language and restructure layout and flow (chosen).** It fixes every measured problem and keeps risk low. Guides stay mostly recognizable.
2. **Full visual redesign.** Rejected. These problems don't need it, the user never approved a new look, and every guide screenshot would go stale.
3. **CSS-only tweaks.** Rejected. CSS can't remove the disabled host buttons from the accessibility tree. It also can't reorder the write actions without breaking reading order, or explain disabled buttons.

## Design (implementer's calls)

### Shell and header (`App.tsx`, `styles.css`)
- When `officeBridge` is present (`.office-shell`), the app picker is replaced by an `.app-current` label: icon, a visually hidden "当前应用：", and the host name.
- Nav items show short labels: 工作台 / 对话 / 设置 / 指南, or Workbench / Chat / Settings / Guide in English. Each keeps its full accessible name through `aria-label`: 对话模式 / 模型设置 / 使用指南, and Chat / Model Settings / User Guide in English. Every visible label is contained in its accessible name (WCAG 2.5.3). The English "Conversation" mode is renamed "Chat" everywhere it is a title.
- The language `<select>` becomes a toggle button. It shows the 文A icon and the target language name, and its accessible name is bilingual: "切换界面语言（Switch interface language）：English" in Chinese, "Switch interface language: 中文" in English.
- Below 600px in Office mode, the brand is hidden, since the Office title bar already shows "TrioBridge AI · 三桥 AI". The sidebar lays out as a single row: nav first, then the language toggle. In the demo, the brand row and language stay, then the app picker row, then the nav row. In every mode, labels are text-only below 600px and the nav never wraps (it scrolls sideways as a last resort).
- The topbar environment label shows only outside the demo.

### Workbench (`Workbench.tsx`)
- The demo note text becomes "演示模式：使用示例内容和固定结果，不调用模型，也不修改 Office 文件。" The badge appears in Office mode only. Generate always reads 生成预览 / Generate Preview. The privacy note is hidden for the demo model.
- Result order: content and warnings → tools row → write actions and help → `EditingConversation`.
- `generateBlocker` is computed as in goal 5 and rendered under the Generate row as `#generate-blocker`. The no-model case adds an "添加模型 / Add a model" text button that opens Settings.
- Focus refs: `generateButton` and `stopButton`. Focus moves through `requestAnimationFrame` after the state change. On a follow-up, focus moves to `outputRef`.
- `.global-notice` becomes `position: sticky; bottom: 12px` with a shadow. The DOM order stays.

### PowerPoint deck Generate (`DeckGenerator.tsx`)
- `#deck-generate-blocker` reads "先填写演示要求。" when the brief is empty. The invalid count already shows its own warning.

### Chat (`Conversation.tsx`, `styles.css`)
- The transcript no longer has its own scroll box: `max-height` and `overflow` are removed, along with `tabIndex`, since the page scrolls. The composer is `position: sticky; bottom: 0` on a surface background with a top border.
- After exchanges change, the newest exchange scrolls into view above the composer. The code measures `getBoundingClientRect()` and does nothing when there is no layout (jsdom).
- Send focuses the textarea, which stays enabled during generation.

### Page scroll memory (`App.tsx`)
- `navigate(next)` saves the current scroll offset per page, then sets the page. A layout effect restores the saved offset for the new page, or 0. A demo host switch clears the saved workbench offset.

## Testing

- Vitest (written first): Office-mode App has no other-host buttons and shows the current app label. Nav accessible names are unchanged. The language toggle switches language. Write actions precede the follow-up panel. No demo badge or label, and Generate is named 生成预览. The generate blocker text and its description are correct per case. Focus goes to Stop while generating and to Generate after Stop. Chat send keeps focus in the textarea.
- Playwright e2e: a new Office-pane fixture page (`tests/e2e/fixtures/office-pane.html`) renders `App` with an Office-mode bridge so real CSS can be measured. It checks header height at 320/360/420 in both languages, a one-row nav and no horizontal overflow. Demo header ≤ 160px. Pinned chat composer. Sticky notice. Page scroll memory.
- Existing suites are updated for the renamed demo Generate button and the language toggle. The full `npm test`, `tsc -b`, `npm run build` and `npm run test:e2e` must pass.

## Left to later pieces

- PowerPoint flows keep their own focus handling and long tool column (piece 2).
- Stale docs: `docs/assets/TrioBridge-AI-User-Guide-*.pptx`, `docs/assets/office-*.webp`, `docs/assets/workbench.png`.
