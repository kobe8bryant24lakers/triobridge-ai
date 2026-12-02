# Shared Shell and Core Flow Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Make the shared Word/Excel/PowerPoint shell shorter and clearer in Office panes. The pane gets a compact header and a host label in place of dead buttons. Write actions move under the result. Demo status is stated once. Disabled Generate buttons explain themselves. Focus stays put, the chat input stays pinned, and notices stay visible.

**Architecture:** Markup changes in `App.tsx`, `Workbench.tsx`, `Conversation.tsx` and `DeckGenerator.tsx`. Responsive CSS lives in `src/styles.css`, keyed on the existing `.office-shell` class. A Vite-served e2e fixture page renders `App` with an Office-mode bridge so Playwright can measure the real Office-pane CSS.

**Tech Stack:** React 19, TypeScript 7, Vite 8, Vitest 4 + Testing Library (jsdom), Playwright 1.65 (chromium + webkit), lucide-react icons.

**Spec:** `docs/superpowers/specs/2026-12-02-shared-shell-flow-design.md`

## Global Constraints

- Never touch the files the user has uncommitted on `main`: `docs/POWERPOINT.md`, `scripts/model-protocol.*`, `scripts/shared-model-store.mjs`, `src/components/PresentationWorkspace.tsx`, `src/core/model-client.ts`, `src/core/types.ts`, `tests/model-protocol-local.test.mjs`, `tests/presentation-conversation.test.tsx`, `tests/shared-model-store.test.mjs`.
- Every new or changed UI string uses `t(zh, en)` with both halves.
- Keep nav accessible names `工作台`, `对话模式`, `模型设置`, `使用指南` (Chinese UI), which tests rely on.
- Keep DESIGN.md tokens; reuse root CSS custom properties. No `:has()` (Safari 15 target).
- Confirm-before-write dialog, 旧预览 labeling and the demo result provenance line ("固定演示样例 · 未调用 AI") are unchanged.
- Breakpoint for the narrow layout stays `max-width: 600px`.

## Review Focus

- A pane narrower than 320px, or larger system text: the nav must stay on one row. It scrolls sideways inside its own box, and the page never overflows horizontally. Pinned in Task 2 (300px e2e case).
- Whitespace-only source or instructions: Generate stays disabled and the blocker still names the missing input. Pinned in Task 4.
- A chat answer taller than the viewport: after it arrives, its first line is visible, not scrolled past. Pinned in Task 6.
- Saving the shared language preference fails: the window still switches language, the existing notice shows and the toggle stays usable. Pinned in Task 1.
- Stop pressed mid-generation: focus returns to Generate and the previous result stays. Pinned in Task 5.

---

### Task 1: Shell markup — host label, short nav labels, language toggle

**Files:**
- Modify: `src/App.tsx`
- Modify: `src/components/Conversation.tsx` (English page title "Conversation" → "Chat" only)
- Create: `tests/shell.test.tsx`
- Modify: `tests/e2e/workspace-language.spec.ts` (combobox → toggle)

**Interfaces:**
- Produces: `.app-current` element (Office mode only). `.language-toggle` button. A nav button per page, with visible short text and `aria-label` set to the full name. `type Page = 'work' | 'conversation' | 'settings' | 'help'` local to `App.tsx`.

- [ ] **Step 1: Write failing tests in `tests/shell.test.tsx`**
  - `renders the current app as a label instead of host buttons inside Office`: render `<App officeBridge={officeBridge('excel')} />`, where `officeBridge(host)` returns a `HostBridge` with `mode: 'office'`, read/insert capabilities and `vi.fn()` methods. Expect `queryByRole('button', { name: 'Word' })` and `queryByRole('button', { name: 'PowerPoint' })` to be null, and `getByText('当前应用：')` to be in the document.
  - `keeps host buttons in the browser demo`: `render(<App />)` → `getByRole('button', { name: 'Excel' })` exists.
  - `keeps full nav names with short visible labels`: for `[['工作台','工作台'],['对话模式','对话'],['模型设置','设置'],['使用指南','指南']]`, `getByRole('button', { name })` has text content containing the short label.
  - `toggles the interface language in one tap`: click `getByRole('button', { name: /Switch interface language/ })` → `document.documentElement.lang === 'en'`, then `getByRole('button', { name: 'Settings' ... })` is absent and `getByRole('button', { name: 'Model Settings' })` is present. Click the toggle again → `zh-CN`.
  - `still switches language when saving the shared preference fails`: render `App` with a profile controller whose `chooseLanguage` rejects. Use `vi.spyOn` on `createProfileController` from `../src/core/profile-store` to wrap the real controller and override `chooseLanguage` to call `setUiLanguage(next)` and then reject. Click the toggle → lang is `en` and `getByRole('status')` contains `Check the local service`. The toggle is enabled.
  - Reset language to `zh-CN` in `afterEach` with `setUiLanguage('zh-CN')`.

- [ ] **Step 2: Run** `npx vitest run tests/shell.test.tsx` — expect FAIL (host buttons present, no toggle).

- [ ] **Step 3: Implement in `src/App.tsx`**
  - When `officeBridge` is set, render `<p className="app-current"><Icon aria-hidden /><span className="visually-hidden">{t('当前应用：','Current app: ')}</span>{HOST_NAMES[host]}</p>` in place of `.app-picker`.
  - Use a nav item table `{ page, Icon, short: t('对话','Chat'), name: t('对话模式','Chat') }`, and likewise `工作台/Workbench`, `设置/Settings` with name `模型设置/Model Settings`, and `指南/Guide` with name `使用指南/User Guide`. Set `aria-label={name}` only when it differs from `short`, and `aria-current="page"` on the active item. Keep `disabled={busy}`.
  - Replace the language `<label><select>` with `<button type="button" className="language-toggle" disabled={savingLanguage} onClick={() => void chooseLanguage(language === 'en' ? 'zh-CN' : 'en')}>`. Inside go the `Languages` icon, a `visually-hidden` span with `t('切换界面语言（Switch interface language）：', 'Switch interface language: ')`, and `<span lang={target}>{target === 'en' ? 'English' : '中文'}</span>`. Add a `title` with the same text.
  - Topbar and footer page names use the full names; the English conversation title becomes `Chat`. In `Conversation.tsx`, change only the H1's English half from `'Conversation'` to `'Chat'`.

- [ ] **Step 4: Update `tests/e2e/workspace-language.spec.ts`:** the language control is now `page.getByRole('button', { name: /Switch interface language/ })`. Replace each `selectOption('en')` / `selectOption('zh-CN')` with `.click()`.

- [ ] **Step 5: Run** `npx vitest run` — expect all pass (shell tests + existing 441).

- [ ] **Step 6: Commit** `git add src/App.tsx src/components/Conversation.tsx tests/shell.test.tsx tests/e2e/workspace-language.spec.ts && git commit -m "Show the current app inside Office and add a one-tap language toggle"`

### Task 2: Compact narrow header CSS + Office-pane e2e fixture

**Files:**
- Modify: `src/styles.css` (sidebar/nav/language rules and the `@media (max-width: 600px)` block)
- Create: `tests/e2e/fixtures/office-pane.html`, `tests/e2e/fixtures/office-pane.tsx`
- Create: `tests/e2e/shell-layout.spec.ts`
- Modify: `DESIGN.md` (Navigation and Layout sections)

**Interfaces:**
- Consumes: Task 1 classes `.app-current`, `.language-toggle`, `.utility-nav`.
- Produces: fixture URL `/tests/e2e/fixtures/office-pane.html?host=word|excel|powerpoint`. It renders `<App officeBridge={{ ...createDemoBridge(host, () => {}), mode: 'office' }} />` with `src/styles.css`.

- [ ] **Step 1: Write failing e2e tests in `tests/e2e/shell-layout.spec.ts`**
  - The helper `headerBottom(page)` returns `Math.round(document.querySelector('.sidebar').getBoundingClientRect().bottom)`. The helper `navRows(page)` returns the number of distinct `top` values among `.utility-nav button`.
  - For widths `[300, 320, 360, 420]` × languages `['zh-CN', 'en']` (set by `addInitScript` writing `triobridge.ui-language.v1`), on `office-pane.html?host=word`, assert:
    - `headerBottom ≤ 64`
    - `navRows === 1`
    - `scrollWidth ≤ innerWidth`
    - the `.language-toggle` is visible, and its top is within the header.
  - Demo `/` at 360px: `headerBottom ≤ 160`, `navRows === 1`, and the `Excel` button is visible.

- [ ] **Step 2: Run** `npx playwright test tests/e2e/shell-layout.spec.ts --project=chromium --trace off` — expect FAIL (216px, two rows).

- [ ] **Step 3: Create the fixture files and implement the CSS**
  - Desktop sidebar:
    - `.app-current` is a non-interactive chip (accent-soft background, `--radius` corners, icon + name, 44px min-height).
    - `.language-toggle` is a compact pill: transparent background, `line` border, 32px min-height, accent icon, 13px text.
  - At ≤600px:
    - Sidebar padding is `8px 12px 0`.
    - `.utility-nav` uses `flex-wrap: nowrap; overflow-x: auto; scrollbar-width: none`.
    - Nav buttons are text-only: icons hidden, 12–13px font, `padding: 10px 8px`, active state is an underline.
  - Additional rules under `.office-shell` at ≤600px:
    - Hide `.brand` and `.app-current`.
    - `.sidebar { flex-direction: row; align-items: center; gap: 8px }`.
    - `.sidebar-main { order: 1; flex: 1; min-width: 0 }`, `.brand-header { order: 2; margin: 0 }`.
  - Demo at ≤600px: tighten the brand margin to 10px and the app-picker margin so three rows fit ≤160px.

- [ ] **Step 4: Run** the spec on both projects: `npx playwright test tests/e2e/shell-layout.spec.ts --trace off` — expect PASS. Then run the existing narrow-width e2e: `npx playwright test tests/e2e/workflows.spec.ts tests/e2e/presentation-workflows.spec.ts --trace off`. Expect PASS, apart from the not-yet-renamed demo Generate label, which Task 3 fixes. Record any such failure and move on.

- [ ] **Step 5: Update `DESIGN.md`** Layout and Navigation paragraphs for this narrow behavior. In Office mode the pane gets a single row (nav + language toggle, brand hidden because the Office title bar names the add-in). The demo keeps a brand row and an app row. Nav labels are short, with full accessible names.

- [ ] **Step 6: Commit** `git commit -am` plus the new files: "Fit the Office pane header into one row".

### Task 3: One demo statement per screen

**Files:**
- Modify: `src/components/Workbench.tsx` (heading badge, demo note, generate label, privacy note)
- Modify: `src/App.tsx` (topbar environment label)
- Modify: `tests/app.test.tsx`, `tests/e2e/workflows.spec.ts`, `tests/e2e/complex-workflows.spec.ts`, `tests/e2e/workspace-language.spec.ts` (rename `生成演示预览` → `生成预览` with `exact: true`; `Generate Demo Preview` → `Generate Preview`)
- Test: `tests/shell.test.tsx`

- [ ] **Step 1: Add failing tests to `tests/shell.test.tsx`**
  - `states demo mode once on the workbench`: `render(<App />)` → `queryByText('浏览器演示')` null, `queryByText('交互演示')` null, and `getAllByText(/演示模式：/)` has length 1. `getByRole('button', { name: '生成预览' })` exists.
  - `keeps the demo result provenance`: read the sample selection, generate → `findByText('固定演示样例 · 未调用 AI')`.

- [ ] **Step 2: Run** `npx vitest run tests/shell.test.tsx` — expect FAIL.

- [ ] **Step 3: Implement**
  - The badge renders only when `bridge.mode === 'office'`.
  - The demo-model note text is exactly `t('演示模式：使用示例内容和固定结果，不调用模型，也不修改 Office 文件。', 'Demo mode: sample content and fixed results. No model is called and no Office file changes.')`. The real-model-in-demo note is unchanged.
  - The Generate label is always `t('生成预览','Generate Preview')` (busy label unchanged).
  - The `.privacy-note` renders only when `!isDemoModel`.
  - The topbar environment span renders only when `officeBridge` is set.

- [ ] **Step 4: Rename the label in the listed test files.** In the Playwright specs, use `{ name: '生成预览', exact: true }`. In `tests/app.test.tsx`, replace `/生成演示预览/` and `'生成演示预览'` with `'生成预览'`.

- [ ] **Step 5: Run** `npx vitest run` and `npx playwright test --project=chromium --trace off` — expect all PASS.

- [ ] **Step 6: Commit** "State demo mode once per workbench screen".

### Task 4: Write actions under the result + generate blockers

**Files:**
- Modify: `src/components/Workbench.tsx`
- Modify: `src/components/DeckGenerator.tsx` (deck brief blocker only)
- Modify: `src/styles.css` (`.generate-blocker`)
- Create: `tests/workbench-flow.test.tsx`

**Interfaces:**
- Produces: `#generate-blocker` paragraph (Workbench) and `#deck-generate-blocker` paragraph (DeckGenerator). Each is referenced by its button's `aria-describedby` only while rendered.

- [ ] **Step 1: Write failing tests in `tests/workbench-flow.test.tsx`.** Render `Workbench` directly, as `tests/app.test.tsx` does, with `createDemoBridge` or an Office bridge.
  - `puts write actions above the follow-up panel`: demo Word, read the sample, generate, then `findByRole('button', { name: '替换已读取选区' })`. The comparison `button.compareDocumentPosition(getByLabelText('继续调整'))` has `Node.DOCUMENT_POSITION_FOLLOWING`. Check the follow-up textarea's label text in `EditingConversation.tsx` before writing the selector.
  - `explains a missing source`: demo Word, nothing read → `getByRole('button', { name: '生成预览' })` is disabled and has accessible description `先读取选区，或在上方粘贴参考内容。`.
  - `treats whitespace as missing`: type `'   '` in `参考内容` → same description.
  - `explains a missing required instruction`: demo Excel (`formula` task) after reading the sample → description `先填写具体要求。`.
  - `explains a missing model inside Office and links to settings`: Office bridge, `profiles: { profiles: [], activeId: '' }`, `onSettings = vi.fn()` → description `还没有可用的模型。`. Clicking `getByRole('button', { name: '添加模型' })` calls `onSettings`.
  - `has no blocker once Generate is enabled`: after reading the sample in Word, the button has no `aria-describedby`.
  - `explains a missing deck brief`: render `DeckGenerator` the way `tests/presentation-draft-flow.test.tsx` does → `生成整套 PPT` is disabled with description `先填写演示要求。`.

- [ ] **Step 2: Run** `npx vitest run tests/workbench-flow.test.tsx` — expect FAIL.

- [ ] **Step 3: Implement**
  - Move the `.write-actions` div and its `field-help` paragraph so they render after `.result-tools` and before `<EditingConversation>`.
  - Compute `generateBlocker: { text: string; settings?: true } | undefined` in this order (only when the button is disabled and `busy === ''`). Exact copy:
    - `pendingCell` → `t('先完成或取消正在编辑的单元格。','Finish or cancel the cell you are editing first.')`
    - no model and not demo → `t('还没有可用的模型。','No model is set up yet.')` + `settings: true`
    - `profiles.mode === 'checking'` → `t('正在读取共享模型设置…','Loading shared model settings…')`
    - shared not ready → `t('本机模型服务未就绪，请在模型设置中检查连接。','The local model service isn’t ready. Check the connection in Model Settings.')`
    - `task.needsSource && !source.trim()` → `bridge.capabilities.read ? t('先读取选区，或在上方粘贴参考内容。','Read the selection or paste source text above first.') : t('先在上方粘贴参考内容。','Paste source text above first.')`
    - `task.needsInstruction && !instruction.trim()` → `t('先填写具体要求。','Enter your requirements first.')`
    - `sourceError || instructionError` → `t('内容超出长度上限，请按上方提示缩短。','Shorten the text as noted above first.')`
  - Render `<p id="generate-blocker" className="field-help generate-blocker">` under `.generate-row`, plus a `text-button` `t('添加模型','Add a model')` calling `onSettings` when `settings`.
  - DeckGenerator: when `!busy && !brief.trim()`, render `<p id="deck-generate-blocker" className="field-help generate-blocker">{t('先填写演示要求。','Enter a presentation brief first.')}</p>` before the button, wired through `aria-describedby`.

- [ ] **Step 4: Run** `npx vitest run` — expect PASS.

- [ ] **Step 5: Commit** "Put write actions under the result and explain disabled Generate buttons".

### Task 5: Focus while generating

**Files:**
- Modify: `src/components/Workbench.tsx`, `src/components/Conversation.tsx`
- Test: `tests/workbench-flow.test.tsx`, `tests/conversation-ui.test.tsx`

**Interfaces:**
- Produces: refs `generateButton`, `stopButton` (`useRef<HTMLButtonElement>(null)`) in Workbench.

- [ ] **Step 1: Add failing tests.** Use the `vi.mock('../src/core/model-client')` pattern from `tests/workbench-conversation.test.tsx` with a deferred promise, and an Office bridge plus one saved profile.
  - `moves focus to Stop while generating and to the result after`: click Generate → `getByRole('button', { name: '停止' })` has focus. Resolve with `'新结果'` → `getByRole('region', { name: '结果预览' })` has focus.
  - `returns focus to Generate after Stop and keeps the previous result`: generate once (resolve `'旧结果'`), generate again, click `停止` → `getByRole('button', { name: '生成预览' })` has focus and `getByText('旧结果')` is still shown.
  - `keeps focus in the chat input after clicking Send` (in `tests/conversation-ui.test.tsx`, using its existing render helper): type a question, click `发送` → `getByLabelText('你的问题')` has focus.

- [ ] **Step 2: Run** both files — expect FAIL.

- [ ] **Step 3: Implement**
  - In `generate(continuing)`, right after `setBusy('generating')`, call `requestAnimationFrame(() => (continuing ? outputRef : stopButton).current?.focus())`.
  - In `finally`, when the run did not succeed and the component is still mounted, call `requestAnimationFrame(() => (continuing ? outputRef : generateButton).current?.focus())`.
  - Success keeps the existing `outputRef` focus.
  - In `Conversation.send`, call `input.current?.focus()` once the request starts.

- [ ] **Step 4: Run** `npx vitest run` — expect PASS.

- [ ] **Step 5: Commit** "Keep keyboard focus in place while generating".

### Task 6: Pinned chat input, sticky notices, page scroll memory

**Files:**
- Modify: `src/components/Conversation.tsx`, `src/App.tsx`, `src/styles.css`
- Test: `tests/e2e/shell-layout.spec.ts`

**Interfaces:**
- Produces: `navigate(next: Page): void` in `App.tsx`. Every former `setPage(...)` call goes through it, including the `onSettings`/`onBack` callbacks.

- [ ] **Step 1: Add failing e2e tests to `tests/e2e/shell-layout.spec.ts`**
  - `chat input stays pinned and a long answer starts in view`:
    - Seed the `example.test` profile in localStorage, as `complex-workflows.spec.ts` does. Route `https://example.test/v1/chat/completions` to answer `'第一行\n' + 'x'.repeat(4000)`.
    - At 360×700, open `对话模式`, send `问题`, wait for `第一行`.
    - Assert the bottom of the `.conversation-composer` rect equals `innerHeight` (±2). Assert the `第一行` text rect top is ≥ 0 and < the composer's top.
  - `notices stay in view`: on the demo at 360×700, read the sample, generate, click `复制` (grant clipboard permissions in chromium; skip webkit if clipboard is unavailable). The `.global-notice` rect bottom is ≤ `innerHeight` and its top is ≥ 0.
  - `pages remember scroll position`:
    - At 360×700, generate in the demo and record `scrollY` (> 0 because the result is focused).
    - Click `模型设置` → `scrollY === 0`.
    - Click `工作台` → `scrollY` is within 2px of the recorded value.

- [ ] **Step 2: Run** the spec on chromium — expect FAIL.

- [ ] **Step 3: Implement**
  - CSS: `.conversation-transcript` loses `max-height` / `overflow` / `scrollbar-gutter`. `.conversation-composer` gets `position: sticky; bottom: 0; z-index: 3; background: var(--surface); border-top: 1px solid var(--line); padding-block: 12px`. `.global-notice` gets `position: sticky; bottom: 12px; z-index: 4; box-shadow: 0 6px 24px #163c3422`.
  - Conversation: remove `tabIndex={0}` from the transcript. Add `composer = useRef<HTMLFormElement>(null)`. Replace the `scrollTop = scrollHeight` effect with `revealLatest()`, which applies this rule to the last `.conversation-exchange` and the composer rects. If either rect has zero height, return. If `exchange.height > composerTop - 16`, call `window.scrollBy({ top: exchange.top - 16 })`. Otherwise, if `exchange.bottom > composerTop - 12`, call `window.scrollBy({ top: exchange.bottom - composerTop + 12 })`.
  - App:
    - `scrollMemory = useRef<Partial<Record<Page, number>>>({})`.
    - `navigate(next)` records `document.scrollingElement!.scrollTop` for the current page, then calls `setPage(next)`.
    - A `useLayoutEffect` on `[page]` sets `document.scrollingElement!.scrollTop = scrollMemory.current[page] ?? 0`.
    - `switchHost` deletes `scrollMemory.current.work`.

- [ ] **Step 4: Run** `npx playwright test tests/e2e/shell-layout.spec.ts --trace off` and `npx vitest run` — expect PASS.

- [ ] **Step 5: Commit** "Pin the chat input, keep notices in view and remember page scroll".

### Task 7: Full verification, changelog, screenshots

**Files:**
- Modify: `CHANGELOG.md` (add an `Unreleased` section listing the user-visible changes and the stale guide assets)

- [ ] **Step 1: Run** `npx tsc -b && npm test && npm run build && npx playwright test --trace off`. Expect 0 failures in every step. Paste the counts into the PR description.
- [ ] **Step 2: Take before/after screenshots** at 360px and 1280px (Word result, PowerPoint, chat, settings) with the scratchpad shoot scripts, and compare them against the baseline shots.
- [ ] **Step 3: Update `CHANGELOG.md`.** Commit "Note the shared shell changes in the changelog".
