# Workbench Redesign Phase 4 Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Settings, Chat and Guide on the new system, dark mode that follows Office, and a final accessibility and 320px pass, the last phase before v0.16.0.

**Architecture:** A small theme module sets `data-theme` on the root before the first render and keeps it in step with Office or the system. Previews opt out with `data-theme="light"`, which the light token block also matches. The three pages lose their workspace headings for visually hidden h1s that take focus after navigation; their bodies are restyled as sections. Chat uses the workbench's model menu, extracted into the shell. No logic changes.

**Tech Stack:** React 19, TypeScript, Vite, Vitest + jsdom, Playwright (Chromium and WebKit), Office.js types.

**Spec:** `docs/superpowers/specs/2026-12-04-workbench-redesign-design.md` (Other screens, Copy rules, Theming, Accessibility, Testing, Phases 4).

## Global Constraints

- **Phase 1–3 rules hold.** Colours only in `src/ui/tokens.css` (`tests/design-tokens.test.ts`); 4px corners; weights 400 and 600; 32 and 36px controls; Fluent icons through `src/ui/icons.tsx`; 2px `--brand` focus ring; no regex lookbehind in `src/`.
- **No logic change.** Profile storage, test-then-save, credential clearing, remember-key, shared-model actions, model requests and the conversation's request flow are untouched. Markup moves; handlers don't change.
- **Scope, from the spec:**
  - Settings: sections with headings and 1px lines; labels on the left from 960px, stacked in the pane; the model list shows the active model selected; Advanced stays a disclosure; About holds the version.
  - Chat: a plain message list without avatars or bubbles; your messages on `--surface`, answers on `--bg`; the input always pinned.
  - Guide: short how-to sections and the two PPTX guide downloads; no hero.
  - Empty states: one sentence with the next action, where an area is blank today.
  - Dark mode following Office; previews keep their output colours.
  - A final accessibility and 320px pass.
- **Scope, carried:**
  - PR #36: after choosing a page from a menu, focus lands on the page body; focus each page's heading instead.
  - PR #37: fields inside a label inherit its 600 weight outside the result editor; one global rule replaces Phase 3's PowerPoint-only and per-area rules.
  - The select chevron's colour is a light-mode literal in a data URI.
  - Chat keeps its own model select; it moves to the shared model menu.
  - Settings' `fieldset > label:has(+ .field-help)` rule: the new layout must not depend on `:has()`.
- **Out of scope:** README line 9 (the release PR); the illustrated guides and the Pages refresh (a docs PR after the release); the v0.16.0 release itself, which needs the user's approval to merge.
- **Theme detection.**
  - Inside Office: `Office.context.officeTheme.isDarkTheme` when it is a boolean, else the luminance of `bodyBackgroundColor`, else light. Read once Office is ready and again when the pane regains focus or becomes visible (`OfficeThemeChanged` exists only for Outlook). Never fall back to `prefers-color-scheme` inside Office.
  - Browser demo and the standalone window: `prefers-color-scheme`, live.
  - `data-theme` is set before the first render, so there is no flash.
- **Names.** Accessible names of surviving controls don't change. `offline/verify-ui.mjs` (run by CI against the packaged app) relies on: heading `Excel 工作台` / `Excel Workspace`; buttons `模型设置`, `返回工作台`, `Back to workbench`, `新增`, `连接并保存`; labels `模型服务`, `接口格式`, `模型 ID`, `服务名称`, `API Base URL`, `密钥操作`, `API Key`; the text `连接成功，配置已在三个应用间共享。`; `.app-header__language`.
  - Removed: the visible headings 连接你的模型, 对话模式 and 把 AI 接入你的工作 with their description paragraphs; Chat's 对话模型 select and its 打开对话模型设置 button (replaced by the model menu, named `当前模型：…` with `模型设置…`, as in the workbench); Chat's 本次对话 heading.
  - New: visually hidden page h1s (模型设置 / Model settings, 对话模式 / Chat, 使用指南 / User guide, matching the header title); Settings section headings; the Guide's section 图文指南 / Illustrated guides with the links 下载中文版（PPTX） / Download the Chinese guide (PPTX) and 下载英文版（PPTX） / Download the English guide (PPTX); the two empty-state sentences in Task 8.
- **Bundle:** at most +8 KB gzip over Phase 3's 358.09 KB, so the cap is 366.1 KB (main JS + CSS).
- **Stacking:** branch `feat/redesign-pages-dark`, PR against `feat/redesign-powerpoint`.
- **Commits** end with `Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>`. No model identifiers. Plain, separate git commands in this worktree.

## Review Focus

1. **The theme changes while the app is open.** Previews stay light, and portalled menus and dialogs follow the new theme. Pinned by Task 2's `follows a system theme change at runtime`.
2. **No Office theme information** (older Mac builds, or an `officeTheme` that throws). The app stays light. Pinned by Task 1's `falls back to light without Office theme information`.
3. **Long Chinese labels at 320px in Settings.** No sideways scroll, labels wrap, controls stay full width. Pinned by Task 9's `settings fits` tests.
4. **The pinned Chat input covers the newest answer.** A new answer scrolls fully above the composer at 320px. Pinned by Task 6's `the newest answer clears the pinned input`.
5. **A focus move breaks scroll memory.** Going to a page and back restores the work page's scroll position. Pinned by Task 4's `keeps each page's scroll position after focusing its heading`.

---

### Task 1: Theme module and startup

**Files:**

- Create: `src/shell/theme.ts`.
- Modify: `src/main.tsx`.
- Test: `tests/theme.test.ts` (new).

**Interfaces:**

- **Produces:**
  - `type Theme = 'light' | 'dark'`.
  - `themeFromColor(color: string): Theme | undefined`: a `#rgb` or `#rrggbb` colour's relative luminance below 0.4 is dark; anything else that parses is light; unparseable is `undefined`.
  - `officeTheme(office?: { context?: { officeTheme?: unknown } }): Theme | undefined`: defaults to `globalThis.Office`; `isDarkTheme` when boolean, else `themeFromColor(bodyBackgroundColor)`; any throw is `undefined`.
  - `applyTheme(theme: Theme, root?: HTMLElement): void` sets `root.dataset.theme`.
  - `followSystemTheme(): () => void` applies `prefers-color-scheme` now and on change; light when `matchMedia` is missing; returns an unsubscribe.
  - `followOfficeTheme(office?): () => void` applies `officeTheme() ?? 'light'` now and on window `focus` and `visibilitychange`; returns an unsubscribe.

- [ ] **Step 1: Write the failing tests** in `tests/theme.test.ts`:
  - `reads light and dark from a colour`: `#262626` and `#000` dark; `#FFFFFF` and `#f3f3f3` light; `red` undefined.
  - `prefers Office's isDarkTheme`: `{ isDarkTheme: true, bodyBackgroundColor: '#ffffff' }` is dark.
  - `falls back to the body colour, then to light without Office theme information`: only `bodyBackgroundColor: '#1f1f1f'` is dark; no `officeTheme`, or a getter that throws, leaves `followOfficeTheme` applying light.
  - `follows the system theme and its changes`: a stubbed `matchMedia` reporting dark sets `data-theme="dark"`; its change event to light sets light; the unsubscribe stops it.
  - `re-reads Office's theme when the pane regains focus`.
- [ ] **Step 2: Run.** `npx vitest run tests/theme.test.ts`. Expected: FAIL (module missing).
- [ ] **Step 3: Implement** `src/shell/theme.ts`. In `main.tsx`: outside Office call `followSystemTheme()` before the first `render`; with `?office=1`, keep light for the boot screen and call `followOfficeTheme()` once `initializeOffice()` resolves, before rendering `App`.
- [ ] **Step 4: Verify.** `npm test` passes.
- [ ] **Step 5: Commit:** "Follow Office's theme, or the system's outside Office".

### Task 2: Dark mode that keeps previews light

**Files:**

- Modify: `src/ui/tokens.css`, `src/styles.css`, and the preview components below.
- Test: `tests/design-tokens.test.ts`; `tests/e2e/dark-mode.spec.ts` (new).

**Interfaces:**

- **Consumes:** Task 1's `data-theme` on the root.
- **Produces:**
  - The light token block's selector is `:root, [data-theme='light']` and it sets `color-scheme: light`, so an element marked `data-theme="light"` is a light island inside a dark root.
  - `--select-chevron` in both blocks (light stroke `#586178`, dark `#9aa4bc`); `select` uses `background-image: var(--select-chevron)`.
  - `data-theme="light"` on every preview surface: the Word/Excel result box (`.result-content`), the chart preview, each `SlideCanvas` figure (the slide and its thumbnails), the demo document and the theme sample. Find the rest with `grep -rn "result-content\|chart-preview\|slide-canvas\|demo-document\|theme-saved-preview\|report-preview" src --include=*.tsx`.

- [ ] **Step 1: Write the failing tests.**
  - `design-tokens.test.ts`: `light tokens also apply to light islands` (the block matching `:root` also matches `[data-theme='light']` and declares `color-scheme: light`); `defines the select chevron in both themes`. Keep the AA pair checks on both blocks; teach `block()` to find a selector inside a selector list.
  - `dark-mode.spec.ts`, with `test.use({ colorScheme: 'dark' })`:
    - `the app follows a dark system theme`: the root's `data-theme` is `dark` and the body background is the dark `--bg`.
    - `previews stay light`: after generating the Word sample, `.result-content` has a white background and dark text; after generating a PowerPoint deck, the slide figure's stage keeps the slide colours.
    - `follows a system theme change at runtime`: `page.emulateMedia({ colorScheme: 'light' })` flips the root to light while a menu is open, and the menu follows.
    - `selects draw their chevron in the dark stroke`.
- [ ] **Step 2: Run.** `npx vitest run tests/design-tokens.test.ts` and `npx playwright test tests/e2e/dark-mode.spec.ts --trace off`. Expected: FAIL.
- [ ] **Step 3: Implement.** Then screenshot the Word result, the PowerPoint deck and Settings at 360 and 1280 in dark, and fix any surface whose colours come from somewhere other than tokens.
- [ ] **Step 4: Verify.** `npm test` passes; the dark-mode spec passes in both browsers.
- [ ] **Step 5: Commit:** "Draw the workbench in dark when the theme is dark, with previews kept light".

### Task 3: Fields read in regular weight everywhere

**Files:**

- Modify: `src/styles.css`, `src/components/presentation/presentation.css`, `src/components/deck-generator.css`.
- Test: `tests/e2e/pages-layout.spec.ts` (new; Tasks 6, 7 and 9 extend it).

**Interfaces:**

- **Produces:** one rule after the base `label` rule: `label :is(input, select, textarea) { font-weight: 400; }`. Remove `.presentation-workspace label :is(input, select, textarea)`, `.ppt-inspector :is(input, select, textarea)`, `.deck-head .field-label input`, `.slide-plan > .field-label input` and the weight in `.slide-plan-row :is(input, select, textarea)`.

- [ ] **Step 1: Write the failing test** `labelled fields read in regular weight`: at 1280, Settings' `API Base URL` field (local mode, after 新增 → 自定义) and Excel's formula instructions field compute `font-weight: 400`.
- [ ] **Step 2: Run.** Expected: FAIL on the Settings field.
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Verify.** The spec passes; `npm test` passes; a 360 screenshot of the deck plan and inspector shows no bold field.
- [ ] **Step 5: Commit:** "Read every labelled field in regular weight".

### Task 4: Page headings and focus after navigation

**Files:**

- Modify: `src/App.tsx`, `src/components/ModelSettings.tsx`, `src/components/Conversation.tsx`.
- Test: `tests/page-focus.test.tsx` (new).

**Interfaces:**

- **Produces:**
  - Each page has one h1 with `tabIndex={-1}` and id `page-title-{page}`: Settings (`模型设置` / `Model settings`, `sr-only`, in all three render paths), Chat (`对话模式` / `Chat`, `sr-only`), Guide (Task 5, `使用指南` / `User guide`, `sr-only`). The work page keeps the Workbench's existing `sr-only` h1, given the same id and `tabIndex={-1}`.
  - The visible h1s 连接你的模型 and 对话模式 and their description paragraphs go.
  - `App.navigate()` focuses the new page's h1 with `focus({ preventScroll: true })` after it renders, never on first load. Back focuses the work page's h1.

- [ ] **Step 1: Write the failing tests:**
  - `focuses each page's heading after navigating`: from the work page, 模型设置 focuses heading `模型设置`; 返回工作台 focuses heading `Excel 工作台`; 对话模式 and 使用指南 likewise.
  - `does not move focus on first load`.
  - `drops the workspace headings`: no heading `连接你的模型` or the visible `对话模式` paragraph `了解插件用法…`.
  - `keeps each page's scroll position after focusing its heading` goes in Task 9's e2e.
- [ ] **Step 2: Run.** `npx vitest run tests/page-focus.test.tsx`. Expected: FAIL.
- [ ] **Step 3: Implement.** Update `model-settings.test.tsx`, `shared-settings.test.tsx` and `conversation-ui.test.tsx` only where they read the removed headings.
- [ ] **Step 4: Verify.** `npm test` passes, including `installer-ui-check.test.tsx`.
- [ ] **Step 5: Commit:** "Focus each page's heading after navigating".

### Task 5: Guide

**Files:**

- Create: `src/components/GuidePage.tsx`.
- Modify: `src/App.tsx` (the inline help page moves out), `src/styles.css`.
- Test: `tests/guide-page.test.tsx` (new).

**Interfaces:**

- **Consumes:** Task 4's page h1 pattern.
- **Produces:** `GuidePage()` renders `section.help-page` with the sr-only h1, then sections (h2 + text, 1px lines between): 连接模型, 提供上下文, 检查后写入, 从桌面 Office 打开 (opening with today's Mac/Windows/Office-version paragraph), 本地模型与隐私, and 图文指南 with two links to `https://kobe8bryant24lakers.github.io/triobridge-ai/assets/TrioBridge-AI-User-Guide-zh-CN.pptx` and `…-en.pptx` (`target="_blank"`, `rel="noreferrer"`), plus the existing README link. The links and the README link are hidden when `nativeWorkbench()` is set, as today.

- [ ] **Step 1: Write the failing tests:** `has no hero` (no heading `把 AI 接入你的工作`); `offers both PPTX guides` (two links with those hrefs); `hides web links in the native window` (`vi.mock('../src/offline/transport')` returning a workbench).
- [ ] **Step 2: Run.** Expected: FAIL.
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Verify.** `npm test` passes.
- [ ] **Step 5: Commit:** "Make the guide short how-to sections with the PPTX guides".

### Task 6: Chat

**Files:**

- Create: `src/shell/ModelMenu.tsx`.
- Modify: `src/components/WorkbenchHeader.tsx`, `src/components/Conversation.tsx`, `src/styles.css`; extract the scroll helper from `src/components/presentation/InsertBar.tsx` into `src/ui/pinned.ts`.
- Test: `tests/conversation-ui.test.tsx`; `tests/e2e/pages-layout.spec.ts`.

**Interfaces:**

- **Produces:**
  - `ModelMenu({ models, modelId, onChooseModel, onSettings, disabled })`: the workbench's model menu as it is today (`MenuButton` named `当前模型：{full}`, radio items, `模型设置…`). `WorkbenchHeader` uses it.
  - `src/ui/pinned.ts`: `scrollerOf(element: Element): Element` and `revealAbove(element: Element, pinned: Element, gap = 8): void` (scrolls `pinned`'s scroller by however much `pinned` covers `element`). `InsertBar` uses them.
  - Chat: a toolbar row with `ModelMenu` (disabled while a reply runs or models are unavailable) and the existing clear action; the boundary line stays; the transcript is a plain list, questions on `--surface` full width, answers on `--bg`, no bubbles or avatars; the composer is always pinned; when an answer arrives, `revealAbove(lastExchange, composer)`.
- [ ] **Step 1: Write the failing tests:**
  - `conversation-ui.test.tsx`: `chooses the chat model from the model menu` (the radio `b` is chosen through the menu; after the shared state moves to `c`, the menu's checked radio is `c`, keeping today's select test's behaviour); `disables the model menu while a reply runs`.
  - `pages-layout.spec.ts`: `the newest answer clears the pinned input` at 320px in both languages (two exchanges in the demo; the last answer's bottom is above the composer's top) and `chat keeps no bubbles` (question rows span the transcript width).
- [ ] **Step 2: Run.** Expected: FAIL.
- [ ] **Step 3: Implement.** Replace the 对话模型 select tests with the menu; keep `你的问题` and the rest.
- [ ] **Step 4: Verify.** `npm test`; the two e2e tests pass in both browsers.
- [ ] **Step 5: Commit:** "Give Chat the shared model menu, a plain message list and a pinned input".

### Task 7: Settings

**Files:**

- Modify: `src/components/ModelSettings.tsx`, `src/App.tsx` (About joins the settings sections), `src/styles.css`.
- Test: `tests/model-settings.test.tsx`, `tests/shared-settings.test.tsx`, `tests/e2e/pages-layout.spec.ts`.

**Interfaces:**

- **Produces:**
  - Sections, each `section.settings-section` with an h2 and a 1px top line: local mode 模型 (saved models with the active one selected and marked ` · 当前使用` as shared mode already does, plus 新增), 连接 (the service fieldset and its actions, with Advanced still a disclosure), 导入与导出, 关于 (the version). Shared mode the same where its controls exist; the checking state shows only the h1 and its status.
  - From 960px a section's labels sit in a 180px column beside full-width controls; help text lines up under the controls; in the pane they stack. The page is at most 760px wide. Nothing depends on `:has()`.
  - Every name in Global Constraints' list is unchanged.

- [ ] **Step 1: Write the failing tests:**
  - `model-settings.test.tsx`: `groups settings into sections` (headings 模型, 连接, 导入与导出, 关于); `marks the active model in the saved list`.
  - `pages-layout.spec.ts`: `settings puts labels beside fields on desktop` (at 1280, `API Base URL`'s label text ends left of its input's left edge) and `settings stacks in the pane` (at 360, the label is above the input).
- [ ] **Step 2: Run.** Expected: FAIL.
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Verify.** `npm test` (including `installer-ui-check.test.tsx`); the e2e tests pass; screenshots at 360 and 1280 in both themes.
- [ ] **Step 5: Commit:** "Lay out settings as sections with labels beside fields on desktop".

### Task 8: Empty states

**Files:**

- Modify: `src/components/PresentationEdit.tsx`, `src/components/DataChart.tsx`, `src/components/presentation/presentation.css`.
- Test: `tests/ppt-empty-states.test.tsx` (new).

**Interfaces:**

- **Produces:** a `p.ppt-empty` in the main column while there is no result:
  - 编辑现有: `读取页面后，填写编辑要求并生成修改方案。` / `Read the slides, then describe the edit and generate a proposal.`
  - 数据图表: `粘贴含表头的数据，或选择素材中的表格。` / `Paste data with headers, or choose a table from your files.`
  - It takes the main grid area from 960px, like 素材生成's.

- [ ] **Step 1: Write the failing tests:** each sentence shows with no result and goes once a proposal or chart exists.
- [ ] **Step 2: Run.** Expected: FAIL.
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Verify.** `npm test` passes.
- [ ] **Step 5: Commit:** "Say what to do next where a PowerPoint result column is empty".

### Task 9: Final pass, docs and gallery

**Files:**

- Modify: `tests/e2e/pages-layout.spec.ts`, `DESIGN.md`.

- [ ] **Step 1: Write the e2e tests** in `pages-layout.spec.ts`:
  - `${language} ${width}px ${page}: fits` for zh-CN and en at 320 and 420px across Settings (local mode), Chat (empty and with an answer) and Guide: `scrollWidth <= innerWidth`.
  - `focuses the page heading from the header and the overflow menu` at 1280 and 360.
  - `keeps each page's scroll position after focusing its heading`: scroll the work page, open 模型设置, go back, the scroll position is restored.
  - `text meets AA contrast in both themes`: on the Word result, Settings, Chat and Guide, in light and dark, every visible text element that isn't disabled, a placeholder, `aria-hidden` or inside a slide has a contrast of at least 4.5 (3 for 18.66px bold or 24px) against its nearest opaque background.
- [ ] **Step 2: Run.** `npx playwright test tests/e2e/pages-layout.spec.ts --trace off`. Expected: FAIL until the CSS holds; fix it until they pass.
- [ ] **Step 3: Write `DESIGN.md`:** the Dark theme section (detection, islands), Settings, Chat, Guide, page headings and focus, the field weight rule.
- [ ] **Step 4: Run everything:** `npm test`; `npx playwright test --trace off` (only the WebKit keyboard skips remain); `npm run test:pages`; `npm run format:check`; `npm run build` (main JS + CSS gzip ≤ 366.1 KB); the offline build (`node node_modules/vite/bin/vite.js build --config offline/vite.config.mjs`, exit 0).
- [ ] **Step 5: Gallery.** A Phase 4 section in the private gallery: Settings, Chat with an answer and Guide before (Phase 3) and after at 360 and 1280; dark shots of the Word result, the PowerPoint deck and Settings at 360 and 1280.
- [ ] **Step 6: Commit:** "Check the pages end to end in both themes and describe them".

## After the last task

1. Final whole-branch review: a self-review against the package (no subagents, by the user's preference), then the advisor.
2. Push, and open the PR against `feat/redesign-powerpoint`, titled "Redesign phase 4: settings, chat, guide and dark mode". In the body: part 4 of 4; nothing checked in real Office; the deferred minors; no private links.
3. Ask the user whether to merge #36–#39 in order and release v0.16.0.
