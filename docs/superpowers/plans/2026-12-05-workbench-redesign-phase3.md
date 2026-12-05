# Workbench Redesign Phase 3: PowerPoint Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Put PowerPoint's three workflows (Create from files, Edit slides, Charts) on the redesigned system: a deck toolbar, three columns on desktop and one column in the pane, plan rows, a large slide with a filmstrip, a slide inspector, and a pinned insert bar.

**Architecture:**

- Only markup, placement and CSS change.
- The workflows keep their state, handlers and model calls, and the PPTX builder and Office bridges are untouched.
- The sources picker's parsed files (the full list and its issues) move up into `PresentationWorkspace`. Each workflow then renders the picker at the top of its own inputs, and each workflow's `.ppt-flow` is its own grid, with no layout across components.
- New shared parts live in `src/components/presentation/`.

**Tech Stack:** React 19, TypeScript, CSS custom properties, Vitest + Testing Library, Playwright (Chromium, WebKit).

**Spec:** `docs/superpowers/specs/2026-12-04-workbench-redesign-design.md` (sections "PowerPoint", "Copy rules", "Accessibility", "Phases" item 3).

## Global Constraints

- **Phase 1 and 2 rules still hold.**
  - Colours come from tokens only (`tests/design-tokens.test.ts`).
  - 4px corners, weights 400 and 600, 32 and 36px controls.
  - Fluent icons through `src/ui/icons.tsx`; 2px `--brand` focus ring.
  - No regex lookbehind in `src/`.
- **No logic change.** Prompts, model calls, the PPTX builder, Office bridges, write paths and the workflows' state machines are untouched (spec non-goals). Handlers move, they don't change.
- **Layout breakpoint.** Desktop is viewport ≥ 960px: `WIDE_QUERY` in CSS, and `useWideLayout()` where the DOM order differs.
  - Desktop grid: the left column and the main column, 24px gaps. Inside a deck preview: the stage plus the inspector.
  - Side widths: 240px (left) and 260px (inspector) from 960 to 1199px, and 300px each from 1200px. At 960 the stage is then about 348px wide.
  - Grid rows: `auto 1fr` with `align-items: start`, so a tall main column never spreads out the left one. Empty rows take no gap: use margins, not `row-gap`.
  - Below 960px: one column, 16px gaps.
  - The `@container (min-width: 760px)` two-column rules go. Layout must not depend on `:has()` (Safari 15.0–15.3).
- **Names.** Chinese names of surviving controls are unchanged. English follows the spec in sentence case. New or changed names, and only these:

  | Control                         | Chinese                           | English                    |
  | ------------------------------- | --------------------------------- | -------------------------- |
  | Deck toolbar (group)            | 整稿工具 (new)                    | Deck tools                 |
  | Edit slides toolbar (group)     | 页面工具 (new)                    | Slide tools                |
  | Toolbar toggles from 字体与主题 | 模板 · 样式 · 尺寸 (new)          | Template · Style · Size    |
  | Insert bar split toggle         | 更多使用方式 (new)                | More ways to use this deck |
  | Chart insert bar (group)        | 使用这张图表 (new)                | Use this chart             |
  | Edit apply bar (group)          | 应用改动 (new)                    | Apply changes              |
  | Inspector findings heading      | 检查结果 (new)                    | Review findings            |
  | Inspector layout line           | 版式：{name} (new)                | Layout: {name}             |
  | Workspace notice dismiss        | 关闭 PPT 提示 → 关闭 (MessageBar) | Dismiss                    |

- **Removed** (spec copy rules: no workspace headings, helper text only for unseen consequences):
  - the 字体与主题 disclosure, now 模板 · 样式 · 尺寸;
  - the 编辑本页文字与备注 disclosure: its fields show directly in the inspector;
  - the headings 从素材生成整套 PPT and 把数据变成可编辑图表, with their description paragraphs;
  - 编辑现有 PPT. The heading 编辑生成稿工作副本 stays, because it says which copy you're editing.
  - The two help lines under Plan slides / Generate deck become one "what gets sent" line:
    - zh: `规划和生成会发送演示要求和已选的 {n} 份素材{images ? '（含图片预览）' : ''}。`
    - en: `Planning and generating send the brief and {englishCount(n, 'selected file')}{images ? ', with image previews' : ''}.`
- **Kept on purpose:**
  - The split button's main label stays 插入到选中页后 / Insert after selected slide, not "Insert after slide N". The slide is read from PowerPoint's selection when you click, and the confirmation names it.
  - Plan slides and Generate deck stay at the end of the left column at both widths. The spec's toolbar "Plan again · Rebuild" are these same two controls, which act on the brief beside them. One control per action keeps names unique.
- **Bundle:** at most +10 KB gzip over Phase 2's 355.05 KB, so the cap is 365.1 KB (JS + CSS).
- **Stacking:** branch `feat/redesign-powerpoint`, PR against `feat/redesign-word-excel`.
- **Commits** end with `Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>`. No model identifiers. Use plain, separate git commands in this worktree.

## Review Focus

1. **Switching workflows keeps the sources.**
   - Each workflow shows the same parsed files. A file you unchecked under Create from files can still be checked in Charts.
   - Pinned by Task 2, `keeps the parsed files across workflows`.
2. **The pinned insert bar never hides what you edit.**
   - At 360px, a focused inspector field such as 演讲备注 scrolls fully above the bar.
   - Pinned by Task 9, `the insert bar does not cover a focused field`.
3. **A 20-slide deck in the pane.**
   - The filmstrip scrolls inside itself, never the page, and keeps the selected slide in view.
   - Arrow keys move the selection.
   - Pinned by Task 5, `moves through slides with the arrow keys`, and Task 9's 320px checks.
4. **No double insert.**
   - While busy, outdated or after an insert attempt, the split button, its menu items and the confirm are disabled as today.
   - Pinned by Task 6, `disables inserting while busy, outdated or already inserted`.
5. **Keyboard through the new bars.**
   - Escape in an open tool panel closes it and returns focus to its toggle.
   - 返回预览 after a menu choice returns focus to the split toggle.
   - Pinned by Task 1, `closes on Escape and returns focus`, and Task 6, `returns focus to the split toggle after 返回预览`.

---

## File map

**Create:**

| File                                             | Holds                                                         |
| ------------------------------------------------ | ------------------------------------------------------------- |
| `src/components/presentation/ToolPanel.tsx`      | A toolbar toggle and its panel                                |
| `src/components/presentation/Filmstrip.tsx`      | Slide thumbnails with arrow-key selection                     |
| `src/components/presentation/InsertBar.tsx`      | The pinned bar: note, Download, split button, confirm slot    |
| `src/components/presentation/SlideInspector.tsx` | The inspector: a section on desktop, a disclosure in the pane |
| `src/components/presentation/presentation.css`   | Workspace grid, toolbar, stage, inspector, bars               |

**Modify:** `PresentationWorkspace.tsx`, `DeckGenerator.tsx`, `SlidePlan.tsx`, `PresentationEdit.tsx`, `DataChart.tsx`, `deck-generator.css`, `styles.css` (PowerPoint rules), `DESIGN.md`, the tests named in each task.

---

### Task 1: Shared parts

**Files:**

- Create: `ToolPanel.tsx`, `Filmstrip.tsx`, `InsertBar.tsx` and `SlideInspector.tsx` under `src/components/presentation/`, plus `presentation.css` (imported from `src/styles.css` after `workbench.css`).
- Test: `tests/ppt-parts.test.tsx`

**Interfaces:**

- **Consumes:** `Button`, `SplitButton` and `MenuEntry` from `src/ui`; `useWideLayout` from `src/shell/useWideLayout`.
- **Produces:**
  - **`ToolPanel`**:
    - Signature: `ToolPanel(props: { id: string; label: string; icon?: ReactNode; open: boolean; onToggle: (open: boolean) => void; disabled?: boolean; children: ReactNode })`.
    - It renders `<div className="ppt-tool">`: a subtle `Button` with `aria-expanded`, `aria-controls={id}` and a `ChevronDown`.
    - When open, it adds `<div id={id} className="theme-sheet ppt-tool-panel" role="region" aria-label={label}>`.
    - Escape inside the panel calls `onToggle(false)` and focuses the toggle.
  - **`Filmstrip`**:
    - Signature: `Filmstrip(props: { count: number; current: number; onSelect: (index: number) => void; disabled: boolean; label: string; itemLabel: (index: number) => string; renderThumbnail: (index: number) => ReactNode; listRef?: Ref<HTMLOListElement> })`.
    - Keep today's markup: `ol.deck-thumbnails[aria-label]`, then `li`, then `button.deck-thumbnail[aria-current]` with `span.deck-thumbnail-number`.
    - On a thumbnail, ArrowLeft/ArrowRight/Home/End select and focus the target thumbnail.
  - **`InsertBar`**:
    - Signature: `InsertBar(props: { label: string; note?: ReactNode; download?: { label: string; icon: ReactNode; onClick: () => void; disabled: boolean }; primary?: { label: string; icon?: ReactNode; onClick: (e: MouseEvent<HTMLButtonElement>) => void; disabled: boolean }; alternatives: MenuEntry[]; menuLabel: string; toggleRef: RefObject<HTMLButtonElement | null>; children?: ReactNode })`.
    - Markup: `<div className="ppt-insert-bar" role="group" aria-labelledby>`. Inside: an `h3.sr-only` with `label`; `children` (the confirm) on top; then a row with the download Button (secondary) and the `SplitButton`; then the note.
  - **`SlideInspector`**:
    - Signature: `SlideInspector(props: { title: string; children: ReactNode })`.
    - Wide: `<section className="ppt-inspector" aria-labelledby><h3>{title}</h3>…`.
    - Narrow: `<details className="ppt-inspector" open><summary><h3>{title}</h3></summary>…`.
    - It starts open and can be collapsed: the spec says collapsible, and jsdom hides a closed disclosure's content from role queries.

- [ ] **Step 1: Write the failing tests** in `tests/ppt-parts.test.tsx`:
  - `ToolPanel toggles its panel and names it`: after a click, the toggle has `aria-expanded="true"` and the region `模板` exists.
  - `ToolPanel closes on Escape and returns focus`: with focus inside the panel, Escape leaves no region `模板` and focuses the toggle.
  - `Filmstrip marks the current slide and moves with the arrow keys`: with 3 items and the current at 0, ArrowRight on the first button calls `onSelect(1)` and focuses button 2. End calls `onSelect(2)`.
  - `InsertBar is a named group with the split toggle`: there is a group `使用这份草稿`, a button `更多使用方式`, and a menu item from `alternatives` after opening it.
  - `SlideInspector is an open disclosure in the pane`: without `matchMedia` it renders an open `details`, `getByRole('heading', { name: '修改第 1 页' })` works, and a button inside it is found by role. Clicking the summary closes it.
  - `SlideInspector is a section on desktop`: with `matchMedia` stubbed to match, there is a region `修改第 1 页`.
- [ ] **Step 2: Run them.** `npx vitest run tests/ppt-parts.test.tsx`. Expected: FAIL (the modules don't exist).
- [ ] **Step 3: Implement** the four parts and their CSS (toolbar, panel and bar basics). Nothing uses them yet.
- [ ] **Step 4: Verify.** The same command passes. `npx tsc -p . --noEmit` is clean.
- [ ] **Step 5: Commit:** "Add the PowerPoint tool panel, filmstrip, insert bar and inspector".

### Task 2: Workspace layout, sources and messages

**Files:**

- Modify: `src/components/MaterialsPicker.tsx` (optional controlled library), `src/components/PresentationWorkspace.tsx`, and the `sources` prop on `DeckGenerator.tsx`, `PresentationEdit.tsx` and `DataChart.tsx`.
- Modify: `presentation.css`. In `src/styles.css`, remove the `@container (min-width: 760px)` `.ppt-flow` rules and the `.presentation-workspace > .notice` rule.
- Test: `tests/presentation-workspace.test.tsx` (new)

**Interfaces:**

- **Consumes:** `MessageBar`.
- **Produces:**
  - `MaterialsPicker` gains `library?: MaterialLibrary; onLibraryChange?: (next: MaterialLibrary) => void`, with `type MaterialLibrary = { materials: MaterialFile[]; issues: string[] }`.
    - With them, the parsed list and issues come from props; without them (the Word report), it keeps its own state as today.
    - Use the exact element types `MaterialsPicker` holds today.
  - `PresentationWorkspace` holds the library and passes `sources: ReactNode` (a `MaterialsPicker` bound to it; `compact` for edit) to `DeckGenerator`, both `PresentationEdit`s and `DataChart`. Each renders it first in its `.ppt-compose`.
  - The progress line and the notice sit in `div.ppt-messages`, above the workflow and at full width, rendered only when either exists.
  - The GPT-6 Pro option stays above the workflow, as `.ppt-pro`.
  - The edit session switch and the candidate confirm stay above the edit workflow, unchanged.
- **Per-workflow desktop grid** (`@media (min-width: 960px)`, on `.ppt-flow`):
  - columns `240px minmax(0, 1fr)`, and `300px minmax(0, 1fr)` from 1200px;
  - areas `"toolbar toolbar" "compose main"`, rows `auto 1fr`, `align-items: start`;
  - `.ppt-toolbar` goes in `toolbar`, `.ppt-compose` in `compose`, and `.slide-plan`, `.ppt-empty` and `.ppt-result` in `main`.
- **Controls inside `.presentation-workspace`:**
  - `.primary` and `.secondary` take the 36px Office button look from tokens.
  - `.text-button` stays a text link.
  - `.icon-button` is 32px.
  - `.notice` paragraphs that later tasks don't replace keep working.

- [ ] **Step 1: Write the failing tests:**
  - `shows notices as message bars`: after a failed `run`, the alert has a button `关闭`, and clicking it removes the alert.
  - `keeps the parsed files across workflows`:
    - in 素材生成, upload `a.md` and `b.md` through `选择素材文件`, then uncheck `b.md`;
    - rerender with `mode="chart"`: the chart's sources list `b.md` unchecked and `a.md` checked.
  - `puts the sources first in each workflow's inputs`: in each of the three modes, the region `素材上下文` is inside that workflow's `.ppt-compose`.
- [ ] **Step 2: Run them.** `npx vitest run tests/presentation-workspace.test.tsx`. Expected: FAIL.
- [ ] **Step 3: Implement.**
  - The notice is a `MessageBar` (error → `error`, else `success`) with `onDismiss`.
  - Lift the library and pass `sources`.
  - Add the per-workflow grid CSS.
  - Check a 1280 screenshot of a tall deck: the left column must not spread out.
- [ ] **Step 4: Verify.** `npm test > <ws>/t2.log 2>&1; tail -5 <ws>/t2.log`. Expected: all passed. Update any test that used `关闭 PPT 提示`.
- [ ] **Step 5: Commit:** "Lay out the PowerPoint workspace as columns with message bars".

### Task 3: Create from files: inputs and the deck toolbar

**Files:**

- Modify: `src/components/DeckGenerator.tsx` and `presentation.css`.
- Tests: `tests/deck-toolbar.test.tsx` (new). Also update `deck-template.test.tsx`, `theme-styles-ui.test.tsx`, `presentation-design.test.tsx` and `deck-preview.test.tsx`: they reach controls that now sit behind 模板, 样式 and 尺寸, or reach toolbar items through the 整稿预览 region.

**Interfaces:**

- **Consumes:** `ToolPanel`.
- **Produces:** `DeckGenerator` renders, in order:
  1. `div.ppt-toolbar[role=group][aria-label=整稿工具]`.
  2. `section.ppt-compose` (`整稿生成要求`).
  3. In the main column, exactly one of:
     - `p.ppt-empty` when there is no plan and no draft;
     - the `SlidePlan` (Task 4) when there is a plan and no draft;
     - `section.ppt-result.draft-preview` (Tasks 5–6) when there is a draft.
- **Placement:** the toolbar comes first. On desktop it sits above both columns; in the pane it sits above the sources and the brief, like a ribbon.
- **Toolbar contents:**
  - **模板 (Template):** the template status, 使用模板文件…, 使用当前演示稿, 使用上次的模板：…, 改回默认主题, the hidden file input, 带入徽标和背景, and its two help lines.
  - **样式 (Style):** 字体, 主题色, the 风格 radios with their hint, 整稿默认背景 and the font-substitution help.
  - **尺寸 (Size):** 页面比例 and the template-size help.
  - One of these three is open at a time, in state `designPanel: 'template' | 'style' | 'size' | undefined`.
  - With a draft, after them: `DeckReview`, `ThemeDesigner`, `DraftLayout` and 撤销布局优化.
- **Toolbar CSS:**
  - The bar is a wrapping row.
  - `.ppt-tool`, `.deck-review`, `.draft-layout`, `.theme-designer` and `.theme-designer > .button-row` are `display: contents` inside the bar.
  - `.theme-sheet` inside the bar gets `order: 1; flex: 1 0 100%`, so toggles stay in one row and an open panel sits under them at full width.
- **Compose:** 演示要求, 生成页数, the "what gets sent" line from the Global Constraints, 规划页面, 生成整套 PPT / 重新生成整套 PPT, and the blocker.
- **Empty state:**
  - zh: `填写演示要求后，可先规划页面，或直接生成整套 PPT。`
  - en: `Describe the deck, then plan the slides or generate the deck directly.`

- [ ] **Step 1: Write the failing tests** in `tests/deck-toolbar.test.tsx`:
  - `groups template, style and size in the deck tools`: the group `整稿工具` has buttons `模板`, `样式` and `尺寸`.
  - Opening `样式` shows the radios `经典`, `醒目` and `简约`.
  - Opening `尺寸` closes `样式` and shows `页面比例`.
  - `adds review, themes and layout once a draft exists`: before generating, the group has no `检查成稿`. After generating, it has `检查成稿`, `快速换主题` and `优化布局`.
  - `says what gets sent`: with 2 checked files and images, the text reads `规划和生成会发送演示要求和已选的 2 份素材（含图片预览）。`.
  - `drops the workspace heading`: there is no heading `从素材生成整套 PPT`.
- [ ] **Step 2: Run.** `npx vitest run tests/deck-toolbar.test.tsx`. Expected: FAIL.
- [ ] **Step 3: Implement.** Then update the listed tests: open 模板, 样式 or 尺寸 before the controls they use, and query toolbar items from `screen`, not from the 整稿预览 region.
- [ ] **Step 4: Verify.** `npm test` passes in full.
- [ ] **Step 5: Commit:** "Move deck settings and whole-draft tools into a PowerPoint toolbar".

### Task 4: Plan rows

**Files:**

- Modify: `src/components/SlidePlan.tsx` and `src/components/deck-generator.css` (the `.slide-plan-card*` rules become `.slide-plan-row*`).
- Test: `tests/slide-plan-editor.test.tsx` (add one test).

**Interfaces:**

- **Consumes:** `AutoGrowTextarea`.
- **Produces:** the same `SlidePlan` props.
- **Markup:**
  - `ol.slide-plan-rows`: one `li.slide-plan-row` per slide, in this order:
    1. the number;
    2. 结论 (input);
    3. 版式 (select);
    4. 数据 or 图片 when the layout needs them;
    5. 要点 (an `AutoGrowTextarea`, 1–4 rows);
    6. the actions: up, down, add after and remove, as compact icon buttons.
  - A row is one line of fields when the plan has at least 760px (a container query on `.slide-plan`, not the viewport). Narrower, it wraps to two lines. At 960 the main column is about 610px, so rows wrap there.
  - The header (页面规划, 演示稿标题) and the footer (按规划生成整套 PPT, 重新规划, 恢复上一版规划) stay. All accessible names are unchanged.

- [ ] **Step 1: Write the failing test** `shows each planned slide as one row`: each `listitem` of the plan contains its `第 N 页结论` input before its `第 N 页版式` select, and the list has class `slide-plan-rows`.
- [ ] **Step 2: Run.** `npx vitest run tests/slide-plan-editor.test.tsx`. Expected: the new test fails.
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Verify.** `npm test` passes.
- [ ] **Step 5: Commit:** "Show the slide plan as compact rows".

### Task 5: The stage and the slide inspector

**Files:**

- Modify: `src/components/DeckGenerator.tsx` and `presentation.css`.
- Tests: `tests/deck-stage.test.tsx` (new). Update `deck-slide-types.test.tsx`, which opens 编辑本页文字与备注.

**Interfaces:**

- **Consumes:** `Filmstrip`, `SlideInspector`, `deckFindings` (from `DeckReview.tsx`) and `useWideLayout`.
- **Produces:** inside `section.draft-preview` (`整稿预览`), the internal grid areas `"head head" "stage inspector" "bar bar"` on desktop (columns `minmax(0, 1fr) 300px`):
  - **head:** h2 整稿预览, the count, 文件标题, and the outdated warning as a `MessageBar` (`warning`).
  - **stage:**
    - In the pane, the filmstrip comes first. On desktop it comes after the slide, following `useWideLayout()`.
    - The large `SlideCanvas` figure 第 N 页预览.
    - The navigator: 预览页面, 上一页 and 下一页.
    - The help line 预览按导出版式绘制….
  - **inspector:** `SlideInspector` titled `修改第 N 页`, in this order:
    1. 版式：{LAYOUT_LABELS[layout]};
    2. 检查结果, a list of `deckFindings(draft)` reasons for this slide, shown only when there are some;
    3. `SlideRefinement` (优化本页内容) and 撤销本页优化 — these are the findings' fixes;
    4. the slide's fields with today's names and limits: 页面标题, 副标题, 要点 or 目录项, columns, 推荐方案, metrics, steps, 演讲备注;
    5. 来源：…;
    6. 本页背景;
    7. 调整页序或移除本页;
    8. 撤销移除页面.

- [ ] **Step 1: Write the failing tests** in `tests/deck-stage.test.tsx`:
  - `shows this slide's findings in the inspector`: with the demo deck, on a slide without notes, the inspector lists `补充演讲备注` under the heading `检查结果`.
  - `moves through slides with the arrow keys`: ArrowRight on the current thumbnail shows the figure `第 2 页预览`.
  - `shows the slide fields without another disclosure`: `页面标题` is in the inspector, and there is no text `编辑本页文字与备注`.
  - `names the slide's layout`: the inspector shows `版式：` followed by the layout label.
- [ ] **Step 2: Run.** `npx vitest run tests/deck-stage.test.tsx`. Expected: FAIL.
- [ ] **Step 3: Implement.** Then update `deck-slide-types.test.tsx`, which reaches the fields without the old disclosure.
- [ ] **Step 4: Verify.** `npm test` passes.
- [ ] **Step 5: Commit:** "Show the selected slide large with a filmstrip and a slide inspector".

### Task 6: The insert bar

**Files:**

- Modify: `src/components/DeckGenerator.tsx` and `presentation.css`.
- Tests: `tests/deck-insert-bar.test.tsx` (new). Update `presentation-insert.test.tsx` and `presentation-draft-flow.test.tsx`, where actions moved into the menu.

**Interfaces:**

- **Consumes:** `InsertBar`.
- **Produces:** the bar sits in the `bar` area, `position: sticky; bottom: 0`.
  - **Label:** 使用这份草稿.
  - **Note**, by capability (exact copy):
    - insert and selected: `插入时以 PowerPoint 中选中的页为准，之后的页面顺延。` / `Inserts after the slide selected in PowerPoint; later slides move down.`
    - insert only: `新页面添加在当前演示稿末尾。` / `New slides go at the end of the open presentation.`
    - no insert: today's `此入口无法将完整页面插入当前稿……`.
  - **Download:** 下载完整 PPT.
  - **Primary:** 插入到选中页后 if insert and selected; else 插入当前演示稿末尾 if insert; else 在 PowerPoint 中打开 if create; else none.
  - **Menu** (更多使用方式): 插入当前演示稿末尾, 在 PowerPoint 中打开 and 在工作副本中继续编辑, each where its capability exists and it isn't the primary.
  - **Confirm slot:** today's confirm text with 确认插入 N 页 and 返回预览.
    - When the insert came from the menu, 返回预览 returns focus to the split toggle; otherwise to the primary.
    - 已检查现有页面，重新选择插入位置 shows here when `appended === 'check'`.
  - **Disabled rules** are today's: `busy || outdated || Boolean(appended)` for inserting, and `busy || outdated` for the rest.
  - **Covered fields:** inside `.draft-preview`, focusable elements get `scroll-margin-bottom` equal to the bar's height, so focus never lands under it.

- [ ] **Step 1: Write the failing tests** in `tests/deck-insert-bar.test.tsx`:
  - `offers the main insert and the other ways behind the split button`: with insert and selected, the primary is `插入到选中页后`. The menu `更多使用方式` has `插入当前演示稿末尾` and `在工作副本中继续编辑`.
  - `falls back to append when nothing is selected`: with insert only, the primary is `插入当前演示稿末尾`.
  - `returns focus to the split toggle after 返回预览`: choose `插入当前演示稿末尾` from the menu, then click `返回预览`. The toggle has focus.
  - `disables inserting while busy, outdated or already inserted`: after a confirmed insert, the primary is disabled and the menu item `插入当前演示稿末尾` has `aria-disabled="true"`.
- [ ] **Step 2: Run.** `npx vitest run tests/deck-insert-bar.test.tsx`. Expected: FAIL.
- [ ] **Step 3: Implement.** Remove the old 使用这份草稿 block. Update the two listed tests.
- [ ] **Step 4: Verify.** `npm test` passes.
- [ ] **Step 5: Commit:** "Pin an insert bar with a split button to the deck preview".

### Task 7: Edit slides on the new system

**Files:**

- Modify: `src/components/PresentationEdit.tsx` and `presentation.css`.
- Tests: `tests/presentation-edit-layout.test.tsx` (new). Update existing edit tests only where a notice became a `MessageBar` or a button moved.

**Interfaces:**

- **Consumes:** `InsertBar` and `MessageBar`.
- **Produces:**
  - **Toolbar:** `div.ppt-toolbar[role=group][aria-label=页面工具]`, first in the flow once slides are read. It holds 直接改文字 (`ExistingSlideTextEditor`), 快速换主题 (`ThemeDesigner`), and 优化布局 with its sheet. These move out of `.ppt-editor-actions`. Add `.ppt-text-tool` and the 优化布局 wrapper to the toolbar's `display: contents` list.
  - **Compose:**
    - It keeps the file actions, 页面范围, 读取页面与对象 / 重新读取页面, the scope line, 查看读取范围与检查结果, 编辑要求, 生成局部修改方案, `SlideTools` and the batch tools.
    - The two `.notice.warning` paragraphs become `MessageBar intent="warning"`.
    - The heading 编辑现有 PPT and its description go. 编辑生成稿工作副本 stays.
  - **Apply bar:** in 改动预览, the apply row and its confirm become an `InsertBar`:
    - label 应用改动;
    - primary 应用所选 N 项改动;
    - download 下载原稿备份, where offered;
    - no alternatives;
    - the confirm, 确认应用改动 / 返回检查, in the confirm slot.

- [ ] **Step 1: Write the failing tests:**
  - `puts the slide tools in a toolbar`: after 读取页面与对象, the group `页面工具` contains `直接改文字`, `快速换主题` and `优化布局`.
  - `pins the apply bar`: the group `应用改动` contains `应用所选 1 项改动`.
  - `shows read warnings as message bars`: when the host can't read, the status carries the open-a-copy hint.
- [ ] **Step 2: Run.** `npx vitest run tests/presentation-edit-layout.test.tsx`. Expected: FAIL.
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Verify.** `npm test` passes.
- [ ] **Step 5: Commit:** "Put Edit slides on the PowerPoint toolbar and apply bar".

### Task 8: Charts on the new system

**Files:**

- Modify: `src/components/DataChart.tsx` and `presentation.css`.
- Tests: `tests/data-chart-layout.test.tsx` (new). Update `presentation-insert.test.tsx` (the chart case) if a button moved.

**Interfaces:**

- **Consumes:** `InsertBar` and `MessageBar`.
- **Produces:**
  - **Compose:** it loses its heading and description, and keeps every field. The parse error becomes `MessageBar intent="warning"`.
  - **图表预览 region:** the chart, the rows line, 核对实际图表数据 and the refine box, then an `InsertBar`:
    - label 使用这张图表;
    - download 下载图表 PPT;
    - primary 插入可编辑图表 / 已尝试插入，请检查末尾 where insert exists;
    - no alternatives.
  - **Confirm slot:** 插在第几页之后 followed by today's confirm (确认插入图表页 / 返回预览).

- [ ] **Step 1: Write the failing tests:**
  - `pins the chart's insert bar`: the group `使用这张图表` contains `下载图表 PPT` and `插入可编辑图表`.
  - `drops the chart heading`: there is no heading `把数据变成可编辑图表`.
- [ ] **Step 2: Run.** `npx vitest run tests/data-chart-layout.test.tsx`. Expected: FAIL.
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Verify.** `npm test` passes.
- [ ] **Step 5: Commit:** "Put Charts on the PowerPoint layout and insert bar".

### Task 9: End-to-end checks, docs, bundle and gallery

**Files:**

- Create: `tests/e2e/ppt-layout.spec.ts`.
- Modify:
  - e2e specs that open 字体与主题 or use moved controls (find them with `grep -rn "字体与主题\|编辑本页文字与备注\|插入当前演示稿末尾\|关闭 PPT 提示" tests/e2e`);
  - `DESIGN.md` (Layout, Navigation, a new PowerPoint section).

- [ ] **Step 1: Write the failing e2e tests** in `tests/e2e/ppt-layout.spec.ts`:
  - `${language} ${width}px ${workflow}: fits`. For `zh-CN` and `en` at 320 and 420 across 素材生成, 编辑现有 and 数据图表:
    - 素材生成: generate the demo deck from a brief.
    - 编辑现有: read the slides, fill 编辑要求 and generate the demo edit proposal.
    - 数据图表: paste the placeholder data.
    - Then `scrollWidth <= innerWidth`, and the visible bar (`使用这份草稿`, `应用改动` or `使用这张图表`) ends at or above `innerHeight`.
  - `desktop puts sources, the slide and its inspector side by side`, at 1280 and at 960, after generating:
    - `演示要求`'s right edge is left of the figure `第 1 页预览`;
    - the region `修改第 1 页`'s left edge is right of the figure;
    - the group `整稿工具` is above all three;
    - at 960 the figure is at least 320px wide.
  - `desktop puts each workflow's inputs beside its result`: at 1280, for 编辑现有 (after the proposal), `编辑要求` is left of the region `改动预览`. For 数据图表 (pasted data), `含表头的数据` is left of the region `图表预览`.
  - `the insert bar does not cover a focused field`: at 360 after generating, open `修改第 1 页` and focus `演讲备注`. Its bottom is at or above the top of `使用这份草稿`.
  - `keyboard through a tool panel`: Tab to `样式`, press Enter, then Escape. The panel is gone and `样式` has focus. WebKit is skipped, as for the other keyboard tests.
- [ ] **Step 2: Run.** `npx playwright test tests/e2e/ppt-layout.spec.ts --trace off`. Expected: FAIL until the CSS and DOM order hold; fix CSS until they pass.
- [ ] **Step 3: Update the moved controls in the existing e2e specs, and write the DESIGN.md prose.**
- [ ] **Step 4: Run everything.**
  - `npm test`.
  - `npx playwright test --trace off`. Only the existing WebKit keyboard skips remain.
  - `npm run test:pages`.
  - `npm run format:check`.
  - `npm run build`: JS + CSS gzip at most 365.1 KB.
  - The offline build: exit 0.
- [ ] **Step 5: Gallery.** Add a Phase 3 section to the same private gallery page: before (Phase 2) and after, at 360 and 1280, for:
  - Create from files with no deck, with a plan, and with a deck;
  - an open tool panel;
  - the insert menu;
  - Edit slides after reading;
  - Charts with pasted data.
- [ ] **Step 6: Commit:** "Check the PowerPoint layout end to end and describe it".

## After the last task

1. Final whole-branch review: a self-review against the package (no subagents, by the user's preference), then the advisor.
2. Push, and open the PR against `feat/redesign-word-excel`, titled "Redesign phase 3: PowerPoint toolbar, columns, filmstrip, inspector and insert bar". In the body:
   - it is part 3 of 4;
   - nothing has been checked in real PowerPoint;
   - the deferred minors;
   - no private links.
