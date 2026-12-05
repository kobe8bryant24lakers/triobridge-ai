# Workbench Redesign, Phase 2: Word and Excel Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking. The user chose inline execution (superpowers:executing-plans), with no subagents.

**Goal:** Rebuild the Word and Excel workbench body (also used by PowerPoint's Text mode) as one Office-style column. It gets:
- a source row;
- instructions with quick chips;
- a result with a tracked-changes markup view and a local figure check;
- a compact refine input;
- a pinned action footer with a split button;
- an Office-style confirm dialog.

**Architecture:**
- The diff and the figure check are pure modules in `src/core/` with their own tests.
- The new base controls land in `src/ui/`: `MenuList`, extracted from `MenuButton`; `SplitButton`, `Chip`, `Dialog` and `AutoGrowTextarea`.
- The Workbench body is split into components in `src/components/workbench/`.
- The Workbench keeps all state and every model and Office call. The new components only render and report events.

**Tech Stack:** React 19, TypeScript 7, Vite 8, Vitest and Testing Library (jsdom), Playwright (Chromium and WebKit).

**Spec:** `docs/superpowers/specs/2026-12-04-workbench-redesign-design.md`, the sections "Word and Excel", "Markup view", "Figure check", "Copy rules" and "Testing". Phase 1's plan (`2026-12-04-workbench-redesign-phase1.md`) holds the tokens and controls this builds on.

## Global Constraints

- **Phase 1 rules still hold:** tokens only in CSS (`tests/design-tokens.test.ts`); 4px corners; weights 400 and 600; Fluent icons through `src/ui/icons.tsx`; 32 and 36px controls; focus ring 2px `--brand`.
- **Safari 15:** no regex lookbehind (`(?<=`, `(?<!`) in any `src/` file, because the build targets `safari15`. A test enforces it.
- **No prompt change:**
  - `buildMessages`, `buildEditingFollowUp`, `appendEditingTurn`, `reportMessages` and the other prompt builders get exactly what they get today.
  - Follow-ups use the model's own `result`.
  - The merged markup text goes only to `prepare`, copy, download and the confirm dialog.
- **Chinese names of surviving controls are unchanged.** English follows the spec's wording in sentence case. The renames, and only these:

  | Control | Chinese | English |
  |---|---|---|
  | Read button before a read | 读取选区 / 读取示例选区 (kept) | Read selection / Read sample selection |
  | Read button after a read | **重新读取** (new name) | Read again |
  | Show or hide the source text | **显示原文 / 收起原文** (new) | Show text / Hide text |
  | Generate before a result | 生成预览 (kept) | Generate |
  | Generate with a result (icon button) | **重新生成** (new) | Generate again |
  | Result heading (the region keeps the name 结果预览) | **草稿 / 回答 / 公式 / 报告 / 新工作表 / 大纲** | Draft / Answer / Formula / Report / New sheet / Outline |
  | Markup view switch (radiogroup 视图 / View) | **修订 / 最终稿** (new) | Markup / Final |
  | Change menu items | **接受 / 拒绝** (new) | Accept / Reject |
  | Word text, main write | 替换已读取选区 → **替换选区** | Replace selection |
  | Word report, main write | 插入排版报告 → **插入报告** | Insert report |
  | Excel formula with a target | **写入 {address}**; without one, 写入选中单元格 (kept) | Write to {address} / Write to selected cell |
  | Split button toggle | **更多写入方式** (new) | More ways to write |
  | Discard | **放弃草稿** (new) | Discard |
  | Try again after a failure or stop | **重试** (new) | Try again |
  | Refine history summary | 查看 N 轮编辑记录 → **历史（N）** | History (N) |
  | Confirm dialog title | 确认写入 → **the action as a question** (below) | the action as a question |
  | Confirm dialog buttons | 返回检查 / 确认写入 (kept) | Back to review / Write |

- **Kept names (do not rename):** 参考内容, 具体要求, 补充要求, 目标语言, 停止, 先列提纲, 结果预览 (region), 结果内容 (region), 编辑, 完成编辑, 取消本轮编辑, 编辑结果, 可视化编辑, 编辑 JSON, 复制, 下载文本, 下载 JSON, 插入到光标处, 创建新工作表, 创建幻灯片, 继续调整, 发送修改要求, 清空编辑对话, 已写入, 旧预览, 公式目标, 固定演示样例 · 未调用 AI.
- **Insert keeps "插入到光标处 / Insert at cursor".** The Word bridge inserts at the range's end, so the spec's "Insert below" would describe it wrongly.
- **Confirm dialog titles, by write kind:**
  - replace: 替换选区？ / Replace the selection?
  - insert: 插入到光标处？ / Insert at the cursor?
  - formula: 写入公式？ / Write the formula?
  - document: 插入报告？ / Insert the report?
  - table: 创建新工作表？ / Create the new sheet?
  - slides: 创建幻灯片？ / Create the slides?
- **Bundle:** at most 12 KB gzip over Phase 1. Phase 1's figure is JS 338.57 KB + CSS 10.06 KB, so the cap is 360.6 KB total.
- **Stacking:** branch `feat/redesign-word-excel`, PR against `feat/redesign-foundation`.
- **Commits** end with `Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>`. No model identifiers. Plain separate git commands in this worktree.

## Review Focus

1. **Word's `\r` paragraph breaks against model `\n`.**
   - Without normalisation every paragraph becomes a change.
   - Expect: the same text with different line endings has zero changes.
   - Pinned by Task 1, `ignores line-ending differences`.
2. **Unrelated or huge texts (30,000 CJK characters) must not freeze the pane.**
   - Expect: the diff returns within about a second, with Markup off and a reason.
   - Pinned by Task 1, `gives up quickly on unrelated long texts`.
3. **Writing what the person reviewed.**
   - With changes rejected, the confirm dialog, copy, download and the write all use the merged text.
   - With all accepted, they use the model's `result` exactly. With all rejected, writing is disabled.
   - Pinned by Task 6, `writes the merged text`, and `rejecting every change disables writing`.
4. **Focus after the split menu.**
   - Choosing an alternative opens the dialog. "Back to review" returns focus to the split button's toggle (the menu item no longer exists), in WebKit too.
   - Pinned by Task 7, `returns focus to the split toggle after Back to review`.
5. **Chinese input in the instruction box.** Ctrl/⌘+Enter generates, except while an IME composition is active.
   - Pinned by Task 4, `does not generate on Ctrl+Enter during composition`.

---

## File map

**Create:**

| File | Holds |
|---|---|
| `src/core/markup.ts` | Tokenizer, diff, changes, merge |
| `src/core/figures.ts` | Figure extraction and checks |
| `src/ui/MenuList.tsx` | The menu list and its keyboard handling, extracted from `MenuButton` |
| `src/ui/SplitButton.tsx` | Split button |
| `src/ui/Chip.tsx` | Chip |
| `src/ui/Dialog.tsx` | Office-style modal dialog |
| `src/ui/AutoGrowTextarea.tsx` | A textarea that grows from 1 to N lines |
| `src/components/workbench/SourceRow.tsx` | Source row |
| `src/components/workbench/Instructions.tsx` | Instructions, chips and the Generate control |
| `src/components/workbench/ResultPanel.tsx` | Result header, states and checks |
| `src/components/workbench/MarkupView.tsx` | Tracked-changes view |
| `src/components/workbench/ActionFooter.tsx` | Pinned footer |
| `src/components/workbench/chips.ts` | Chips per task |
| `src/components/workbench/workbench.css` | Styles for the above, imported from `styles.css` |

New tests:
- `tests/markup.test.ts`
- `tests/figures.test.ts`
- `tests/ui-controls-2.test.tsx`
- `tests/workbench-compose.test.tsx`
- `tests/workbench-result.test.tsx`
- `tests/workbench-markup.test.tsx`
- `tests/workbench-footer.test.tsx`

**Modify:**
- Components: `src/ui/MenuButton.tsx`, `src/components/Workbench.tsx`, `src/components/ConfirmWrite.tsx`, `src/components/EditingConversation.tsx`.
- Styles: `src/styles.css`, `src/shell/shell.css`.
- Docs: `DESIGN.md` (components prose).
- The tests named in each task.

---

### Task 1: Markup diff

**Files:** Create `src/core/markup.ts`. Test `tests/markup.test.ts`.

**Interfaces:**

- Produces:
  - `normalizeLines(text: string): string`: replaces `\r\n` and `\r` with `\n`.
  - `tokenize(text: string): string[]`, applied after `normalizeLines`. Concatenating the tokens gives the normalised text back. One token each for:
    - a Latin word (`[A-Za-z]+` with inner `'`/`’`);
    - a number, with its decimal and thousands marks and a trailing `%`/`‰`;
    - each CJK, kana or Hangul character;
    - each run of spaces or tabs;
    - each `\n`;
    - each other character.
  - `interface MarkupChange { id: number; removed: string; added: string }`
  - `type MarkupPart = { kind: 'same'; text: string } | { kind: 'change'; change: MarkupChange }`
  - `interface Markup { parts: MarkupPart[]; changes: MarkupChange[] }`
  - `markupOf(before: string, after: string, maxEdits = 4000): Markup | undefined`
    - Myers O(ND) over tokens, after trimming the common prefix and suffix.
    - `undefined` when the edit count passes `maxEdits`.
    - Runs of non-equal tokens make one change, followed by a cleanup: an equality between two changes merges into them when its length in characters is at most the longer side of each neighbouring change (diff-match-patch's semantic rule).
    - `id`s are 0..n-1 in order.
  - `mergeMarkup(markup: Markup, rejected: ReadonlySet<number>): string`: equal text, plus `added` for accepted changes and `removed` for rejected ones.

- [ ] **Step 1: Write the failing tests** in `tests/markup.test.ts`:
  - `tokenizes Latin words, spaces and punctuation`: `tokenize("Hello, world's end.")` equals `['Hello', ',', ' ', "world's", ' ', 'end', '.']`.
  - `tokenizes CJK one character at a time and keeps numbers whole`: `tokenize('共18,000人，增长41.7%')` equals `['共', '18,000', '人', '，', '增', '长', '41.7%']`.
  - `round-trips every text`: for five samples (Latin, CJK, mixed, numbers, blank lines), `tokenize(x).join('')` equals `normalizeLines(x)`.
  - `ignores line-ending differences`: `markupOf('一\r二\r\n三', '一\n二\n三')!.changes` has length 0.
  - `finds a word change`: `markupOf('The cat sat.', 'The dog sat.')!.changes` equals `[{ id: 0, removed: 'cat', added: 'dog' }]`.
  - `groups a rewritten phrase into one change`: rewriting "We will allow more time for group practice" to "We'll give group practice more time" gives at most 3 changes.
  - `merging keeps the result or the source`:
    - with an empty rejected set, `mergeMarkup(m, new Set())` equals `normalizeLines(after)`;
    - with every id rejected, it equals `normalizeLines(before)`. Check both for a CJK pair and a Latin pair.
  - `merges a partial choice`: `markupOf('A b C', 'X b Y')` with id 1 rejected merges to `'X b C'`.
  - `gives up quickly on unrelated long texts`: two different random 30,000-character CJK strings (seeded) return `undefined` in under 1,500ms.
  - `handles a 30,000-character rewrite with a few edits fast`: 30,000 characters with 10 edits give 10 changes in under 500ms.
  - `uses no regex lookbehind in src`: no `.ts` or `.tsx` file under `src/` contains `(?<=` or `(?<!`.

- [ ] **Step 2: Run them.** `npx vitest run tests/markup.test.ts`. Expected: FAIL (module missing).

- [ ] **Step 3: Implement `src/core/markup.ts`.** The tokenizer uses a sticky regex with alternatives, without lookbehind. Myers keeps one `V` array per `d` only up to `maxEdits`, so memory stays bounded.

- [ ] **Step 4: Verify.** `npx vitest run tests/markup.test.ts`. Expected: 11 passed.

- [ ] **Step 5: Commit:** "Add a token diff for the tracked-changes view".

### Task 2: Figure check

**Files:** Create `src/core/figures.ts`. Test `tests/figures.test.ts`.

**Interfaces:**

- Produces:
  - `extractFigures(text: string): { key: string; shown: string }[]`, distinct, in order.
    - Full-width digits, `．` and `％` become ASCII.
    - A comma followed by exactly three digits is a thousands mark and is removed.
    - `key` is `String(Number(digits))` with any `%`/`‰` dropped. `shown` is the figure as written.
    - Digits directly preceded or followed by an ASCII letter are not figures (`A1`, `B6`, `5G`).
    - Signs are ignored. No lookbehind: the neighbours are checked by index.
  - `interface FigureCheck { sourceCount: number; missing: string[]; added: string[] }` (`missing` and `added` are `shown` values).
  - `checkFigures(input: { result: string; source: string; reference: string; keep: boolean }): FigureCheck`
    - `missing` is source figures absent from the result, only when `keep`.
    - `added` is result figures absent from `source + reference`.

- [ ] **Step 1: Write the failing tests** in `tests/figures.test.ts`:
  - `extracts and normalises figures`: `extractFigures('共 18 人，收入 1,234.50 万，占 41.7%；２０２５年')` gives the keys `['18', '1234.5', '41.7', '2025']` and the shown values `['18', '1,234.50', '41.7%', '２０２５']`.
  - `skips digits attached to letters`: `extractFigures('单元格 B6 和 A1:C4，5G 网络')` is `[]`.
  - `splits a Chinese comma list`: `extractFigures('18，24，30')` gives the keys `['18', '24', '30']`.
  - `reports kept figures for a rewrite`: `checkFigures({ source: 'Ran 18, 24 and 30 sessions', result: '18, 24 and 30 sessions ran', reference: '', keep: true })` equals `{ sourceCount: 3, missing: [], added: [] }`.
  - `reports missing and added figures`: source `'18 人'` and result `'20 人，增长 41.7%'` with `keep: true` give `missing: ['18']` and `added: ['20', '41.7%']`.
  - `counts the instructions and files as source`: `reference: '目标 41.7%'` removes `41.7%` from `added`.
  - `checks 30,000 characters quickly`: under 200ms. The spec's target is 50ms; the cap is generous for CI.

- [ ] **Step 2: Run them.** `npx vitest run tests/figures.test.ts`. Expected: FAIL.

- [ ] **Step 3: Implement `src/core/figures.ts`.**

- [ ] **Step 4: Verify.** `npx vitest run tests/figures.test.ts tests/markup.test.ts`. Expected: all passed. The no-lookbehind test covers this file too.

- [ ] **Step 5: Commit:** "Add a local figure check for drafts and reports".

### Task 3: Base controls: MenuList, SplitButton, Chip, Dialog, AutoGrowTextarea

**Files:**
- Create: `src/ui/MenuList.tsx`, `src/ui/SplitButton.tsx`, `src/ui/Chip.tsx`, `src/ui/Dialog.tsx`, `src/ui/AutoGrowTextarea.tsx`.
- Modify: `src/ui/MenuButton.tsx` (use `MenuList`; add `variant: 'primary'` and `triggerRef`), `src/ui/controls.css`.
- Test: `tests/ui-controls-2.test.tsx`. `tests/ui-controls.test.tsx` must stay green, unchanged.

**Interfaces:**

- `MenuList(props: { entries: MenuEntry[]; label: string; id?: string; initialFocus: 'checked' | 'first' | 'last'; onClose: (returnFocus: boolean) => void; className?: string; style?: CSSProperties })`
  - It renders the `role="menu"` element, focuses the start item in a layout effect, and keeps the arrow, Home, End, Enter, Space, Escape and Tab behaviour and the outside-pointerdown close.
  - Calling `onClose(true)` asks the owner to return focus; the owner does the focusing.
- `MenuButton` keeps its props.
  - It adds `variant: 'subtle' | 'secondary' | 'primary'`.
  - It adds `triggerRef?: Ref<HTMLButtonElement>`, which exposes the trigger.
- `SplitButton(props: { label: string; icon?: ReactNode; onClick: (event: MouseEvent<HTMLButtonElement>) => void; disabled?: boolean; menuLabel: string; entries: MenuEntry[]; menuDisabled?: boolean; toggleRef?: Ref<HTMLButtonElement> })`
  - It renders a primary `Button`, then a primary icon-only `MenuButton` (`ChevronDown`) named `menuLabel`, with `align='end'`.
  - The two halves share one border radius pair (left and right).
  - When `entries` is empty, only the primary button renders.
- `Chip(props: { label: string; onClick: () => void; disabled?: boolean })`: a `type="button"` with class `ui-chip`, 28px tall.
- `Dialog(props: { title: string; children: ReactNode; footer: ReactNode; busy?: boolean; onCancel: () => void; initialFocus?: RefObject<HTMLElement | null>; returnFocus?: HTMLElement | null; className?: string })`
  - It moves ConfirmWrite's behaviour as is: `showModal`, the Tab cycle over `button:not(:disabled), [tabindex="0"], input[type="radio"]:checked:not(:disabled)`, Escape calling `onCancel` unless `busy`, and focus restored to `returnFocus` (else the previous active element) through `requestAnimationFrame` on unmount.
  - The `<dialog>` is named by its `<h2>` title.
- `AutoGrowTextarea(props: TextareaHTMLAttributes<HTMLTextAreaElement> & { minRows?: number; maxRows?: number; ref?: Ref<HTMLTextAreaElement> })`
  - Defaults are 1 and 4. It sets `rows` from the content's line count, capped at `maxRows`, and scrolls beyond that.
  - Line count is used, not `scrollHeight`, so jsdom behaves.

- [ ] **Step 1: Write the failing tests** in `tests/ui-controls-2.test.tsx`:
  - `SplitButton runs the main action and offers the others`:
    - clicking the primary calls `onClick` once;
    - the toggle has `aria-haspopup="menu"` and the name `menuLabel`;
    - opening it and pressing Enter on the second item calls that entry's `onSelect`;
    - focus then returns to the toggle.
  - `SplitButton exposes its toggle through toggleRef`: `ref.current` is the toggle button.
  - `SplitButton without alternatives is a plain button`: there is no toggle.
  - `Chip is a button named by its label`.
  - `Dialog is named by its title, traps Tab and closes on Escape`:
    - the role `dialog` has the name of the title;
    - Tab cycles between its two footer buttons;
    - Escape calls `onCancel`, and doesn't while `busy`.
  - `Dialog returns focus to returnFocus when closed`.
  - `AutoGrowTextarea grows with lines up to maxRows`: values with 1, 3 and 9 lines give `rows` 1, 3 and 4.
  - Also run `tests/ui-controls.test.tsx`. All 11 existing MenuButton, Tabs, Segmented and MessageBar tests pass unchanged after the `MenuList` extraction.

- [ ] **Step 2: Run them.** `npx vitest run tests/ui-controls-2.test.tsx`. Expected: FAIL.

- [ ] **Step 3: Implement.** Extract `MenuList` first and run `tests/ui-controls.test.tsx` (11 passed), then add the rest.
  - Styles go in `controls.css`: chips use `--surface`, a 1px `--line` border, a 4px radius and 13px text.
  - The split toggle is 32px wide, with a 1px `--on-brand` divider at 30% opacity, written as `color-mix` free: use a `box-shadow: inset 1px 0 0 var(--brand-hover)`.

- [ ] **Step 4: Verify.** `npx vitest run tests/ui-controls-2.test.tsx tests/ui-controls.test.tsx tests/design-tokens.test.ts`. Expected: all passed.

- [ ] **Step 5: Commit:** "Add the split button, chip, dialog and growing input".

### Task 4: Compose column: source row, instructions, chips and Generate

**Files:**
- Create: `src/components/workbench/SourceRow.tsx`, `src/components/workbench/Instructions.tsx`, `src/components/workbench/chips.ts`, `src/components/workbench/workbench.css` (imported from `src/styles.css` after `shell.css`).
- Modify: `src/components/Workbench.tsx`, the compose `<section>` (about lines 883–1156): remove the task description, the old source heading, the old generate row and its CSS.
- Tests:
  - new `tests/workbench-compose.test.tsx`;
  - update `tests/workbench-focus.test.tsx` (the second generation uses 重新生成);
  - update every test that reads twice, or generates with a result present (found by running the suite; fix only those).

**Interfaces:**

- `SourceRow(props)`, with these props:
  - `summary: string` is the snapshot label plus ` · {n} 字符 / {n} characters`. With nothing read, it is the one-sentence hint for the host and task (below).
  - `formulaTarget?: string`: for the formula task, the target line `公式目标：… / Formula target: …`. Before generating it reads `在 Excel 中选中放公式的单元格 / select the cell in Excel`.
  - `readLabel: string` (读取选区 / 读取示例选区 / 重新读取), `reading: boolean`, `canRead: boolean`, `onRead()`.
  - `expanded: boolean` and `onToggle()`. The toggle is a button with `aria-expanded` and `aria-controls="source-text"`, named 显示原文 / 收起原文.
  - `children` is the existing source `<textarea id="source-text">`, labelled 参考内容. It stays mounted and is hidden when collapsed, with the `hidden` attribute.
- **Expanded rule:** open while the source is empty or typed, and closed after a read. The person can toggle it, and the choice lasts until the next read.
- **Hints:**
  - Word, needing a source: `在 Word 中选中文字，然后点「读取选区」，或直接粘贴。 / Select text in Word, then choose Read selection, or paste it here.`
  - Excel: `在 Excel 中选中数据，然后点「读取选区」。 / Select data in Excel, then choose Read selection.`
  - PowerPoint: `在幻灯片中选中文字，然后点「读取选区」，或直接粘贴。 / Select text on a slide, then choose Read selection, or paste it here.`
  - Tasks without `needsSource`: `可选：读取选区作为参考。 / Optional: read a selection as reference.`
  - In demo mode, the read button's demo name appears in the hint.
- `chips.ts`: `chipsFor(taskId: string, host: HostKind): { label: string; text: string }[]`, using `t()`.

  | Task | Chips (zh label → inserted text; en label → text) |
  |---|---|
  | Word rewrite, PowerPoint rewrite | 更简短→更简短 / Shorter→Make it shorter; 更正式→更正式 / More formal→Make it more formal; 通俗易懂→用通俗的说法 / Plain language→Use plain language; 保留术语→保留我的术语 / Keep my terms→Keep my terms |
  | summarize | 一句话→一句话概括 / One sentence→Summarize in one sentence; 要点列表→用要点列出 / Bullets→Use bullet points; 只列行动项→只列行动项 / Actions only→List actions only |
  | Word generate | 通知→写一份通知 / Notice→Write a notice; 邮件→写一封邮件 / Email→Write an email; 计划→写一份计划 / Plan→Write a plan |
  | Excel formula | 求和→求和 / Sum→Sum; 平均值→平均值 / Average→Average; 占总计百分比→占总计的百分比 / Percentage of total→Percentage of the total |
  | other tasks | [] |

  A chip sets the instruction to its text when the box is empty, or appends `；{text}` (zh) or `; {text}` (en), then focuses the box.
- `Instructions(props)` renders, in order:
  - the existing label (具体要求 or 补充要求 with 必填 or 可选);
  - an `AutoGrowTextarea id="instruction"` (`minRows` 2, `maxRows` 4), with today's placeholder and error wiring;
  - for translate, the 目标语言 select in place of chips, otherwise the chips;
  - the Generate control;
  - 先列提纲 for reports;
  - the blocker line;
  - the what-gets-sent note.
- **Generate control:**
  - With no result: the primary `Button` 生成预览 / Generate (`ref={generateButton}`).
  - With a result: an `IconButton` 重新生成 / Generate again, with the same ref.
  - While generating: a `Button` 停止 / Stop (`ref={stopButton}`) in the same place. The Workbench's existing focus code keeps working, because both refs stay.
- **Keyboard:** Ctrl+Enter or ⌘+Enter in the instruction box calls `generate()`, unless `event.nativeEvent.isComposing`, an active composition (tracked with composition events, as `EditingConversation` does) or `keyCode === 229`.
- **Report files:** the existing `MaterialsPicker` row stays under the source row for 结构化报告. Its toggle, 参考文件 · N 份已选, is the spec's "Files (N)" row. Restyle only; don't rename it.

- [ ] **Step 1: Write the failing tests** in `tests/workbench-compose.test.tsx`:
  - `shows the read selection as a summary and collapses the text`: after 读取选区 (an Office bridge returning a 20-character text), the summary has the label and `20 字符`, `显示原文` has `aria-expanded="false"`, and the source textarea is hidden. Clicking it shows the text.
  - `keeps the paste box open when nothing was read`: on first render the 参考内容 textarea is visible, and the hint names 读取选区.
  - `offers 重新读取 after a read`.
  - `fills and appends chips`: on the Word rewrite task, clicking 更简短 then 更正式 leaves the instruction `更简短；更正式`.
  - `swaps chips for the language select when translating`.
  - `generates with Ctrl+Enter`: Ctrl+Enter in the instruction box starts generation (the model mock is called once).
  - `does not generate on Ctrl+Enter during composition`: a `compositionstart`, then Ctrl+Enter with `isComposing`, doesn't call the model.
  - `turns Generate into Generate again and Stop`: before a result, 生成预览 is a primary button. While generating, 停止 is present and 生成预览 is not. With a result, 重新生成 is present and 生成预览 is not.
  - `shows the formula target in the source row`: on the Excel formula task with a demo bridge, the row says `在 Excel 中选中放公式的单元格`; after generating it shows the target label.

- [ ] **Step 2: Run them.** `npx vitest run tests/workbench-compose.test.tsx`. Expected: FAIL.

- [ ] **Step 3: Implement the components** and replace the compose section in `Workbench.tsx`. Remove the `task-description` paragraph and the `.source-heading`, `.source-meta` and `.generate-row` markup; their CSS goes too.

- [ ] **Step 4: Update the existing tests the change breaks.** Change only names in the table above. Then `npm test > <ws>/t4.log 2>&1; tail -5 <ws>/t4.log`. Expected: all passed.

- [ ] **Step 5: Commit:** "Rebuild the compose column with a source row, chips and one Generate control".

### Task 5: Result panel: header, states, checks and refine

**Files:**
- Create: `src/components/workbench/ResultPanel.tsx`.
- Modify: `src/components/Workbench.tsx` (the result `<section>`, about lines 1157–1552); `src/components/EditingConversation.tsx`, restyled for every caller (Workbench, DeckGenerator, DataChart, PresentationEdit).
- Tests: new `tests/workbench-result.test.tsx`; update tests that expect `查看 N 轮编辑记录` (the only rename here).

**Interfaces:**

- `ResultPanel(props)`, given:
  - `title`: from `resultTitle(task, host)`. That is `草稿 / Draft` for text output in Word and PowerPoint, `回答 / Answer` for text output in Excel, `公式 / Formula`, `报告 / Report`, `新工作表 / New sheet` and `大纲 / Outline`.
  - `count`, from today's `.result-summary` values, reworded:
    - `{n} 字符 / {n} characters`;
    - `{n} 节 · {m} 张表 / {n} sections · {m} tables` (the plural rule as today);
    - `{n} 行 · {c} 列 · {f} 个公式 / {n} rows · {c} columns · {f} formulas`;
    - `{n} 页 · {b} 条要点 / {n} slides · {b} bullets`;
    - the markup count (Task 6).
  - `status`: the 已写入 / 旧预览 / 待修正 tag, or none.
  - `provenance`: `固定演示样例 · 未调用 AI` or the model label.
  - `editControls`: the existing 编辑 / 完成编辑 / 取消本轮编辑 / 可视化编辑 / 编辑 JSON buttons, moved into the header as compact subtle buttons, with the same names and handlers.
  - `checks: ReactNode[]`.
  - `children`: the existing `result-content` region, unchanged inside.
- The region keeps `aria-label` 结果预览 and `ref={outputRef}`. The visible `<h2 id="result-heading">` is the title.
- **States:**
  - **Generating with no result:** one line, `正在生成… · {model short name}` (or `演示模型`), in a `role="status"` paragraph. Nothing else in the panel.
  - **Generating with a result:** the same line above the kept result.
  - **Empty and idle:** one sentence, `结果会显示在这里，写入前由你检查。 / Your result appears here for review before anything is written.` No icon or illustration. Remove `.empty-result`, `.preview-symbol` and `.flow-hint` and their CSS.
  - **Generation failed or stopped:**
    - a new Workbench state, `generationError: { text: string; stopped: boolean } | undefined`;
    - `generate()` and `makeReportPlan()` set it in place of `setNotice` in their `catch`, and clear it when they start;
    - the panel shows a `MessageBar` (`error`, or `info` when stopped) with a 重试 / Try again button that calls the same generate (a follow-up when the failure was a follow-up);
    - the previous result stays.
- **Checks row:**
  - **Figure check:** for `task.output === 'text'` and `'document'`, from `checkFigures`, with `keep` for task ids `rewrite` and `translate`. `source` is the text captured at generation (new state `generatedFrom: { source: string; instruction: string }`, set on success). `reference` is the instruction, plus for reports each material's `text` and `JSON.stringify(tables)`.
  - **Lines** (role `status`, `Info` or `CheckCheck` icon, muted, never an error colour):
    - `原文中的 {n} 个数字都已保留 / All {n} figures kept`;
    - `草稿缺少：{list} / Missing from the draft: {list}`;
    - `原文中没有：{list} / Not in your source: {list}`.
    - A list shows up to 8, then ` 等 {k} 个 / and {k} more`.
  - The existing dense-slides warning, `formatError` alert and outdated notice move into this row unchanged.
- **EditingConversation:**
  - one `AutoGrowTextarea` (`minRows` 1, `maxRows` 4), still labelled 继续调整 (visually hidden label), with the placeholder `提出修改… / Ask for a change…`;
  - an icon-only send button still named 发送修改要求;
  - the help line is dropped; the Enter/Shift+Enter and IME rules stay;
  - the history is a `<details>` summarised `历史（{n}） / History ({n})`, holding the rounds and the 清空编辑对话 button;
  - the stale and unavailable lines stay.

- [ ] **Step 1: Write the failing tests** in `tests/workbench-result.test.tsx`:
  - `titles the result by kind`: a Word rewrite shows the heading 草稿 and an Excel ask shows 回答. The region 结果预览 exists.
  - `shows one line while generating`: with a pending model call, the panel has `正在生成…` and the model's name, and no 结果内容 region.
  - `shows a failure in the result area with Try again`: with a rejected model call, an alert in the panel and 重试. 重试 calls the model again, and a previous result stays visible.
  - `shows the figure check`:
    - a rewrite whose result keeps every figure shows `原文中的 3 个数字都已保留`;
    - a draft with a new number shows `原文中没有：41.7%`.
  - `counts report figures from the files as source`: a report built from a file containing `1840` doesn't list `1840`.
  - `keeps the refine names in a compact form`: 继续调整, 发送修改要求 and the `历史（1）` summary exist after one result. 清空编辑对话 is inside the history.

- [ ] **Step 2: Run them.** `npx vitest run tests/workbench-result.test.tsx`. Expected: FAIL.

- [ ] **Step 3: Implement**, then fix only the tests this breaks: the history summary, and errors now in the result area.

- [ ] **Step 4: Verify.** `npm test > <ws>/t5.log 2>&1; tail -5 <ws>/t5.log`. Expected: all passed. Include the PowerPoint tests that use `EditingConversation`.

- [ ] **Step 5: Commit:** "Rebuild the result panel with states, figure checks and a compact refine".

### Task 6: Markup view with per-change accept and reject

**Files:**
- Create: `src/components/workbench/MarkupView.tsx`.
- Modify: `src/components/Workbench.tsx`, `src/components/workbench/ResultPanel.tsx`.
- Test: `tests/workbench-markup.test.tsx`.

**Interfaces:**

- **Availability:** `markupAvailable = task.id === 'rewrite' && Boolean(generatedFrom?.source.trim()) && !editing && wordMarkdownFormat(result) === null`.
  - Otherwise the switch is shown disabled, with a `title` and visible reason: `含格式的结果只显示最终稿 / Formatted results show the final version only`.
  - If `markupOf` returns `undefined`: `改动太多，无法逐处标注 / Too many changes to mark up`.
- **Data:**
  - `markup = useMemo(() => markupAvailable ? markupOf(generatedFrom.source, result) : undefined, [markupAvailable, generatedFrom, result])`. No recompute while editing, because `markupAvailable` is false then.
  - `rejected: Set<number>`, reset to empty whenever `result` changes (keyed by the result string).
  - `finalText = markup && rejected.size ? mergeMarkup(markup, rejected) : result`.
- **The write path uses `finalText`:**
  - `prepare()` for kinds `replace` and `insert` (Word and PowerPoint text);
  - `copy()` for text output;
  - `download()` for text output;
  - ConfirmWrite gets `writeValue = finalText` through `prepare`, as today.
  - Follow-ups still use `result`.
  - When `markup && rejected.size === markup.changes.length && markup.changes.length > 0`, writing is blocked: add it to `writeBlocked`.
- **View switch:**
  - `Segmented label="视图 / View"` with 修订 / Markup and 最终稿 / Final, in the result header.
  - The default is Markup when available. The choice lasts for the session.
  - Final renders `WordTextPreview text={finalText}` (Word) or the `pre` (PowerPoint).
- `MarkupView(props: { markup: Markup; rejected: ReadonlySet<number>; onDecide: (id: number, accept: boolean) => void })`:
  - Each part renders inline. A change is a `span` with `role="button"`, `tabIndex={0}`, `aria-haspopup="menu"` and `aria-expanded`.
  - When accepted, it contains `<del>` (old) and `<ins>` (new). Each gets a visually hidden prefix, `删除： / deleted: ` and `插入： / inserted: `.
  - When rejected, the old text shows plain, with a dashed underline and a hidden `（已拒绝） / (rejected)`.
  - Click, Enter or Space opens a `MenuList` (label `修改 {i}/{n} / Change {i} of {n}`) anchored under the span, with radios 接受 / Accept and 拒绝 / Reject. Choosing calls `onDecide` and returns focus to the span.
  - Text stays inline and wraps normally (spans, not inline-flex buttons).
  - CSS: `del` uses `--danger` with a line-through; `ins` uses `--brand` with an underline and no background.
- **Header count with markup:** `接受 {a} / {n} 处修改 / {a} of {n} changes`, or `{n} 处修改 / {n} changes` when all are accepted.

- [ ] **Step 1: Write the failing tests** in `tests/workbench-markup.test.tsx`. They use a Word Office bridge whose read text is `The cat sat on the mat.`, with the model returning `The dog sat on a mat.`
  - `shows tracked changes by default`: the radiogroup 视图 has 修订 checked. The view has two changes; the first contains `deleted: cat` / `删除：cat` and `插入：dog`. The header says `2 处修改`.
  - `rejects one change from the keyboard`: Tab to the first change, Enter, ArrowDown to 拒绝, Enter. The header says `接受 1 / 2 处修改`, and focus is back on the change.
  - `writes the merged text`: after rejecting change 1, 替换选区 opens the dialog with `The cat sat on a mat.` in 即将写入的结果 (the Content to write region), and `prepareWrite` is called with that text.
  - `copies the merged text`: the clipboard gets the merged text.
  - `rejecting every change disables writing`: with both rejected, 替换选区 is disabled.
  - `uses the model's result for follow-ups`: after rejecting one change, sending 继续调整 includes the full model result in the request (`reply` call 2 contains `The dog sat on a mat.`).
  - `turns markup off for formatted results`: a result with `# Heading` disables 修订 and shows the reason.
  - `turns markup off when the diff gives up`: with `markupOf` mocked to return `undefined`, the reason `改动太多，无法逐处标注` shows.
  - `PowerPoint's rewrite task shows markup too`: a PowerPoint demo bridge, Text mode and 改写文案.

- [ ] **Step 2: Run them.** `npx vitest run tests/workbench-markup.test.tsx`. Expected: FAIL.

- [ ] **Step 3: Implement.**

- [ ] **Step 4: Verify.** `npm test > <ws>/t6.log 2>&1; tail -5 <ws>/t6.log`. Expected: all passed.

- [ ] **Step 5: Commit:** "Show rewrites as tracked changes with per-change accept and reject".

### Task 7: Action footer, confirm dialog and notices

**Files:**
- Create: `src/components/workbench/ActionFooter.tsx`.
- Modify: `src/components/Workbench.tsx` (the `.result-tools`, `.write-actions`, `.field-help` and notice blocks), `src/components/ConfirmWrite.tsx` (on `Dialog`).
- Tests: new `tests/workbench-footer.test.tsx`; update the tests that use 替换已读取选区, 插入排版报告, 写入选中单元格 (when a target exists) and `Confirm Write` / `Back to Review`. Check the `queryBy` and `.not` assertions too (for example `conversation-ui.test.tsx:254`).

**Interfaces:**

- `ActionFooter(props: { primary?: { label: string; icon: ReactNode; onClick: (e: MouseEvent<HTMLButtonElement>) => void; disabled: boolean }; alternatives: MenuEntry[]; toggleRef: RefObject<HTMLButtonElement | null>; onDiscard: () => void; discardDisabled: boolean; note: string; notice?: ReactNode })`
  - It renders a `<div className="action-footer" role="group" aria-label="写入 / Write">`.
  - When the Workbench has a result, it is sticky at the bottom.
  - Inside: `notice` (a MessageBar) on top; then a row with the `SplitButton` (`menuLabel` 更多写入方式), and 放弃草稿 as a subtle button pushed to the right; then the one-line note.
- **The Workbench builds `primary` and `alternatives`** from today's `can*` flags, in this table:

  | Case | Primary | Alternatives (menu items) |
  |---|---|---|
  | `canReplace` | 替换选区 (`prepare('replace', button)`) | 插入到光标处 (if `canInsert`), 复制, 下载文本 |
  | `canInsert` only | 插入到光标处 | 复制, 下载文本 |
  | `canDocument` | 插入报告 | 复制, 下载 JSON |
  | `canTable` | 创建新工作表 | 复制, 下载 JSON |
  | `canFormula` | 写入 {address} when `formulaTarget` exists, else 写入选中单元格 | 复制 |
  | `canSlides` | 创建幻灯片 | 复制, 下载 JSON |
  | no write (answers, unsupported) | 复制 | 下载文本 / 下载 JSON as today |

  - Every write alternative calls `prepare(kind, toggleRef.current!)`, so the dialog returns focus to the toggle.
  - The disabled rules are today's: writes use `writeBlocked`, copy and download use theirs.
- **Discard:**
  - `invalidate(true)`, clears `generationError`, `generatedFrom`, `rejected` and the view choice;
  - then focuses the Generate control (`generateButton`) in a `requestAnimationFrame`;
  - disabled while `active`.
- **Note (non-demo):** `修改要求会连同当前草稿和近期对话发送给模型。 / Changes you ask for are sent with the current draft and recent conversation.` The compose column keeps its generation note.
- **Notices:**
  - With a result, the Workbench's `notice` renders as the footer's `MessageBar` (with today's dismiss as `onDismiss`: the button 关闭 / Dismiss).
  - Without a result, it renders as today's sticky `.global-notice`, restyled as a `MessageBar`.
- **ConfirmWrite:**
  - It renders through `Dialog` with `title = confirmTitle(plan.kind ?? outputKind)` from the Global Constraints list. `WritePlan` has no kind, so the Workbench passes the `WriteKind` it prepared, as a new prop `kind: WriteKind`.
  - The target label, comparison, choices, warnings and help stay.
  - Footer buttons, right-aligned: 返回检查 / Back to review (initial focus, as today), then 确认写入 / Write (primary).

- [ ] **Step 1: Write the failing tests** in `tests/workbench-footer.test.tsx`:
  - `offers the main write and the alternatives in one split button`:
    - a Word Office bridge with replace and insert, after a result, has a button 替换选区;
    - a button 更多写入方式, whose menu has 插入到光标处, 复制 and 下载文本.
  - `uses the formula target in the write button`: an Excel formula result has the button `写入 Sheet1!E2` (the demo target).
  - `answers offer Copy as the main action`: an Excel explain result has the primary 复制 and a menu with 下载文本.
  - `titles the dialog with the action`: 替换选区 opens a dialog named `替换选区？`, with buttons 返回检查 and 确认写入.
  - `returns focus to the split toggle after Back to review`: open the menu, choose 插入到光标处, then 返回检查. Focus is on 更多写入方式.
  - `discards the draft`: 放弃草稿 removes the 结果内容 region and focuses 生成预览.
  - `shows notices in the footer when a result exists`: after copying, the status `结果已复制。` is inside the group 写入.
  - `keeps the write note out of demo mode`.

- [ ] **Step 2: Run them.** `npx vitest run tests/workbench-footer.test.tsx`. Expected: FAIL.

- [ ] **Step 3: Implement.** Then update the renamed names in the existing tests with a careful replace, checking every `queryBy`/`.not` use.

- [ ] **Step 4: Verify.** `npm test > <ws>/t7.log 2>&1; tail -5 <ws>/t7.log`. Expected: all passed.

- [ ] **Step 5: Commit:** "Pin a split-button action footer and make the confirm step an Office dialog".

### Task 8: Layout, end-to-end checks, bundle and gallery

**Files:**
- Modify:
  - styles: `src/components/workbench/workbench.css`, `src/styles.css` (the `.workspace-grid` rules);
  - end-to-end specs that use renamed controls (`tests/e2e/*.spec.ts`, found by `grep -rn "替换已读取选区\|插入排版报告\|Confirm Write\|Back to Review\|轮编辑记录" tests/e2e`);
  - `DESIGN.md` (Components: Buttons, Inputs, Task choices and status, Cards, Write confirmation).
- Test: new `tests/e2e/workbench-layout.spec.ts`.

**Interfaces:**

- **Layout:**
  - **From 960px:** `.workspace-grid` is `grid-template-columns: 400px minmax(0, 1fr); gap: 32px`. The compose column scrolls with the page, and the result column holds the panel and the sticky footer.
  - **Below 960px:** one column, with 16px gaps.
  - The footer is `position: sticky; bottom: 0` with a `--bg` background, a 1px `--line` top border and 12px padding.
- **Copy:** remove every remaining Title Case English label in the Word and Excel body that isn't a proper noun.
- **Preview containers** (`.result-content`):
  - 15px text, line height 1.65;
  - a `--bg` background, a 1px `--line` border, 4px corners and 12px 16px padding.
  - The document styles inside a Word or report preview keep their own output colours (spec: previews don't change with the theme).

- [ ] **Step 1: Write the failing end-to-end tests** in `tests/e2e/workbench-layout.spec.ts`:
  - `${language} ${width}px ${host}: the workbench fits with a result`. For `zh-CN` and `en`, widths 320 and 420, and the hosts `word` (rewrite), `excel` (formula) and `powerpoint` (Text, rewrite):
    - in the browser demo, read the sample, generate, then check `scrollWidth <= innerWidth`;
    - the footer's bottom is at most `innerHeight`;
    - the split button, its toggle and 放弃草稿 share one row.
  - `desktop puts input and result side by side`: at 1280 on Word, the 结果预览 region's left edge is at least 400px right of the instruction box's left edge.
  - `keyboard path through the split button and the confirm dialog` (WebKit skipped, as the other keyboard tests are):
    - at 360px on Word, read and generate, then Tab to 更多写入方式, Enter, ArrowDown to 插入到光标处, Enter;
    - the dialog `插入到光标处？` is open with 返回检查 focused; Escape closes it;
    - focus is on 更多写入方式.
  - `markup decisions survive switching to Final and back`, in both browsers.

- [ ] **Step 2: Run them.** `npx playwright test tests/e2e/workbench-layout.spec.ts --trace off`. Expected: FAIL until the CSS holds.

- [ ] **Step 3: Implement the layout CSS** and update the renamed names in the existing end-to-end specs.

- [ ] **Step 4: Run everything.**
  - `npm test`: all passed.
  - `npx playwright test --trace off > <ws>/e2e.log 2>&1; tail -6 <ws>/e2e.log`: all passed, with only the existing WebKit keyboard skips.
  - `npm run test:pages`: all passed.
  - `npm run format:check`: clean.
  - `npm run build`: main JS + CSS gzip is at most 360.6 KB. Record the numbers.
  - `node node_modules/vite/bin/vite.js build --config offline/vite.config.mjs`: exit 0.

- [ ] **Step 5: Make the gallery.**
  - Take before and after shots: before from `feat/redesign-foundation`'s look (the Phase 1 "after" shots), after from this branch.
  - Shots: Word rewrite with markup, a rejected change, the split menu open, the confirm dialog, Excel formula, Excel answer, and the PowerPoint Text rewrite, at 360 and 1280.
  - Publish them to the same private gallery page as a "Phase 2" section (republish the Phase 1 gallery file with the new section added; also fix its test count).

- [ ] **Step 6: Commit:** "Lay out the workbench in two columns on desktop and check it end to end".

---

## After the last task

1. Run the final whole-branch review: a self-review against the package (no subagents, by request), then the advisor. Check especially that `offline/verify-ui.mjs` still finds its names: the installer UI check test covers it.
2. Push, and open the PR against `feat/redesign-foundation`, titled "Redesign phase 2: Word and Excel workbench with tracked changes and figure checks". In the body:
   - it is part 2 of 4, shipping with v0.16.0;
   - nothing has been checked in real Office;
   - the deferred minors;
   - no private links.
