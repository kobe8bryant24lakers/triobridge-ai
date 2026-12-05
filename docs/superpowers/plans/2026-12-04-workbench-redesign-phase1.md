# Workbench Redesign, Phase 1: Foundation Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking. The user chose inline execution (superpowers:executing-plans), with no subagents.

**Goal:** Replace the teal sidebar shell with the porcelain-indigo foundation: design tokens, Fluent icons, the recoloured mark, the shell's base controls, and a 48px pane header (44px desktop top bar). The header owns task, model and page navigation.

**Architecture:**

- Every stylesheet reads tokens from `src/ui/tokens.css`. Base controls live in `src/ui/`; the shell lives in `src/shell/`.
- App owns the one `<header>`. Workbench keeps all task and model state, and renders its task switcher and model menu into two header slots through a React portal.
- When Workbench is rendered on its own (unit tests), the controls render inline. While the work page is hidden, they don't render at all.

**Tech Stack:**

- React 19, TypeScript 7, Vite 8.
- Vitest and Testing Library (jsdom; no `matchMedia`, so the narrow layout).
- Playwright (Desktop Chrome and Desktop Safari at 1280px, so the wide layout unless a test sets the viewport).
- `@fluentui/react-icons` 2.0.347, headless SVG atoms.

**Spec:** `docs/superpowers/specs/2026-12-04-workbench-redesign-design.md` (this plan is Phase 1 of 4).

## Global Constraints

- **Colour tokens:** exactly the spec's table (light and dark) plus the builder tokens in Task 1.
  - No colour literal in any `src/**/*.css` file except `src/ui/tokens.css`.
  - Slide and preview content lines carry a `/* token-exempt: <reason> */` comment.
- **Type:**
  - Font stack: `"Segoe UI Variable Text", "Segoe UI", -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei UI", "Microsoft YaHei", sans-serif`.
  - Sizes 12/13/14/15/16/20; weights 400 and 600 only; line height 1.45 (previews 1.65).
- **Shape:**
  - 4px grid; control heights 32 (compact) and 36 (default).
  - Every corner is `var(--radius)` (4px), except circles (`50%`).
  - 1px lines. Shadows only on menus, popovers and dialogs.
  - Focus ring 2px `--brand`, offset 1px.
  - Motion at most 120ms, and none under `prefers-reduced-motion`.
- **Icons:** Fluent System Icons, 16 and 20 Regular only, through `src/ui/icons.tsx`. `lucide-react` is removed.
- **Header height:** 48px below 960px wide; 44px from 960px.
- **Offline:** no remote fonts, scripts or images. The build target stays `es2020`/`safari15`.
- **Width:** Chinese (default) and English fit every shell control from 300 to 420px, with no horizontal scroll.
- **Names:**
  - Chinese accessible names of surviving controls are unchanged: `对话模式`, `模型设置`, `使用指南`, `返回工作台`, task labels, and `Word`/`Excel`/`PowerPoint`.
  - The visually hidden `切换界面语言（Switch interface language）：` / `Switch interface language: ` prefix stays.
  - English shell names take sentence case: `Model settings`, `User guide`, `Back to workbench`.
- **No prompt change.** `TASKS` labels stay as they are in this phase, because `buildMessages()` sends `task.label` to the model.
- **Bundle:** main JS + CSS gzip at most 15 KB over v0.15.0 for this phase. The baseline, measured on this branch before any change: JS 329.31 KB, CSS 9.92 KB.
- **Copy:** no taglines, slogans or workspace headings; sentence case; helper text only for consequences people can't see.
- **Commits:**
  - End every commit with `Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>`.
  - No model identifiers in commits or the PR.
  - In this worktree, run git and cd as plain separate commands.

## Review Focus

1. **Header at 300–420px in both languages with the longest labels** (Excel `Explain a Formula`, `结构化报告`, a long model such as `合成测试模型 · gpt-4.1-mini`).
   - Expect: one row, no taller than 48px, no horizontal scroll.
   - The task and model labels truncate with an ellipsis and carry a `title` with the full text.
   - Opened menus sit inside the viewport.
   - Pinned by Task 6, `header fits one row and its menus stay on screen`.
2. **Busy state through the portal.**
   - While generating, writing or switching models, these are disabled exactly when today's tiles and nav are (Workbench `active`, App `busy`): the task switcher, the model menu, the page items, the back button and the demo's app items.
   - The language item stays enabled unless it is saving.
   - Pinned by Task 5, `header controls are disabled while the workbench is busy`, and Task 4, `page and app items are disabled while busy`.
3. **Menu keyboard and focus.**
   - Enter, Space and ArrowDown open the menu on the checked or first item; arrows wrap; Home and End work.
   - Esc and choosing an item return focus to the trigger. Tab and an outside pointerdown close the menu.
   - Pinned by the Task 3 `MenuButton` tests.
4. **The hidden Workbench doesn't leak.**
   - Settings, Chat and Guide show back and title, never the task switcher or model menu.
   - Coming back restores the task, the result and the scroll position.
   - Pinned by Task 4, `other pages show back and title, not the task switcher`, and the existing scroll-memory e2e.
5. **Shared-model race and empty model list.**
   - Choosing a model while another app activates a different one ends on the authoritative model.
   - With no models, the button reads `添加模型` and its menu offers `模型设置…`.
   - Pinned by Task 5 (the adapted `app.test.tsx` race and `offers model settings when no model exists`).

---

## File map

**Create:**

| File | Holds |
|---|---|
| `src/ui/tokens.css` | Tokens (light, dark) and base element rules |
| `src/ui/controls.css` | Styles for the `src/ui` controls |
| `src/ui/icons.tsx` | Fluent icon components under today's lucide names |
| `src/ui/Mark.tsx` | The three-arch mark |
| `src/ui/Button.tsx` | `Button`, `IconButton` |
| `src/ui/MenuButton.tsx` | ARIA menu button |
| `src/ui/Tabs.tsx` | Pivot tabs |
| `src/ui/Segmented.tsx` | Segmented radio group |
| `src/ui/MessageBar.tsx` | Inline message bar |
| `src/shell/useWideLayout.ts` | Narrow or wide layout |
| `src/shell/header-slots.tsx` | `HeaderSlots`, `HeaderPortal` |
| `src/shell/AppHeader.tsx`, `src/shell/shell.css` | The header |
| `src/components/WorkbenchHeader.tsx` | Task switcher and model menu |
| `src/core/version.ts` | The app version |

New tests:

- `tests/design-tokens.test.ts`
- `tests/icons.test.tsx`
- `tests/ui-controls.test.tsx`
- `tests/workbench-header.test.tsx`
- `tests/helpers/shell.ts` (helpers, not a test file)

**Modify:**

- Styles: `src/styles.css`, `src/components/deck-generator.css`, `src/components/slide-canvas.css`.
- Pages and docs: `index.html`, `DESIGN.md`.
- Assets: `public/icon.svg`, `public/icon-32.png`, `public/icon-80.png`, `public/ASSETS.md`.
- Packages: `package.json`, `package-lock.json`.
- Components: the 20 files that import `lucide-react`, `src/App.tsx`, `src/components/Workbench.tsx`, `src/components/ModelSettings.tsx`.
- The tests named in each task.

---

### Task 1: Tokens, stylesheet migration, recoloured assets and the teal sweep

**Files:**
- Create: `src/ui/tokens.css`
- Modify:
  - Styles: `src/styles.css` (replace the `:root` block with `@import './ui/tokens.css';`), `src/components/deck-generator.css`, `src/components/slide-canvas.css`.
  - Pages and docs: `index.html:6`, `DESIGN.md`.
  - Assets: `public/icon.svg`, `public/icon-32.png`, `public/icon-80.png`, `public/ASSETS.md`.
- Test: `tests/design-tokens.test.ts`

**Interfaces:**

- Produces: CSS custom properties that every later task reads.
  - Colour tokens are defined in `:root`, with dark values under `:root[data-theme='dark']`. Nothing sets `data-theme` until Phase 4.

    | Token | Light | Dark |
    |---|---|---|
    | `--bg` | `#FFFFFF` | `#0F1524` |
    | `--surface` | `#F3F5FA` | `#18213A` |
    | `--surface-strong` | `#E9EDF4` | `#22305A` |
    | `--line` | `#DDE3EE` | `#2A3554` |
    | `--ink` | `#18202F` | `#E8ECF5` |
    | `--muted` | `#586178` | `#9AA4BC` |
    | `--brand` | `#23408E` | `#8FA8F0` |
    | `--brand-hover` | `#1B3373` | `#A9BCF4` |
    | `--brand-tint` | `#E8EDF8` | `#22305A` |
    | `--danger` | `#C2412D` | `#F07A63` |
    | `--warning` | `#8A5A00` | `#E0B25C` |
    | `--warning-bg` | `#FFF4E0` | `#3A2E12` |

    Builder tokens (the spec leaves these to the builder):

    | Token | Light | Dark | Use |
    |---|---|---|---|
    | `--on-brand` | `#FFFFFF` | `#0F1524` | Text and icons on `--brand`; white on dark `--brand` would fail AA |
    | `--danger-tint` | `#FDF1EE` | `#3A1D17` | Error bar fill |
    | `--control-stroke` | `#7A8399` | `#7D88A3` | Bottom stroke of inputs and selects, at least 3:1 |
    | `--overlay` | `rgb(15 21 36 / 0.4)` | `rgb(0 0 0 / 0.6)` | Dialog backdrop |
    | `--shadow-menu` | `0 2px 4px rgb(24 32 47 / 0.14), 0 8px 16px rgb(24 32 47 / 0.14)` | the same shape, alpha `0.5` | Menus |
    | `--shadow-dialog` | `0 8px 16px rgb(24 32 47 / 0.14), 0 32px 64px rgb(24 32 47 / 0.2)` | the same shape, alpha `0.6` | Dialogs |
    | `--mark-1`, `--mark-2`, `--mark-3` | `#8FA8F0`, `#4A66B5`, `#23408E` | `#4A66B5`, `#8FA8F0`, `#C5D3F7` | The mark |
    | `--host-word`, `--host-excel`, `--host-powerpoint` | `#185ABD`, `#107C41`, `#C43E1C` | `#5B9BEA`, `#4CB07A`, `#F07A57` | Host glyphs only |

  - Non-colour tokens, `:root` only:
    - `--font-ui`: the spec's font stack;
    - `--radius: 4px`;
    - `--motion: 120ms ease`;
    - `--header-height`: `48px`, and `44px` under `@media (min-width: 960px)`.
  - Old names are gone:

    | Old | New |
    |---|---|
    | `--accent` | `--brand` |
    | `--accent-hover` | `--brand-hover` |
    | `--accent-soft` | `--brand-tint` |
    | `--surface` (white) | `--bg` |
    | `--canvas` | `--surface` |
    | `--error` | `--danger` |
    | `--error-bg` | `--danger-tint` |

    Replace `var(--surface)` with `var(--bg)` before replacing `var(--canvas)` with `var(--surface)`. In the other order the two collapse into one.

- [ ] **Step 1: Capture the "before" gallery.**
  - Start `npm run dev -- --port 3150 --strictPort` in the background (not 3117, which Playwright's own server needs), and stop it after the shots.
  - With Playwright at `deviceScaleFactor: 2`, screenshot `/?demo-host=word`, `excel` and `powerpoint` at 360×800 and 1280×800 (Chinese).
  - Save them to `<scratchpad>/gallery/before-<host>-<width>.png`. Task 6 pairs them with the "after" shots.

- [ ] **Step 2: Write the failing test** in `tests/design-tokens.test.ts`. It reads files with `node:fs`, and a small helper parses `name: value` pairs from the `:root {…}` and `:root[data-theme='dark'] {…}` blocks of `src/ui/tokens.css`.
  - `defines every colour token in light and dark`: both blocks define the same colour-token names, and the names include all 24 theme tokens above (12 from the spec, 12 builder tokens).
  - `meets WCAG AA contrast in both themes`: WCAG 2.1 relative-luminance contrast, in each theme.
    - At least 4.5 for `ink/bg`, `ink/surface`, `ink/surface-strong`, `muted/bg`, `muted/surface`, `brand/bg`, `brand/surface`, `brand/brand-tint`, `on-brand/brand`, `on-brand/brand-hover`, `danger/bg`, `danger/danger-tint` and `warning/warning-bg`.
    - At least 3 for `control-stroke/bg` and `control-stroke/surface`.
  - `keeps colour literals in the token file`: in every `src/**/*.css` except `src/ui/tokens.css`, every declaration value (the text after `:` up to `;`) on a line without `token-exempt` must not match `/#[0-9a-f]{3,8}\b|\b(rgb|rgba|hsl|hsla)\(|\b(white|black)\b/i`.
  - `uses one corner radius and two weights`: on lines without `token-exempt`, in the same files:
    - `border-radius` values are only `var(--radius)`, `0`, `50%` or `inherit`;
    - `font-weight` values are only `400`, `600`, `normal` or `inherit`.
  - `leaves no teal in the app`: no file matches `/126b61|0c544b|e8f2ee|18,\s*107,\s*97/i`.
    - Scope: text files under `src/`, `public/` and `offline/` (skipping `node_modules`), plus `index.html`, `offline.html`, `manifest.xml` and `DESIGN.md`.
    - `docs/` is out of scope on purpose. The Pages site and the guides get the docs PR after release (spec, Non-goals).

- [ ] **Step 3: Run it.** `npx vitest run tests/design-tokens.test.ts`. Expected: FAIL. `tokens.css` doesn't exist yet, and literals and teal are present.

- [ ] **Step 4: Create `src/ui/tokens.css`** with the tokens above. Also add these base rules:
  - `html`: `font-family: var(--font-ui)`, 14px, line height 1.45, `color: var(--ink)`, `background: var(--bg)`, `color-scheme: light`, `accent-color: var(--brand)`, `scroll-padding-top: calc(var(--header-height) + 8px)`.
  - `:root[data-theme='dark']`: `color-scheme: dark`.
  - `:focus-visible`: `outline: 2px solid var(--brand); outline-offset: 1px`.
  - Scrollbars: `scrollbar-color: var(--control-stroke) transparent`.

- [ ] **Step 5: Migrate the stylesheets.**
  - Start `src/styles.css` with `@import './ui/tokens.css';` and delete its old `:root` variables.
  - Rename the old variables, in the order given in Interfaces.
  - Replace each literal by its role:

    | Today | Token |
    |---|---|
    | Dark green-grey text (`#233b37`, `#54655b`, `#536b5d`, `#526d60`, `#4f6859`, …) | `--ink`, or `--muted` for secondary text |
    | Teal and green accents (`#126b61`, `#0c544b`, `#155c49`, `#15453b`, `#205a3e`, `#397857`, `#648d78`, `#769987`, `#81ad98`, …) | `--brand` / `--brand-hover` |
    | Pale green fills (`#e8f2ee`, `#e9f3ec`, `#edf4ed`, `#eff4ef`, `#e1ede5`, `#dfebe2`, `#c9e7dc`) | `--brand-tint` (selected or checked) or `--surface` (quiet) |
    | Page and card backgrounds (`#edf2f0`, `#f7f9f7`, `#f5f8f5`, `#fbfcfa`, `#eef5f0`, `#fff`/`white` backgrounds) | `--bg` / `--surface` |
    | Borders (`#dae3de`, `#e8ede8`, `#d2dfd5`, `#cbd9d3`, `#bdcdc3`, `#c3d6c8`, `#b8cfc0`, `#d9e4d9`, `#dde5de`) | `--line`. Text inputs and selects get `--line` sides and a 1px `--control-stroke` bottom |
    | Gold focus (`#d0a23f`, `#d9b66b`, `#b79040`, `#b48724`) | `--brand` (the focus ring) |
    | Warning (`#70551a`, `#80631d`, `#fff8e8`, `#b07a1c`) | `--warning` / `--warning-bg` |
    | Error (`#a73030`, `#812727`, `#fff0ed`, `#74514b`) | `--danger` / `--danger-tint` |
    | Success green (`#255c40`) | `--brand` (no green in the UI) |
    | Shadows (`#163c3422`, `#163c3433`, `#183b3266`) | `--shadow-menu` (popovers, sticky notices) or `--shadow-dialog` |
    | `white` text on an accent fill | `--on-brand` |

  - Every other `border-radius` becomes `var(--radius)`, except `50%` circles. Weights 500, 550, 650 and 700 become 600. Font families become `var(--font-ui)`.
  - In `slide-canvas.css`, colours that draw slide content get `/* token-exempt: slide content */`. The warning chips there become `--warning` / `--warning-bg`.

- [ ] **Step 6: Recolour the assets.**
  - `public/icon.svg`: the rect fill becomes `#23408E` and the baseline stroke `#8FA8F0`; the arches stay white.
  - Regenerate the PNGs:
    - `sips -s format png -z 32 32 public/icon.svg --out public/icon-32.png`
    - `sips -s format png -z 80 80 public/icon.svg --out public/icon-80.png`
    - Read both PNGs to check them visually.
  - `public/ASSETS.md`: "green palette" becomes "porcelain-indigo palette (`#23408E`, `#8FA8F0`)".
  - `index.html`: `theme-color` becomes `#23408E`.
  - `DESIGN.md`: rewrite the front matter (`colors`, `typography`, `rounded`) and the Colors, Typography, Elevation and Shapes sections to the tokens and rules above. The Overview points to the spec. Delete what no longer exists (sidebar, gold focus).

- [ ] **Step 7: Verify.**
  - `npx vitest run tests/design-tokens.test.ts`. Expected: 5 passed.
  - `npm test > <workspace>/t1.log 2>&1; tail -5 <workspace>/t1.log`. Expected: all passed.
  - `npm run build`. Expected: exit 0.

- [ ] **Step 8: Commit.** `git add` the files above, then `git commit -m "Introduce porcelain indigo design tokens and retire the teal palette"` (with the trailer).

### Task 2: Fluent System Icons replace lucide-react

**Files:**
- Create: `src/ui/icons.tsx`
- Modify:
  - `package.json`, `package-lock.json`;
  - `src/ui/tokens.css` (icon base rules);
  - the 20 files that import `lucide-react` (`grep -rl lucide-react src`);
  - `public/ASSETS.md`.
- Test: `tests/icons.test.tsx`

**Interfaces:**

- Produces `src/ui/icons.tsx`:
  - `export type IconProps = Omit<SVGProps<SVGSVGElement>, 'ref' | 'width' | 'height'> & { size?: number }` and `export type Icon = (props: IconProps) => ReactElement`.
  - One `Icon` per name, built by `fluentIcon(Icon16: FluentIcon, Icon20: FluentIcon): Icon`.
    - `size` defaults to 16. A size of 18 or more renders the 20px Regular variant; anything smaller renders the 16px variant.
    - Every other prop passes through.
    - Fluent sets `aria-hidden="true"` unless `aria-label` or `title` is given, and adds `data-fui-icon`.
  - Every import is a per-file headless atom, `@fluentui/react-icons/headless/svg/<file>`, never the package root.
  - Lucide name → Fluent base name (atom file):

    | Lucide | Fluent (atom file) |
    |---|---|
    | `AlertCircle` | `ErrorCircle` (`error-circle`) |
    | `ArrowDown` | `ArrowDown` |
    | `ArrowDownToLine` | `ArrowDownload` |
    | `ArrowLeft` | `ArrowLeft` |
    | `ArrowRight` | `ArrowRight` |
    | `ArrowUp` | `ArrowUp` |
    | `BookOpen` | `BookOpen` |
    | `Check` | `Checkmark` |
    | `CheckCheck` | `CheckmarkCircle` |
    | `ChevronLeft` | `ChevronLeft` |
    | `ChevronRight` | `ChevronRight` |
    | `Copy` | `Copy` |
    | `Download` | `ArrowDownload` |
    | `Eye` | `Eye` |
    | `EyeOff` | `EyeOff` |
    | `FileCheck2` | `DocumentCheckmark` |
    | `FileInput` | `DocumentArrowLeft` |
    | `FilePenLine` | `DocumentEdit` |
    | `FilePlus2` | `DocumentAdd` |
    | `FileText` | `DocumentText` |
    | `FolderOpen` | `FolderOpen` |
    | `Grid2X2` | `Table` |
    | `KeyRound` | `Key` |
    | `Languages` | `LocalLanguage` |
    | `LayoutDashboard` | `Board` |
    | `ListChecks` | `TaskListSquareLtr` |
    | `ListOrdered` | `TextNumberListLtr` |
    | `LoaderCircle` | `SpinnerIos` |
    | `MessageCircle` | `Chat` |
    | `Monitor` | `Desktop` |
    | `Palette` | `Color` |
    | `PanelsTopLeft` | `BoardSplit` |
    | `Pencil` | `Edit` |
    | `PencilLine` | `Edit` |
    | `Plus` | `Add` |
    | `Presentation` | `SlideText` |
    | `RefreshCw` | `ArrowClockwise` |
    | `RotateCcw` | `ArrowCounterclockwise` |
    | `ScanText` | `ScanText` |
    | `Send` | `Send` |
    | `Settings2` | `Settings` |
    | `ShieldCheck` | `ShieldCheckmark` |
    | `Sparkles` | `Sparkle` |
    | `Square` | `Stop` |
    | `Trash2` | `Delete` |
    | `Undo2` | `ArrowUndo` |
    | `Upload` | `ArrowUpload` |
    | `Wifi` | `PlugConnected` |
    | `X` | `Dismiss` |

  - New names for the shell: `ChevronDown`, `MoreHorizontal`, `Info`, `Warning`.
  - Names drop out as their last use goes (Task 4 removes `LayoutDashboard`, `Monitor` and `Languages` if they become unused). `noUnusedLocals` doesn't flag exports, so delete them by hand.
- Consumes: nothing.

- [ ] **Step 1: Install.**
  - `npm install --save-exact @fluentui/react-icons@2.0.347`
  - `npm uninstall lucide-react`
  - Expected: `package.json` lists `"@fluentui/react-icons": "2.0.347"` and no `lucide-react`.

- [ ] **Step 2: Write the failing test** in `tests/icons.test.tsx`:
  - `renders the 16px variant below 18 and the 20px variant from 18`: `render(<Settings2 size={16} />)` gives an svg with `width="16"`. Sizes 17, 20 and 34 give `16`, `20` and `20`.
  - `hides icons from assistive technology by default`: `aria-hidden="true"` and `data-fui-icon` are present, and `className="spin"` passes through.
  - `keeps lucide out of the app`: no file under `src/` contains `lucide-react`, and `package.json` has no `lucide-react` dependency.

- [ ] **Step 3: Run it.** `npx vitest run tests/icons.test.tsx`. Expected: FAIL (module `src/ui/icons` not found).

- [ ] **Step 4: Implement `src/ui/icons.tsx`** from the table. Add to `tokens.css`:
  - `:where([data-fui-icon]) { display: inline-block; flex: none; vertical-align: middle; }`
  - `@media (forced-colors: active) { [data-fui-icon] { forced-color-adjust: auto; } }`

- [ ] **Step 5: Switch the imports.**
  - In each of the 20 files, replace `from 'lucide-react'` with the relative `ui/icons` path (`'./ui/icons'` from `App.tsx`, `'../ui/icons'` from `components/`).
  - Delete `strokeWidth={1.5}` at `Workbench.tsx` (the `FileCheck2` in the empty state).
  - `public/ASSETS.md`: UI icons now come from the MIT-licensed Fluent System Icons (`@fluentui/react-icons`).

- [ ] **Step 6: Verify.**
  - `npx vitest run tests/icons.test.tsx`. Expected: 3 passed.
  - `npx tsc -b`. Expected: exit 0.
  - `npm test > <workspace>/t2.log 2>&1; tail -5 <workspace>/t2.log`. Expected: all passed.
  - `npm run build`. Expected: exit 0, with the main JS gzip at most 337 KB (the icons are measured at about +5.5 KB gzip over lucide).

- [ ] **Step 7: Commit:** "Use Fluent System Icons in place of lucide".

### Task 3: Base controls for the shell

**Files:**
- Create: `src/ui/Button.tsx`, `src/ui/MenuButton.tsx`, `src/ui/Tabs.tsx`, `src/ui/Segmented.tsx`, `src/ui/MessageBar.tsx`, `src/ui/controls.css` (imported from `src/styles.css` right after the tokens).
- Test: `tests/ui-controls.test.tsx`

**Interfaces** (React 19, so `ref` is an ordinary prop):

- `Button(props: ButtonHTMLAttributes<HTMLButtonElement> & { variant?: 'primary' | 'secondary' | 'subtle'; size?: 'default' | 'compact'; icon?: ReactNode; ref?: Ref<HTMLButtonElement> })`
  - Defaults: `type="button"`, `variant='secondary'`, `size='default'`.
  - Class: `ui-button ui-button--<variant> ui-button--<size>`.
  - Heights are 36 for default and 32 for compact.
- `IconButton(props: Omit<ButtonHTMLAttributes<HTMLButtonElement>, 'children'> & { label: string; icon: ReactNode; size?: 'default' | 'compact'; ref?: Ref<HTMLButtonElement> })`
  - `aria-label={label}` and `title={label}`. It is square: 36 or 32.
- `type MenuEntry`:
  - `{ kind: 'item'; id: string; label: string; accessibleLabel?: string; lang?: string; icon?: ReactNode; disabled?: boolean; onSelect: () => void }`
  - `| { kind: 'radio'; id: string; label: string; checked: boolean; disabled?: boolean; onSelect: () => void }`
  - `| { kind: 'separator'; id: string }`
- `MenuButton(props: { label: ReactNode; accessibleLabel?: string; title?: string; icon?: ReactNode; chevron?: boolean; entries: MenuEntry[]; disabled?: boolean; variant?: 'subtle' | 'secondary'; size?: 'default' | 'compact'; align?: 'start' | 'end'; menuLabel?: string; className?: string })`
  - The trigger has `aria-haspopup="menu"` and `aria-expanded`. While open it has `aria-controls`, pointing at a `role="menu"` element named by `menuLabel ?? accessibleLabel`.
  - Items render as `menuitem` or `menuitemradio` (with `aria-checked`). Disabled items get `aria-disabled="true"`.
  - The menu has the `--shadow-menu` shadow and is aligned to the trigger's `align` edge, with `max-width: calc(100vw - 16px)`.
- `Tabs(props: { label: string; items: { id: string; label: string }[]; selected: string; onSelect: (id: string) => void; idPrefix: string; panelId?: string; disabled?: boolean })`
  - `role="tablist"` with `role="tab"` children; each tab has `id={idPrefix-id}`, `aria-selected` and `aria-controls={panelId}`.
  - Roving tabindex: only the selected tab has `tabIndex=0`.
  - Activation is manual: arrows move focus, and Enter, Space or a click activates. Switching a task clears its result, so arrowing past a tab must not switch.
- `Segmented(props: { label: string; items: { id: string; label: string }[]; selected: string; onSelect: (id: string) => void; disabled?: boolean })`
  - `role="radiogroup"` with `role="radio"` buttons and `aria-checked`. Roving tabindex.
  - Arrows move focus and select, as the radio group pattern does.
- `MessageBar(props: { intent: 'info' | 'success' | 'warning' | 'error'; children: ReactNode; onDismiss?: () => void; className?: string })`
  - The error intent renders `role="alert"`; the others render `role="status"`.
  - Each intent has a leading icon: `Info`, `CheckCheck`, `Warning`, `AlertCircle`.
  - With `onDismiss`, there is a compact `IconButton` labelled `t('关闭', 'Dismiss')`.
- Spec controls deferred to Phase 2, where they get their first users: split button, chip, dialog, input and select. Ledger this as a ruling at task start.

- [ ] **Step 1: Write the failing tests** in `tests/ui-controls.test.tsx`. Use `userEvent` throughout.
  - `MenuButton opens on Enter and focuses the checked radio`: three radio entries with the second checked. Focus the trigger and press Enter. Expect `aria-expanded="true"`, and focus on the `menuitemradio` named by the second label.
  - `MenuButton moves with arrows, wraps, and supports Home and End`: ArrowDown from the last item focuses the first. End focuses the last; Home focuses the first. Disabled items and separators are skipped.
  - `MenuButton selects with Enter, closes and returns focus to the trigger`: `onSelect` is called once, the menu is gone and the trigger has focus.
  - `MenuButton closes on Escape and returns focus`.
  - `MenuButton closes on Tab and on a pointer down outside`.
  - `MenuButton ignores disabled items`: clicking an `aria-disabled` item doesn't call `onSelect`.
  - `disabled MenuButton does not open`.
  - `Tabs move focus with arrows and activate on Enter`: ArrowRight focuses the next tab without calling `onSelect`. Enter calls `onSelect(nextId)`. Only the selected tab has `tabindex="0"`.
  - `Segmented selects with arrows`: ArrowRight calls `onSelect` with the next id, and only the checked radio has `tabindex="0"`.
  - `MessageBar uses alert for errors and status otherwise`, and the dismiss button calls `onDismiss`.
  - `IconButton is named by its label`: it has the name `label`, and `title` equals `label`.

- [ ] **Step 2: Run them.** `npx vitest run tests/ui-controls.test.tsx`. Expected: FAIL (modules missing).

- [ ] **Step 3: Implement the five components and `controls.css`.**
  - Tokens only; 4px corners; menu items 32px tall; selected tab with a 2px `--brand` underline and weight 600; segmented on `--surface-strong` with the checked item on `--bg`.
  - Focus moves into the open menu in a `useLayoutEffect`. The outside listener is a capture-phase `pointerdown` on `document`, removed on close.

- [ ] **Step 4: Verify.**
  - `npx vitest run tests/ui-controls.test.tsx`. Expected: 11 passed.
  - `npx vitest run tests/design-tokens.test.ts`. Expected: 5 passed (`controls.css` uses tokens only).

- [ ] **Step 5: Commit:** "Add the base controls for the redesigned shell".

### Task 4: The shell: header, pages, notices and About

**Files:**
- Create: `src/shell/useWideLayout.ts`, `src/shell/header-slots.tsx`, `src/shell/AppHeader.tsx`, `src/shell/shell.css` (imported from `styles.css` after `controls.css`), `src/ui/Mark.tsx`, `src/core/version.ts`, `tests/helpers/shell.ts`.
- Modify:
  - `src/App.tsx`: remove the sidebar, the top bar and the footer.
  - `src/components/ModelSettings.tsx`: remove the in-page back buttons.
  - `src/styles.css`: delete the rules of removed elements.
- Tests to change:
  - `tests/shell.test.tsx` (rewrite) and `tests/shell-language-failure.test.tsx`;
  - `tests/conversation-ui.test.tsx` (lines 244, 262–271);
  - `tests/workbench-conversation.test.tsx` (331–345);
  - `tests/app.test.tsx:49`;
  - `tests/model-settings.test.tsx:108`.

**Interfaces:**

- `useWideLayout(): boolean`, with `WIDE_QUERY = '(min-width: 960px)'`.
  - It subscribes with `useSyncExternalStore`.
  - It returns `false` when `window.matchMedia` is missing (jsdom).
- `interface HeaderSlots { wide: boolean; start: HTMLElement | null; end: HTMLElement | null }`
- `HeaderPortal({ slots, slot, children }: { slots: HeaderSlots | null | undefined; slot: 'start' | 'end'; children: ReactNode }): ReactNode`
  - `undefined`: render `children` inline. This is a component rendered without the shell.
  - `null`: render nothing. The page is hidden.
  - An object: `createPortal(children, slots[slot])` when that element exists, otherwise nothing.
- `type Page = 'work' | 'conversation' | 'settings' | 'help'`, exported from `AppHeader.tsx`.
- `AppHeader(props: { page: Page; wide: boolean; busy: boolean; onNavigate: (page: Page) => void; nextLanguage: UiLanguage; savingLanguage: boolean; onToggleLanguage: () => void; hosts?: { current: HostKind; onSwitch: (host: HostKind) => void }; startRef: (el: HTMLElement | null) => void; endRef: (el: HTMLElement | null) => void })`
  - It renders a `<header className="app-header">`, sticky at the top, `var(--header-height)` tall, with a 1px `--line` bottom border.
  - **Every page:** `<Mark />` at 16px.
  - **Work page:** `<div ref={startRef} className="app-header__start" />`, a spacer, and `<div ref={endRef} className="app-header__end" />`.
  - **Other pages:** an `IconButton` (`ArrowLeft`) labelled `t('返回工作台', 'Back to workbench')`, disabled when `busy`, which navigates to `work`. Then a title `<span className="app-header__title">`: `对话模式`/`Chat`, `模型设置`/`Model settings` or `使用指南`/`User guide`. Not a heading; the pages keep their own `h1`.
  - **Narrow:** a `MenuButton` with `IconButton` styling (`MoreHorizontal`), labelled `t('更多选项', 'More options')`, `align='end'`. Its entries, in order:
    1. With `hosts` only: radios `Word`, `Excel`, `PowerPoint`, disabled when `busy`, then a separator.
    2. Items `对话模式`/`Chat`, `模型设置`/`Model settings` and `使用指南`/`User guide` (icons `MessageCircle`, `Settings2`, `BookOpen`), disabled when `busy`. Then a separator.
    3. A language item. Its visible label is `English` or `中文`, with `lang={nextLanguage}`. Its `accessibleLabel` is `t('切换界面语言（Switch interface language）：', 'Switch interface language: ') + label`. It is disabled while `savingLanguage`.
  - **Wide:**
    - With `hosts`: after the mark, today's app buttons (`aria-pressed`, host glyphs coloured `--host-*`, disabled when `busy`).
    - At the end: subtle `Button`s with icon and short label (`对话`/`Chat`, `设置`/`Settings`, `指南`/`Guide`). Their `aria-label`s are the full names, they carry `aria-current="page"` on the current page, and they are disabled when `busy`.
    - Then the language button: today's markup, with the same hidden prefix.
    - Fitting at 960px: Excel's five English tabs plus the right group are wider than 960px.
      - `.app-header__start` takes `flex: 1 1 auto; min-width: 0` and scrolls its tabs sideways (`overflow-x: auto`, scrollbar hidden). The page never scrolls sideways.
      - Below 1200px the page buttons show icons only; their names stay in `aria-label` and `title`.
      - The model button is at most 220px wide.
    - Fitting in the pane: the task trigger and the model button shrink (`min-width: 0`, ellipsis). Chinese task labels (5 characters at most) must not truncate from 320px.
- `Mark({ size = 16 }: { size?: number })`: the three arches of `public/icon.svg`, stroked in `--mark-1`, `--mark-2` and `--mark-3` from left to right. No tile; `aria-hidden="true"`.
- `APP_VERSION = '0.15.0'` in `src/core/version.ts`. A test keeps it equal to `package.json`'s version.
- App:
  - It keeps `startSlot` and `endSlot` in state, set by callback refs.
  - It passes `header={page === 'work' ? { wide, start: startSlot, end: endSlot } : null}` to `Workbench`. That prop is added in Task 5; until then, App doesn't pass it.
  - App notices become `MessageBar`s in a `.app-messages` region right under the header, in the flow, not overlaying content: `languageSaveFailed` is a warning and `profiles.warning` an error.
  - The Settings page renders `<ModelSettings …/>` then `<section className="settings-about" aria-labelledby="about-title">` containing `<h2 id="about-title">{t('关于', 'About')}</h2>` and `<p>TrioBridge AI {APP_VERSION}</p>`.
  - Removed: `.sidebar`, the brand and subtitle, the tagline, the version line, `.topbar`, `.main-footer`, the "current app" label inside Office (Office panes don't name their host), and `ICONS`.
  - The skip link stays.
- ModelSettings: delete the three in-page `返回工作台` / `Back to workspace` buttons and the now-unused `onBack` prop. The header's back button replaces them, which avoids two controls with one name.
- `tests/helpers/shell.ts`, for unit tests (narrow layout):
  - `openPage(user, name)` opens `更多选项` / `More options` and clicks `menuitem` `{ name }`.
  - `toggleLanguage(user)` does the same with `menuitem` `{ name: /Switch interface language/ }`.

- [ ] **Step 1: Rewrite `tests/shell.test.tsx`** (failing):
  - `inside Office the header has no app buttons`: with `officeBridge('excel')` and the overflow menu open, no `menuitemradio` named `Excel` exists, and no `button` named `Excel` either.
  - `the browser demo lists the apps in the overflow menu`: the overflow menu has `menuitemradio` `Excel`. Choosing it makes `Excel` `aria-checked="true"` when the menu opens again.
  - `keeps full page names`: the overflow menu has `menuitem`s named `对话模式`, `模型设置` and `使用指南`.
  - `toggles the interface language in one tap`: `toggleLanguage` sets `document.documentElement.lang` to `en`. The menu item then reads `中文`, and the items are named `Chat`, `Model settings` and `User guide`. Toggling again returns to `zh-CN`.
  - `other pages show back and title, not the task switcher`: after `openPage('模型设置')`, there is a `button` `返回工作台` and the header contains the text `模型设置`. No button whose name starts with `任务：` or `当前模型：` exists. Clicking back returns to the work page.
  - `page and app items are disabled while busy`: render `App` and start a demo generation (`读取示例选区`, then `生成预览`, with a model fetch that never resolves). With the overflow open, the page items and app radios have `aria-disabled="true"` and the language item does not.
  - `shows the version under Settings › About`: after `openPage('模型设置')`, the heading `关于` and the text `TrioBridge AI 0.15.0` are present. `APP_VERSION` equals `package.json`'s `version`.
  - Keep `states demo mode once on the workbench` and `keeps the demo result provenance` unchanged.

- [ ] **Step 2: Run it.** `npx vitest run tests/shell.test.tsx`. Expected: FAIL.

- [ ] **Step 3: Implement** the interfaces above and `shell.css`.
  - Pane header: 48px, padding `0 8px 0 12px`, gap 4px, `min-width: 0` on the slots and the title, ellipsis on long text.
  - Wide top bar: 44px.
  - `.app-messages`: padding 8px 12px, gap 8px.
  - Delete the CSS of every removed element (`.app-shell` grid, `.sidebar*`, `.brand*`, `.app-picker`, `.app-nav`, `.utility-nav`, `.bridge-mark`, `.topbar`, `.main-footer`, `.language-toggle`, `.app-current`, and their media-query copies).

- [ ] **Step 4: Update the other shell tests** to the helpers, keeping what they assert:
  - `shell-language-failure` uses `toggleLanguage`. The re-enabled check becomes: the language menu item isn't `aria-disabled` after reopening.
  - `conversation-ui:244/262/266/267/271` and `workbench-conversation:331/345` use `openPage('对话模式')` / `openPage('模型设置')`.
  - `conversation-ui:270` and `workbench-conversation:337` click `button` `返回工作台`.
  - `app.test:49` and `model-settings:108` use `openPage('模型设置')`. `model-settings:126` keeps clicking `返回工作台` (now the header button).

- [ ] **Step 5: Verify.**
  - `npx vitest run tests/shell.test.tsx tests/shell-language-failure.test.tsx tests/conversation-ui.test.tsx tests/workbench-conversation.test.tsx tests/app.test.tsx tests/model-settings.test.tsx`. Expected: all passed.
  - Then `npx tsc -b` and `npm test > <workspace>/t4.log 2>&1; tail -5 <workspace>/t4.log`. Expected: all passed.

- [ ] **Step 6: Commit:** "Replace the sidebar with an Office-style pane header".

### Task 5: Workbench header: task switcher and model menu

**Files:**
- Create: `src/components/WorkbenchHeader.tsx`; test `tests/workbench-header.test.tsx`.
- Modify:
  - `src/components/Workbench.tsx`: the header region (lines 757–900) and the task tiles (lines 902–930).
  - `src/App.tsx`: pass `header`.
  - `src/styles.css`: delete `.page-heading`, `.work-heading`, `.connection-badge`, `.model-strip`, `.model-select`, `.ppt-mode-nav`, `.task-options` and `.task-option`.
  - `tests/helpers/shell.ts`: add `chooseTask` and `chooseModel`.
- Tests to change:
  - `tests/workbench-language.test.tsx:41,45,48`;
  - `tests/app.test.tsx:154–158`;
  - `tests/workbench-report-plan.test.tsx:55,213`;
  - `tests/workbench-table-extras.test.tsx:65`;
  - `tests/model-settings.test.tsx:127`.

**Interfaces:**

- Consumes `HeaderSlots` and `HeaderPortal` (Task 4), and `MenuButton`, `Tabs` and `Segmented` (Task 3).
- `Workbench` gets the prop `header?: HeaderSlots | null`.
- `WorkbenchHeader(props: { slots: HeaderSlots | null | undefined; choiceLabel: string; choices: { id: string; label: string }[]; selected: string; onSelect: (id: string) => void; models: { id: string; label: string; short: string }[]; modelId: string; onChooseModel: (id: string) => void; onSettings: () => void; disabled: boolean; panelId: string })`
  - **Start slot**, through `HeaderPortal`:
    - Wide (`slots?.wide`): `<Tabs label={choiceLabel} idPrefix="task" …/>`.
    - Otherwise: a subtle `MenuButton` with `chevron`, at 15px weight 600.
      - Its `label` is the selected choice's label and its `title` is the full label.
      - Its `accessibleLabel` is `t('任务：', 'Task: ') + label`.
      - Its entries are radios.
  - **End slot:** a compact secondary `MenuButton`, `align='end'`.
    - Its `label` is the selected model's `short`, or `t('添加模型', 'Add a model')` with none.
    - Its `accessibleLabel` is `t('当前模型：', 'Current model: ') + full label`, and its `title` is the full label.
    - Its entries are a radio per model, a separator, then the item `t('模型设置…', 'Model settings…')`, which calls `onSettings`.
  - With `slots === undefined` (standalone), both render inline in `<div className="workbench-header-inline">` at the top of the Workbench.
- **Word and Excel:**
  - `choices` is `tasks`, and `onSelect` is `selectTask(id)`, which holds today's tile `onClick` body verbatim (`setTaskId`, `setFormulaTarget(undefined)`, `setReportPlan(undefined)`, `setPreviousReportPlan(undefined)`, `invalidate(true)`).
  - `choiceLabel` is `t('任务', 'Tasks')`.
- **PowerPoint:**
  - `choices` are the workflows `generate`/`素材生成`/`Create from files`, `edit`/`编辑现有`/`Edit slides`, `chart`/`数据图表`/`Charts` and `text`/`文案与大纲`/`Text`.
  - `onSelect` is `setPresentationMode`, and `choiceLabel` is `t('PPT 工作模式', 'PowerPoint mode')`.
  - In `text` mode, `<Segmented label={t('文案任务', 'Text task')} items={tasks} selected={taskId} onSelect={selectTask} disabled={active} />` takes the tiles' place.
- **Models:**
  - With `bridge.mode === 'demo'`, the first entry is `{ id: '__demo__', label: t('演示模型 · 无需 API Key', 'Demo model · No API key required'), short: t('演示模型', 'Demo model') }`.
  - Then one per profile: `label: `${p.name} · ${p.model}${customFormatSuffix(p)}``, `short: p.name`.
  - `onChooseModel` is today's `chooseModel`.
- **Disabled:** `disabled` is Workbench's `active`, as today's tiles and select are.
- **Removed from Workbench:** the visible `h1` and subtitle (replaced by `<h1 className="sr-only">` reading `${HOST_NAMES[host]} 工作台` / `${HOST_NAMES[host]} workbench`), the connection badge, the model strip (`#active-model` and the settings icon button), `.ppt-mode-nav`, and the `选择任务` heading with its tiles. The task description paragraph stays until Phase 2.
- **Test helpers:**
  - `chooseTask(user, name)` clicks the button whose name starts with `任务：` or `Task: `, then `menuitemradio` `{ name }`.
  - `chooseModel(user, name)` does the same with `当前模型：` or `Current model: `.

- [ ] **Step 1: Write the failing tests** in `tests/workbench-header.test.tsx`. Render `Workbench` standalone, as the existing tests do.
  - `lists this app's tasks and switches with a fresh result`: in Word, the task menu lists the five Word tasks. Choosing `提炼摘要` makes the trigger name `任务：提炼摘要`, and the result region shows no previous result.
  - `lists PowerPoint workflows and shows text tasks as a segmented control`: in PowerPoint, the menu lists `素材生成`, `编辑现有`, `数据图表` and `文案与大纲`. Choosing `文案与大纲` shows `radiogroup` `文案任务` with the radios `演示大纲`, `改写文案` and `整理要点`.
  - `chooses a model and opens model settings`: with two profiles, `chooseModel('b · b')` calls `onChooseModel('b')`. `模型设置…` calls `onSettings`.
  - `offers model settings when no model exists`: with `profiles: []` and an Office bridge, the trigger reads `添加模型` and the menu holds only `模型设置…`.
  - `header controls are disabled while the workbench is busy`: during a pending generation, the task and model triggers are disabled.
  - `renders through the header slots and not at all while hidden`: with two detached `div`s as `{ wide: false, start, end }`, `start` contains the task trigger and `end` the model trigger. With `header={null}`, neither trigger exists anywhere.
  - `uses tabs in the wide layout`: with `wide: true`, `start` contains `tablist` `任务` with five tabs, and `生成公式` etc. don't appear in Word.

- [ ] **Step 2: Run them.** `npx vitest run tests/workbench-header.test.tsx`. Expected: FAIL.

- [ ] **Step 3: Implement** `WorkbenchHeader` and the Workbench changes. Wire `header` in App.

- [ ] **Step 4: Update the existing tests:**
  - `workbench-language`: `chooseTask(user, '翻译文本')`. After switching to English, the trigger is named `Task: Translate`. Line 48 opens the model menu and expects `menuitemradio` `/模型设置/`.
  - `app.test` race: `chooseModel(user, 'b · b')`, rerender with `activeId: 'c'`, and expect the trigger name `当前模型：c · c` both before and after `finish()`.
  - `workbench-report-plan:55,213` and `workbench-table-extras:65`: `chooseTask` with the same names.
  - `model-settings:127`: open the model menu and expect `menuitemradio` `OpenAI · gpt-4.1-mini`.

- [ ] **Step 5: Verify.**
  - `npx tsc -b`, then `npm test > <workspace>/t5.log 2>&1; tail -5 <workspace>/t5.log`. Expected: all passed.
  - `grep -rn "aria-pressed" src/components/Workbench.tsx`. Expected: no task or mode buttons left.

- [ ] **Step 6: Commit:** "Move task and model choice into the pane header".

### Task 6: Layout, end-to-end checks, bundle and the before/after gallery

**Files:**
- Modify:
  - `tests/e2e/shell-layout.spec.ts`: rewrite the header tests; keep the chat, notice, scroll and focus tests.
  - The e2e specs with changed selectors:
    - `workflows.spec.ts` (tasks at 162; PPT modes at 64; pages at 86, 102, 113);
    - `complex-workflows.spec.ts` (9, 34, 69, 101–106, 194, 218);
    - `presentation-workflows.spec.ts` (35, 77, 167, 194, 229, 277);
    - `generated-slide-editing.spec.ts` (65–67);
    - `generated-working-copy.spec.ts` (13, 17, 23, 48);
    - `workspace-language.spec.ts` (8, 11).
  - `src/shell/shell.css` and `src/ui/controls.css`, for the fixes these checks find.
- Test: the e2e specs above.

**Interfaces:**

- **Desktop e2e** (1280px, wide layout):
  - Tasks and PPT workflows are `getByRole('tab', { name, exact: true })`, with `aria-selected` in place of `aria-pressed`.
  - Pages stay `button` `对话模式`, `模型设置`, `使用指南`. "Back to the work page" is `button` `返回工作台`.
  - The language toggle stays `button` `/Switch interface language/`.
  - The app switcher stays `button` `Word`, `Excel`, `PowerPoint`.
  - `workspace-language`: the English workflow tab is `Text` (was `Text and Outlines`).
- **Narrow e2e** (an explicit viewport under 960px) uses the overflow menu: `button` `更多选项`, then `menuitem`.

- [ ] **Step 1: Rewrite the header tests** in `shell-layout.spec.ts` (failing until the CSS holds):
  - `header fits one row and its menus stay on screen`. For `zh-CN` and `en`, at widths 300, 320, 360 and 420, and for `word`, `excel` and `powerpoint` on `OFFICE_PANE`, with the synthetic long model `合成测试模型` and model id `gpt-4.1-mini`:
    - the `header` bottom is at most 48;
    - every direct child of the header shares one row (their tops differ by less than 4px);
    - `scrollWidth <= innerWidth`;
    - after opening the task menu, then the overflow menu, each `role=menu` box lies within `[0, innerWidth]`;
    - in `zh-CN` from 320px, the task trigger's label isn't truncated (its `scrollWidth <= clientWidth`).
  - `wide layout shows the top bar with tabs and page buttons`: for `zh-CN` and `en`, at 960 and 1280, on Excel (the longest tabs):
    - the header is 44px tall;
    - `tablist` and `button` `对话模式` / `Chat` are visible;
    - `scrollWidth <= innerWidth`.
  - `the task menu works from the keyboard` (skip WebKit, as the existing focus test does): Tab to the task trigger, Enter, ArrowDown, Enter. The trigger is focused and named `任务：提炼摘要`.
  - Replace `360px browser demo keeps its app switcher within 160px` with `the browser demo's app choice sits in the overflow menu at 360px`: `menuitemradio` `Excel` is visible after opening `更多选项`.
  - Keep the chat-pinned, notices, scroll-memory and focus-ring tests, updating their page buttons to `openPage` steps and the back button to `返回工作台`.

- [ ] **Step 2: Update the other specs** as Interfaces lists.

- [ ] **Step 3: Run.** `npx playwright test --trace off > <workspace>/e2e.log 2>&1; tail -15 <workspace>/e2e.log`. Expected: all passed in Chromium and WebKit, with only the existing documented skips. Fix CSS (not tests) for any header that wraps, overflows or clips.

- [ ] **Step 4: Check the bundle.** `npm run build`. Expected: main JS gzip plus CSS gzip at most 354.2 KB (339.23 + 15). Record both numbers for the PR.

- [ ] **Step 5: Run the Pages and installer checks the PR touches.**
  - `npm run test:pages > <workspace>/pages.log 2>&1; tail -8 <workspace>/pages.log`. Expected: all passed. The Pages build copies `public/icon*`.
  - `npm run format:check`. Expected: no differences (run `npm run format` first if needed).

- [ ] **Step 6: Make the after gallery.**
  - Take the same shots as Task 1 Step 1, saved as `after-*.png`.
  - Add the narrow header with the task menu open, and the overflow menu open.
  - Publish a private before/after Artifact page, for review, with the images inline.

- [ ] **Step 7: Commit:** "Check the new header at every pane width and update end-to-end tests".

---

## After the last task

1. Run the final whole-branch review per superpowers:executing-plans.
   - The user asked for no subagents, so this is a self-review against the package. Then call the advisor as the fresh pair of eyes.
   - Ledger it as `Final review: self-review (no subagents, by request) + advisor`.
2. Use superpowers:finishing-a-development-branch.
   - The user has already chosen to push and open the PR: `feat/redesign-foundation` → `main`, titled "Redesign foundation: porcelain indigo tokens, Fluent icons and the pane header".
   - Summary and test plan in the body; no private artifact links.
   - Note that the pane still needs a look in real Office on Mac and Windows.
3. Phase 2 (Word and Excel) is planned next, on a branch stacked on this one.
