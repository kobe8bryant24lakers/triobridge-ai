# Theme Styles Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Add three deck styles (classic, bold, minimal) that change covers, section slides, title rules and card tints, chosen in 字体与主题 or with a quick theme.

**Architecture:** `PresentationTheme.style` drives decoration in `layoutSlide`, so the preview and the export agree. Text positions on content slides do not change. Bold and minimal covers reuse the large-type block of the statement and section layouts.

**Tech Stack:** React 19, TypeScript, Vitest, Playwright, pptxgenjs.

**Spec:** `docs/superpowers/specs/2026-12-03-ppt-theme-styles-design.md`

## Global Constraints

- No style, or `classic`, exports byte-for-byte as before. `tests/render-characterization.test.ts`, its snapshot and the `FROZEN` map are untouched.
- Presets: 蓝色简报 `classic`, 夜间讲堂 `bold`, 纸本阅读 `minimal`.
- Bold and minimal covers fit the title from 44 down to 28 pt and the subtitle from 22 down to 16 pt.
- Every string uses `t(zh, en)`. Prettier and `tsc -b` stay clean.

## Review Focus

- **A bold cover on a slide with its own background picture** keeps the picture visible (no accent fill over it). Pinned in Task 1.
- **A dark theme with the bold style:** accent-filled slides use text readable on the accent. Pinned in Task 1, using 夜间讲堂's colours.
- **A model theme suggestion with a misspelt style** is refused as a whole set with the usual message, and nothing is applied. Pinned in Task 2.
- **Picking the last template after choosing bold** keeps bold. Pinned in Task 3.
- **A bold deck built inside a company template** keeps the template's cover and section layouts, with no accent fill on them. Pinned in Task 1 (framed theme).

---

### Task 1: Drawing the styles

**Files:**
- Modify: `src/presentation/types.ts` (`DeckStyle`, `PresentationTheme.style`)
- Modify: `src/presentation/slide-scene.ts`
- Modify: `src/presentation/render.ts` (`validateTheme`)
- Test: `tests/theme-styles.test.ts` (new), `tests/render-template.test.ts`

**Interfaces:**
- Produces:
  - `type DeckStyle = 'classic' | 'bold' | 'minimal'`.
  - `PresentationTheme.style?: DeckStyle`.

- [ ] **Step 1: Write the failing tests** (`describe('theme styles: drawing')`). `lay(page, style, size?)` is `layoutSlide` with `{ ...DEFAULT_THEME, style }`.
  - Cover:
    - bold: the first element is a `rect` covering the whole page in `color(theme.accent)`. Title and subtitle colours equal `color(readableOn(theme.accent, '#FFFFFF'))`, and so do the footers.
    - minimal: no rect wider than 10% of the page, and the title is named `TrioBridge Title` with a font size between 28 and 44.
    - classic: identical elements to no style.
  - Section, bold: a full-page accent rect, with number and name in the readable-on-accent colour. Minimal: the number's font size is below the classic number's.
  - Content (bullets) title mark:
    - classic: one `line`.
    - bold: no `line`, but a `rect` under the title that is at most 10% of the page wide.
    - minimal: no `line` and no rect above the content area.
  - Metric card fill is bold `tint(accent, background, 0.16)`, minimal `tint(…, 0.04)` and classic `tint(…, 0.08)`.
  - A bold cover with `page.background` set has no full-page rect.
  - A bold cover with 夜间讲堂's colours has title text readable on the accent (contrast of at least 4.5).
  - With a framed (template) theme and bold, a cover has no full-page rect (it uses the template's placeholders).
  - For every slide of `stressDecks.zh` and `stressNewTypes.zh/en` in bold and minimal, at `WIDE` and `STANDARD`: every element is on the page, no text boxes overlap, and there is exactly one `TrioBridge Title`.
  - `renderDeck` with `style: 'loud'` is rejected with 演示稿主题无效.
- [ ] **Step 2: Run them to watch them fail.** Run: `npx vitest run tests/theme-styles.test.ts`.
- [ ] **Step 3: Implement** the table in spec goal 2. Bold and minimal covers and closing slides share the statement and section block code.
- [ ] **Step 4: Run** `npx vitest run tests/theme-styles.test.ts tests/slide-scene.test.ts tests/slide-types.test.ts tests/render-characterization.test.ts tests/render-template.test.ts`. Expected: PASS, with the snapshot unchanged.
- [ ] **Step 5: Commit** "Draw decks in classic, bold and minimal styles".

### Task 2: Presets, validation and model themes

**Files:**
- Modify: `src/presentation/design-themes.ts` (`STYLE_LABELS`, `STYLE_HINTS`, `builtInThemes`, `validatedTheme`, `parseThemes`)
- Modify: `src/components/ThemeDesigner.tsx` (prompt, card label and tile)
- Test: `tests/theme-styles.test.ts` (`describe('theme styles: presets')`), plus the existing theme designer tests

**Interfaces:**
- Produces:
  - `STYLE_LABELS: Record<DeckStyle, string>` (getters, both languages).
  - `STYLE_HINTS: Record<DeckStyle, string>`.

- [ ] **Step 1: Write the failing tests.**
  - `builtInThemes().map((t) => t.style)` equals `['classic', 'bold', 'minimal']`.
  - `validatedTheme({ ...valid, style: 'bold' }).style` is `'bold'`. Without a style, the result has no `style` key. `style: 'loud'` throws.
  - `parseThemes` accepts three themes that differ only in style.
  - A theme set with one invalid style throws.
  - The theme designer card for 夜间讲堂 shows `醒目`.
- [ ] **Step 2: Run them to watch them fail.**
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Run** `npx vitest run tests/theme-styles.test.ts tests/presentation-design.test.tsx`. Expected: PASS.
- [ ] **Step 5: Commit** "Give quick themes a style".

### Task 3: Choosing the style in 字体与主题

**Files:**
- Modify: `src/components/DeckGenerator.tsx` (radio group; `applyTemplate` keeps the style)
- Test: `tests/theme-styles-ui.test.tsx` (new)

- [ ] **Step 1: Write the failing tests.**
  - After generating, choosing 醒目 draws the cover with a full-page accent rect in the main preview (the stage's first child has the accent background).
  - Choosing 经典 restores the band.
  - Applying 夜间讲堂 from 快速换主题 selects 醒目.
  - With 简约 chosen, picking a template file keeps 简约 checked, and so does using the last template after a reload.
  - Downloading after choosing 简约 calls `renderDeck` with `style: 'minimal'`.
- [ ] **Step 2: Run them to watch them fail.**
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Run** `npx vitest run`. Expected: all PASS.
- [ ] **Step 5: Commit** "Choose a deck style in font and theme".

### Task 4: Fit check, docs and verification

**Files:**
- Modify: `tests/e2e/fixtures/slide-canvas.tsx`. Also draw the stress cover and closing slides and `stressNewTypes`, in bold and minimal, as `data-layout="new"` sections (`data-deck` like `style-bold-zh`).
- Modify: `CHANGELOG.md` (EN and ZH), `docs/POWERPOINT.md`, `DESIGN.md`, and the spec's "Changes during implementation"

- [ ] **Step 1: Run** `npx playwright test tests/e2e/layout-overflow.spec.ts --trace off`. Expected: PASS. Check that a mutation (an oversized stress cover title) makes it fail, then restore.
- [ ] **Step 2: Visual check.** All three styles in the default and 夜间讲堂 colours, and bold inside a company template, in Chinese and English. Publish a private gallery before the PR.
- [ ] **Step 3: Docs.**
- [ ] **Step 4: Full verification.** Run: `npx tsc -b && npm test && npm run build && npx playwright test --trace off && npm run test:pages && npm run format:check`. Expected: all green.
- [ ] **Step 5: Commit** "Document deck styles".
