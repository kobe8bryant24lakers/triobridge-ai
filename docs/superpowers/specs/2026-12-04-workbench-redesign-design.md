# Workbench redesign: Office-native layout in porcelain indigo

Status: for approval · 2026-12-04

## Why

The user finds the workbench "too AI-generated" and asked for a redesign from scratch: visual style, layout, interactions and user experience. The current design doesn't need to be preserved.

The current UI reads as machine-made because of:

- a tagline and a large heading inside a tool pane;
- a card around everything;
- a decorative empty state, and pill badges;
- helper text under almost every control;
- one teal on pale grey.

For a tool that edits people's documents, that look costs trust.

From four mocked-up directions and four palettes (a private design canvas shared in the session), the user chose:

- **Direction A, "Inline":** the workbench looks and behaves like a first-party Office pane.
- **Colour 3, "Porcelain indigo":** one calm brand blue in all three apps, with vermilion only for deletions and errors.

## Goals

1. **Office-native.** Office-sized controls, 1px lines, 4px corners, system fonts, Fluent-style icons, no decorative chrome. It should look at home next to Word's own panes.
2. **Porcelain indigo everywhere.** The brand is the same indigo in Word, Excel and PowerPoint. Today's teal is gone from the app, its icon and its assets.
3. **A shorter path.** In a 320px pane you can see the task, the source, the instructions, the result and the main action, and you read down one column.
4. **Review before writing feels familiar.** A text rewrite shows as tracked changes against your selection, like Word's Review tab. A local check also says whether the figures survived.
5. **Nothing lost.** Every current feature, safety step (confirm dialog, "what gets sent" note), language and entry point keeps working.
6. **Both widths.** The task pane (320–480px) is one column. The desktop window (960px and up) uses its width: two columns for Word and Excel, three for PowerPoint.
7. **Light and dark.** The workbench follows Office's theme.

## Non-goals

- No change to model calls, prompts, the Office bridges, write paths, the PPTX builder or file parsing. This is a UI-layer project.
- No new AI features beyond the local figure check and the markup view.
- The Pages homepage and the illustrated guides get their own docs PR after release.
- No product rename.

## Anti-goals (a failure even if everything works)

- "Office-ish" but off: wrong proportions, mixed radii, off-grid spacing. Close is worse than distinct.
- Any feature or safety step lost, or hidden behind more clicks than today without a reason.
- Horizontal scrolling at 320px, or text cut off in Chinese.
- Marketing copy creeping back: taglines, "Your next draft starts here", decorative illustrations.
- Contrast below WCAG AA, or teal left behind anywhere.

## Constraints

- **Office task panes** are 320–480px wide (Windows WebView2, Mac WKWebView). The build target stays `es2020, safari15`.
- **Offline.** The installed workbench works offline, so no remote fonts, scripts or images. Use system fonts only.
- **Languages.** Simplified Chinese (the default) and English must both fit, in every control at 320px.
- **Accessibility.** WCAG 2.1 AA contrast; everything reachable by keyboard; existing semantics kept (labels, roles, live regions).
- **Tests.** 61 test files query mostly by accessible name (about 1,060 role, label and text queries; 57 by class). Controls that survive keep their accessible names. Tests change only where the structure changes, for example task tiles becoming tabs or a menu.
- **Bundle.** At most 40 KB gzip more than v0.15.0, icons included.

## Approaches considered

1. **Own design system, restyled and restructured components (chosen).** Tokens as CSS custom properties; a small set of base controls; components keep their logic and get new markup and CSS.
   - Keeps the bundle small, the logic and most tests intact, and lets the work ship in phases.
2. **Fluent UI React v9 with an indigo brand ramp.** The most literally Office-like.
   - It adds roughly 150–250 KB and a CSS-in-JS styling engine.
   - Every component would move to it at once, and many test selectors would change.
   - The custom parts (slide canvas, markup view, previews) stay custom anyway.
3. **Reskin only (colours and fonts).** Cheapest, but it keeps the layout, cards and copy that make it read as AI-made, so it misses the point.

## Visual system

### Colour tokens

Defined once as CSS custom properties on `:root`, swapped by `[data-theme="dark"]`.

| Token | Light | Dark | Use |
|---|---|---|---|
| `--bg` | `#FFFFFF` | `#0F1524` | pane background |
| `--surface` | `#F3F5FA` | `#18213A` | bars, selected rows, quiet fills |
| `--surface-strong` | `#E9EDF4` | `#22305A` | pressed, segmented background |
| `--line` | `#DDE3EE` | `#2A3554` | 1px dividers, control borders |
| `--ink` | `#18202F` | `#E8ECF5` | text |
| `--muted` | `#586178` | `#9AA4BC` | secondary text (AA on `--bg` and `--surface`) |
| `--brand` | `#23408E` | `#8FA8F0` | primary buttons, links, focus, insertions, "kept" |
| `--brand-hover` | `#1B3373` | `#A9BCF4` | hover |
| `--brand-tint` | `#E8EDF8` | `#22305A` | selection, checks, selected tab |
| `--danger` | `#C2412D` | `#F07A63` | deletions, errors |
| `--warning` | `#8A5A00` on `#FFF4E0` | `#E0B25C` on `#3A2E12` | warnings |

There is no green in the UI. "Kept" and success use the brand indigo. Office's own host colours appear only in host glyphs.

### Type

- **Family:** `"Segoe UI Variable Text", "Segoe UI", -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei UI", "Microsoft YaHei", sans-serif`.
- **Sizes:**
  - 12: captions and notes
  - 13: secondary text
  - 14: body and controls
  - 15: document previews
  - 16: pane titles
  - 20: desktop page titles
- **Weights:** 400 and 600 only. Line height 1.45; previews 1.65.

### Shape and space

- 4px grid.
- Control heights 32 (compact) and 36 (default).
- 4px corners; 1px lines.
- No shadows except menus, popovers and dialogs (two Fluent-like elevations).
- Focus ring: 2px `--brand`, offset 1px.

### Icons and mark

- **Icons:** Fluent System Icons (`@fluentui/react-icons`, MIT; tree-shaken; 16 and 20 regular) replace `lucide-react`.
- **Mark:** today's three-arch mark stays, recoloured in the indigo ramp (`#8FA8F0`, `#4A66B5`, `#23408E`). `public/icon.svg` and the 32px and 80px PNGs are regenerated, and `public/ASSETS.md` is updated.

## The shell

### Task pane (narrower than 960px)

- **Header (48px):** the mark (16px); the task switcher (current task + chevron; a menu of this app's tasks); the model button (name; a menu of models + "Model settings…"); an overflow menu (Chat, Settings, Guide, language).
  - The language item names the language it switches to, as the 文A button does today.
- **Removed:** the sidebar, the "Word Workspace" heading and subtitle, the "Connected to Office" badge, the footer tagline and the version line (the version moves to Settings › About).
- **Notices** are inline message bars under the header (info, warning, error). They don't stack over the content.

### Desktop window (960px and wider)

- **Top bar (44px):**
  - the mark;
  - in the browser demo or the standalone window, an app switcher (Word · Excel · PowerPoint);
  - pivot tabs for this app's tasks, or for PowerPoint's four workflows;
  - on the right: model button, Chat, Settings, Guide, language.
- **Body:**
  - Word and Excel: a 400px input column and a flexible result column.
  - PowerPoint: three columns.

## Word and Excel

One column in the pane, read top to bottom:

1. **Source row.**
   - With a selection: "Your selection · 192 characters · Workshop brief.docx" and "Read again".
   - Tasks that need no source show what they work on instead. For Excel formulas: "Formula target: select the cell in Excel", which becomes "Sessions!B6 · table A1:C4" after generating.
   - Structured Report adds a files row: "Files (2)", which opens the existing picker.
2. **Instructions.** An input that grows to four lines, with quick chips that fill or append common requests:
   - Rewrite: Shorter · More formal · Plain language · Keep my terms
   - Summarize: One sentence · Bullets · Actions only
   - Translate: the target-language select replaces the chips
   - Draft: Notice · Email · Plan
   - Excel: Sum · Average · Percentage of total
   - Structured Report: "Outline first" sits beside Generate.

   **Generate** is the primary button until a result exists, then becomes an icon button, "Generate again".
3. **Result.**
   - A title for the kind of result (Draft, Formula, Report, New sheet, Answer) and a count ("4 changes", "2 sections · 1 table").
   - For plain-text rewrites, a **Markup | Final** switch (below).
   - The existing previews (formula with its target line, table, report, outline) are restyled, not changed.
   - A checks row (figures, warnings).
   - **Refine:** a one-line "Ask for a change…" input. The editing history sits behind "History (n)" instead of a standing panel.
4. **Action footer.** Pinned to the bottom.
   - A split button for the main write, with a menu for the alternatives.
   - A secondary button and Discard.
   - One line on what gets sent.

| Result | Primary | Menu |
|---|---|---|
| Word text | Replace selection | Insert below · Copy · Download text |
| Word report | Insert report | Copy · Download JSON |
| Excel formula | Write to Sessions!B6 | Copy |
| Excel table | Create sheet | Copy · Download JSON |
| Answers (explain, Q&A, analyze, summaries without Word) | Copy | Download text |

The confirm dialog stays, restyled as an Office dialog. Its title is the action ("Replace the selection?"). It shows current and new content side by side (stacked in the pane) and keeps the Excel fill choice.

States and editing:

- **Generating.** Generate becomes Stop. The result area shows "Generating…" with the model's name, and nothing else moves. Ctrl+Enter (⌘↵ on Mac) in Instructions generates.
- **Failure or Stop.** An error message bar in the result area, with Try again. The previous result stays, as today.
- **Editing a result.** An Edit button in the result header opens today's editors in place (text, outline, report, table) and becomes Done. Cancel restores the previous result.
- **Report outline.** "Outline first" produces the outline as the first result, in the result column on desktop and below the instructions in the pane. Its primary button is "Build report from outline".

### Markup view (new)

- **Where:** plain-text rewrites in Word and PowerPoint (no Markdown block structure in the result). Headings, lists and tables show Final only, and Markup is disabled with a short reason.
- **What:** inline tracked changes against the read selection: deletions struck through in `--danger`, insertions underlined in `--brand`. Screen readers hear "inserted" and "deleted".
- **How:** a token diff. Latin text splits into words and punctuation; Chinese, Japanese and Korean text splits into single characters. The diff is computed locally (Myers/LCS) on at most 30,000 characters, already the source limit.
- **Per-change accept/reject:** clicking a change, or tabbing to it and pressing Enter, offers Accept / Reject. Every change starts accepted, and the header counts them ("3 of 4 changes"). Apply writes the merged text, and the confirm dialog shows that text. Rejecting every change disables Apply.

### Figure check (new, local)

Numbers are extracted from the source plus instructions, and from the result:

- digits with decimals, thousands separators, %, ‰ and full-width digits, normalised;
- Chinese numerals are out of scope.

The check reports:

- **"All N figures kept":** when every source number appears in a rewrite or translation.
- **"Not in your source: 41.7%, 2025":** numbers in the result that appear in neither the source nor the instructions. Applies to every text task and to reports.

It never blocks writing, sends nothing anywhere and runs in under 50 ms for 30,000 characters.

## PowerPoint

### Desktop (960px and wider): three columns

- **Top bar:** pivot tabs Create from files · Edit slides · Charts · Text. Text holds today's three tasks (Presentation outline · Rewrite slide text · Organize key points) as a segmented control. They use the Word layout above.
- **Toolbar:** Plan again · Rebuild · Template ▾ · Style ▾ · Size ▾ · Review ▾ · Themes ▾ · Layout ▾. The last three are today's whole-draft tools.
- **Left:** sources (checkboxes), brief, slide count, "what gets sent".
- **Centre:** the selected slide drawn large, with a filmstrip of thumbnails below.
- **Right:** an inspector for the selected slide: takeaway, layout, points, speaker notes, background, source, and review findings with their fixes.
- **Bottom bar:** insertion target note · Download · split button "Insert after slide N" (menu: Append to end · Open in PowerPoint · Open a working copy).
- **Before a deck exists:** the centre shows the slide plan as compact rows (takeaway · layout · points) with Build deck from plan.

### Task pane: the same parts in one column

- **Before generating:** sources (collapsible) → brief → count → Plan slides / Generate deck.
- **After generating:** a horizontal filmstrip → the selected slide → "Slide N" details (collapsible) → a pinned insert bar.

### Other workflows

Edit slides, Charts and Text keep their behaviour. They move onto the same command bars, inspector and message bars. In the pane, the task switcher lists the four workflows.

## Other screens

- **Settings:** sections with headings and 1px separators.
  - Desktop puts labels on the left; the pane stacks them.
  - The model list shows the active model selected.
  - Advanced settings stay behind a disclosure.
  - About holds the version.
- **Chat:** a plain message list, no avatars or bubbles. Your messages sit on `--surface`, answers on `--bg`. The input is pinned.
- **Guide:** short how-to sections and the two PPTX guide downloads. No hero.
- **Dialogs:** title, body, buttons on the right, 4px corners, elevation 16.
- **Empty states:** one sentence with the next action, such as "Select text in Word, then choose Read selection". No illustrations.

## Copy rules

- No taglines, slogans or workspace headings.
- Sentence case.
- Helper text only where an action has a consequence people can't see: what gets sent, what gets replaced, what Excel or PowerPoint will do.
- Chinese and English change together; Chinese labels stay short enough for 320px.
- Accessible names of surviving controls don't change.

## Theming

- **Light** is the default.
- **Dark:** the task pane reads `Office.context.officeTheme` (body background luminance) and listens for theme changes where the API offers them. The standalone window and the browser demo follow `prefers-color-scheme`.
- **Previews** stay as their output looks: a slide or a Word paragraph doesn't turn dark.

## Accessibility

- Tokens are chosen to pass AA, and `--muted` passes on `--bg` and `--surface`.
- Menus and split buttons follow the ARIA menu-button pattern: arrow keys, Esc, return focus.
- Tabs follow the tabs pattern.
- The markup view uses `<ins>` and `<del>` with visually hidden labels.
- Motion is limited to 120 ms fades and slides, off under `prefers-reduced-motion`.

## Testing

- Keep accessible names; update tests where tiles become tabs or menus, or panels become disclosures.
- New unit tests:
  - the diff tokenizer: Latin, CJK, mixed, punctuation and numbers;
  - the figure extraction and comparison;
  - the theme detection.
- New e2e checks, in Chinese and English:
  - no horizontal scroll at 320px on each screen;
  - keyboard paths through the task menu, the split button and the confirm dialog.
- A token check: no colour literal outside the token file, except slide and preview content.
- A before/after gallery per phase for review.

## Phases

The work comes as stacked PRs, released together as v0.16.0.

1. **Foundation:** tokens, base controls (button, split button, menu, tabs, segmented, input, select, chip, message bar, dialog), Fluent icons, recoloured mark and icons, the shell (pane header, desktop top bar, menus), copy clean-up in the shell.
2. **Word and Excel:** source row, instructions and chips, result area, markup view, figure check, action footer, refine input, the restyled previews and confirm dialog.
3. **PowerPoint:** create from files (three columns and pane), plan rows, filmstrip and inspector, insert bar; Edit slides, Charts and Outline on the new system.
4. **Settings, Chat, Guide, dark mode,** a final accessibility and 320px pass, then the release. The guides and the Pages refresh follow as a docs PR.

## Risks

- **Size.** About 16,000 lines of components and 2,800 lines of CSS. Mitigated by the phases and by not touching logic.
- **Test churn** where structure changes. Mitigated by keeping names and updating tests in the same commit as the change.
- **Diff quality on mixed Chinese and English text.** Mitigated by character-level CJK tokens and tests on real samples.
- **Office theme detection** differs between Windows and Mac versions. Falls back to light.

## Left to the builder

- Component and CSS file organisation.
- Which icon goes with each action.
- The PowerPoint layout between 600 and 960px.
- Exact chip lists in Chinese.
- Timings within the motion rules.

## Decided by the user

- Direction A, "Inline" (Office-native).
- Colour 3, "Porcelain indigo".
- Per-change accept/reject in the markup view: yes.
- Dark mode, following Office: yes, in this project (phase 4).
- The mark: keep today's three arches, recoloured indigo.

## Calls made in this design (the user can overrule)

- Own CSS design system rather than Fluent UI React v9 (see Approaches).
- Fluent System Icons replace `lucide-react`.
- The language switch moves into the overflow menu, so the 320px header has room. It still names the language it switches to.
- The version moves from the sidebar to Settings › About.
- No green in the UI: "kept" and success use indigo; warnings are amber; errors and deletions vermilion.
- Editing history moves behind "History (n)"; refining is a one-line input.
- The desktop layout starts at 960px.
- Stacked PRs per phase, one release (v0.16.0) at the end.
- The figure check skips Chinese numerals (一百二十) for now.
