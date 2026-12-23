# Refined porcelain, phase 2 (PowerPoint): Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Make PowerPoint's plan a one-screen outline, show a deck's slide first, and keep every card's main action in reach.

**Architecture:** Text results and PowerPoint cards share one footer, `ActionFooter`, which sticks above the request box by a measured `--composer-height`. A PowerPoint component no longer sits inside `PptCard`; it gets a `frame` function from the thread and returns the card with its own heading, tools and actions in place. The page variants keep today's structure.

**Tech Stack:** React 19, TypeScript, plain CSS custom properties, Fluent System Icons (headless), Vitest + Testing Library, Playwright (Chromium and WebKit).

**Spec:** [2026-12-22-porcelain-look-design.md](../specs/2026-12-22-porcelain-look-design.md), section "Phase 2: PowerPoint".

## Global Constraints

- Everything in the phase 1 plan's Global Constraints.
- What the model is asked and what is written to Office don't change. The one exception is the guidance behind questions about the add-in, which quotes the build button's name.
- Only the card changes. `variant="page"` (More tools, and the tests that render a page) keeps its structure, its picker and its confirmations.
- Accessible names of plan fields and row buttons stay as they are: 第 N 页结论, 第 N 页版式, 第 N 页要点（每行一条）, 第 N 页上移, 第 N 页下移, 在第 N 页后添加一页, 删除第 N 页.
- Guides, READMEs and POWERPOINT.md follow in phase 4. The in-app guide and guidance follow here.

## Review Focus

1. **A panel opens over the box (pasted text, files) while a card's footer is pinned**: the footer moves up with it and never covers the panel. → Task 1.
2. **A card shorter than the window**: its footer sits at the card's end with no gap, and its menu still opens inside the window. → Task 1.
3. **A plan of 20 slides, or takeaways at the 64-character limit in English**: rows stay 44px, text ends in an ellipsis, and the full takeaway is one click away. → Task 2.
4. **A reply that changes the plan or deck while a row or 修改第 N 页 is open**: the open part shows the new content, and nothing points past the last slide. → Tasks 2 and 3.
5. **A deck that can't be inserted here** (the Mac standalone window, a browser): the main button is the first way that works, and the note says why. → Task 3.

---

### Task 1: One footer for every card, pinned above the box

**Files:**
- Modify: `src/components/workbench/{ActionFooter.tsx,workbench.css}`, `src/ui/SplitButton.tsx`, `src/components/presentation/InsertBar.tsx`, `src/components/presentation-runtime.ts`, `src/components/assistant/powerpoint/PptCard.tsx`, `src/components/assistant/{Assistant,Composer}.tsx`, `src/components/assistant/assistant.css`, `src/components/{DeckGenerator,PresentationEdit,DataChart}.tsx`
- Test: create `tests/card-footer.test.tsx`, `tests/e2e/card-footer.spec.ts`; update `tests/ppt-parts.test.tsx`, `tests/e2e/ppt-layout.spec.ts`

**Interfaces:**
- `ActionFooterProps` gains `label?: string` (default 写入), `menuLabel?: string`, `secondary?: { label: string; icon?: ReactNode; onClick: () => void; disabled: boolean }`, `children?: ReactNode` (above the row: a confirmation, or what blocks the main action) and `primary.describedBy?: string`; `alternatives` and `toggleRef` become optional.
- `InsertBarProps.download` is renamed `secondary`.
- In `presentation-runtime.ts`: `interface CardParts { heading?: ReactNode; tools?: ReactNode; bar?: InsertBarProps; children?: ReactNode }` and `type CardFrame = (parts: CardParts) => ReactNode`. `DeckGenerator`, `PresentationEdit` and `DataChart` take `frame?: CardFrame`; a card without one renders `plainFrame` (heading, tools, children, `InsertBar`), which the standalone card tests use.
- `PptCardProps` gains `CardParts`; `heading` replaces the text of its `h2`.
- `Composer` keeps `--composer-height` on its parent equal to its own height.

- [ ] **Step 1: Write the failing unit test** `tests/card-footer.test.tsx`: 'a PowerPoint card puts its main action, its other ways and 放弃 in one group' (render `PptCard` with a `bar`: the group named by `bar.label` holds the main button, the arrow and 放弃); 'a card with nothing to use yet offers 放弃 alone'; 'a blocked main action says why' (`primary.describedBy` reaches the button's description).
- [ ] **Step 2: Write the failing e2e test** `tests/e2e/card-footer.spec.ts`, using the bottom of the card's footer group and the top of `.assistant-composer`:
  - 'a tall result keeps its write button in the window': Word, a 40-line rewrite from the test model, 360×600: at the top, the middle and the end of the scroll the write button is whole between the header and the box.
  - 'the footer moves up with the box': typing six lines leaves it whole; opening 粘贴文字 never has the footer over the panel.
  - "a pinned footer's menu is whole and takes a click": open 更多写入方式, every item's centre hits itself, and 复制 or the first item closes it.
  - 'a focused field is clear of the footer and the box': editing a tall result, focus from the keyboard.
- [ ] **Step 3: Run** both. Expected: FAIL.
- [ ] **Step 4: Implement.** The footer is `position: sticky; bottom: var(--composer-height, 0px); z-index: 4` inside `.assistant-run`, over the box's 3 so its menu can cross it; it spans the card's width, fades what scrolls behind it over 12px, and is static under 440px of height. `ActionFooter` calls `useKeepFocusClear`. Slide changes put 下载原稿备份, and a chart 下载图表 PPT, behind the arrow.
- [ ] **Step 5: Update** `ppt-layout.spec.ts`: 'the deck download menu stays under the pointer over the pinned box' tests a menu that opens down over the box from a card that ends above it. Run `npx vitest run` and `npx playwright test card-footer ppt-layout result-card workbench-layout --trace off`. Expected: PASS.
- [ ] **Step 6: Commit** "Keep every card's main action in reach, in one footer".

### Task 2: The plan as an outline

**Files:**
- Create: `src/components/LayoutDrawing.tsx`, `src/components/DeckTitle.tsx`
- Modify: `src/components/SlidePlan.tsx`, `src/components/DeckGenerator.tsx`, `src/components/deck-generator.css`, `src/core/conversation.ts`, `src/components/GuidePage.tsx`, `src/components/assistant/Assistant.tsx` (examples for PowerPoint replies)
- Test: `tests/slide-plan-editor.test.tsx`, create `tests/deck-title.test.tsx`, `tests/e2e/slide-plan.spec.ts`; update every test that names the build button or reads plan fields without opening a row

**Interfaces:**
- `SlidePlan` props: `plan, context, busy, outdated, canRestore, onChange, onRestore, open: number | undefined, onOpen(index: number | undefined), headingRef?, heading?, children?` (its actions, where it isn't a card's content).
- `planBar({ plan, context, busy, onBuild, onReplan, onFix }): InsertBarProps` in `SlidePlan.tsx`. The primary is t(`按规划生成 ${n} 页`, `Build ${n} slides`); `children` is the first problem as a button calling `onFix(index)`, or as text when no slide has it.
- `planNote(slide: PlanSlide, context: MaterialContext): string` in `SlidePlan.tsx`: the layout, then its data's name, or its count (`条`/*points*, 项/*metrics*, 步/*steps*); a cover, section, statement or closing shows its layout alone.
- `LayoutDrawing({ layout }: { layout: SlideLayout })`: a 32×20 `aria-hidden` drawing for each of the 13 layouts, in tokens only.
- `DeckTitle({ value, label, heading, disabled, onChange })`: the title with a pencil; the pencil opens an input named `label`; Enter or leaving it keeps the text, Escape restores it, and both return focus to the pencil.

- [ ] **Step 1: Write the failing unit tests.** In `slide-plan-editor`: 'shows each slide as one row, closed'; 'opens one row at a time'; 'a slide that can't be built says so on its row, and the footer opens it'; 'a moved slide stays open and keeps focus'; 'a new slide opens with its takeaway focused'; 'removing a slide moves focus to the row in its place'; 'names a chart's data and counts points, metrics and steps'. In `deck-title`: Enter, blur, Escape, focus. The harness holds `open`.
- [ ] **Step 2: Write the failing e2e tests** in `slide-plan.spec.ts`: acceptance 1 (the plan's height, and the build button at both sizes and languages through the scroll); at 320px in English no plan label is cut and nothing scrolls sideways.
- [ ] **Step 3: Run** them. Expected: FAIL.
- [ ] **Step 4: Implement.** Rows are a heading holding the toggle button (`aria-expanded`, `aria-controls`). Actions show an icon and a word: 上移 下移 加一页 删除 · Up Down Add Remove. `DeckGenerator` holds the open row, passes `planBar` to the card's footer, and to `InsertBar` under a folded plan. 已规划 and 已生成 notices stay on the page variant only. The guide and guidance name 「按规划生成」 / *Build*. PowerPoint's reply box reads 例如：第 3 页换成对比 / *e.g. make slide 3 a comparison* for a deck.
- [ ] **Step 5: Update** the other tests, then run `npx vitest run` and `npx playwright test slide-plan deck-generation-timeout presentation-workflows generated --trace off`. Expected: PASS.
- [ ] **Step 6: Commit** "Show the slide plan as an outline".

### Task 3: The deck, slide first

**Files:**
- Modify: `src/components/DeckGenerator.tsx`, `src/components/{DeckReview,DraftLayout,ThemeDesigner,PresentationEdit}.tsx` (labels), `src/components/presentation/{Filmstrip,SlideInspector}.tsx`, `presentation.css`, `deck-generator.css`
- Test: `tests/ppt-cards.test.tsx`, `tests/deck-stage.test.tsx`, `tests/ppt-parts.test.tsx`, `tests/e2e/ppt-layout.spec.ts`; update tests that name the three tools or use the picker in a card

**Interfaces:**
- `SlideInspector({ title, note, open, onOpen, children })`: in the pane a disclosure whose state its owner keeps; on desktop a column.
- `Filmstrip`: the current thumbnail alone has `tabIndex={0}`.
- `cardPage(deck: Locator, n: number)` in `shell-helpers.ts` selects a slide by its thumbnail; `buildDeck` waits for the first one.

- [ ] **Step 1: Write the failing tests.** Unit: 'a deck card shows the slide, then thumbnails, tools and the slide's fields' (document order, no picker); 'the thumbnails are one Tab stop'; 'choosing a finding opens the slide's fields and focuses its thumbnail'; 'the deck's title names its card and can be changed'; 'without a way to insert, the main button is the next way and the note says why'. E2e: acceptance 2 at 360×720 in both languages, and 7 at 320px.
- [ ] **Step 2: Run** them. Expected: FAIL.
- [ ] **Step 3: Implement** the order in the spec for the card. Labels: 换主题 · Themes, 布局 · Layout, 检查 · Review. 下载完整 PPT is an icon in the pane's header and leaves the menu.
- [ ] **Step 4: Update** the other tests; run `npx vitest run` and `npx playwright test ppt generated presentation dark-mode --trace off`. Expected: PASS.
- [ ] **Step 5: Commit** "Show a deck's slide first".

### Task 4: The desktop window

**Files:**
- Modify: `src/components/presentation-runtime.ts` (`CardStatus.wide?: boolean`), `src/components/DeckGenerator.tsx`, `src/components/assistant/Assistant.tsx`, `assistant.css`, `presentation.css`
- Test: `tests/e2e/ppt-layout.spec.ts`

- [ ] **Step 1: Write the failing test**, replacing 'the deck card puts the slide and its inspector side by side' at 1280 and 960: the card is wider than 760 at 1280 and at most 1080; the slide is at least 640 wide at 1280 and 480 at 960; its fields are beside it; the tools are in the card's header; scrolling to the last field keeps the slide's top in the window; the box is as wide as the card. 'a text result keeps its 760px'.
- [ ] **Step 2: Run** it. Expected: FAIL.
- [ ] **Step 3: Implement.** `.assistant[data-wide]` is at most 1080px; a message's bubble stays at most 640px. The deck's grid is `minmax(0, 1fr) 300px`, its stage sticky under the header.
- [ ] **Step 4: Run** `npx playwright test ppt-layout shell-layout --trace off`. Expected: PASS.
- [ ] **Step 5: Commit** "Give a deck the desktop window's width".

### Task 5: Documents, review, pull request

- [ ] DESIGN.md (cards, footer, plan, deck) and CHANGELOG.md's Unreleased, in both languages.
- [ ] All gates: `npm run format:check`, `npm run check`, the whole Playwright suite, `npm run test:pages`, `npx vite build --config offline/vite.config.mjs`, and the overflow sweep over PowerPoint's states.
- [ ] Look at every state in both themes and languages, in the pane and on desktop.
- [ ] Review the branch against the spec, add "4 · Phase 2, as built" to the canvas, scan for personal information, push, and open the pull request against `feat/porcelain-look`.
