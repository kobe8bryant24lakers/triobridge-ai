# One Assistant Box, Phase 4 (Guides, README, Pages) Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** The illustrated guides, both READMEs, both homepages, `docs/POWERPOINT.md` and TESTING.md's checklist teach the request box that phases 1–3 shipped. v0.17.0 follows in its own PR, on the user's word.

**Architecture:**

- **No app code changes.** Docs, two decks, one screenshot and one new test file.
- **Screenshots** come from a scratch harness kept in this plan's git-ignored workspace (`.superpowers/sdd/<plan>/harness/`). It renders `App` in office mode with a bridge holding the workshop data, and routes the tutorial model to canned replies. It is never committed.
- **Decks:** a scratch builder (python-pptx and lxml in a venv) rebuilds each deck from its v0.16.0 git copy at `da1c638`.
  - The skill's `add_slide.py` clones design slides, `clean.py` drops unused ones, then python-pptx fills text, pictures and notes.
  - One outline table (below) drives both languages.
- **`tests/user-docs.test.mjs`** (node, `fflate`) guards what can drift: page numbers, Contents links, notes, section order, retired terms, and the slide counts quoted in the READMEs and on the homepages.

**Tech Stack:**

- Python 3.12 venv with python-pptx 1.0.2, lxml and Pillow (scratch).
- The pptx skill's `add_slide.py`, `clean.py`, `office/validate.py` and `office/soffice.py`.
- LibreOffice with `FONTCONFIG_FILE` listing `/System/Library/Fonts`, then pdftoppm.
- Playwright (chromium) for the captures.
- node:test with `fflate`.

**Spec:** `docs/superpowers/specs/2026-12-13-one-assistant-box-design.md`, section "Phase 4: Guides, README, Pages and release" (approved 2026-12-14; corrected the same day: the homepage's three app previews are drawings and stay).

## Global Constraints

**The decks**

- Build from the git copies at `da1c638` (`git show da1c638:docs/assets/<deck>`), never from a rebuilt copy. Reuse their slide designs, fonts and colours, at 13.333 × 7.5 in.
- English: 34 slides, as in the outline. Chinese: the same 34, plus the 成稿优化 slides that still apply (the label check decides).
- Each slide covers one job. A slide that shows the interface gets a fresh screenshot. Every slide after the cover has notes with steps and sample prompts.
- Kept, with updated text: the workshop sample data, the linked Contents slide, installation (Windows and Mac), model settings and troubleshooting.
- Removed: the task and workflow choosers, the four PowerPoint modes, preview-then-confirm and the Chat page.
- Every quoted UI label in slide text and notes exists in the app's current `t('中文', 'English')` strings, in that deck's language.
- No 文A in English slide text; the slide fonts lack the glyph. Notes may name it.
- The cover says v0.17.0, the version that ships the box.
- `docProps/core.xml` gains no creator or lastModifiedBy. The decks are opened in PowerPoint only as scratch copies, closed without saving.

**Screenshots**

- Light theme, 460 CSS px pane at deviceScaleFactor 2 (920 px wide), as in v0.16.0.
- Fictional workshop data only.
- English shots in the English UI, Chinese shots in the Chinese UI. No mixed-language screens.

**Homepage**

- `docs/assets/workbench.png` keeps its name and 1440 × 877 size, and both homepages keep sharing it (Chinese UI, as today). `office-*.webp` are drawings and stay unchanged.
- The four steps are exactly: EN "Connect a model", "Select and send", "Check the card", "Write"; ZH 连接模型、选中并发送、检查卡片、写入.
- The steps say that Undo reverses a write, and that a formula over a filled cell, Fill down and slide reorders ask first.

**Not in this PR**

- No version bumps, download-link changes or CHANGELOG heading. Those belong to the release PR.
- The CHANGELOG gets one Unreleased line per language.

**Commits and PR**

- Commits as `kobe8bryant24lakers` with the noreply email, ending with the Co-Authored-By line. No model identifiers anywhere. No `/Users/`, scratch or `/private/tmp` paths in committed files.

## Review Focus

1. **Text overflow in reused boxes.** New copy in a box sized for old copy, and the Chinese line breaks in particular. Each deck task runs `fit.py` and reviews a full-size render of every slide.
2. **A repair prompt in desktop PowerPoint** after cloning: shared notes or media parts, or broken hyperlink rels. Each deck task runs `validate.py --original`, and Task 6 opens scratch copies in PowerPoint for Mac.
3. **Contents rows that jump to the wrong slide, or ranges that skip or overlap**, after reordering. The guard test checks links and ranges in both decks.
4. **Guide text that names a label the app no longer has, or describes behaviour the app doesn't have** (what asks first, what is read on Send). The label check runs on both decks. Each slide's behaviour claims are checked against the e2e tests that pin them (`tests/e2e/workflows.spec.ts`, `presentation-workflows.spec.ts`, `pages-layout.spec.ts`) during the deck tasks.
5. **Language mixing in screenshots** (an English label in a Chinese shot, or the reverse), and screenshots that show a demo-mode notice. Each capture is viewed. `capture.cjs` fails a shot whose pane shows the demo notice text.

---

## The outline (drives Tasks 1–3)

Design numbers are v0.16.0 slide numbers. Slides 1–45 have the same designs in both decks. "→ GS" means recolour to the Getting started palette, which the two new cross-app sections (the request box; asking and following up) use.

| #     | Section                 | Working title (EN)                                                 | Design   | Captures                               |
| ----- | ----------------------- | ------------------------------------------------------------------ | -------- | -------------------------------------- |
| 1     | —                       | Cover (v0.17.0)                                                    | 1        | —                                      |
| 2     | Getting started         | Find your task (Contents, 8 rows)                                  | 2        | —                                      |
| 3     | Getting started         | Your first request in Word                                         | 3        | —                                      |
| 4     | Getting started         | Two ways to open the Windows workspace                             | 4        | —                                      |
| 5     | Getting started         | The Mac window and task pane                                       | 5        | —                                      |
| 6     | Getting started         | What happens when you send                                         | 6        | —                                      |
| 7     | Model settings          | Connect a local or custom model                                    | 7        | `settings-models`, `settings-advanced` |
| 8     | Model settings          | Match the protocol to the API endpoint                             | 8        | —                                      |
| 9     | Model settings          | Share model settings across apps                                   | 9        | —                                      |
| 10    | The request box         | Start with a suggestion, or just type                              | 13 → GS  | `box-starters`                         |
| 11    | The request box         | The action button and Redo as                                      | 11 → GS  | `action-menu`, `redo-as`               |
| 12    | The request box         | Add pasted text and files with +                                   | 12 → GS  | `plus-menu`, `files-attached`          |
| 13    | The request box         | One conversation, and New conversation                             | 16 → GS  | `thread`                               |
| 14    | Word                    | Review a rewrite as tracked changes                                | 12       | `word-markup`, `word-reject`           |
| 15    | Word                    | Summarize, translate, or draft                                     | 14       | —                                      |
| 16    | Word                    | Build a report from your files                                     | 17       | `word-outline`, `word-report`          |
| 17    | Word                    | Replace the selection or insert at the cursor                      | 13       | `word-write`                           |
| 18    | Excel                   | Write a formula into its cell                                      | 19       | `excel-formula`                        |
| 19    | Excel                   | Fill a formula down the column                                     | 21       | `excel-fill`                           |
| 20    | Excel                   | Explain formulas and analyze data                                  | 20       | `excel-explain`                        |
| 21    | Excel                   | Create a new sheet from a description                              | 23       | `excel-table`                          |
| 22    | PowerPoint              | Make a deck: plan first, then build                                | 30       | `ppt-plan`, `ppt-deck`                 |
| 23    | PowerPoint              | Use a company template and a style                                 | 31       | `ppt-design`, `ppt-template`           |
| 24    | PowerPoint              | Change selected slides                                             | 34       | `ppt-change`                           |
| 25    | PowerPoint              | Build an editable chart from data                                  | 37       | `ppt-chart`, `ppt-chart-data`          |
| 26    | PowerPoint              | Outlines, slide text and key points                                | 26       | —                                      |
| 27    | PowerPoint              | More tools                                                         | 40       | `ppt-more`                             |
| 28    | Ask and follow up       | Ask with or without a selection                                    | 11 → GS  | `ask-word`, `ask-ppt`                  |
| 29    | Ask and follow up       | Chat without reading the document                                  | 13 → GS  | `chat`                                 |
| 30    | Ask and follow up       | Follow up on an answer                                             | 16 → GS  | `follow-up`                            |
| 31    | Troubleshooting         | Why a response can be cut short                                    | 42       | —                                      |
| 32    | Troubleshooting         | Recover after a write fails                                        | 43       | —                                      |
| 33    | Troubleshooting         | Connection and installation problems                               | 44       | —                                      |
| 34    | Troubleshooting         | What to check before sharing                                       | 45       | —                                      |
| 35–38 | 成稿优化 (Chinese only) | Old Chinese slides 46–49, each kept only if the label check passes | zh 46–49 | `ppt-themes`, `ppt-layout` where kept  |

**Contents rows (8), and section labels in slide order:**

- EN: Getting started 03–06 · Model settings 07–09 · The request box 10–13 · Word 14–17 · Excel 18–21 · PowerPoint 22–27 · Ask and follow up 28–30 · Troubleshooting 31–34.
- ZH: 开始使用 · 模型设置 · 输入框 · Word · Excel · PowerPoint · 提问与追问 · 排查与维护, then 成稿优化 as the footer link it is today, if any of its slides stay.

Slide 2 keeps its own label, Getting started (开始使用). The Contents slide moves from 3 × 2 rows to 4 × 2: rows every 1.08 in from y = 2.50 in, subtitles 0.60 in below each row's top.

---

### Task 1: Screenshot harness and captures, in both languages

**Files (scratch only; nothing committed):**

- Create: `.superpowers/sdd/2026-12-14-one-assistant-box-phase4/harness/guide-pane.html` and `guide-pane.tsx`
- Create: `<scratchpad>/p4/tools/capture.cjs`
- Create: `<scratchpad>/p4/tools/strings.py`, which already exists and writes `strings.json`
- Create: `<scratchpad>/p4/shots/{en,zh}/<capture>.png`

**Interfaces:**

- Produces: 29 PNGs per language, named as in the outline's Captures column. Chinese also gets `ppt-themes` and `ppt-layout`. Each is 920 px wide, except crops that the outline marks for a wider frame.
- Produces: `strings.json`, a list of `{at, zh, en}` pairs read from `src`, for the label check.
- Consumes: `App` from `src/App.tsx`, `createDemoBridge` from `src/office/demo.ts` (for its write plans and presentation access only), and the payload formats pinned in the e2e specs.

- [ ] **Step 1: Write `guide-pane.tsx`.** It renders `<App officeBridge={bridge} />`, where `bridge` = `{ ...createDemoBridge(host, () => {}), mode: 'office', readSelection, formulaTarget }`, with workshop data chosen by `?host=word|excel|powerpoint&lang=en|zh-CN&scene=<name>`:
  - **Word:** "The pilot is on Wednesday. Please prepare your materials in advance.", and a workshop recap passage (three sessions: 18, 24 and 30 attendees; 72 in total; 50 feedback forms). Chinese versions mirror the English ones.
  - **Excel:** sheet Sessions, A1:C4 = Session / Attendance / Feedback forms, rows 18/12, 24/16 and 30/22, with B6 selected (the target for `=SUM(B2:B4)`).
  - **PowerPoint:** the demo presentation access, with slide titles replaced by workshop titles.
  - **Files:** `workshop-brief.md` and `sessions.csv`, served to the + menu's file input by Playwright's `setInputFiles`.

  The tutorial model is a localStorage profile: Local API, `http://127.0.0.1:8001/v1`, `example-model`, Claude (Anthropic Messages), no key, 60 s. Capture contexts route `http://127.0.0.1:8001/v1/messages` to canned replies, in that protocol's response shape. The language is set the way `tests/e2e/workspace-language.spec.ts` sets it.

- [ ] **Step 2: Write `capture.cjs <lang> <outdir> [names…]`.** It runs one named scene per outline capture, serves the harness with `npm run dev -- --port 3117`, waits for each state through role and text locators, then crops to the region the slide needs.
  - Stretch the viewport to the page height before cropping, because the footer is sticky.
  - Click a tracked change with the mouse at its centre.
  - Fail the scene if the pane contains the demo notice (`以下为固定演示样例` / `This is fixed demo content`).
  - Exit non-zero if any scene fails.
- [ ] **Step 3: Run it in both languages.**
  - Run: `node capture.cjs en shots/en && node capture.cjs zh-CN shots/zh`
  - Expected: exit 0; 29 files in `shots/en` and 31 in `shots/zh`.
- [ ] **Step 4: View every PNG.** Each one must show:
  - the outline's job;
  - workshop data;
  - one language only;
  - no demo notice;
  - no cut-off card edges.

  Re-shoot any that fail, then record the list in the ledger.

---

### Task 2: The English guide

**Files:**

- Create: `tests/user-docs.test.mjs`
- Modify: `docs/assets/TrioBridge-AI-User-Guide-en.pptx` (rebuilt)
- Modify: `README.md:7` (slide count only), `docs/index.html:447` (slide count only)
- Scratch: `<scratchpad>/p4/tools/{build_deck.py,copy_en.py,labels.py,fit.py,render.sh}`

**Interfaces:**

- Produces, used by Tasks 3–5:
  - `readDeck(path) → { slides: [{ label, text, notes, links }] }`, exported only inside `tests/user-docs.test.mjs`. `label` is the slide's first text run, `links` the 1-based targets of its internal slide-jump links.
  - `build_deck.py --lang <en|zh-CN> --base da1c638 --out <pptx>`, which reads `OUTLINE` (the table above as data) and `COPY` (`copy_en.py` or `copy_zh.py`). Each slide's `COPY` entry gives:
    - `title`;
    - `texts`: every content text box in shape-tree order, with the count checked against the design;
    - `pictures`: `(capture, alt)` per picture frame, the image fitted inside the frame's region by aspect and centred;
    - `notes`.
  - `labels.py <pptx> <lang>`: lists each quoted label (EN “…”, ZH 「…」) not found in `strings.json`. Exit 1 if any.
  - `fit.py <pptx>`: lists each text box whose estimated lines exceed its height, using PIL metrics for the run's font and size. Exit 1 if any.
- Consumes: Task 1's shots and `strings.json`.

- [ ] **Step 1: Write the failing test, `tests/user-docs.test.mjs`** (EN only for now; Task 3 adds zh-CN):

```js
const GUIDES = { en: 'docs/assets/TrioBridge-AI-User-Guide-en.pptx' };
const SECTIONS = { en: ['Getting started', 'Model settings', 'The request box', 'Word', 'Excel',
  'PowerPoint', 'Ask and follow up', 'Troubleshooting'] };
const RETIRED = { en: ['Read selection', 'Generate a preview', 'Chat page', 'Table Q&A',
  'Create from files', 'Edit slides'] };
test('each guide numbers its pages out of its real slide count', …);
  // every slide n ≥ 2 contains `${pad2(n)}  /  ${total}`
test('each guide\'s Contents rows jump to the first slide of their ranges', …);
  // slide 2's link targets == the starts of its "NN–MM" ranges; ranges cover 3..total
  // with no gap or overlap (zh-CN: the 成稿优化 footer range included)
test('each guide runs its sections in order', …);
  // distinct consecutive labels of slides 3..total == SECTIONS[lang] (zh: + 成稿优化 if present)
test('every slide after the cover has speaker notes', …);
test('the guides teach the box, not the retired screens', …);
  // no RETIRED[lang] term in any slide text or notes
test('English slides keep 文A out of their text', …);
test('the READMEs and homepages quote each guide\'s real slide count', …);
  // README.md "(PowerPoint, N slides)"; docs/index.html "PowerPoint · N slides · English"
```

- [ ] **Step 2: Run it.**
  - Run: `node --test tests/user-docs.test.mjs`
  - Expected: FAIL on "runs its sections in order" and "teach the box", because the v0.16.0 deck still has six sections and says "Read selection". The page, Contents, notes, 文A and count tests pass on the old deck: they are invariants the rebuild must keep.
- [ ] **Step 3: Build the scratch tools and `copy_en.py`.** Write the copy slide by slide from the outline, the screenshots and the app's behaviour as the e2e specs pin it:
  - Send reads the selection.
  - The card shows the result.
  - The write button writes, and Office Undo reverses it.
  - A formula over a filled cell, Fill down and slide reorders ask first.
  - Follow-ups send at most 7 earlier pairs.
  - 对话 never reads the document.

  Box sizes follow the old copy's length. Notes carry steps and sample prompts.

- [ ] **Step 4: Build the deck and run every check.**
  - Run: `python build_deck.py --lang en --base da1c638 --out docs/assets/TrioBridge-AI-User-Guide-en.pptx && python <skill>/scripts/office/validate.py docs/assets/TrioBridge-AI-User-Guide-en.pptx --original <old en.pptx> && python labels.py … en && python fit.py … && sh render.sh …`
  - Expected: validate passes, labels prints nothing and exits 0, fit exits 0, and render writes 34 JPGs and a contact sheet.
- [ ] **Step 5: Review each render at full size.** Check the Visual QA list from the pptx skill:
  - overflow;
  - overlap;
  - titles at the same height;
  - recoloured slides matching Getting started;
  - pictures inside their panels;
  - Contents in 4 × 2 rows.

  Fix the copy or the builder and rebuild until clean.

- [ ] **Step 6: Update the counts.** Set `README.md:7` and `docs/index.html:447` to 34 slides. Run `node --test tests/user-docs.test.mjs` and `npm test`. Expected: PASS.
- [ ] **Step 7: Commit.** Add `tests/user-docs.test.mjs`, the deck, `README.md` and `docs/index.html`, with the message "Rebuild the English guide around the request box".

---

### Task 3: The Chinese guide

**Files:**

- Modify: `docs/assets/TrioBridge-AI-User-Guide-zh-CN.pptx` (rebuilt), `tests/user-docs.test.mjs` (add zh-CN)
- Modify: `README.zh-CN.md:7` and the slide count in `docs/zh-CN.html` (counts only)
- Scratch: `<scratchpad>/p4/tools/copy_zh.py`

**Interfaces:**

- Consumes: Task 2's `build_deck.py`, `labels.py`, `fit.py`, `render.sh` and `readDeck`.

- [ ] **Step 1: Extend the test.**
  - `GUIDES['zh-CN']`.
  - `SECTIONS['zh-CN'] = ['开始使用','模型设置','输入框','Word','Excel','PowerPoint','提问与追问','排查与维护']`, plus `'成稿优化'` when the deck has it.
  - `RETIRED['zh-CN'] = ['对话模式','表格问答','编辑现有','文案与大纲','素材生成','「读取选区」','「生成预览」']`.
  - Count patterns: `（PowerPoint，N 页）` in `README.zh-CN.md`, `PowerPoint · N 页 · 简体中文` in `docs/zh-CN.html`.
- [ ] **Step 2: Run it.**
  - Run: `node --test tests/user-docs.test.mjs`
  - Expected: FAIL on zh-CN sections and retired terms only.
- [ ] **Step 3: Decide the 成稿优化 slides.** Run `labels.py` on old slides 46–49 rewritten for the box. Keep a slide only if every label it needs exists. Ledger the ruling for each slide, then write `copy_zh.py`.
- [ ] **Step 4: Build and check.**
  - Run: `build_deck.py --lang zh-CN …`, then validate `--original`, `labels.py … zh-CN`, `fit.py`, and `render.sh` with CJK fonts.
  - Expected: all exit 0, and the slide count is 34 plus the 成稿优化 slides kept.
- [ ] **Step 5: Review every render at full size, as in Task 2.**
- [ ] **Step 6: Update the counts.** Set `README.zh-CN.md:7` and the zh-CN homepage count to the deck's count. Run `node --test tests/user-docs.test.mjs` and `npm test`. Expected: PASS.
- [ ] **Step 7: Commit** "Rebuild the Chinese guide around the request box".

---

### Task 4: The homepage, in both languages

**Files:**

- Modify: `docs/index.html`, `docs/zh-CN.html`, `docs/assets/workbench.png`, `tests/pages.test.mjs`

**Interfaces:**

- Consumes: the browser demo (`npm run dev`), Chinese UI, with a canned model.

- [ ] **Step 1: Write the failing test in `tests/pages.test.mjs`, "the homepages teach the request box".**
  - EN `docs/index.html` contains the four steps "Connect a model", "Select and send", "Check the card" and "Write".
  - EN lacks "Review the preview", "Confirm the destination" and "Material folders".
  - ZH contains 连接模型, 选中并发送, 检查卡片 and 写入.
  - ZH lacks 表格问答, 素材生成 and 确认写入.
  - Both say "Undo" / 撤销, and name what asks first.
  - The `workbench.png` IHDR is 1440 × 877.
- [ ] **Step 2: Run it.**
  - Run: `node --test tests/pages.test.mjs`
  - Expected: FAIL on the step and term assertions; the size assertion passes, as an invariant.
- [ ] **Step 3: Rewrite the text.** In both pages, rewrite the hero captions, the features (what you ask for in Word, in Excel and in PowerPoint, plus "Ask and follow up") and "From selection to result" around the box. Keep the section ids, the layout classes and the `#guide` text that hosted.spec checks (`127.0.0.1:8001/v1`).
- [ ] **Step 4: Retake `workbench.png`.** Use the Chinese browser demo at a 1200 × 731 viewport and deviceScaleFactor 1.2, with a Word rewrite card showing tracked changes. Save it as PNG at 1440 × 877.
- [ ] **Step 5: Run the checks.**
  - Run: `node --test tests/pages.test.mjs && npm run test:pages`
  - Expected: PASS, with 20 or more hosted checks green.
- [ ] **Step 6: View both pages.** Look at each at 360 and 1280 px.
- [ ] **Step 7: Commit** "Show the request box on both homepages".

---

### Task 5: READMEs, POWERPOINT.md, TESTING.md and the changelog

**Files:**

- Modify: `README.md`, `README.zh-CN.md` ("Working with documents" and the guide lines), `docs/POWERPOINT.md`, `docs/TESTING.md`, `CHANGELOG.md`, `tests/user-docs.test.mjs`

- [ ] **Step 1: Extend `tests/user-docs.test.mjs`.**
  - **READMEs:** README.md lacks "Read selection", "preview" in its "Working with documents" section, and "Chat page". README.zh-CN lacks 生成预览, 编辑现有 and 读取选区.
  - **POWERPOINT.md:** contains 做一份 PPT…, 修改选中的页, 数据图表 and 更多工具; lacks 素材生成 and 编辑现有.
  - **TESTING.md:** lacks `## 跨版本 Office 验收清单` and contains `## 输入框：真实 Office 验收清单`. Its dated records before that heading are unchanged: their text up to the old heading equals the `da1c638` copy's.
  - **CHANGELOG.md:** Unreleased mentions the guides in both languages.
- [ ] **Step 2: Run it.**
  - Run: `node --test tests/user-docs.test.mjs`
  - Expected: FAIL on README, POWERPOINT.md, TESTING.md and CHANGELOG.
- [ ] **Step 3: Rewrite.**
  - **READMEs:** "Working with documents" around the box (starters, Send reads, the card, the write button, Undo, what asks first, asking and following up), plus the guide lines' wording.
  - **POWERPOINT.md:** the two starters; the plan and deck cards (Design: Template, Style, Size; append or insert); Change selected slides and what asks first; Chart; More tools (working copy, backgrounds, themes, chart builder).
  - **TESTING.md:** the new checklist, built from phases 1–3's checks, for one Mac and one Windows run, per app, each line a step and its expected result.
  - **CHANGELOG:** one Unreleased line per language: the guides, README and homepage now teach the request box.
- [ ] **Step 4: Run the checks.**
  - Run: `node --test tests/user-docs.test.mjs && npm test && npm run format:check`
  - Expected: PASS.
- [ ] **Step 5: Commit** "Teach the request box in the READMEs, POWERPOINT.md and TESTING.md".

---

### Task 6: Final review, gates, gallery and PR

- [ ] **Step 1: Self-review.** Run `review-package` from merge-base `da1c638` to HEAD. Review the package against the spec and this plan's Review Focus. Ledger `Final review: self-review (no subagent tool)`, and fix each Critical or Important finding RED→GREEN.
- [ ] **Step 2: Run the gates.**
  - Run: `npm run format:check && npm run check && npx playwright test --trace off && npm run test:pages && npx vite build --config offline/vite.config.mjs`
  - Expected: all green, with the outputs read.
- [ ] **Step 3: Check both decks in PowerPoint.** Copy both decks to the scratchpad. Open each copy in PowerPoint for Mac through AppleScript, read its slide count, and close without saving.
  - Expected: no repair prompt, and the counts match.
  - If automation is refused, say so in the PR body and to the user.
- [ ] **Step 4: Publish the gallery.** A private before/after Artifact with:
  - old and new contact sheets for both decks;
  - six or more full-size new slides;
  - the old and new homepage steps and features;
  - the old and new `workbench.png`;
  - the README sections.
- [ ] **Step 5: Run the personal-info scan.** Check the PR title and body, the commit messages, the diff's added lines, both decks' `docProps/*.xml` and all text inside the decks. Look for the user's name, emails, `/Users/`, `/private/tmp`, scratch paths, private artifact links, secrets, tokens and IPs other than 127.0.0.1.
- [ ] **Step 6: Open the PR.** Push `feat/one-box-guides` and open the PR through `gh api`, with a summary, the rulings, a test plan and the footer. Then ask the user whether to watch it.
- [ ] **Step 7: Update the memory.** Update `one-assistant-box.md` and `MEMORY.md`, and delete this plan's workspace once the review is clean.
