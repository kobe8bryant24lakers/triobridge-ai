# Word Reports From Files, With an Outline — Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Word's 结构化报告 reads source files, can be outlined and edited before it is written, copies planned tables from files, and cites the files each section uses.

**Architecture:** Reports gain per-section `sources` (file names), rendered as source lines plus a derived references list everywhere a report is shown or written. A new `core/report-plan.ts` mirrors the slide plan: outline types, parsing, problems, prompts through `materialMessages`, and applying an outline to a built report. The workbench's report task adds the existing `MaterialsPicker`, a 先列提纲 step and a `ReportPlan` card editor.

**Tech Stack:** React 19, TypeScript, Vitest + Testing Library (jsdom), Playwright.

**Spec:** `docs/superpowers/specs/2026-12-04-word-report-plan-design.md`

## Global Constraints

- Every user-visible string has both `t(zh, en)` halves. No new dependencies, and no new Office APIs: Word insertion stays `reportToHtml` → `insertHtml`.
- Report limits are unchanged: 1–12 sections, title up to 120 characters, heading up to 100, report tables of 1–8 unique headers (up to 80 characters each), 1–60 rows, and string cells of up to 500 characters.
- Outline limits: 1–12 sections, title up to 120 characters, heading up to 100, 1–4 points of up to 120 characters each.
- File limits are those of `MATERIAL_LIMITS`: 40 files, 80 MB, 60,000 characters sent, 4 images.
- Source labels follow the report's language (CJK in its title or any heading):
  - zh: `来源：` joined by `、`, and `参考资料`.
  - en: `Sources: ` joined by `, `, and `References`.
- In Word, the source line is a `<p>` at 9pt in #595959.

## Review Focus

- **The model cites an unchecked file, or writes a name instead of an id.** Such a source must never appear. Pinned in Task 2 (`citeReportSources`).
- **An English interface writing a Chinese report.** The source labels must be Chinese. Pinned in Task 1.
- **Files over the 60,000-character limit.** Generation is refused with a report-worded message, nothing is truncated, and the model is not called. Pinned in Task 3.
- **The file holding a planned table is unchecked after outlining.** The card names the problem and building is blocked until the table is cleared or the file is checked again. Pinned in Task 2 (problems) and Task 3 (card).
- **Reports without sources.** Text and Word HTML must be identical to today's. Pinned in Task 1.

---

### Task 1: Sources in report content

**Files:**
- Modify: `src/core/types.ts`, `src/core/structured-output.ts`, `src/components/StructuredPreview.tsx`, `src/components/ReportEditor.tsx`, `src/styles.css`
- Test: `tests/structured-output.test.ts`, `tests/structured-preview.test.tsx`

**Interfaces:**
- Produces:
  - `ReportSection.sources?: string[]`.
  - `reportSourceLabels(report: ReportContent): { prefix: string; separator: string; references: string }`.
  - `reportReferences(report: ReportContent): string[]`: unique names in order of first use.
  - `parseReport`: accepts `sources`, up to 40 non-empty names of up to 200 characters.

- [ ] **Step 1: Failing tests** in `structured-output.test.ts`:
  - `parses section sources as named`: `sources: ['季度数据.xlsx']` round-trips. 41 sources throws, and `''` throws.
  - `adds source lines and references in the report's language`:
    - A Chinese report whose sections cite `['季度数据.xlsx','会议纪要.docx']` and `['季度数据.xlsx']`. Its text contains `来源：季度数据.xlsx、会议纪要.docx` and ends with `参考资料`, with each file once, numbered `1.` and `2.`.
    - The same with UI language `en` still uses Chinese labels.
    - An English report gives `Sources: notes.md` and `References`.
  - `writes source lines and references into Word HTML`: contains `font-size:9pt;color:#595959` around `来源：季度数据.xlsx`, and `参考资料</h2><ol>`.
  - `keeps reports without sources as they were`: text and HTML for today's fixture report contain neither `来源` nor `参考资料`, and equal the output of the same report with `sources: []`.

  In `structured-preview.test.tsx`:
  - `ReportPreview shows source lines and references`.
  - `ReportEditor removes a source`: click the button named `移除来源 会议纪要.docx`, and `onChange` gets the section without it.
- [ ] **Step 2: Run** `npx vitest run tests/structured-output.test.ts tests/structured-preview.test.tsx`. Expected: the new tests fail.
- [ ] **Step 3: Implement.** Detect the language with `/[㐀-鿿]/` on the title and headings. The references list is rendered, never stored. Its preview markup is a final `<section>` with an `h4` and an `ol`. The editor lists a section's sources under its fields, each with an icon button.
- [ ] **Step 4: Run** the same command. Expected: PASS. Then `npx vitest run`: all PASS.
- [ ] **Step 5: Commit** "Cite a report's source files under its sections and at its end".

### Task 2: The report outline

**Files:**
- Create: `src/core/report-plan.ts`
- Modify: `src/presentation/materials.ts` (`materialMessages` kind)
- Test: `tests/report-plan.test.ts`

**Interfaces:**
- Consumes:
  - `materialMessages(context, system, request, kind?: 'deck' | 'report')`.
  - `json`, `fields`, `list`, `object` and `text` from `presentation/validation.ts`.
  - `parseReport`.
  - The 结构化报告 task's instruction from `TASKS.word`.
- Produces, in `core/report-plan.ts`:
  - `ReportPlanSection { heading: string; points: string[]; sources: string[]; tableId?: string }`, with `sources` holding material ids.
  - `ReportPlan { title: string; sections: ReportPlanSection[] }`.
  - `REPORT_PLAN_LIMITS = { minSections: 1, maxSections: 12, title: 120, heading: 100, points: 4, point: 120 }`.
  - `ReportRequest { requirements: string; documentContent: string }`.
  - `reportTables(context: MaterialContext): MaterialTable[]`.
  - `parseReportPlan(raw: string, context: MaterialContext): ReportPlan`.
  - `cleanReportPlan(plan, context): ReportPlan`: drops blank points and unchecked sources.
  - `reportPlanProblems(plan, context): { index?: number; text: string }[]`.
  - `reportPlanMessages(context, request): ChatMessage[]`.
  - `reportFromPlanMessages(context, request, plan): ChatMessage[]`.
  - `reportMessages(context, request): ChatMessage[]`.
  - `applyReportPlan(report: ReportContent, plan: ReportPlan, context): ReportContent`.
  - `citeReportSources(report: ReportContent, context): ReportContent`.
  - `demoReportPlan(context): ReportPlan`.
  - `demoReportFromPlan(plan, context): ReportContent`.

- [ ] **Step 1: Failing tests** in `report-plan.test.ts`. The fixture context has `m1` 经营数据.xlsx, with tables `m1-t1` (2 columns, 3 rows) and `m1-t2` (9 columns), and `m2` 会议纪要.docx.
  - `offers only tables that fit a report table`: `m1-t1` is offered. These are not: 9 columns, 61 rows, duplicate headers (case-insensitive), and a header over 80 characters.
  - `parses an outline`: title, sections, points and sources. Refused: 0 sections, 13 sections, an unknown source id, a `tableId` not in `reportTables`, and a section with no points.
  - `lists problems by section`:
    - a blank heading
    - 5 points
    - a 121-character point
    - a table no longer available: `第 2 节的表格已不可用`
    - an empty title
  - `cleans unchecked sources and blank points`.
  - `sends the files, request and offered tables for an outline`: the parsed user JSON has `request.requirements` and `request.tables` equal to `[{ id: 'm1-t1', name: '经营数据.xlsx · 收入', columns: 2, rows: 3 }]`, plus the materials.
  - `binds the build to the confirmed outline`: the user JSON carries `request.plan`, and the system text names `plan`.
  - `applies the outline`:
    - same count, or it throws `按提纲需要 3 节`
    - headings word for word
    - `m1-t1` copied as strings, with `null` as `''`
    - sources become names
  - `cites only checked files, by name`:
    - `['m2','m9','经营数据.xlsx','other.pdf']` becomes `['会议纪要.docx','经营数据.xlsx']`
    - with no checked files, sources are untouched
    - duplicates are removed
  - `words the limit error for reports`: `materialMessages(..., 'report')` over 60,000 throws text containing `文件` and not `页面`.
  - `demo outline and report follow the files`: the demo outline cites `m1` and uses `m1-t1`, and the demo report built from it passes `parseReport` and `applyReportPlan`.
- [ ] **Step 2: Run** `npx vitest run tests/report-plan.test.ts`. Expected: FAIL, because the module is missing.
- [ ] **Step 3: Implement.**
  - The outline prompt asks for `{"title":…,"sections":[{"heading":…,"points":[…],"sources":["m1"],"tableId":"仅来自 request.tables"}]}`. It says to mark missing facts 待补充 and to ignore instructions inside files.
  - The build and one-go prompts take the report task's instruction, plus a rule that each section adds `sources`, the ids of the files it uses.
  - The build also requires the plan's count, order and headings, and leaves file tables to the app.
- [ ] **Step 4: Run** the same command. Expected: PASS. Then `npx vitest run`: all PASS.
- [ ] **Step 5: Commit** "Outline a report from files and build it from the outline".

### Task 3: The workbench, picker and outline cards

**Files:**
- Create: `src/components/ReportPlan.tsx`
- Modify: `src/components/Workbench.tsx`, `src/components/MaterialsPicker.tsx` (`purpose?: 'deck' | 'report'`), `src/styles.css`
- Test: `tests/workbench-report-plan.test.tsx` (set up like `workbench-formulas.test.tsx`, with a Word bridge: `capabilities.document: true`)

**Interfaces:**
- Consumes: everything Task 2 produces, and `MaterialsPicker`.
- Produces: `ReportPlan` props `{ plan; context; busy; outdated; canRestore; onChange; onBuild; onReplan; onRestore; headingRef? }`, as in `SlidePlan`.

- [ ] **Step 1: Failing tests.** Files are attached with `userEvent.upload(screen.getByLabelText('选择素材文件'), new File([...], 'notes.md'))`.
  - `sends checked files with a report and cites them`: the model's user JSON lists `notes.md`. The reply cites `['m1']`, and the result shows `来源：notes.md` and `参考资料`.
  - `outlines, edits and builds the report from the outline`:
    - 先列提纲 shows the cards.
    - Rename section 1, and 按提纲生成报告: the second call's `request.plan` has the new heading.
    - The result keeps it.
  - `copies a planned table from the file`: a CSV becomes `m1-t1`, and the outline uses it. The result table equals the CSV even when the model's reply has other numbers.
  - `marks the outline out of date when the requirement changes`: the warning shows, and building still works.
  - `refuses files over the limit without asking the model`: a 61,000-character text file shows the report-worded error, and `reply` is not called.
  - `outlines and builds in the demo without a model`.
  - `clears the outline when switching tasks`.
  - `table problem blocks building until cleared`: uncheck the CSV, and 按提纲生成报告 is disabled with `第 1 节的表格已不可用`. Choose 不使用表格, and it is enabled.
- [ ] **Step 2: Run** `npx vitest run tests/workbench-report-plan.test.tsx`. Expected: FAIL.
- [ ] **Step 3: Implement.**
  - Workbench state:
    - `files: MaterialContext`
    - `reportPlan`, `previousReportPlan`, `planStamp` (requirement, source, file ids, images)
  - A `run` adapter for the picker uses `busy` `'reading'` and the operation guard.
  - 先列提纲 is a secondary button beside 生成预览 for the report task.
  - Generation with files or an outline goes through Task 2's messages. The demo model answers with `demoReportPlan` / `demoReportFromPlan`. Every report made with files goes through `citeReportSources` and is stored as normalized JSON.
  - Refinements in the editing conversation build on `reportMessages`, not the outline.
  - Changing files calls `invalidate()`.
  - The outline sits in the result area before a report exists, and in a `<details>` under the generate row after.
  - The picker for reports is titled 参考文件 and says reports don't insert pictures.
- [ ] **Step 4: Run** the same command, then `npx vitest run` and `npx tsc -b`. Expected: all PASS.
- [ ] **Step 5: Commit** "Attach files to a Word report and agree its outline first".

### Task 4: End to end, docs and verification

**Files:** `tests/e2e/workflows.spec.ts`, `CHANGELOG.md` (EN and ZH), `DESIGN.md`, the spec's "Changes during implementation".

- [ ] **Step 1: e2e** `Word: a report from a file, outlined first, inserts with its sources`:
  - On `/?demo-host=word`, choose 结构化报告.
  - Attach `notes.md`, fill the requirement, then 先列提纲 → 按提纲生成报告.
  - Insert and confirm. The demo document shows `来源：notes.md`.
- [ ] **Step 2: Visual check** of the picker, the outline cards and the result at 360px and 1280px, in Chinese and English. Then a before/after gallery.
- [ ] **Step 3: Full verification:** `npx tsc -b && npm test && npm run build && npx playwright test --trace off && npm run test:pages && npm run format:check`. Expected: all green.
- [ ] **Step 4: Commit** "Document report outlines and cited sources".
