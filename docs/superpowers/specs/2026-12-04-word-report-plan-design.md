# Word reports from files, with an outline (piece 4b)

Date: 2026-12-04 · Status: approved ("go ahead") · Size: project

## Intent

Word's 结构化报告 writes a whole report in one go from the requirement, plus any text read from Word or pasted in. The result is inserted into Word with styled headings, lists and tables, and that part works well. Three things are missing:

- **Files.** A report usually comes from files: last quarter's spreadsheet, meeting notes, a PDF. The PowerPoint side reads those (素材); the report cannot.
- **Agreeing the sections first.** A long report is easier to steer at the outline than to fix afterwards. The PowerPoint side plans slides before building them; reports have no such step.
- **Where facts come from.** A reader cannot tell which file a section relies on.

This piece reuses the PowerPoint side's file reading and plan pattern for reports, and cites the files used.

## Approaches

- **Add files and an optional outline to the existing 结构化报告 task.** Chosen.
  - It reuses `MaterialsPicker`, `readMaterials` and `materialMessages`, and follows the slide plan's pattern: an outline of cards, then a build bound to that outline.
  - The workbench keeps owning the result, editing, the editing conversation and the Word insert, which already work.
- **A separate report composer, like the deck generator.** Rejected. It would duplicate the result, edit and write flow.
- **Files only, without an outline.** Rejected. It drops half of what was asked.

## Goals (acceptance criteria)

1. **Source files in 结构化报告.**
   - Word's report task shows the same picker as PowerPoint's 素材, titled 参考文件 / Source files. It reads txt, md, csv, tsv, json, docx, xlsx, pptx, pdf and images on this device, and checked files go to the model.
   - Text read from Word, or pasted into 参考内容, still goes along.
   - Over 60,000 characters in total, generation is refused with a message that names files and text and says nothing was truncated.
   - Images go to the model only with the existing "send image previews" switch. The picker says reports don't insert pictures.
2. **An optional outline.** A 先列提纲 / Outline first button sits beside 生成预览.
   - The model proposes a title and 1–12 sections. Each section has a heading (up to 100 characters), 1–4 points it will cover (up to 120 characters each), the files it draws on, and optionally a table from a file.
   - The outline is edited as cards: heading, points (one per line), source files (checkboxes of the checked files) and a table (a select). Sections can be moved, added and removed. The title is editable.
   - Problems block the build and are listed, naming the section. These include a missing heading, too many points, and a table no longer available.
   - 按提纲生成报告 / Build report from outline writes the report. 重新列提纲 asks again, and 恢复上一版提纲 restores the previous outline.
   - After the requirement, the source text or the checked files change, the outline says so but can still be built.
   - 生成预览 still writes the report in one go, as today, with or without files.
3. **Built from the outline.**
   - The report has the same number of sections, in the same order, and keeps each section's heading word for word.
   - A different section count is refused with a message to generate again.
   - Each section cites the outline's files.
4. **Tables from files.**
   - A section given a table in the outline gets that table's headers and cells copied from the file, as text, not retyped by the model.
   - Only tables that fit a report table are offered: 1–8 unique headers of up to 80 characters, 1–60 rows, cells up to 500 characters.
5. **Sources cited.**
   - Each section with sources ends with a source line: 来源：季度数据.xlsx、会议纪要.docx, or "Sources: …" for an English report.
   - The report ends with 参考资料 / References, listing each file once, in order of first use.
   - Both appear in the preview, in the text shown in the write confirmation and in copied text, and in Word.
   - The labels follow the report's language (CJK in its title or headings), not the interface language.
   - A section's sources must be checked files. Ids or names that match none are dropped, so a source line never names a file that was not given.
   - The visual editor lists a section's sources, and each can be removed.
6. **Unchanged.**
   - A report without files has no source lines or references, and is inserted exactly as before.
   - Existing report JSON parses as before.
   - Every string has both `t(zh, en)` halves.
   - The demo can attach files, outline and build without a model.

## Non-goals

- Numbered citations inside sentences, and Word footnotes. Footnotes need WordApi 1.5, which Office 2016 and 2019 lack.
- Pictures inserted into the report.
- Tables from files in one-go generation. Tables come from files through the outline only.
- Keeping file tables exact through later model refinements or manual edits. The copy is exact when built from the outline.

## Design

- **`core/types.ts`.** `ReportSection` gains `sources?: string[]`: file names, as shown in the report.
- **`core/structured-output.ts`.**
  - `parseReport` accepts `sources`: up to 40 non-empty names of up to 200 characters, kept as given.
  - `reportToText` and `reportToHtml` add the source line after each cited section, and a 参考资料 / References list at the end. The list is derived from the sections' sources when rendering, not stored as a section, so it never counts toward the 12.
  - `reportSourceLabels(report)` picks the labels by language.
  - In Word the source line is a small grey paragraph (9pt, #595959), and the references are an `h2` with an ordered list.
- **`core/report-plan.ts` (new).**
  - Types: `ReportPlan { title; sections: ReportPlanSection[] }` and `ReportPlanSection { heading; points; sources; tableId? }`.
  - Limits: `REPORT_PLAN_LIMITS`.
  - `reportTables(context)`: tables that fit a report table.
  - `parseReportPlan(raw, context)`: unknown sources or tables are refused.
  - `cleanReportPlan`: drops blank points and sources no longer checked.
  - `reportPlanProblems`.
  - Messages for the outline, for building from it and for one-go generation with files: `reportPlanMessages`, `reportFromPlanMessages` and `reportMessages`, all through `materialMessages`.
  - `applyReportPlan(report, plan, context)`: checks the section count, keeps headings, copies tables and sets sources to the outline's file names.
  - `citeReportSources(report, context)`: maps model ids to names, keeps only checked files, and leaves sources alone when no files are checked.
  - Demo outline and report: `demoReportPlan` and `demoReportFromPlan`.
- **`presentation/materials.ts`.** `materialMessages` takes a `kind` (`'deck' | 'report'`) that words its limit error and its untrusted-data note for reports.
- **`components/MaterialsPicker.tsx`.** A `purpose` prop (`'deck' | 'report'`) swaps the title and the image note.
- **`components/ReportPlan.tsx` (new).** The outline cards, modelled on `SlidePlan`: problems, build, replan and restore.
- **`components/Workbench.tsx`.**
  - The report task shows the picker under 参考内容, and 先列提纲 in the generate row.
  - With files or an outline, generation goes through the report messages. Without them, it goes through `buildMessages`, as today.
  - Every report result made with files is passed through `citeReportSources`, and the stored result is that normalized JSON.
  - Before a report exists, the outline shows in the result area. Afterwards it sits in a `<details>` under the generate row.
  - Switching tasks clears the outline. The outline is outdated when the requirement, the source text, the checked files or the image switch differ from when it was made. Changing files also marks a result outdated, as source edits do.
  - Refinements in the editing conversation use the one-go report messages (files and requirement), the current result and the conversation. The outline is not resent once a report exists.
  - The model writes file ids, as in the deck prompts. The app turns them into names.
- **`components/StructuredPreview.tsx` and `ReportEditor.tsx`.** Source lines, references, and removable sources.
- **`office/demo.ts`.** The demo model answers the outline and the build with the demo outline and report.

## Testing

- **Structured output:**
  - sources parsed, limited and kept
  - source lines and references in text and HTML, with Chinese and English labels
  - reports without sources unchanged
- **Report plan:**
  - parse, unknown sources and tables refused
  - problems
  - eligible tables
  - apply: count, headings, tables copied, sources named
  - citation filtering
  - messages carry the files, plan and tables
- **Workbench:**
  - files reach the model
  - outline, edit and build
  - one-go generation with files cites sources
  - an outdated outline warns
  - an over-limit refusal
  - the demo outline and build
- **e2e:** the demo Word report with an attached file goes from outline to build to insert, and the inserted report shows its source line.

## Left to the builder

- Exact wording of hints and problems, within the goals.

## Changes during implementation (2026-12-04)

- **The picker stays mounted in Word.** Outside the report task it is hidden rather than removed, so read files and their checkboxes survive switching tasks. A remounted picker would forget its list while the checked files still went to the model.
- **File reading has its own busy state,** so 读取选区 doesn't spin while files are read. Errors from reading, such as too many files, go to the notice.
- **Reports keep the normal model timeout.** The deck's purpose only lifts timeouts and is validated as a presentation purpose; a very long report from large files can be given more time in Model Settings.
- **One file over 60,000 characters** is refused when it is read, as for decks. The report's limit message therefore covers files that only exceed the limit together.
- **CSV tables are named by their file.** A CSV's table carries the file's name, so "file · table" would repeat it; `reportTableName` gives the file alone, in the card and the prompt.
- **Layout from the visual check.** In the report pane the picker drops its second rule under the file list, and the outline opens with a rule of its own under 结果预览.
- **The privacy note** names checked files when a report sends them.
- **No sources without files.** Allowing `sources` in report JSON would also let a model cite sources in a report made without files, such as "国家统计局 2025". That would look like a verified citation. Sources the model writes are dropped when no files were used, for one-go reports and refinements alike. Output that doesn't parse is kept as it is, to be repaired as before.
- **Source names up to 1,000 characters,** not 200. Files picked from a folder are named by their path, which can be long.
- **References in Word are numbered paragraphs** ("1. name"), not an `<ol>`. The report's own numbered items are written the same way, so Word never continues another list's numbering.
- **The outline folds once a report is built,** as the slide plan does. Otherwise, in a narrow pane every card sat between the requirement and the report.

