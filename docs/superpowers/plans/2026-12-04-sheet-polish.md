# New-Sheet Polish Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** New sheets from 创建数据表 land finished: columns sized to content, a frozen header, per-column totals and dropdowns for categorical columns.

**Architecture:** `TableContent` gains optional per-column `totals` and `options`, validated in `parseTable`, proposed by the model, shown in `TablePreview` and edited in the `TableEditor` inspector. `prepareExcelTable` finishes the sheet in version-gated steps and says in `before` what this Excel will skip.

**Tech Stack:** React 19, TypeScript, Vitest + Testing Library, Office.js mocks, Playwright.

**Spec:** `docs/superpowers/specs/2026-12-04-sheet-polish-design.md`

## Global Constraints

- `TableTotal = 'sum' | 'average' | 'count'`. SUBTOTAL codes: sum 109, average 101, count 103.
- Sum and average are allowed only where every cell in the column is a number, a formula or null.
- Options:
  - 2–20 unique values per list, each 1–40 characters with no ASCII comma
  - the list joins with `,` to at most 255 characters
  - every non-null cell in the column is one of the values (a string), and no formulas
- Widths: autofit, plus 18pt for the filter button, clamped to 60–260pt. Before ExcelApi 1.2, a fixed 110pt as today.
- Version gates:
  - autofit 1.2
  - totals row (`showTotals`) 1.3
  - freeze (`freezePanes.freezeRows(1)`) 1.7
  - list validation 1.8
- Totals label: `合计` / `Total`, by CJK in the table's name or headers.
- Every user-visible string has both `t(zh, en)` halves.

## Review Focus

- **A header containing `[`, `]`, `#` or `'`.** The SUBTOTAL structured reference must escape it with `'`. Pinned in Task 3.
- **A totals row and filters.** SUBTOTAL leaves out filtered rows. Pinned in Task 3, with the formula codes asserted.
- **Old tables (no totals or options).** They parse to the same object as before. Pinned in Task 1.
- **Editing a dropdown cell to a value outside its list.** It is refused in the editor, with the allowed values named. Pinned in Task 2.
- **Older Excel.** The confirmation names the steps it will skip before anything is written. Pinned in Task 3.

---

### Task 1: Totals and dropdowns in table content

**Files:** `src/core/types.ts`, `src/core/structured-output.ts`, `src/core/tasks.ts` (table instruction), `src/office/complex-samples.ts` (demo totals and options), `src/components/StructuredPreview.tsx` (`TablePreview`), `src/styles.css`; tests `tests/structured-output.test.ts`, `tests/structured-preview.test.tsx`.

**Interfaces (produces):**
- `TableTotal`.
- `TableContent.totals?: (TableTotal | null)[]` and `TableContent.options?: (string[] | null)[]`.
- `tableTotalLabel(table: TableContent): string`.
- `TOTAL_LABELS: Record<TableTotal, () => string>`: 求和 / 平均 / 计数.
- `optionsProblem(values: string[]): string | undefined`: the list rules, shared with the editor.
- `totalAllowed(table: TableContent, column: number, total: TableTotal): boolean`.

- [ ] **Step 1: Failing tests.**
  - `parses totals and options`:
    - a table with `totals: [null, 'sum']` and `options: [['未开始','进行中','已完成'], null]` round-trips.
    - All-null `totals` and `options` give an object equal to the same table without them.
  - `refuses invalid totals and options`, each naming the column. The cases:
    - a wrong length
    - an unknown function
    - sum on a text column
    - one value
    - 21 values
    - a 41-character value
    - a duplicate
    - a value with `,`
    - a joined list over 255 characters
    - a cell outside the list
    - a formula in an options column
  - `labels totals by the table's language`: `合计` for a Chinese table, `Total` for headers `['Task','Hours']`.
  - `TablePreview shows the totals row, dropdown marks and values`:
    - the last row reads `合计 | 求和`
    - the header cell has ▾
    - the text `状态：未开始、进行中、已完成` appears
  - `the table prompt explains totals and options`: the instruction contains `totals` and `options`.
  - `the demo table sums money and offers regions`:
    - parsing the sample gives `totals` sum on 收入/成本/差额 and null on 差额率
    - `options` on 区域 has 4 values
- [ ] **Step 2: Run** `npx vitest run tests/structured-output.test.ts tests/structured-preview.test.tsx`. Expected: the new tests FAIL.
- [ ] **Step 3: Implement.** Make the table's own text (`tableToText`) unchanged.
- [ ] **Step 4: Run** the same command, then `npx vitest run`. Expected: all PASS.
- [ ] **Step 5: Commit** "Let a new table carry per-column totals and dropdown values".

### Task 2: The table editor's column inspector

**Files:** `src/components/TableEditor.tsx`; test `tests/table-editor.test.tsx` (new).

**Interfaces:** consumes `TOTAL_LABELS`, `totalAllowed` and `optionsProblem` from Task 1.

- [ ] **Step 1: Failing tests.**
  - `changes a column's total, and drops the row when none are left`:
    - In the inspector of the selected numeric column, 本列合计 set to 求和 gives `totals[c] === 'sum'`.
    - Set back to 无 with no others, it gives `totals` undefined.
  - `offers sum and average only where they are allowed`: on a text column those options are disabled.
  - `edits a column's dropdown values`:
    - Typing `未开始\n进行中` into 下拉选项（每行一个） gives `options[c]` equal to `['未开始','进行中']`.
    - Clearing it gives null for that column, or `options` undefined when none are left.
    - An invalid list shows `optionsProblem`'s message as an alert.
  - `refuses a cell outside its dropdown`: applying `处理中` to a column with options shows an alert naming the allowed values, and `onChange` is not called.
- [ ] **Step 2: Run** `npx vitest run tests/table-editor.test.tsx`. Expected: FAIL.
- [ ] **Step 3: Implement** both fields in the inspector, after 本列显示格式.
- [ ] **Step 4: Run** the same command, then `npx vitest run`. Expected: all PASS.
- [ ] **Step 5: Commit** "Edit a column's total and dropdown values in the table editor".

### Task 3: Finishing the new sheet in Excel

**Files:** `src/office/bridge.ts` (`prepareExcelTable`); tests in `tests/office.test.ts` ("Excel structured table creation": extend `setup` with `freezePanes`, `dataValidation`, `autofitColumns`, column width reads, `showTotals`, `getTotalRowRange`, and API-set lists).

- [ ] **Step 1: Failing tests.**
  - `fits columns to content within 60–260pt`: autofit widths `[20, 300]` are written as `[60, 260]`, after `+18`, and rows are autofitted after wrap is turned on.
  - `keeps 110pt before ExcelApi 1.2`.
  - `freezes the header row`: `freezeRows(1)`, from ExcelApi 1.7.
  - `writes the table's totals row with SUBTOTAL`:
    - `showTotals` is true.
    - The totals row formulas are `['合计', '=SUBTOTAL(109,[收入])', '=SUBTOTAL(101,[率])', '']`.
    - Totals take the column number formats.
  - `escapes structured references`: a header `成本[元]#'` gives `=SUBTOTAL(109,[成本'[元']'#''])`.
  - `adds list validation to a dropdown column's data rows`: `B2:B4` gets `{ list: { inCellDropDown: true, source: '未开始,进行中,已完成' } }`.
  - `names the steps older Excel skips before writing`: with ExcelApi 1.1–1.2 only, `before` mentions 冻结, 合计 and 下拉. Nothing is called for them.
  - `names totals and dropdown columns in the confirmation`.
- [ ] **Step 2: Run** `npx vitest run tests/office.test.ts`. Expected: the new tests FAIL.
- [ ] **Step 3: Implement** the steps in the order: values and formats, widths, table and totals, validation, freeze.
- [ ] **Step 4: Run** the same command, then `npx vitest run`. Expected: all PASS.
- [ ] **Step 5: Commit** "Finish a new sheet: fitted columns, frozen header, totals and dropdowns".

### Task 4: End to end, docs and verification

- [ ] **Step 1: e2e** `Excel: a new sheet's preview shows its totals row and dropdown column`:
  - Use the demo Excel 创建数据表 with the complex sample.
  - The preview's last row starts with `合计`, and the 区域 header shows ▾.
- [ ] **Step 2: Visual check** of the preview and the inspector at 360px and 1280px, in Chinese and English. Then a before/after gallery.
- [ ] **Step 3: Docs.** CHANGELOG (EN and ZH), DESIGN.md, and the spec's changes.
- [ ] **Step 4: Full verification:** `npx tsc -b && npm test && npm run build && npx playwright test --trace off && npm run test:pages && npm run format:check`. Expected: all green.
- [ ] **Step 5: Commit** "Document new-sheet totals, dropdowns and finishing".
