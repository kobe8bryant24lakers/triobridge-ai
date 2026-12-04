# New sheets that read like finished tables (piece 4c)

Date: 2026-12-04 · Status: approved ("Yes") · Size: project (small)

## Intent

Excel's 创建数据表 previews a table, lets you edit cells and each column's number format, and writes a new sheet as an Excel table (filters, banded rows) with its formulas checked. The sheet still needs finishing by hand:

- **Widths.** Every column is the same width (110pt) with wrapped text.
- **Header.** The header row scrolls away.
- **Totals.** There is no totals row.
- **Status columns.** They are free text, so values drift (进行中, 进行, 处理中).

This piece makes the new sheet usable as it lands.

## Approaches

- **Extend the table JSON with per-column totals and dropdown options, and finish the sheet in the existing write.** Chosen.
  - The model proposes both, the preview shows them, and the table editor lets you change them.
  - The write sizes columns, freezes the header, turns on the table's own totals row and adds list validation.
- **One "add totals" switch that sums every numeric column.** Rejected. Summing a unit price or a rate gives a wrong total.
- **Finishing steps only, without totals or dropdowns.** Rejected. It drops half of what was agreed.

## Goals (acceptance criteria)

1. **Columns sized to content.**
   - Each column is autofitted to its header and cells, plus room for the filter button. It is kept between 60pt and 260pt.
   - Text longer than the cap wraps, and rows are autofitted after.
   - This needs ExcelApi 1.2. Older Excel keeps today's fixed 110pt.
2. **The header row is frozen.** This needs ExcelApi 1.7. Older Excel skips it, and the confirmation says so before writing.
3. **Totals, chosen per column.**
   - The table JSON may carry `totals`: one entry per column, `"sum"`, `"average"`, `"count"` or `null`.
   - Sum and average are allowed only on columns whose cells are all numbers, formulas or empty. Count is allowed on any column.
   - With any total set:
     - The preview shows a totals row: the column's function as 求和 / 平均 / 计数, and 合计 (or "Total" for an English table) in the first column when that column has none.
     - The confirmation says which columns are totalled.
     - Excel shows the table's own totals row (`showTotals`). Cells use `SUBTOTAL(109|101|103, [column])`, so filtered-out rows are left out, in the column's number format.
   - The totals row needs ExcelApi 1.3. Older Excel skips it, and the confirmation says so before writing.
   - In the table editor, the selected column's inspector has 本列合计: 无, 求和, 平均 or 计数. Sum and average are offered only where they are allowed. Setting every column to 无 removes the row.
4. **Dropdowns for categorical columns.**
   - The table JSON may carry `options`: one entry per column, `null` or a list of 2–20 unique values of up to 40 characters each. Values have no ASCII commas, and the list joins to at most 255 characters.
   - Every non-empty cell in such a column must be one of its values. Formulas are not allowed there.
   - The preview marks the column's header with ▾ and lists its values under the table. The confirmation says which columns get dropdowns.
   - Excel applies list validation, with in-cell dropdown and stop alerts, to the column's data rows.
   - This needs ExcelApi 1.8. Older Excel writes the values without the dropdown, and the confirmation says so before writing.
   - In the editor, the inspector has 下拉选项（每行一个）. Clearing it removes the dropdown. A cell edited to a value outside the list is refused, as other invalid edits are.
5. **The model proposes them.**
   - The 创建数据表 prompt explains `totals` and `options`.
   - Totals are added only where they mean something: amounts, hours and quantities, but not prices or rates.
   - Options are for status, priority, category or owner columns, with every row using them.
   - Both are optional.
6. **Unchanged.**
   - Tables without `totals` and `options` parse and write as before, apart from the widths and the frozen header.
   - The demo sample gains totals (收入, 成本 and 差额 summed; 差额率 left alone) and a 区域 dropdown, so the demo shows them.
   - Every string has both `t(zh, en)` halves.

## Non-goals

- Conditional formatting, charts and totals on formulas other than the three functions.
- Writing to an existing sheet.
- Dropdowns whose values come from another range.

## Design

- **`core/types.ts`.** `TableContent` gains:
  - `totals?: (TableTotal | null)[]`, where `TableTotal = 'sum' | 'average' | 'count'`
  - `options?: (string[] | null)[]`
- **`core/structured-output.ts`.**
  - `parseTable` validates both fields as above. It drops a `totals` that is all null and an `options` that is all null, so old and new tables compare equal.
  - `tableTotalLabel(table)` gives 合计 or Total, by the table's language (CJK in its name or headers).
  - `tableToText` is unchanged: it is the table's data.
- **`components/StructuredPreview.tsx` (`TablePreview`).** The totals row as the table's last row, the ▾ marks, and a list of dropdown values.
- **`components/TableEditor.tsx`.** 本列合计 and 下拉选项 in the column inspector, validated through `parseTable` like other edits.
- **`office/bridge.ts` (`prepareExcelTable`).**
  - `before` names totals and dropdown columns and the steps this Excel will skip.
  - `commit` writes in this order:
    1. values and formats
    2. column widths (autofit and clamp)
    3. the table and its totals row
    4. list validation
    5. freeze
  - Each step is gated by its ExcelApi version.
  - Structured references escape `'`, `#`, `[` and `]` with a leading `'`.
- **`core/tasks.ts`.** The table task's instruction gains the two fields and their rules.
- **`office/complex-samples.ts`.** The demo sample gains its totals and options.

## Testing

- **Structured output:**
  - totals and options parsed and validated: wrong length, sum on a text column, an option value outside the list, a comma, too many values or too long
  - all-null fields dropped
  - totals labels by language
- **Preview and editor:**
  - the totals row, the ▾ marks and the option list
  - the inspector changing a total and the options
  - an out-of-list cell edit refused
- **Bridge (mocked Excel):**
  - autofit and clamping
  - freeze
  - `showTotals` and SUBTOTAL formulas with escaped references and number formats
  - list validation on the data rows
  - older API sets skipping steps, named in `before`
- **e2e:** the demo table preview shows the totals row and the 区域 dropdown mark.

## Left to the builder

- Exact wording of the confirmation notes, within the goals.

## Changes during implementation (2026-12-04)

- **No 110pt fallback.** Creating a table already needs ExcelApi 1.2 (on 1.1 the 创建数据表 write isn't offered), so columns are always autofitted.
- **A summed column refuses text in the editor,** as a dropdown column refuses values outside its list. Otherwise the table would only be rejected when editing finishes.
- **The demo's confirmation names totals and dropdowns too.** The notes live in `tableFinishNotes`, shared by Excel and the demo.
- **The layout tests count data rows.** They counted the preview's rows, and the demo table now adds a totals row.
- **A model's extras that don't fit are dropped, not fatal.**
  - The cause: a dropdown or summed column holding 待补充 made the whole table fail, though such tables parsed before this piece.
  - Generated tables, from one-go generation and refinements alike, drop only the totals and dropdowns that don't fit their rows.
  - `parseTable` stays strict for edits. The prompt asks for null rather than 待补充 in those columns.
- **The editor holds a list that leaves out values in use.** It names the cells, keeps the list out of the table until it fits, and holds 完成编辑. Otherwise, finishing would leave a table that only JSON editing could repair.

