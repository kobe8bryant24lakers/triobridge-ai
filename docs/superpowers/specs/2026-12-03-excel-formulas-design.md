# Excel formulas that land where they belong (piece 4a)

Date: 2026-12-03 · Status: approved ("go ahead") · Size: project

## Intent

生成公式 asks the model for one formula and writes it into whatever single cell is selected when you confirm, and nothing more:

- **Context.** The model only sees your headers if you clicked 读取选区 first. Otherwise its references are guesses.
- **Target.** The formula's references assume a cell, but the write goes to the cell selected at confirm time.
- **Rows.** A per-row formula (margin for each region) must be copied down by hand.
- **Checks.** Nothing checks the result.

This piece makes the formula aware of where it goes and what is around it, lets it fill a column, and checks what Excel calculates.

## Approaches

- **Capture the target when generating, and fill with R1C1 at write time.** Chosen.
  - At generation, the selected cell becomes the formula's target, and the table around it becomes the model's context.
  - At confirmation, the write can cover the target alone or the column down to the end of the table.
  - Each row gets the same relative formula through `formulasR1C1`. That is how Excel's fill handle adjusts references.
- **Ask the model for one formula per row.** Rejected. It multiplies tokens and errors, and the rows can disagree.
- **Write at the confirm-time selection, as today.** Rejected. A formula written into a different row than it was made for points at the wrong cells.

## Goals (acceptance criteria)

1. **The target is the cell you selected when you generated.**
   - Generating a formula reads the selected cell; a range of more than one cell is refused with 先选中一个要放公式的单元格.
   - The result shows 公式目标 with the cell and the table around it.
   - Confirming writes to that cell, even if the selection has moved. When no target was captured (an older Excel, or a demo without one), today's behaviour stays.
2. **The model sees the table around the target.**
   - The context includes the target cell, the sheet, and the table's address and size.
   - It also includes the table's first rows (header plus up to 30 rows, up to 20 columns, cells clipped to 200 characters), as values and display text.
   - When you also read a selection, the model gets that selection, with the target and the table address but not the sampled rows.
   - The prompt says references are relative to the target, and that a per-row calculation is written for the target's row with relative references.
3. **Fill the column.** The confirmation offers 只写入 E2 and 填充 E2:E13（12 行）.
   - **When it is offered:**
     - The target is on a data row of the table (below the header).
     - The target sits in one of the table's columns or the column right after it.
     - There are rows below it within the table.
     - Those cells are empty or hold formulas, and there are at most 5,000 of them.
   - Formulas in the fill range are named as replaced. When a cell below holds data, the fill is not offered and the dialog says why.
   - The default is the single cell.
   - A column fill writes the formula into the target, reads back its R1C1 form, and writes that into every row below, so each row's references follow its row.
4. **The result is checked.** After writing, the written cells' displayed results are read back.
   - Formula errors (#NAME?, #REF!, #DIV/0!, #VALUE!, #N/A, #NUM!, #NULL!, #SPILL!, #CALC!) are reported with up to eight addresses.
   - In manual calculation mode, or while Excel is still calculating, the notice says the results are not yet verified.
5. **Stale protection.** If the target or the fill range changed after the dialog opened, the write is refused, as today.
6. **Guidance.**
   - The 具体要求 example no longer suggests naming a result cell. It reads 例如：计算每个区域的毛利率（毛利 ÷ 销售额）.
   - A hint says to select the cell for the formula first.
7. **Unchanged.**
   - The demo still writes its sample formula to B6.
   - Other Excel tasks and Word are untouched.
   - Every string has both `t(zh, en)` halves.

## Non-goals

- Filling across a row, or into several columns at once.
- Previewing the formula's result before writing.
- Spilled dynamic-array formulas (the prompt still prefers Office 2016 functions).

## Design

- **`core/types.ts`.**
  - `FormulaTarget { address; worksheetId; context; label }`.
  - `WriteChoice { id; label; detail?; warning? }`.
  - `WritePlan.choices?` and `commit(text, choice?)`.
  - `HostBridge.formulaTarget?()`, and `prepareWrite(kind, source?, output?, target?)`.
- **`office/bridge.ts` (Excel, ExcelApi 1.2 and up).**
  - `formulaTarget()` uses `getSurroundingRegion()` (1.7) for the table, and falls back to the used range.
  - `prepareExcelFormula(target?)` decides whether a fill is offered, snapshots the target and fill range, and commits as in goals 3–5.
- **`core/tasks.ts`.** The formula instruction gains the target, table and relative-reference rules in both languages.
- **`components/Workbench.tsx`.**
  - On generation, the formula task captures the target and builds the context.
  - The result shows the target.
  - The write passes the target.
  - The notice reports the written range and any warnings.
- **`components/ConfirmWrite.tsx`.** Renders `plan.choices` as radio buttons with their details and warnings, and passes the chosen id to `commit`.
- **`office/demo.ts`.** `formulaTarget()` returns the demo's B6 with the demo table. No fill is offered.

## Testing

- **Bridge (mocked Excel):**
  - The target and context captured from one cell, and a range refused.
  - The fallback without 1.7.
  - The write going to the captured cell after the selection moves.
  - The fill offered, withheld for data below, and withheld when too long.
  - The R1C1 fill writes.
  - Errors and manual calculation reported.
  - Stale fill cells refused.
- **Workbench:**
  - Generating captures the target and sends its context.
  - The target is shown.
  - The dialog's choices reach `commit`.
  - The placeholder and hint.
- **e2e:** the demo formula flow is unchanged.

## Left to the builder

- Exact wording of the choices' details, within the goals.

## Changes during implementation (2026-12-04)

- **Wordy tables send fewer rows.** The sampled rows are trimmed from the bottom, header kept, until the context fits in 20,000 characters.
  - This wasn't in the approved text.
  - Ten columns of 50-character notes already exceeded the 30,000-character source limit, so generating failed with "selection too long" though one cell was selected.
- **A read selection goes with the sampled rows** (goal 2 said without them). The rows are dropped only when the two together exceed the source limit.
  - The source text is often a note, or the target cell itself. Without the rows the model would lose the headers.
  - A read Excel selection is already JSON, so it goes in as data rather than as a string, whose quotes would be escaped again. If even the target and the selection don't fit, the selection goes alone, as before. The write still goes to the target.
- **A cell set apart from the table reads the sheet's data.** A total under a blank row, or a cell past a spacer column, is its own surrounding region, so the used range is read instead.
  - This wasn't in the approved text. Without it, such a cell sent no table at all.
- **The target is kept only with its result.** A failed regeneration keeps the previous result and its target, so a formula is never written to a cell selected for a generation that failed.
- **The write button keeps its label** 写入选中单元格. The 公式目标 line and the dialog's 写入 Sheet1!E2 name the cell before anything is written.
- **Fills and checks need ExcelApi 1.2.** On 1.1 hosts no target is captured, and the write is a plain write into the selected cell, as before.
- **Data below means no fill.** When any cell below the target holds data, the fill isn't offered and the plan names up to three such cells, so data is never overwritten. A table whose totals row (合计) holds values gets no fill; the user writes the cell and drags the fill handle.
