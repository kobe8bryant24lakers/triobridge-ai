# Excel Formulas Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Formulas are generated for the selected cell with the table around it as context, can fill the column, and are checked after writing.

**Architecture:**
- The Excel bridge gains `formulaTarget()`, which captures the cell and the table around it. Its formula write plan offers a cell or column choice and fills with `formulasR1C1`.
- The workbench captures the target when generating and passes it to the write. The confirmation dialog renders the plan's choices.

**Tech Stack:** Office.js (ExcelApi 1.2+, 1.7 for surrounding regions), React 19, Vitest.

**Spec:** `docs/superpowers/specs/2026-12-03-excel-formulas-design.md`

## Global Constraints

- **Context sample:** the header plus up to 30 rows, up to 20 columns, with cells clipped to 200 characters.
- **Fill limit:** 5,000 rows. It is offered only when every cell below is empty or a formula.
- **Default choice:** the single cell.
- **Unchanged demo:** B6, with no fill.
- **Errors reported:** #NAME?, #REF!, #DIV/0!, #VALUE!, #N/A, #NUM!, #NULL!, #SPILL! and #CALC!, with up to eight addresses.
- Every string uses `t(zh, en)`. Prettier and `tsc -b` stay clean.

## Review Focus

- **The selection moves between generating and confirming:** the write still goes to the captured target. Pinned in Task 2.
- **The table's last row is a totals row (合计):** the fill covers it too. Since 合计 is data, the fill is offered only when that cell is empty or a formula. The dialog states the range, so a user can pick the single cell. Pinned in Task 2 (a fill that stops is named).
- **Older Excel (ExcelApi 1.2–1.6):** the target still works, using the used range as the table. Pinned in Task 1.
- **A merged or protected target that rejects the write:** the error reaches the notice, and nothing is half written for a single cell. Pinned in Task 2 (a failing write rejects the commit).
- **The user edits the formula text before writing:** the edited formula is written and filled. Pinned in Task 3.

---

### Task 1: Capture the target and its table

**Files:** `src/core/types.ts`, `src/office/bridge.ts`, `src/office/demo.ts`; tests in `tests/office.test.ts` (`describe('Excel formula target')`).

**Interfaces:**
- Produces:
  - `FormulaTarget`.
  - `HostBridge.formulaTarget?: () => Promise<FormulaTarget>`. The Excel bridge sets it when ExcelApi 1.2 is supported, and the demo bridge sets it too.
- `FormulaTarget.context` is the JSON `{ target, sheet, table, rows, columns, values, displayValues }`.

- [ ] **Step 1: Failing tests.**
  - One selected cell `Sheet1!E2` next to region `A1:D13` (1.7 mocked) gives:
    - `address` `Sheet1!E2` and `worksheetId` `sheet-id`;
    - a context with target `E2`, table `A1:D13`, rows 13, columns 4 and the sampled values;
    - a label containing `E2` and `A1:D13`.
  - A 2-cell selection is refused with `一个`.
  - Without 1.7, the used range is the table.
  - A region of 40 rows by 25 columns samples 31 rows by 20 columns, and a 300-character cell is clipped to 200 characters.
- [ ] **Step 2: Run.** `npx vitest run tests/office.test.ts` → FAIL.
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Run.** → PASS.
- [ ] **Step 5: Commit** "Capture the cell a formula is for and the table around it".

### Task 2: Write to the target, fill the column, check the results

**Files:** `src/core/types.ts` (`WriteChoice`, `WritePlan.choices`, `commit(text, choice?)`, the `prepareWrite` target), `src/office/bridge.ts`; tests in `tests/office.test.ts`.

- [ ] **Step 1: Failing tests.** With target `Sheet1!E2` and region `A1:D13`:
  - **Choices:** the plan offers `cell` and `column`, and the column choice's label names `E2:E13` and 12 行.
  - **Cell commit:** writes `E2` only, after the selection has moved.
  - **Column commit:** writes the formula to `E2`, reads its `formulasR1C1`, and sets `E3:E13`'s `formulasR1C1` to 11 rows of it.
  - **Data below:** a constant in `E7` withholds the column choice, and the plan says why.
  - **Formulas below:** they keep the choice, with a warning naming them.
  - **Too long:** more than 5,000 rows withholds the choice.
  - **Error read-back:** a `#DIV/0!` in `E5` gives a warning naming `E5`. Manual calculation mode gives the not-yet-verified warning.
  - **Stale and failed writes:** a change in `E9` after preparing refuses the column commit before writing anything. A write that throws rejects the commit.
- [ ] **Step 2: Run** → FAIL. **Step 3: Implement.** **Step 4: Run** → PASS.
- [ ] **Step 5: Commit** "Fill a formula down its column and check what Excel calculates".

### Task 3: The workbench and confirmation dialog

**Files:** `src/components/Workbench.tsx`, `src/components/ConfirmWrite.tsx`, `src/core/tasks.ts` (formula instruction); tests in `tests/workbench-formulas.test.tsx` (new, set up like `tests/workbench-conversation.test.tsx`).

- [ ] **Step 1: Failing tests.** With a bridge mocking `formulaTarget` and `prepareWrite`:
  - **Context sent:** generating calls `formulaTarget` once, before the model. The user message's `documentContent` contains the target `E2` and the table, and the system prompt mentions relative references.
  - **Target shown:** the result shows 公式目标：Sheet1!E2.
  - **Write:** `prepareWrite` receives the captured target. The dialog lists 只写入 E2 and 填充 E2:E13. Choosing the fill calls `commit` with `'column'`. The notice names `E2:E13`.
  - **Refusal:** a refused target (a range) shows its message and does not call the model.
  - **Edited formula:** editing the formula before writing commits the edited text.
  - **Guidance:** the placeholder is the new example, and the hint is shown.
- [ ] **Step 2: Run** → FAIL. **Step 3: Implement.** **Step 4: Run** `npx vitest run`. Expected: all PASS.
- [ ] **Step 5: Commit** "Generate formulas for the selected cell and choose how to write them".

### Task 4: Docs and verification

- [ ] **Step 1: Docs.** Update `CHANGELOG.md` (EN and ZH) and `DESIGN.md`, and add the spec's "Changes during implementation".
- [ ] **Step 2: Visual check** of the demo formula flow at 360 px.
- [ ] **Step 3: Full verification.** Run: `npx tsc -b && npm test && npm run build && npx playwright test --trace off && npm run test:pages && npm run format:check`. Expected: all green.
- [ ] **Step 4: Commit** "Document formula targets and column fills".
