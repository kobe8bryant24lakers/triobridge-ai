import { uiMessage } from '../i18n-errors';
import { t } from '../i18n';
import { keptByService } from '../core/kept';
import { openFile } from './file';
import { MAX_SOURCE_LENGTH } from '../core/tasks';
import { parseFormula, parseOutline } from '../core/output';
import { slideFontSize } from '../core/slide-layout';
import type {
  FormulaTarget,
  HostBridge,
  HostKind,
  SelectionSnapshot,
  WritePlan,
} from '../core/types';
import { wordSelectionWarning } from './word-safety';
import { wordMarkdownFormat } from '../../offline/app/word-markdown.mjs';
import {
  columnName,
  NUMBER_FORMATS,
  parseReport,
  parseTable,
  reportToHtml,
  tableFinishNotes,
  tableMatrix,
  tableTotalLabel,
} from '../core/structured-output';

const CHANGED = '目标内容或选区在读取后已经变化。请重新选中内容后再发送。';
const MAX_CELLS = 2000;
/** Reading found no selected text. */
export const NO_SELECTION = '没有读取到内容。请先在文档中选中文字或单元格。';
/** Reading found selected cells with nothing in them. */
export const EMPTY_RANGE = '选区为空，请选中包含数据或公式的单元格。';
/** Office couldn't read text from the selection: in PowerPoint, slides rather than text are selected. */
export const NO_TEXT_SELECTION = '无法读取选区。请进入文本编辑状态，选中文字后重试。';

function requireText(text: string): string {
  if (!text.trim()) throw new Error(NO_SELECTION);
  if (text.length > MAX_SOURCE_LENGTH) throw new Error('选区内容超过 30,000 字符，请缩小选区。');
  return text;
}

export function supports(set: string, version = '1.1'): boolean {
  return Office.context.requirements.isSetSupported(set, version);
}

function selectedText(): Promise<string> {
  return new Promise((resolve, reject) =>
    Office.context.document.getSelectedDataAsync(Office.CoercionType.Text, (result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) resolve(String(result.value ?? ''));
      else reject(new Error(NO_TEXT_SELECTION));
    }),
  );
}

function setSelectedText(text: string): Promise<void> {
  return new Promise((resolve, reject) =>
    Office.context.document.setSelectedDataAsync(
      text,
      { coercionType: Office.CoercionType.Text },
      (result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) resolve();
        else reject(new Error('Office 无法写入当前选区。请检查文档是否只读，或复制结果手动粘贴。'));
      },
    ),
  );
}

type WordBlockBoundaries = {
  before: OfficeExtension.ClientResult<Word.LocationRelation> | null;
  after: OfficeExtension.ClientResult<Word.LocationRelation> | null;
  paragraphs: Word.ParagraphCollection;
  inserting: boolean;
};

function wordBlockBoundaries(range: Word.Range, inserting: boolean): WordBlockBoundaries {
  const precise = supports('WordApi', '1.3');
  const target = inserting && precise ? range.getRange('End') : range;
  const paragraphs = target.paragraphs;
  // Read only style names, never the neighboring paragraphs' text. Older Word
  // lacks exact boundary comparison but can still preserve both outside styles.
  paragraphs.load('items/style');
  return {
    before: precise
      ? target.getRange('Start').compareLocationWith(paragraphs.getFirst().getRange('Start'))
      : null,
    after: precise
      ? target.getRange('End').compareLocationWith(paragraphs.getLast().getRange('End'))
      : null,
    paragraphs,
    inserting,
  };
}

function wordBoundaryStyle(name: unknown): string {
  if (typeof name !== 'string' || !name.trim())
    throw new Error('无法确认原段落样式，请重新选择写入位置。');
  // Style names come from the document. Escape the CSS string and HTML raw-text
  // delimiters so a custom style cannot end this stylesheet or inject markup.
  return name.replace(
    /[\\"<>&\u0000-\u001f\u007f]/g,
    (char) => `\\${char.charCodeAt(0).toString(16)} `,
  );
}

function wordInsertionHtml(
  formatted: ReturnType<typeof wordMarkdownFormat>,
  boundaries: WordBlockBoundaries | null,
): string | null {
  if (!formatted) return null;
  if (!formatted.block) return formatted.html;
  if (!boundaries) throw new Error('无法确认段落边界，请重新选择写入位置。');
  const before = !boundaries.before || ['After', 'AdjacentAfter'].includes(boundaries.before.value);
  const after = !boundaries.after || ['Before', 'AdjacentBefore'].includes(boundaries.after.value);
  if (!before && !after) return formatted.html;
  const items = boundaries.paragraphs.items;
  const last = items[items.length - 1];
  const first = boundaries.inserting ? last : items[0];
  // Word drops empty <p> boundaries. A line break keeps them present, and an
  // explicit original style prevents the imported boundary restyling neighbors.
  // Keep both boundaries in the same write; never split or delete text first.
  const leading = before
    ? `p.trioWordBefore{mso-style-name:"${wordBoundaryStyle(first?.style)}";}`
    : '';
  const trailing = after
    ? `p.trioWordAfter{mso-style-name:"${wordBoundaryStyle(last?.style)}";}`
    : '';
  return `<style>${leading}${trailing}</style>${before ? '<p class="trioWordBefore"><br></p>' : ''}${formatted.html}${after ? '<p class="trioWordAfter"><br></p>' : ''}`;
}

async function readWord(): Promise<SelectionSnapshot> {
  return Word.run(async (context) => {
    const range = context.document.getSelection();
    range.load('text');
    const ooxml = range.getOoxml();
    await context.sync();
    const text = requireText(range.text);
    const warning = wordSelectionWarning(ooxml.value);
    if (warning)
      return { text, label: t('Word · 已读取的文字选区', 'Word · Selected text'), warning };
    context.trackedObjects.add(range);
    await context.sync();
    return {
      text,
      label: t('Word · 已读取的文字选区', 'Word · Selected text'),
      replace: async (value: string) =>
        Word.run(range, async (ctx) => {
          const formatted = wordMarkdownFormat(value);
          const boundaries = formatted?.block ? wordBlockBoundaries(range, false) : null;
          // Word can substitute its default CJK font on insertText. Read the
          // current selection's East Asian font alongside the stale-content check.
          const font = !formatted && supports('WordApiDesktop', '1.3') ? range.font : null;
          font?.load('nameFarEast');
          range.load('text');
          const currentOoxml = range.getOoxml();
          await ctx.sync();
          if (range.text !== text) throw new Error(CHANGED);
          const structureWarning = wordSelectionWarning(currentOoxml.value);
          if (structureWarning) throw new Error(structureWarning);
          const html = wordInsertionHtml(formatted, boundaries);
          if (html) range.insertHtml(html, Word.InsertLocation.replace);
          else {
            const eastAsianFont = font?.nameFarEast;
            const inserted = range.insertText(value, Word.InsertLocation.replace);
            // A mixed selection has no single font. Leave Latin fonts and the
            // surrounding paragraph alone, and commit in the same Word batch.
            if (eastAsianFont?.trim()) inserted.font.nameFarEast = eastAsianFont;
          }
          await ctx.sync();
        }),
      dispose: async () => {
        context.trackedObjects.remove(range);
        await context.sync();
      },
    };
  });
}

async function prepareWordInsertion(structured = false, markdownBlock = false): Promise<WritePlan> {
  return Word.run(async (context) => {
    const range = context.document.getSelection();
    range.load('text');
    await context.sync();
    const before = range.text;
    context.trackedObjects.add(range);
    await context.sync();
    return {
      label: structured
        ? t(
            '在已确认光标或选区后新起段落插入报告（保留原文）',
            'Insert the report in a new paragraph after the cursor or selection and keep the original',
          )
        : markdownBlock
          ? t(
              '在已确认光标或选区后新起段落插入排版内容（保留原文）',
              'Insert formatted content in a new paragraph after the cursor or selection and keep the original',
            )
          : before
            ? t(
                '在已确认选区末尾插入（保留原文）',
                'Insert after the confirmed selection and keep the original',
              )
            : t('在已确认光标处插入', 'Insert at the confirmed cursor position'),
      before,
      commit: async (text: string) =>
        Word.run(range, async (ctx) => {
          const formatted = structured ? null : wordMarkdownFormat(text);
          const boundaries = formatted?.block ? wordBlockBoundaries(range, true) : null;
          const reportHtml = structured ? reportToHtml(parseReport(text)) : null;
          range.load('text');
          await ctx.sync();
          if (range.text !== before) throw new Error(CHANGED);
          const html = reportHtml || wordInsertionHtml(formatted, boundaries);
          // A heading inserted directly at a paragraph's end can merge into
          // that paragraph and restyle the user's existing text in Word.
          if (structured && html)
            range
              .insertParagraph('', Word.InsertLocation.after)
              .insertHtml(html, Word.InsertLocation.replace);
          // End is the tracked range's exact end, including a cursor in the
          // middle of a paragraph. Do not move the block after its parent paragraph.
          else if (html) range.insertHtml(html, Word.InsertLocation.end);
          else range.insertText(text, Word.InsertLocation.end);
          await ctx.sync();
        }),
      dispose: async () => {
        context.trackedObjects.remove(range);
        await context.sync();
      },
    };
  });
}

/** SUBTOTAL function numbers that leave out filtered rows: sum, average, non-empty count. */
const SUBTOTAL_CODES = { sum: 109, average: 101, count: 103 } as const;
/** A column in a structured reference: ' # [ ] are escaped with a leading '. */
const structuredColumn = (header: string) => `[${header.replace(/(['#[\]])/g, "'$1")}]`;

async function prepareExcelTable(raw: string): Promise<WritePlan> {
  const table = parseTable(raw);
  // Finishing steps by API set: totals row 1.3, freezing 1.7, dropdowns 1.8 (tables need 1.2).
  const canTotal = supports('ExcelApi', '1.3');
  const canFreeze = supports('ExcelApi', '1.7');
  const canValidate = supports('ExcelApi', '1.8');
  const skipped = [
    !canFreeze && t('冻结首行', 'freezing the header row'),
    table.totals && !canTotal && t('合计行', 'the totals row'),
    table.options && !canValidate && t('下拉选项', 'dropdowns'),
  ].filter(Boolean);
  const signature = JSON.stringify(table);
  const address = `A1:${columnName(table.headers.length - 1)}${table.rows.length + 1}`;
  const sheetName = await Excel.run(async (context) => {
    const sheets = context.workbook.worksheets;
    sheets.load('items/name');
    await context.sync();
    const names = new Set(sheets.items.map((sheet) => sheet.name.toLocaleLowerCase()));
    let name = table.name;
    for (let i = 2; names.has(name.toLocaleLowerCase()); i += 1) {
      const suffix = ` (${i})`;
      name = `${table.name.slice(0, 31 - suffix.length)}${suffix}`;
    }
    return name;
  });
  return {
    label: t(
      `新建工作表「${sheetName}」 · ${address}`,
      `Create worksheet “${sheetName}” · ${address}`,
    ),
    before: [
      t(
        `新工作表，${table.rows.length + 1} 行 × ${table.headers.length} 列（含表头）。现有工作表不会被覆盖。`,
        `New worksheet, ${table.rows.length + 1} rows × ${table.headers.length} columns including headers. Existing sheets will be kept.`,
      ),
      ...tableFinishNotes(table),
      ...(skipped.length
        ? [
            t(
              `此版本 Excel 不支持${skipped.join('、')}，将跳过。`,
              `This version of Excel skips ${skipped.join(', ')}.`,
            ),
          ]
        : []),
    ].join(' '),
    warning: t(
      '公式将在 Excel 中计算。创建失败时可能留下新工作表，请按错误提示检查后再试。',
      'Excel will calculate the formulas. If creation fails, check for a partially created worksheet before trying again.',
    ),
    commit: async (value) => {
      if (JSON.stringify(parseTable(value)) !== signature)
        throw new Error('数据表与确认时的内容不同，请返回检查后重新确认。');
      let creationStarted = false;
      let created = false;
      try {
        return await Excel.run(async (context) => {
          const sheets = context.workbook.worksheets;
          sheets.load('items/name');
          await context.sync();
          if (
            sheets.items.some(
              (sheet) => sheet.name.toLocaleLowerCase() === sheetName.toLocaleLowerCase(),
            )
          )
            throw new Error('目标工作表名称已被使用，请返回检查后重新创建。');
          creationStarted = true;
          const sheet = sheets.add(sheetName);
          await context.sync();
          created = true;
          const range = sheet.getRange(address);
          range.formulas = tableMatrix(table);
          range.numberFormat = [
            table.headers.map(() => '@'),
            ...table.rows.map(() => table.formats.map((format) => NUMBER_FORMATS[format])),
          ];
          // Columns fit their content plus the filter button, between 60pt and 260pt;
          // longer text then wraps.
          range.format.wrapText = false;
          range.format.autofitColumns();
          const columns = table.headers.map((_, c) => range.getColumn(c));
          columns.forEach((column) => column.format.load('columnWidth'));
          await context.sync();
          columns.forEach((column) => {
            column.format.columnWidth = Math.min(260, Math.max(60, column.format.columnWidth + 18));
          });
          range.format.wrapText = true;
          const nativeTable = sheet.tables.add(address, true);
          nativeTable.style = 'TableStyleMedium2';
          if (table.totals && canTotal) {
            const totals = table.totals;
            nativeTable.showTotals = true;
            const totalsRow = nativeTable.getTotalRowRange();
            totalsRow.formulas = [
              table.headers.map((header, c) => {
                const total = totals[c];
                if (total) return `=SUBTOTAL(${SUBTOTAL_CODES[total]},${structuredColumn(header)})`;
                return c === 0 ? tableTotalLabel(table) : '';
              }),
            ];
            totalsRow.numberFormat = [
              table.formats.map((format, c) =>
                totals[c] === 'count'
                  ? '#,##0'
                  : totals[c] && format !== 'text'
                    ? NUMBER_FORMATS[format]
                    : 'General',
              ),
            ];
          }
          if (table.options && canValidate)
            table.options.forEach((values, c) => {
              if (!values) return;
              const column = columnName(c);
              sheet.getRange(`${column}2:${column}${table.rows.length + 1}`).dataValidation.rule = {
                list: { inCellDropDown: true, source: values.join(',') },
              };
            });
          if (canFreeze) sheet.freezePanes.freezeRows(1);
          range.format.autofitRows();
          await context.sync();
          range.load('text');
          const application = context.workbook.application;
          const canReadCalculationState = supports('ExcelApi', '1.9');
          application.load(
            canReadCalculationState ? ['calculationMode', 'calculationState'] : ['calculationMode'],
          );
          sheet.activate();
          await context.sync();
          if (table.rows.some((row) => row.some((cell) => cell && typeof cell === 'object'))) {
            if (application.calculationMode === 'Manual')
              return {
                warning: t(
                  `工作表「${sheetName}」已创建。Excel 当前为手动计算模式，公式结果尚未验证；请使用 Excel 的“立即计算”后检查结果。`,
                  `Worksheet “${sheetName}” was created. Excel is in manual calculation mode. Use Calculate Now in Excel, then check the formulas.`,
                ),
              };
            if (canReadCalculationState && application.calculationState !== 'Done')
              return {
                warning: t(
                  `工作表「${sheetName}」已创建，Excel 仍有待完成的计算；请等待计算结束后检查公式结果。`,
                  `Worksheet “${sheetName}” was created. Wait for Excel to finish calculating, then check the formulas.`,
                ),
              };
          }
          const errors: string[] = [];
          table.rows.forEach((row, r) =>
            row.forEach((cell, c) => {
              if (cell && typeof cell === 'object' && FORMULA_ERROR.test(range.text[r + 1][c]))
                errors.push(`${columnName(c)}${r + 2} ${range.text[r + 1][c]}`);
            }),
          );
          return errors.length
            ? {
                warning: t(
                  `工作表「${sheetName}」已创建，但发现 ${errors.length} 个公式错误：${errors.slice(0, 8).join('、')}。请在 Excel 中检查引用和输入数据。`,
                  `Worksheet “${sheetName}” was created with ${errors.length} formula errors: ${errors.slice(0, 8).join(', ')}. Check the references and inputs in Excel.`,
                ),
              }
            : {
                done: () =>
                  t(`已新建工作表「${sheetName}」。`, `Created the sheet “${sheetName}”.`),
              };
        });
      } catch (error) {
        if (creationStarted)
          throw new Error(
            t(
              `工作表「${sheetName}」${created ? '已创建，但写入或检查未完成' : '可能已创建，但未能确认结果'}。请检查该表，删除未完成的表后再试。${officeError(error)}`,
              `Worksheet “${sheetName}” ${created ? 'was created, but writing or verification did not finish' : 'may have been created, but the result could not be confirmed'}. Inspect it and remove the incomplete copy before retrying. ${uiMessage(officeError(error))}`,
            ),
          );
        throw error;
      }
    },
  };
}

async function readExcel(): Promise<SelectionSnapshot> {
  return Excel.run(async (context) => {
    const range = context.workbook.getSelectedRange();
    range.load(['address', 'rowCount', 'columnCount']);
    await context.sync();
    if (range.rowCount * range.columnCount > MAX_CELLS)
      throw new Error('一次最多读取 2,000 个单元格，请缩小选区。');
    range.load(['text', 'values', 'formulas']);
    await context.sync();
    const displayValues = range.text;
    const values = range.values as unknown[][];
    const formulas = range.formulas as unknown[][];
    const hasFormulas = formulas.some((row) =>
      row.some((cell) => typeof cell === 'string' && cell.startsWith('=')),
    );
    if (!hasFormulas && !values.some((row) => row.some((cell) => cell !== '' && cell != null)))
      throw new Error(EMPTY_RANGE);
    // JSON retains tabs/newlines in cell values and avoids ambiguous TSV boundaries.
    // Compact serialization leaves more of the 30k budget available for actual cells.
    const text = JSON.stringify({
      address: range.address,
      values,
      displayValues,
      ...(hasFormulas ? { formulas } : {}),
    });
    return {
      text: requireText(text),
      label: t(
        `${range.address} · ${range.rowCount} 行 × ${range.columnCount} 列`,
        `${range.address} · ${range.rowCount} rows × ${range.columnCount} columns`,
      ),
    };
  });
}

/** How much of the table around a formula's target the model reads. */
const CONTEXT_ROWS = 31,
  CONTEXT_COLUMNS = 20,
  CONTEXT_CELL = 200,
  /** Characters of context, under the 30,000 source limit: wordy tables send fewer rows. */
  CONTEXT_BUDGET = 20_000;
/** An address without its sheet name: "Sheet1!E2" → "E2". */
const localAddress = (address: string) => address.slice(address.lastIndexOf('!') + 1);

/**
 * Captures the selected cell as a formula's target, with the table around it: the surrounding
 * region (ExcelApi 1.7), else (or for a cell standing alone) the sheet's used range. The model
 * reads the table's header and first rows, clipped, so its references fit the sheet.
 */
async function excelFormulaTarget(): Promise<FormulaTarget> {
  return Excel.run(async (context) => {
    const cell = context.workbook.getSelectedRange();
    cell.load(['address', 'rowCount', 'columnCount']);
    cell.worksheet.load(['id', 'name']);
    await context.sync();
    if (cell.rowCount !== 1 || cell.columnCount !== 1)
      throw new Error(
        t('请先选中一个要放公式的单元格。', 'Select the one cell for the formula first.'),
      );
    let region = supports('ExcelApi', '1.7')
      ? cell.getSurroundingRegion()
      : cell.worksheet.getUsedRange();
    region.load(['address', 'rowCount', 'columnCount']);
    await context.sync();
    // A cell set apart by a blank row or column, such as a total under a gap, is its own region:
    // read the sheet's data instead.
    if (region.rowCount === 1 && region.columnCount === 1) {
      region = cell.worksheet.getUsedRange();
      region.load(['address', 'rowCount', 'columnCount']);
      await context.sync();
    }
    const sample = region
      .getCell(0, 0)
      .getResizedRange(
        Math.min(region.rowCount, CONTEXT_ROWS) - 1,
        Math.min(region.columnCount, CONTEXT_COLUMNS) - 1,
      );
    sample.load(['values', 'text']);
    await context.sync();
    const clip = (value: unknown) =>
      typeof value === 'string' && value.length > CONTEXT_CELL
        ? value.slice(0, CONTEXT_CELL)
        : value;
    const table = localAddress(region.address);
    const values = (sample.values as unknown[][]).map((row) => row.map(clip));
    const displayValues = sample.text.map((row) => row.map(clip));
    const contextOf = (count: number) =>
      JSON.stringify({
        target: localAddress(cell.address),
        sheet: cell.worksheet.name,
        table,
        rows: region.rowCount,
        columns: region.columnCount,
        values: values.slice(0, count),
        displayValues: displayValues.slice(0, count),
      });
    // The header row alone always fits: 20 cells of 200 characters, twice.
    let count = values.length;
    let json = contextOf(count);
    while (json.length > CONTEXT_BUDGET && count > 1) json = contextOf(--count);
    return {
      address: cell.address,
      worksheetId: cell.worksheet.id,
      context: json,
      label: t(`${cell.address} · 表格 ${table}`, `${cell.address} · table ${table}`),
    };
  });
}

/** Excel's formula error results, as displayed. */
const FORMULA_ERROR = /^#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|SPILL!|CALC!)/;
/** The most rows a formula is filled down in one write. */
const MAX_FILL_ROWS = 5000;

/**
 * Plans a formula write: into the captured target (else the selected cell), and, when the target
 * sits on a data row of a table with empty or formula cells below it, optionally down the column
 * to the table's last row. A fill copies the target's R1C1 formula into every row, so references
 * follow each row as Excel's fill handle does. After writing, Excel's results are checked.
 */
async function prepareExcelFormula(captured?: FormulaTarget): Promise<WritePlan> {
  return Excel.run(async (context) => {
    const range = captured
      ? context.workbook.worksheets
          .getItem(captured.worksheetId)
          .getRange(localAddress(captured.address))
      : context.workbook.getSelectedRange();
    range.load(['address', 'rowCount', 'columnCount', 'rowIndex', 'columnIndex']);
    await context.sync();
    if (range.rowCount !== 1 || range.columnCount !== 1)
      throw new Error('请在 Excel 中选中一个目标单元格，再点击写入公式。');
    range.load(['formulas', 'values', 'text']);
    range.worksheet.load(['id', 'name']);
    // Filling and checking results need ExcelApi 1.2 (R1C1 formulas, resized ranges).
    const modern = supports('ExcelApi', '1.2');
    const region = modern
      ? supports('ExcelApi', '1.7')
        ? range.getSurroundingRegion()
        : range.worksheet.getUsedRange()
      : undefined;
    region?.load(['rowIndex', 'columnIndex', 'rowCount', 'columnCount']);
    await context.sync();
    const worksheetId = range.worksheet.id;
    const address = range.address;
    const cellAddress = localAddress(address);
    const column = columnName(range.columnIndex ?? 0);
    const signature = JSON.stringify([range.formulas, range.values]);

    // A column fill: the target is on a data row (below the header), in one of the table's
    // columns or the one right after it, with rows below it inside the table.
    let fill: { range: string; below: string; rows: number; signature: string } | undefined;
    let replaced: string[] = [];
    let note: string | undefined;
    if (region) {
      const lastRow = region.rowIndex + region.rowCount - 1;
      const below = lastRow - range.rowIndex;
      const inTable =
        range.rowIndex > region.rowIndex &&
        range.columnIndex >= region.columnIndex &&
        range.columnIndex <= region.columnIndex + region.columnCount;
      if (inTable && below > 0) {
        if (below > MAX_FILL_ROWS)
          note = t(
            `表格超过 5,000 行，只写入 ${cellAddress}；需要整列时请在 Excel 中拖动填充柄。`,
            `The table has more than 5,000 rows, so only ${cellAddress} is written. Drag the fill handle in Excel to fill the column.`,
          );
        else {
          const cells = range.getOffsetRange(1, 0).getResizedRange(below - 1, 0);
          cells.load(['formulas', 'values']);
          await context.sync();
          const at = (r: number) => `${column}${range.rowIndex + 2 + r}`;
          const formulas = cells.formulas as unknown[][];
          const values = cells.values as unknown[][];
          const isFormula = (r: number) =>
            typeof formulas[r][0] === 'string' && (formulas[r][0] as string).startsWith('=');
          const data = values.flatMap((row, r) =>
            !isFormula(r) && row[0] !== '' && row[0] !== null ? [at(r)] : [],
          );
          if (data.length)
            note = t(
              `${data.slice(0, 3).join('、')} 已有数据，只写入 ${cellAddress}，不会覆盖下方单元格。`,
              `${data.slice(0, 3).join(', ')} already hold data, so only ${cellAddress} is written and the cells below are kept.`,
            );
          else {
            replaced = formulas.flatMap((_, r) => (isFormula(r) ? [at(r)] : []));
            fill = {
              range: `${cellAddress}:${column}${lastRow + 1}`,
              below: `${column}${range.rowIndex + 2}:${column}${lastRow + 1}`,
              rows: below + 1,
              signature: JSON.stringify([formulas, values]),
            };
          }
        }
      }
    }

    return {
      label: t(`写入 ${address}`, `Write to ${address}`),
      before: String(range.formulas[0][0] ?? range.text[0][0]) || t('（空单元格）', '(Empty cell)'),
      overwrites:
        String(range.formulas[0][0] ?? '') !== '' || String(range.values[0][0] ?? '') !== '',
      ...(note && { warning: note }),
      ...(fill && {
        choices: [
          { id: 'cell', label: t(`只写入 ${cellAddress}`, `Write ${cellAddress} only`) },
          {
            id: 'column',
            label: t(
              `填充 ${fill.range}（${fill.rows} 行）`,
              `Fill ${fill.range} (${fill.rows} rows)`,
            ),
            detail: t(
              '每行的引用随行调整，与在 Excel 中拖动填充柄相同。',
              "Each row's references follow its row, as with Excel's fill handle.",
            ),
            ...(replaced.length && {
              warning: t(
                `将替换 ${replaced.length} 个已有公式：${replaced.slice(0, 8).join('、')}。`,
                `Replaces ${replaced.length} existing formula${replaced.length === 1 ? '' : 's'}: ${replaced.slice(0, 8).join(', ')}.`,
              ),
            }),
          },
        ],
      }),
      commit: async (raw: string, choice?: string) => {
        const formula = parseFormula(raw);
        const filling = choice === 'column' ? fill : undefined;
        return Excel.run(async (ctx) => {
          const sheet = ctx.workbook.worksheets.getItem(worksheetId);
          const target = sheet.getRange(cellAddress);
          target.load(['formulas', 'values']);
          const rest = filling && sheet.getRange(filling.below);
          rest?.load(['formulas', 'values']);
          await ctx.sync();
          if (JSON.stringify([target.formulas, target.values]) !== signature)
            throw new Error(CHANGED);
          if (rest && JSON.stringify([rest.formulas, rest.values]) !== filling!.signature)
            throw new Error(CHANGED);
          target.formulas = [[formula]];
          await ctx.sync();
          if (rest) {
            target.load('formulasR1C1');
            await ctx.sync();
            const r1c1 = target.formulasR1C1[0][0];
            rest.formulasR1C1 = Array.from({ length: filling!.rows - 1 }, () => [r1c1]);
            await ctx.sync();
          }
          const written = filling ? filling.range : cellAddress;
          const done = () => t(`已在 ${written} 写入公式。`, `Wrote the formula to ${written}.`);
          if (!modern) return { done };
          // Check what Excel calculated.
          const results = filling ? sheet.getRange(filling.range) : target;
          results.load('text');
          const application = ctx.workbook.application;
          const canReadState = supports('ExcelApi', '1.9');
          application.load(
            canReadState ? ['calculationMode', 'calculationState'] : ['calculationMode'],
          );
          await ctx.sync();
          if (application.calculationMode === 'Manual')
            return {
              warning: t(
                `已在 ${written} 写入公式。Excel 当前为手动计算模式，结果尚未验证；请使用“立即计算”后检查。`,
                `Wrote the formula to ${written}. Excel is in manual calculation mode, so the results are not verified yet. Use Calculate Now, then check them.`,
              ),
            };
          if (canReadState && application.calculationState !== 'Done')
            return {
              warning: t(
                `已在 ${written} 写入公式，Excel 仍在计算；请等待计算结束后检查结果。`,
                `Wrote the formula to ${written}. Excel is still calculating; check the results when it finishes.`,
              ),
            };
          const errors = results.text.flatMap((row, r) =>
            FORMULA_ERROR.test(row[0]) ? [`${column}${range.rowIndex + 1 + r} ${row[0]}`] : [],
          );
          return errors.length
            ? {
                warning: t(
                  `已在 ${written} 写入公式，但有 ${errors.length} 个结果出错：${errors.slice(0, 8).join('、')}。请检查引用和数据。`,
                  `Wrote the formula to ${written}, but ${errors.length} results are errors: ${errors.slice(0, 8).join(', ')}. Check the references and data.`,
                ),
              }
            : { done };
        });
      },
    };
  });
}

async function addSlides(raw: string): Promise<void> {
  const slides = parseOutline(raw);
  // PowerPointApi 1.4 is checked before reaching this function.
  await PowerPoint.run(async (context) => {
    const collection = context.presentation.slides;
    collection.load('items/id');
    const pageSetup = supports('PowerPointApi', '1.10')
      ? context.presentation.pageSetup
      : undefined;
    pageSetup?.load(['slideWidth', 'slideHeight']);
    await context.sync();
    const previousIds = collection.items.map((slide) => slide.id);
    const width = pageSetup?.slideWidth ?? 720;
    const height = pageSetup?.slideHeight ?? 405;
    if (!Number.isFinite(width) || !Number.isFinite(height) || width < 200 || height < 200)
      throw new Error('无法确认幻灯片尺寸，请复制大纲后手动排版。');
    for (let i = 0; i < slides.length; i += 1) collection.add();
    await context.sync();
    collection.load('items/id');
    await context.sync();
    const currentIds = collection.items.map((slide) => slide.id);
    if (
      currentIds.length !== previousIds.length + slides.length ||
      previousIds.some((id, i) => currentIds[i] !== id)
    )
      throw new Error('建页期间演示文稿页序发生变化，已停止填充。请检查新增的空白页并撤销后重试。');
    // Bind by ID after creation so later reordering cannot redirect writes to old slides.
    const created = currentIds.slice(previousIds.length).map((id) => collection.getItem(id));
    for (const slide of created) slide.shapes.load('items');
    await context.sync();
    for (const [i, content] of slides.entries()) {
      const slide = created[i];
      // Default layouts can contain title/body placeholders; clear only the new slides.
      for (const shape of slide.shapes.items) shape.delete();
      const title = slide.shapes.addTextBox(content.title, {
        left: width * 0.055,
        top: height * 0.075,
        width: width * 0.89,
        height: height * 0.18,
      });
      title.textFrame.textRange.font.size = slideFontSize(
        content.title,
        width * 0.89,
        height * 0.18,
        28,
        18,
      );
      title.textFrame.textRange.font.bold = true;
      title.textFrame.autoSizeSetting = 'AutoSizeTextToFitShape';
      // Older hosts use a 720×405 safe area; 1.10+ follows the actual page size.
      const bodyText = content.bullets.map((b) => `• ${b}`).join('\n\n');
      const body = slide.shapes.addTextBox(bodyText, {
        left: width * 0.055,
        top: height * 0.29,
        width: width * 0.89,
        height: height * 0.61,
      });
      body.textFrame.textRange.font.size = slideFontSize(
        bodyText,
        width * 0.89,
        height * 0.61,
        16,
        12,
      );
      body.textFrame.autoSizeSetting = 'AutoSizeTextToFitShape';
    }
    await context.sync();
  });
}

export async function createOfficeBridge(host: HostKind): Promise<HostBridge> {
  const nativeWord = host === 'word' && supports('WordApi');
  const nativeExcel = host === 'excel' && supports('ExcelApi');
  const nativeTable = nativeExcel && supports('ExcelApi', '1.2');
  const commonText = supports('TextCoercion');
  let selectionRevision = 0;
  let guarded = false;
  const onSelectionChanged = () => {
    selectionRevision += 1;
  };
  if (host === 'powerpoint' && commonText) {
    guarded = await new Promise<boolean>((resolve) => {
      const timer = setTimeout(() => resolve(false), 2500);
      Office.context.document.addHandlerAsync(
        Office.EventType.DocumentSelectionChanged,
        onSelectionChanged,
        (result) => {
          clearTimeout(timer);
          resolve(result.status === Office.AsyncResultStatus.Succeeded);
        },
      );
    });
  }
  const canReplace = nativeWord || (host === 'powerpoint' && guarded);
  return {
    ...(host === 'powerpoint' ? { presentation: createPresentationAccess() } : {}),
    ...(nativeWord ? { document: createDocumentAccess() } : {}),
    ...(nativeExcel ? { workbook: createWorkbookAccess() } : {}),
    ...(nativeTable ? { formulaTarget: excelFormulaTarget } : {}),
    host,
    mode: 'office',
    file: async () => openFile(),
    kept: keptByService(),
    capabilities: {
      read: nativeWord || nativeExcel || commonText,
      replace: canReplace,
      insert: nativeWord,
      formula: nativeExcel,
      slides: host === 'powerpoint' && supports('PowerPointApi', '1.4'),
      document: nativeWord,
      table: nativeTable,
    },
    readSelection: async () => {
      if (nativeWord) return readWord();
      if (nativeExcel) return readExcel();
      if (!commonText) throw new Error('当前 Office 无法读取选区。可将内容粘贴到输入框。');
      const revision = selectionRevision;
      const text = requireText(await selectedText());
      if (revision !== selectionRevision) throw new Error(CHANGED);
      return {
        text,
        label: t(
          `${host === 'powerpoint' ? 'PowerPoint' : 'Office'} · 文本选区`,
          `${host === 'powerpoint' ? 'PowerPoint' : 'Office'} · Selected text`,
        ),
        ...(host === 'word'
          ? {
              warning: t(
                '当前 Word 版本不支持自动写入排版结果，请更新 Office，或复制结果手动粘贴。',
                'This version of Word cannot write formatted results. Update Office, or copy the result and paste it manually.',
              ),
            }
          : {}),
        ...(canReplace
          ? {
              replace: async (value: string) => {
                const currentText = await selectedText();
                if (selectionRevision !== revision || currentText !== text)
                  throw new Error(CHANGED);
                await setSelectedText(value);
              },
            }
          : {}),
      };
    },
    prepareWrite: async (kind, source, output, target) => {
      if (kind === 'replace' && source?.replace && canReplace)
        return {
          label: t(`替换 ${source.label}`, `Replace ${source.label}`),
          before: source.text,
          ...(nativeWord
            ? {
                warning: wordMarkdownFormat(output || '')
                  ? t(
                      '将按 Markdown 排版替换选区，原选区的字体和段落样式可能改变。',
                      'Replacing with formatted Markdown can change the fonts and paragraph styles inside the selection.',
                    )
                  : t(
                      '将以纯文本替换，选区内部的字体、加粗和段落样式可能改变。需要保留排版时，请返回并选择插入。',
                      'Replacing with plain text can change fonts, emphasis, and paragraph styles inside the selection. Insert the result to keep the original formatting.',
                    ),
              }
            : {}),
          commit: source.replace,
        };
      if (kind === 'insert' && nativeWord)
        return prepareWordInsertion(false, Boolean(wordMarkdownFormat(output || '')?.block));
      if (kind === 'document' && nativeWord) {
        parseReport(output || '');
        return prepareWordInsertion(true);
      }
      if (kind === 'table' && nativeTable) return prepareExcelTable(output || '');
      if (kind === 'formula' && nativeExcel) return prepareExcelFormula(target);
      if (kind === 'slides' && host === 'powerpoint' && supports('PowerPointApi', '1.4'))
        return {
          label: t('在演示文稿末尾添加幻灯片', 'Append slides to the presentation'),
          before: t('保留所有现有幻灯片', 'Keep all existing slides'),
          commit: addSlides,
        };
      throw new Error('此版本 Office 不支持该写入操作。请复制结果并手动粘贴。');
    },
    dispose: () => {
      if (guarded)
        Office.context.document.removeHandlerAsync(
          Office.EventType.DocumentSelectionChanged,
          { handler: onSelectionChanged },
          () => {},
        );
    },
  };
}

export function officeError(error: unknown): string {
  if (error instanceof Error && error.name === 'RichApi.Error')
    return t(
      'Office 操作失败，可能是目标已改变或文档只读。请重新选择内容后重试；结果仍可复制。',
      'The Office operation failed. The target may have changed or the document may be read-only. Reselect the content and try again, or copy the result.',
    );
  return error instanceof Error
    ? error.message
    : t('操作未完成，请重试。', 'The operation did not complete. Try again.');
}
import { createDocumentAccess } from './document';
import { createPresentationAccess } from './presentation';
import { createWorkbookAccess } from './workbook';
