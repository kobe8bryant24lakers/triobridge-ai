// The steps that the page asks for in a workbook (src/workbook/types.ts). They are checked here:
// nothing else reaches Excel. A helper has 95 seconds and may say so much, so what is too much for
// one is asked for in parts, and put together again.

const invalid = () => Error('要对工作簿做的改动无效。');
const ROWS = 1_048_576;
const COLUMNS = 16_384;
/** As many cells as one helper reads or writes, and as many steps as it is given. */
const CELLS = 60_000;
const STEPS = 400;

const columnOf = (letters) =>
  [...letters].reduce((sum, one) => sum * 26 + one.charCodeAt(0) - 64, 0);
function lettersOf(column) {
  let letters = '';
  for (let n = column; n; n = Math.floor((n - 1) / 26))
    letters = String.fromCharCode(65 + ((n - 1) % 26)) + letters;
  return letters;
}
/** The rows and columns of a range such as B2:D9, A:C or 3:4, or nothing. */
function areaOf(range) {
  if (typeof range !== 'string') return undefined;
  const cells = /^([A-Z]{1,3})([1-9]\d{0,6})(?::([A-Z]{1,3})([1-9]\d{0,6}))?$/.exec(range);
  const columns = /^([A-Z]{1,3}):([A-Z]{1,3})$/.exec(range);
  const rows = /^([1-9]\d{0,6}):([1-9]\d{0,6})$/.exec(range);
  let area;
  if (cells) {
    const [, left, top, right = left, bottom = top] = cells;
    area = { top: +top, bottom: +bottom, left: columnOf(left), right: columnOf(right) };
  } else if (columns)
    area = { top: 1, bottom: ROWS, left: columnOf(columns[1]), right: columnOf(columns[2]) };
  else if (rows) area = { top: +rows[1], bottom: +rows[2], left: 1, right: COLUMNS };
  const { top, bottom, left, right } = area ?? { top: 1, bottom: 0 };
  return top <= bottom && left <= right && bottom <= ROWS && right <= COLUMNS ? area : undefined;
}
const rowsOf = ({ top, bottom }) => bottom - top + 1;
const columnsOf = ({ left, right }) => right - left + 1;
const sizeOf = (area) => rowsOf(area) * columnsOf(area);
const isOpen = (area) => rowsOf(area) === ROWS || columnsOf(area) === COLUMNS;
const named = ({ top, bottom, left, right }) => {
  const [from, to] = [lettersOf(left) + top, lettersOf(right) + bottom];
  return from === to ? from : `${from}:${to}`;
};

const text =
  (most, least = 0) =>
  (value) =>
    typeof value === 'string' && value.length >= least && value.length <= most;
const number = (least, most) => (value) =>
  Number.isFinite(value) && value >= least && value <= most;
const whole = (least, most) => (value) =>
  Number.isSafeInteger(value) && value >= least && value <= most;
const oneOf =
  (...all) =>
  (value) =>
    all.includes(value);
const yesOrNo = (value) => typeof value === 'boolean';
const like = (pattern) => (value) => typeof value === 'string' && pattern.test(value);
const listOf =
  (is, least = 1, most = 1000) =>
  (value) =>
    Array.isArray(value) && value.length >= least && value.length <= most && value.every(is);
const maybe = (is) => (value) => value === undefined || value === null || is(value);
/** An object with these fields, each as it should be, and with none of any other name. */
const fields = (all, only) => (value) =>
  value !== null &&
  typeof value === 'object' &&
  !Array.isArray(value) &&
  Object.entries(all).every(([key, is]) => is(value[key])) &&
  (!only || Object.keys(value).every((key) => key in all));

const isRange = (value) => areaOf(value) !== undefined;
const isColor = like(/^#[0-9a-f]{6}$/i);
const isLine = like(/^(?:none|(?:thin|medium|thick|double) #[0-9a-f]{6})$/i);
const isEntry = (value) =>
  value === null || typeof value === 'boolean' || Number.isFinite(value) || text(32_767)(value);
/** A sheet that is there may have a name that couldn't be given today. */
const isSheet = text(31, 1);
const isNewSheet = like(/^(?!')[^\\/?*[\]:\u0000-\u001f]{1,31}(?<!')$/);
/** A range with its sheet, as in 'My notes'!B2:B9. */
const isPlace = (value) => {
  const at = typeof value === 'string' ? value.lastIndexOf('!') : -1;
  return at > 0 && at <= 70 && isRange(value.slice(at + 1));
};
const LOOKS = {
  number: text(255, 1),
  bold: yesOrNo,
  italic: yesOrNo,
  underline: yesOrNo,
  color: isColor,
  fill: (value) => value === 'none' || isColor(value),
  size: number(1, 409),
  font: text(80, 1),
  align: oneOf('left', 'center', 'right', 'general'),
  wrap: yesOrNo,
  lines: fields(
    Object.fromEntries(
      ['top', 'bottom', 'left', 'right', 'rows', 'columns'].map((edge) => [edge, maybe(isLine)]),
    ),
    true,
  ),
};
const isLook = fields(
  Object.fromEntries(Object.entries(LOOKS).map(([key, is]) => [key, maybe(is)])),
  true,
);
const isChartType = oneOf(
  ...['column', 'bar', 'line', 'area', 'pie', 'doughnut', 'scatter'],
  ...['stacked column', 'stacked bar'],
);
const CONDITIONS = {
  ...Object.fromEntries(
    ['below', 'above', 'equal', 'at least', 'at most'].map((is) => [
      is,
      { value: (value) => Number.isFinite(value) || text(255)(value) },
    ]),
  ),
  between: { from: Number.isFinite, to: Number.isFinite },
  containing: { text: text(255, 1) },
  ...Object.fromEntries(['duplicate', 'empty', 'error'].map((is) => [is, {}])),
  largest: { count: whole(1, 1000) },
  smallest: { count: whole(1, 1000) },
  formula: { formula: like(/^=[^]{1,8191}$/) },
};
const isCondition = (when) =>
  typeof when?.is === 'string' &&
  Object.hasOwn(CONDITIONS, when.is) &&
  fields({ is: text(20), ...CONDITIONS[when.is] }, true)(when);

const on = { sheet: isSheet, range: isRange };
const onSheet = { sheet: isSheet, name: text(255, 1) };
/** What each step has to say. */
const KINDS = {
  cells: on,
  looks: { ...on, keys: listOf(oneOf(...Object.keys(LOOKS))) },
  write: { ...on, cells: listOf(listOf(isEntry, 1, COLUMNS), 1, ROWS) },
  style: { ...on, look: isLook },
  likewise: { ...on, from: isRange },
  width: { ...on, to: (value) => value === 'fit' || listOf(number(0, 255), 1, COLUMNS)(value) },
  insert: { ...on, move: oneOf('down', 'right') },
  delete: { ...on, move: oneOf('up', 'left') },
  sort: { ...on, by: listOf(fields({ column: whole(0, COLUMNS), down: yesOrNo }, true), 1, 64) },
  addSheet: { name: isNewSheet, after: maybe(isSheet) },
  removeSheet: { name: isSheet },
  renameSheet: { name: isSheet, to: isNewSheet },
  addTable: {
    ...on,
    name: maybe(like(/^[\p{L}_\\][\p{L}\p{N}_.\\]{0,254}$/u)),
    style: maybe(like(/^[A-Za-z0-9]{1,60}$/)),
  },
  removeTable: onSheet,
  resizeTable: { ...onSheet, range: isRange },
  totals: { ...onSheet, range: isRange, on: yesOrNo },
  addChart: {
    sheet: isSheet,
    chart: fields(
      {
        type: isChartType,
        title: text(255),
        labels: maybe(isPlace),
        series: listOf(
          fields({ name: maybe(text(255)), nameAt: maybe(isPlace), values: isPlace }, true),
          1,
          255,
        ),
        at: isRange,
        width: number(10, 5000),
        height: number(10, 5000),
      },
      true,
    ),
  },
  removeChart: onSheet,
  changeChart: { ...onSheet, type: maybe(isChartType), title: maybe(text(255)) },
  addRule: {
    ...on,
    rule: fields(
      { when: isCondition, color: maybe(isColor), fill: maybe(isColor), bold: maybe(yesOrNo) },
      true,
    ),
  },
  removeRule: { ...on, id: text(80, 1) },
  options: {
    ...on,
    // Excel takes no longer list.
    list: (value) =>
      value === null || (listOf(text(255, 1), 1, 255)(value) && value.join(',').length <= 255),
  },
  freeze: { sheet: isSheet, rows: whole(0, 1000), columns: whole(0, 1000) },
  filter: {
    sheet: isSheet,
    range: (value) => value === null || isRange(value),
    by: maybe(
      listOf(
        fields(
          {
            column: whole(0, COLUMNS),
            values: maybe(listOf(text(32_767), 1, 10_000)),
            meets: maybe(listOf(text(255, 1), 1, 2)),
          },
          true,
        ),
        0,
        COLUMNS,
      ),
    ),
  },
  select: on,
};
/** Whether what a step says goes together with its range. */
function fits(step) {
  const area = areaOf(step.range);
  if (!area) return true;
  const [rows, columns] = [rowsOf(area), columnsOf(area)];
  const inside = ({ column }) => column < columns;
  switch (step.do) {
    case 'write':
      return step.cells.length === rows && step.cells.every((row) => row.length === columns);
    case 'width':
      return step.to === 'fit' || step.to.length === columns;
    case 'likewise': {
      const from = areaOf(step.from);
      return rowsOf(from) === rows && columnsOf(from) === columns;
    }
    case 'sort':
      return step.by.every(inside);
    case 'filter':
      return (step.by ?? []).every((one) => inside(one) && (one.values || one.meets));
  }
  return true;
}
/** The steps with nothing but what is known of them. */
export function checkedSteps(steps) {
  if (!Array.isArray(steps)) throw invalid();
  return steps.map((step) => {
    const kind = Object.hasOwn(KINDS, step?.do) ? KINDS[step.do] : undefined;
    if (!kind || !fields(kind)(step)) throw invalid();
    const own = Object.keys(kind).flatMap((key) =>
      step[key] === undefined ? [] : [[key, step[key]]],
    );
    const checked = { do: step.do, ...Object.fromEntries(own) };
    if (!fits(checked)) throw invalid();
    return checked;
  });
}

const weight = (step) =>
  ['cells', 'looks', 'write'].includes(step.do) ? sizeOf(areaOf(step.range)) : 0;
/** Some rows of a step that is cut. */
function rowsOfStep(step, from, count) {
  const area = areaOf(step.range);
  const top = area.top + from;
  const range = named({ ...area, top, bottom: Math.min(area.bottom, top + count - 1) });
  return {
    ...{ ...step, range },
    ...(step.cells && { cells: step.cells.slice(from, from + count) }),
  };
}
function inPieces(step) {
  const area = weight(step) > CELLS ? areaOf(step.range) : undefined;
  // How a whole column looks is mostly said in a word.
  if (!area || (step.do === 'looks' && isOpen(area))) return [step];
  const most = Math.max(1, Math.floor(CELLS / columnsOf(area)));
  const pieces = [];
  for (let from = 0; from < rowsOf(area); from += most) pieces.push(rowsOfStep(step, from, most));
  return pieces;
}

/** Ranges below each other of which the same is said, as one. */
function joined(blocks, wordOf) {
  const all = [];
  const last = new Map();
  for (const block of blocks) {
    const area = areaOf(block.range);
    const key = `${area.left}:${area.right} ${wordOf(block)}`;
    const above = last.get(key);
    if (above && above.area.bottom + 1 === area.top) above.area.bottom = area.bottom;
    else {
      const own = { block, area };
      all.push(own);
      last.set(key, own);
    }
  }
  return all.map(({ block, area }) => ({
    ...block,
    range: isOpen(area) ? block.range : named(area),
  }));
}
/** What the pieces of a step answered, as if it had been one. */
function together(step, replies) {
  if (replies.length === 1) return replies[0];
  if (step.do === 'cells') {
    const values = [];
    const formulas = [];
    const formats = [];
    for (const reply of replies) {
      const { length } = values;
      for (const [row, column, formula] of reply.formulas ?? [])
        formulas.push([row + length, column, formula]);
      for (const row of reply.values ?? []) values.push(row);
      formats.push(...(reply.formats ?? []));
      // Those there was no time for came as looks.
      for (const { range, look } of reply.blocks ?? []) formats.push({ range, code: look.number });
    }
    return { values, formulas, formats: joined(formats, ({ code }) => code) };
  }
  if (step.do === 'looks') {
    const blocks = replies.flatMap((reply) => reply.blocks);
    // An outline is that of its block alone.
    const wordOf = ({ range, look }) =>
      JSON.stringify(look) + (look.lines?.rows || look.lines?.columns ? range : '');
    return { blocks: joined(blocks, wordOf) };
  }
  return replies[0];
}
/** What a helper had no time for of a piece: for cells, these are only their number formats. */
const restOf = (piece, range) =>
  piece.do === 'cells'
    ? { do: 'looks', sheet: piece.sheet, range, keys: ['number'] }
    : { ...piece, range };

/**
 * Carries out checked steps in the workbook with this guard, as many helpers as it takes. When one
 * can't be carried out, those before it are done, and `failed` says why it stopped.
 */
export async function carryOut(office, guard, steps) {
  const queue = steps.flatMap((step, at) => inPieces(step).map((piece) => ({ at, piece })));
  const replies = steps.map(() => []);
  let next = 0;
  let failed;
  while (next < queue.length && failed === undefined) {
    let end = next;
    for (let cells = 0; end < queue.length && end - next < STEPS; end++) {
      cells += weight(queue[end].piece);
      if (cells > CELLS && end > next) break;
    }
    const some = queue.slice(next, end);
    let got;
    try {
      got = await office('workbookRun', { guard, steps: some.map(({ piece }) => piece) });
    } catch (error) {
      // What earlier ones did is there.
      if (!next) throw error;
      failed = error.message;
      break;
    }
    failed = got.failed ?? undefined;
    if (!got.replies.length) failed ??= 'Excel 没有完成这项操作。';
    // One that doesn't come to all of them had no more time, and neither had one with a rest.
    const again = [];
    for (const [i, { rest, long, ...reply }] of got.replies.entries()) {
      const { at, piece } = some[i];
      if (long) {
        // Its texts are too much for one answer.
        const rows = rowsOf(areaOf(piece.range));
        const half = Math.ceil(rows / 2);
        if (rows === 1) failed = '单元格里的内容过长，读不出来。';
        else {
          queue.splice(next, 1);
          again.push(
            { at, piece: rowsOfStep(piece, 0, half) },
            { at, piece: rowsOfStep(piece, half, rows - half) },
          );
        }
        break;
      }
      replies[at].push(reply);
      next++;
      again.push(...(rest ?? []).map((range) => ({ at, piece: restOf(piece, range) })));
    }
    queue.splice(next, 0, ...again);
  }
  const done = next < queue.length ? queue[next].at : steps.length;
  return {
    replies: steps.slice(0, done).map((step, at) => together(step, replies[at])),
    ...(failed !== undefined && { failed }),
  };
}

/** An object without the fields that have nothing in them, and so for all that is in it. */
export function withoutNulls(value) {
  if (Array.isArray(value)) return value.map(withoutNulls);
  if (value === null || typeof value !== 'object') return value;
  return Object.fromEntries(
    Object.entries(value).flatMap(([key, one]) => (one === null ? [] : [[key, withoutNulls(one)]])),
  );
}
