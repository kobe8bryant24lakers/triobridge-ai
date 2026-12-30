// Tables: words in their cells, and rows and columns that come and go.
import {
  fieldsOf,
  lineNow,
  outside,
  refuse,
  Refusal,
  same,
  tableIn,
  textIn,
  type Change,
  type Desk,
  type Fields,
  type TableAt,
} from './desk';
import { format as formatOf } from './ops-looks';
import { wordsOf } from './ops-words';
import type { Step } from '../../document/types';

const plain = (text: unknown) =>
  String(text ?? '')
    .toLowerCase()
    .replace(/\s+/g, ' ')
    .trim();
/** A row by its number, as the listing has it, or by what is in it: 1 is the first. */
export function rowIn(value: unknown, table: TableAt, desk: Desk): number {
  const { draft } = desk;
  const text = plain(value);
  const { rows: count } = draft.read.info.tables[table.shown - 1];
  const row = Number(/^(?:row|第)?\s*(\d+)\s*(?:行)?$/.exec(text)?.[1] ?? NaN);
  if (row >= 1 && row <= count) return lineNow(table, row, 'row', desk);
  const texts = draft.tableTexts(table.now).map((cells) => cells.map(plain));
  const only = (is: (cells: string[]) => boolean) => {
    const own = texts.flatMap((cells, i) => (is(cells) ? [i + 1] : []));
    return own.length === 1 ? own[0] : 0;
  };
  const named =
    text &&
    (only(([first]) => first === text) ||
      only((cells) => cells.includes(text)) ||
      only(([first]) => first.startsWith(text)));
  if (named) return named;
  if (/^(?:the )?(?:last|end|bottom)\b|^最后/.test(text)) return draft.tables[table.now - 1].rows;
  const strange = text && !Number.isFinite(Number(text)) ? String(value) : '';
  return refuse(
    `table ${table.shown} has rows 1 to ${count}${strange ? `, and none of them begins with “${strange}”` : ''}`,
  );
}
/** A column by what its first cell says, or its number. */
export function columnIn(value: unknown, table: TableAt, desk: Desk): number {
  const [head] = desk.draft.tableTexts(table.now);
  const own = plain(value);
  const named = head.findIndex((one) => plain(one) === own) + 1;
  if (named) return named;
  const number = Number(own.replace(/^(?:column|列)\s*/, ''));
  const { columns: count } = desk.draft.read.info.tables[table.shown - 1];
  if (Number.isInteger(number) && number >= 1 && number <= count)
    return lineNow(table, number, 'column', desk);
  return refuse(
    `table ${table.shown} has no column “${String(value)}”. It has ${head.map((one) => one || '(empty)').join(', ')}`,
  );
}
/** The paragraph a cell begins with, and how many it has. */
function cellAt({ now, shown }: TableAt, row: number, column: number, { draft }: Desk) {
  const at = draft.paragraphs.flatMap(({ cell }, i) =>
    cell?.table === now && cell.row === row && cell.column === column ? [i + 1] : [],
  );
  return at.length
    ? at
    : refuse(`table ${shown} has no cell in row ${row}, column ${column}: cells are merged there`);
}
/** Whether any of a table may change. */
const isAllowed = ({ now }: TableAt, { draft }: Desk) =>
  draft.paragraphs.some(({ cell }, i) => cell?.table === now && draft.touches(i + 1));

export function cells(desk: Desk, one: Fields): Change[] {
  const { draft } = desk;
  const table = tableIn(one.table, desk);
  const wanted = Array.isArray(one.set) ? one.set.map(fieldsOf) : [one];
  const texts = wanted.map((cell) => {
    const row = rowIn(cell.row, table, desk);
    const [at] = cellAt(table, row, columnIn(cell.column, table, desk), desk);
    if (!draft.touches(at)) outside();
    const now =
      textIn(cell.text ?? cell.value ?? cell.with) ??
      (cell.format
        ? draft.paragraphs[at - 1].text
        : refuse('say in text what the cell is to read'));
    return { at, now: now.replace(/\s*\n\s*/g, ' ').trim() };
  });
  const { texts: changed, steps, bold } = wordsOf(desk, texts);
  const changes: Change[] = steps.length
    ? [
        {
          ...{ kind: 'words', what: 'cells', table: table.shown },
          ...{ ids: changed.map(({ id }) => id), texts: changed, steps },
        },
      ]
    : [];
  changes.push(...bold);
  // How they are to look is said with their words as well.
  const looks = wanted.flatMap(({ format, row, column }) =>
    format ? [{ ...fieldsOf(format), table: one.table ?? 1, row, column }] : [],
  );
  for (const look of looks) {
    try {
      changes.push(formatOf(desk, look));
    } catch (error) {
      if (!(error instanceof Refusal && error.kind === 'same')) throw error;
    }
  }
  return changes.length ? changes : same();
}

/** What cells of a row are to read: in order, or by the names of the columns. */
function cellsIn(value: unknown, head: string[]): string[] {
  if (Array.isArray(value)) return head.map((_, i) => textIn(value[i]) ?? '');
  const given = Object.entries(fieldsOf(value));
  const strange = given.find(([name]) => !head.some((one) => plain(one) === plain(name)));
  if (strange) refuse(`there is no column “${strange[0]}”. There are ${head.join(', ')}`);
  return head.map((one) => textIn(given.find(([name]) => plain(name) === plain(one))?.[1]) ?? '');
}
export function rows(desk: Desk, one: Fields): Change {
  const { draft } = desk;
  const table = tableIn(one.table, desk);
  if (!isAllowed(table, desk)) outside();
  const { now, shown } = table;
  const texts = draft.tableTexts(now);
  const steps: Step[] = [];
  let removed: string[][] = [];
  if (one.delete !== undefined) {
    const numbers = [one.delete].flat().flatMap((value) => {
      const [, from, to] = /(\d+)\s*[-–~]\s*(\d+)/.exec(String(value)) ?? [];
      const first = rowIn(from ?? value, table, desk);
      const last = to ? rowIn(to, table, desk) : first;
      return Array.from({ length: Math.max(0, last - first) + 1 }, (_, i) => first + i);
    });
    const unique = [...new Set(numbers)].sort((a, b) => b - a);
    if (unique.length >= texts.length)
      refuse(`these are all rows. Delete the table: {"op":"delete","table":${shown}}`);
    removed = [...unique].reverse().map((row) => texts[row - 1]);
    for (const at of unique)
      steps.push(...draft.make({ do: 'removeRows', table: now, at, count: 1 }));
  }
  const given = one.rows ?? one.values;
  const added =
    Array.isArray(given) && given.length
      ? (Array.isArray(given[0]) || typeof given[0] === 'object' ? given : [given]).map((row) =>
          cellsIn(row, texts[0]),
        )
      : [];
  if (added.length) {
    const side = one.before === undefined ? 'after' : 'before';
    const at = rowIn(one.before ?? one.after ?? 'last', table, desk);
    steps.push(...draft.make({ do: 'addRows', table: now, at, side, rows: added }));
  }
  if (!steps.length) refuse('say which rows are new in rows, or which go in delete');
  const ids = draft.paragraphs.flatMap(({ cell }, i) =>
    cell?.table === now ? [draft.ids[i]] : [],
  );
  return { kind: 'rows', table: shown, added, removed, ids, steps };
}

export function columns(desk: Desk, one: Fields): Change {
  const { draft } = desk;
  const table = tableIn(one.table, desk);
  if (!isAllowed(table, desk)) outside();
  const { now, shown } = table;
  const texts = draft.tableTexts(now);
  const tableIds = () =>
    draft.paragraphs.flatMap(({ cell }, i) => (cell?.table === now ? [draft.ids[i]] : []));
  if (one.delete !== undefined) {
    const at = columnIn(one.delete, table, desk);
    if (texts[0].length === 1)
      refuse(`it is the only column. Delete the table: {"op":"delete","table":${shown}}`);
    const cellsThere = texts.map((row) => row[at - 1] ?? '');
    const steps = draft.make({ do: 'removeColumn', table: now, at });
    return {
      kind: 'columns',
      table: shown,
      removed: cellsThere[0],
      cells: cellsThere,
      ids: tableIds(),
      steps,
    };
  }
  const name = textIn(one.name) ?? refuse('say in name what the new column is called');
  if (texts[0].some((own) => plain(own) === plain(name)) && !Array.isArray(one.values))
    refuse(
      `table ${shown} has a column “${name}” already. To change its cells use cells, and for their look format with "table" and "column"`,
    );
  const values = Array.isArray(one.values) ? one.values.map((value) => textIn(value) ?? '') : [];
  const side = one.before === undefined ? 'after' : 'before';
  const at =
    one.before === undefined && one.after === undefined
      ? texts[0].length
      : columnIn(one.before ?? one.after, table, desk);
  const own = [name, ...texts.slice(1).map((_, i) => values[i] ?? '')];
  const steps = draft.make({ do: 'addColumn', table: now, at, side, cells: own });
  return { kind: 'columns', table: shown, added: name, cells: own, ids: tableIds(), steps };
}
