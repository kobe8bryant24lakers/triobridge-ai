// Paragraphs that are written anew where some of them are the cells of a table.
import { hanShare } from '../../document/tidy';
import { outside, refuse, same, type Change, type Desk } from './desk';
import { placeOf } from './map';
import { neat, withoutMarks, wordsOf } from './ops-words';

/** What stands below the heading of a table in Markdown. */
const RULE = /^\s*\|?\s*:?-{2,}:?\s*(?:\|\s*:?-{2,}:?\s*)*\|?\s*$/;
/** The cells of a line for a row, which has tabs or | between them. */
function cellsIn(line: string): string[] | undefined {
  const own = line.trim().replace(/^(?:row|第)?\s*\d*\s*行?\s*[:：]\s*(?=.*[|\t])/i, '');
  const between = own.includes('\t') ? '\t' : own.includes('|') ? '|' : undefined;
  if (!between) return undefined;
  const cells = between === '|' ? own.replace(/^\|/, '').replace(/\|$/, '') : own;
  return cells.split(between).map((cell) => cell.trim());
}
const FIGURES = /^[\s\d.,:%‰+\-–—()/€$£¥￥]*\d[\s\d.,:%‰+\-–—()/€$£¥￥]*$/;
/** What stands for a figure that nobody knows. */
const OPEN =
  /\b(?:not|none|unknown|open|confirm\w*|pending|tb[acd]|n\/a|missing)\b|[待未无暂]|^\W*\[/i;
/** Whether a figure would become the words of another paragraph. */
function isStrange(was: string, now: string): boolean {
  if (!FIGURES.test(was) || OPEN.test(now)) return false;
  const figures = was.match(/\d[\d.,]*/g) ?? [];
  if (figures.some((one) => now.includes(one))) return false;
  return hanShare(now) > 0.3 ? now.length > 4 : (now.match(/\p{L}{2,}/gu)?.length ?? 0) > 1;
}

/** A line for each paragraph outside of tables, and in them one for each row or for each cell. */
export function rewriteTables(desk: Desk, named: number[], text: string): Change[] {
  const { draft } = desk;
  const { paragraphs } = draft;
  const lines = text.split(/\n+/).filter((line) => line.trim() && !RULE.test(line));
  const cellAt = (at: number) => paragraphs[at - 1].cell;
  const rowOf = (at: number) => {
    const { table, row } = cellAt(at)!;
    return paragraphs.flatMap(({ cell }, i) =>
      cell?.table === table && cell.row === row ? [i + 1] : [],
    );
  };
  const placed = (at: number[]) =>
    placeOf({ from: numberOf(at[0]), to: numberOf(at[at.length - 1]) });
  const numberOf = (at: number) => Number(/\d+/.exec(draft.shown(at))?.[0] ?? at);
  /** The table as it was shown. */
  const tableOf = (at: number): number => {
    const own = Number(/^p(\d+)$/.exec(draft.ids[at - 1])?.[1] ?? 0);
    return draft.read.info.paragraphs[own - 1]?.cell?.table ?? cellAt(at)!.table;
  };

  let places = named.filter((at) => cellAt(at) || paragraphs[at - 1].text.trim());
  const [first] = places;
  const own = cellAt(first);
  if (places.length === 1 && own) {
    const row = rowOf(first);
    const cells = cellsIn(lines[0]);
    if (cells && (cells.length !== row.length || row[0] !== first))
      refuse(
        `${draft.shown(first)} is a cell of table ${tableOf(first)}, in row ${own.row} (${placed(row)}). A line for a row has its ${row.length} cells, with | between them`,
      );
    // The first cell stands for all from there on.
    if (cells)
      places = paragraphs.flatMap(({ cell }, i) => {
        const isMeant = cell?.table === own.table && cell.row >= own.row;
        return isMeant && cell.row < own.row + lines.length ? [i + 1] : [];
      });
  }
  if (!places.every((at) => draft.allows(at))) outside();

  /** Paragraphs, and rows of tables. */
  const units: number[][] = [];
  for (const at of places) {
    const last = units[units.length - 1];
    const [one, other] = [cellAt(at), last && cellAt(last[0])];
    if (one && other && one.table === other.table && one.row === other.row) last.push(at);
    else units.push([at]);
  }
  /** A cell can have several paragraphs: its text is that of the first. */
  const firsts = (unit: number[]) =>
    unit.filter((at, i) => i === 0 || cellAt(at)?.column !== cellAt(unit[i - 1])?.column);
  const byRow = units.map((unit, i) => (cellAt(unit[0]) ? cellsIn(lines[i] ?? '') : undefined));
  const isByRow =
    lines.length === units.length &&
    units.every((unit, i) => {
      const count = firsts(unit).length;
      return !cellAt(unit[0]) || (byRow[i]?.length ?? 1) === count;
    });
  if (!isByRow && lines.length !== places.length) {
    const at = places.find((one) => cellAt(one))!;
    const table = paragraphs.flatMap(({ cell }, i) =>
      cell?.table === cellAt(at)!.table ? [i + 1] : [],
    );
    refuse(
      `table ${tableOf(at)} is ${placed(table)}. Give a line for each paragraph and one for each row, its cells with | between them`,
    );
  }
  const texts = isByRow
    ? units.flatMap((unit, i) =>
        firsts(unit).map((at, column) => ({ at, now: byRow[i]?.[column] ?? lines[i] })),
      )
    : places.map((at, i) => ({ at, now: lines[i] }));
  for (const { at, now } of texts) {
    const { text: was, cell } = paragraphs[at - 1];
    if (cell && isStrange(was, now))
      refuse(
        `${draft.shown(at)} is a cell of table ${tableOf(at)} with “${was}” in it, in row ${cell.row} (${placed(rowOf(at))}). Look up the number of the paragraph that is meant`,
      );
  }

  const changes: Change[] = [];
  const write = (some: typeof texts, table?: number) => {
    const {
      texts: changed,
      steps,
      bold,
    } = wordsOf(
      desk,
      some.map(({ at, now }) => ({
        at,
        now: neat([{ text: (table ? now : withoutMarks(now, desk, at)).trim() }], desk)
          .map((part) => part.text)
          .join(''),
      })),
    );
    if (steps.length)
      changes.push({
        ...{ kind: 'words', what: table ? 'cells' : 'rewrite', ...(table && { table }) },
        ...{ ids: changed.map(({ id }) => id), texts: changed, steps },
      });
    changes.push(...bold);
  };
  write(texts.filter(({ at }) => !cellAt(at)));
  for (const table of new Set(texts.flatMap(({ at }) => (cellAt(at) ? [tableOf(at)] : []))))
    write(
      texts.filter(({ at }) => cellAt(at) && tableOf(at) === table),
      table,
    );
  return changes.length ? changes : same();
}
