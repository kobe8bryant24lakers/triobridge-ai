// Steps name cells by the places they had when the workbook was read. Once some have come or gone,
// the steps after that have to follow.
import { addressOf, adjusted, areaNow, columnsOf, parseArea, rowsOf, type Shift } from './refs';
import type { Entry, Step } from './types';

/** What a step does to the places of other cells. */
export function shiftOf(step: Step): Shift | undefined {
  if (step.do !== 'insert' && step.do !== 'delete') return undefined;
  return {
    area: parseArea(step.range, step.sheet)!,
    added: step.do === 'insert',
    along: step.move === 'down' || step.move === 'up' ? 'rows' : 'columns',
  };
}

/** Rows or columns that stand together now: where they begin, and which ones of `all` they are. */
function together(all: (number | undefined)[]): { at: number; own: number[] }[] {
  const found: { at: number; own: number[] }[] = [];
  all.forEach((at, i) => {
    if (at === undefined) return;
    const last = found[found.length - 1];
    if (last && last.at + last.own.length === at) last.own.push(i);
    else found.push({ at, own: [i] });
  });
  return found;
}

/** A step as it has to be carried out after `shifts`: in parts, or not at all, if need be. */
export function followed(step: Step, shifts: Shift[]): Step[] {
  if (!shifts.length) return [step];
  const address = (text: string) => {
    const area = parseArea(text, '')!;
    const now = areaNow(area, shifts);
    return now && addressOf(now);
  };
  if (step.do === 'addChart') {
    const { chart } = step;
    const series = chart.series.flatMap((one) => {
      const values = address(one.values);
      const nameAt = one.nameAt && address(one.nameAt);
      return values ? [{ ...one, values, ...(nameAt && { nameAt }) }] : [];
    });
    if (!series.length) return [];
    const labels = chart.labels && address(chart.labels);
    return [{ ...step, chart: { ...chart, series, ...(labels && { labels }) } }];
  }
  if (!('sheet' in step) || !('range' in step) || step.range === null) return [step];
  const { sheet } = step;
  const area = parseArea(step.range, sheet)!;
  const now = areaNow(area, shifts);
  if (step.do === 'write') {
    const rows = together(
      step.cells.map(
        (_, i) => areaNow({ ...area, top: area.top + i, bottom: area.top + i }, shifts)?.top,
      ),
    );
    const columns = together(
      Array.from(
        { length: columnsOf(area) },
        (_, i) => areaNow({ ...area, left: area.left + i, right: area.left + i }, shifts)?.left,
      ),
    );
    return rows.flatMap(({ at: top, own }) =>
      columns.map(({ at: left, own: some }): Step => ({
        ...step,
        range: addressOf(
          { sheet, top, left, bottom: top + own.length - 1, right: left + some.length - 1 },
          false,
        ),
        cells: own.map((r) =>
          some.map((c): Entry => {
            const entry = step.cells[r][c];
            return typeof entry === 'string' && entry.startsWith('=')
              ? adjusted(entry, sheet, ...shifts)
              : entry;
          }),
        ),
      })),
    );
  }
  if (!now) return [];
  const range = addressOf(now, false);
  if (step.do === 'sort') {
    const by = step.by.flatMap(({ column, down }) => {
      const own = areaNow({ ...area, left: area.left + column, right: area.left + column }, shifts);
      return own ? [{ column: own.left - now.left, down }] : [];
    });
    return by.length && rowsOf(now) > 1 ? [{ ...step, range, by }] : [];
  }
  if (step.do === 'addRule' && step.rule.when.is === 'formula') {
    const formula = adjusted(step.rule.when.formula, sheet, ...shifts);
    return [{ ...step, range, rule: { ...step.rule, when: { is: 'formula', formula } } }];
  }
  if (step.do === 'likewise') {
    const from = areaNow(parseArea(step.from, sheet)!, shifts);
    return from ? [{ ...step, range, from: addressOf(from, false) }] : [];
  }
  return [{ ...step, range } as Step];
}
