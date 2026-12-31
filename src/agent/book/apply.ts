import { kept } from '../../workbook/numbers';
import {
  addressOf,
  adjusted,
  areaNow,
  contains,
  MOST_COLUMNS,
  MOST_ROWS,
  overlaps,
  parseArea,
  referencesIn,
  shifted,
  sizeOf,
  type Area,
  type Shift,
} from '../../workbook/refs';
import { shiftOf } from '../../workbook/steps';
import {
  isError,
  type Cell,
  type CellsRead,
  type Entry,
  type Look,
  type LookKey,
  type Reply,
  type Step,
  type WorkbookAccess,
} from '../../workbook/types';
import { stepOn, type BookChange } from './changes';
import { Draft } from './draft';
import type { BookRead } from './read';

// Carries changes out, and takes them back. Excel's own Undo can't be used from outside, and a
// program that changes a workbook may even clear it, so what was there before is kept here.

/** What is in some cells: formulas as such, and the number formats. */
interface Contents {
  at: Area;
  entries: Cell[][];
  formats: { range: string; code: string }[];
}
type LookBlock = { range: string; look: Look };
/** One thing that was done, as it is taken back. All places are those right after it. */
export type Back =
  /**
   * Cells get back what was in them, where what was written is still there. Of a write that was
   * refused halfway nobody knows what is there now.
   */
  | { kind: 'cells'; before: Contents; after?: Contents }
  | { kind: 'steps'; steps: Step[] }
  /** Lines that were put in go again, unless something else is in them by now. */
  | { kind: 'added'; step: Deletion; after: Contents }
  /** So does a sheet. */
  | { kind: 'sheet'; after: Contents }
  /** Lines that were deleted come back, and formulas that lost them get back what they were. */
  | {
      kind: 'deleted';
      lines: { step: Extract<Step, { do: 'insert' }>; before?: Contents; looks?: LookBlock[] }[];
      hurt: { before: Contents; after?: Contents }[];
    }
  | { kind: 'sorted'; before: Contents; after: Contents; looks: LookBlock[] };

/** Changes that were made in one go. */
export interface Applied {
  /** Those that were made, in their order. */
  done: BookChange[];
  /** The one that Excel refused, and why. A part of it may be there that couldn’t be taken back. */
  refused?: { change: BookChange; why: string; halfway?: true };
  /** Those that it didn’t come to any more. */
  left: BookChange[];
  /** The person stopped it. */
  stopped?: boolean;
  /** What has come and gone. */
  shifts: Shift[];
  /** What takes it back, the last first. */
  undo: Back[];
  /** Something of it can’t be taken back. */
  final?: boolean;
}

const ALL_LOOKS: LookKey[] = [
  ...(['number', 'bold', 'italic', 'underline', 'color', 'fill', 'size', 'font'] as const),
  ...(['align', 'wrap', 'lines'] as const),
];
/** What a table style changes. */
const OF_TABLES: LookKey[] = ['bold', 'color', 'fill', 'lines'];
const cells = (at: Area): Step => ({ do: 'cells', ...stepOn(at) });
function contentsOf(at: Area, reply: Reply): Contents {
  const { values, formulas, formats } = reply as CellsRead;
  const entries = values.map((row) => row.map((value) => (value === '' ? null : value)));
  for (const [row, column, formula] of formulas) entries[row][column] = formula;
  return { at, entries, formats };
}
const isFormula = (entry: Cell): entry is string =>
  typeof entry === 'string' && entry.startsWith('=');
/** What is in a cell as it is written back: a text stays one, whatever it looks like. */
const back = (value: Cell, code: string, wasFormula: boolean): Entry => {
  if (value === null) return '';
  if (typeof value !== 'string' || isError(value) || wasFormula || code === '@') return value;
  return kept(value);
};
/** The number format of each cell of some contents. */
function codesOf({ at, formats }: Contents): (row: number, column: number) => string {
  const own = formats.map(({ range, code }) => ({ area: parseArea(range, at.sheet)!, code }));
  return (row, column) =>
    own.find(
      ({ area }) =>
        row >= area.top && row <= area.bottom && column >= area.left && column <= area.right,
    )?.code ?? 'General';
}
/** Writes cells as they were, whatever is in them now. */
function wholly(contents: Contents): Step {
  const codeOf = codesOf(contents);
  const { at, entries } = contents;
  return {
    ...{ do: 'write', ...stepOn(at) },
    cells: entries.map((row, r) =>
      row.map((entry, c) => back(entry, codeOf(at.top + r, at.left + c), isFormula(entry))),
    ),
  };
}
const formatsBack = ({ at, formats }: Contents): Step[] =>
  formats.map(({ range, code }) => ({
    ...{ do: 'style', sheet: at.sheet, range, look: { number: code } },
  }));
/** The looks of cells that were read, for the whole range: each cell has these lines. */
const looksBack = (sheet: string, looks: LookBlock[]): Step[] =>
  looks.map(({ range, look }) => {
    const { lines } = look;
    if (!lines) return { do: 'style', sheet, range, look };
    const { top = 'none', bottom = 'none', left = 'none', right = 'none' } = lines;
    const between = (one: string, other: string) => (one === 'none' ? other : one);
    const all = { rows: between(bottom, top), columns: between(right, left), ...lines };
    return {
      do: 'style',
      sheet,
      range,
      look: { ...look, lines: { top, bottom, left, right, ...all } },
    };
  });
/** Lines that come or go, as far as there is something in them. */
function filledPart({ grids }: BookRead, area: Area): Area | undefined {
  const all = grids.get(area.sheet)?.area;
  if (!all) return undefined;
  const wide = area.left === 1 && area.right === MOST_COLUMNS;
  const long = area.top === 1 && area.bottom === MOST_ROWS;
  const own = {
    ...area,
    ...(wide && { left: all.left, right: all.right }),
    ...(long && { top: all.top, bottom: all.bottom }),
  };
  return overlaps(own, all) ? own : undefined;
}

/** A step or several, with what is read around them. */
interface Part {
  steps: Step[];
  /** What takes it back, by what the steps answered. */
  back?: (replies: Reply[]) => Back | undefined;
  /** What takes it back when the change goes no further than this. */
  atOnce?: Step[];
  /** It can be done in part, and taken back once anything has been answered. */
  partly?: boolean;
  final?: boolean;
}
const undoneBy = (steps: Step[]): Back => ({ kind: 'steps', steps });

/** What a change does, and how it is taken back. The draft goes along. */
function partsOf(change: BookChange, draft: Draft): Part[] {
  const parts: Part[] = [];
  const { steps } = change;
  /** What this change puts in: all that is written there goes with it. */
  let own: Area | undefined;
  let put: Extract<Step, { do: 'insert' | 'addSheet' }> | undefined;
  for (let i = 0; i < steps.length; i++) {
    const step = steps[i];
    const { read } = draft;
    const area = 'range' in step && step.range ? parseArea(step.range, step.sheet) : undefined;
    const isOwn = Boolean(own && area && contains(own, area));
    /** The step alone, with what takes it back unless that is gone with the lines or the sheet. */
    const alone = (back: (reply: Reply) => Step | undefined): Part => ({
      steps: [step],
      back: ([reply]) => {
        const other = isOwn ? undefined : back(reply);
        return other && undoneBy([other]);
      },
    });
    switch (step.do) {
      case 'cells':
      case 'looks':
      case 'select':
        continue;
      case 'write':
        parts.push(
          isOwn
            ? { steps: [step] }
            : {
                steps: [cells(area!), step, cells(area!)],
                partly: true,
                back: ([before, , after]) => ({
                  ...{ kind: 'cells', before: contentsOf(area!, before) },
                  ...(after && { after: contentsOf(area!, after) }),
                }),
              },
        );
        break;
      case 'style':
      case 'likewise': {
        const keys = step.do === 'style' ? (Object.keys(step.look) as LookKey[]) : ALL_LOOKS;
        parts.push(
          isOwn
            ? { steps: [step] }
            : {
                steps: [{ do: 'looks', ...stepOn(area!), keys }, step],
                partly: true,
                back: ([{ blocks = [] }]) => undoneBy(looksBack(area!.sheet, blocks)),
              },
        );
        break;
      }
      case 'width': {
        // Rows that go again don't take the widths of their columns with them.
        const goes = isOwn && own!.top === 1 && own!.bottom === MOST_ROWS;
        parts.push({
          steps: [step],
          back: ([{ widths }]) =>
            widths && !goes ? undoneBy([{ ...step, to: widths }]) : undefined,
        });
        break;
      }
      case 'insert': {
        [own, put] = [area!, step];
        const move = step.move === 'down' ? 'up' : 'left';
        parts.push({ steps: [step], atOnce: [{ ...step, do: 'delete', move }] });
        break;
      }
      case 'addSheet':
        own = { sheet: step.name, top: 1, left: 1, bottom: MOST_ROWS, right: MOST_COLUMNS };
        put = step;
        parts.push({ steps: [step], atOnce: [{ do: 'removeSheet', name: step.name }] });
        break;
      case 'delete': {
        // Those that follow each other go together.
        let last = i;
        while (steps[last + 1]?.do === 'delete') last++;
        const all = steps.slice(i, last + 1) as Deletion[];
        parts.push(deletion(all, read));
        draft.make(all);
        i = last;
        continue;
      }
      case 'sort': {
        const looks: Step = { do: 'looks', ...stepOn(area!), keys: ALL_LOOKS };
        parts.push({
          steps: [cells(area!), looks, step, cells(area!)],
          partly: true,
          back: ([reply, own, , after]) => {
            const before = contentsOf(area!, reply);
            if (after)
              return {
                ...{ kind: 'sorted', before, looks: own.blocks ?? [] },
                after: contentsOf(area!, after),
              };
            // By some of its columns, the rows may have another order already.
            return own && undoneBy([...looksBack(step.sheet, own.blocks ?? []), wholly(before)]);
          },
        });
        break;
      }
      case 'renameSheet':
        parts.push(alone(() => ({ do: 'renameSheet', name: step.to, to: step.name })));
        break;
      case 'addTable': {
        // A table names the columns that have no name, and its colors stay when it goes.
        const header = { ...area!, bottom: area!.top };
        const { sheet } = step;
        const looks: Step = { do: 'looks', ...stepOn(area!), keys: OF_TABLES };
        parts.push(
          isOwn
            ? { steps: [step] }
            : {
                steps: [cells(header), looks, step, cells(header)],
                back: ([before, { blocks = [] }, { name = '' }, after]) =>
                  undoneBy([
                    { do: 'removeTable', sheet, name },
                    ...writeBack(contentsOf(header, before), contentsOf(header, after)).steps,
                    ...looksBack(sheet, blocks),
                  ]),
              },
        );
        break;
      }
      case 'resizeTable': {
        const range = read.info.sheets
          .find(({ name }) => name === step.sheet)
          ?.tables.find(({ name }) => name === step.name)?.range;
        parts.push({
          steps: [step],
          back: () => (range ? undoneBy([{ ...step, range }]) : undefined),
        });
        break;
      }
      case 'totals':
        parts.push(alone(() => ({ ...step, on: !step.on })));
        break;
      case 'addChart':
        parts.push(
          alone(({ name }) => (name ? { do: 'removeChart', sheet: step.sheet, name } : undefined)),
        );
        break;
      case 'changeChart':
        // One whose kind can’t be made here can’t be had back either.
        parts.push(
          alone(({ chart }) =>
            chart && (chart.type || !step.type) ? { ...step, ...chart } : undefined,
          ),
        );
        break;
      case 'addRule': {
        const { sheet, range } = step;
        parts.push(
          alone(({ name }) => (name ? { do: 'removeRule', sheet, range, id: name } : undefined)),
        );
        break;
      }
      case 'options':
        parts.push(alone(({ list = null }) => ({ ...step, list })));
        break;
      case 'freeze':
        parts.push(alone(({ frozen }) => ({ ...step, ...(frozen ?? { rows: 0, columns: 0 }) })));
        break;
      case 'filter':
        parts.push(alone(({ range = null }) => ({ ...step, range })));
        break;
      case 'removeSheet':
      case 'removeTable':
      case 'removeChart':
      case 'removeRule':
        parts.push({ steps: [step], final: true });
        break;
    }
    draft.make([step]);
  }
  if (!own || !put) return parts;
  // Whether what was put in can go again shows by what is in it now.
  const at = filledPart(draft.read, own) ?? { ...own, bottom: own.top, right: own.left };
  const lines = put.do === 'insert' ? put : undefined;
  parts.push({
    steps: [cells(at)],
    back: ([reply]) => {
      const after = contentsOf(at, reply);
      if (!lines) return { kind: 'sheet', after };
      const move = lines.move === 'down' ? 'up' : 'left';
      return { kind: 'added', step: { ...lines, do: 'delete', move }, after };
    },
  });
  return parts;
}

type Deletion = Extract<Step, { do: 'delete' }>;
/** Lines that go, with what was in them, and the formulas elsewhere that need them. */
function deletion(steps: Deletion[], read: BookRead): Part {
  const areas = steps.map(({ sheet, range }) => parseArea(range, sheet)!);
  const filled = areas.map((area) => filledPart(read, area));
  const shifts = steps.map((step) => shiftOf(step)!);
  const reads = filled.flatMap((part): Step[] =>
    part ? [cells(part), { do: 'looks', ...stepOn(part), keys: ALL_LOOKS }] : [],
  );
  const hurt = hurtBy(areas, read).flatMap((before) => {
    const at = areaNow(before.at, shifts);
    return at ? [{ before, at }] : [];
  });
  return {
    steps: [...reads, ...steps, ...hurt.map(({ at }) => cells(at))],
    partly: true,
    back: (replies) => {
      if (replies.length <= reads.length) return undefined;
      const now = replies.slice(reads.length + steps.length);
      const made = steps.slice(0, Math.max(0, replies.length - reads.length));
      let next = 0;
      const lines = filled.map((part) =>
        part
          ? { before: contentsOf(part, replies[next++]), looks: replies[next++].blocks ?? [] }
          : undefined,
      );
      return {
        kind: 'deleted',
        // The other way round: the first one that comes back is the last one that went.
        lines: made
          .map(({ move, ...step }, i) => ({
            step: {
              ...step,
              ...{
                do: 'insert' as const,
                move: move === 'up' ? ('down' as const) : ('right' as const),
              },
            },
            ...lines[i],
          }))
          .reverse(),
        hurt: hurt.map(({ before, at }, i) => ({
          before,
          ...(now[i] && { after: contentsOf(at, now[i]) }),
        })),
      };
    },
  };
}
/** Formulas that need cells which will be gone, in runs of cells below each other. */
function hurtBy(areas: Area[], read: BookRead): Contents[] {
  const runs: Contents[] = [];
  for (const [sheet, grid] of read.grids) {
    if (!grid.formulas) continue;
    const { top, left, bottom, right } = grid.area;
    for (let column = left; column <= right; column++) {
      let run: Contents | undefined;
      for (let row = top; row <= bottom; row++) {
        const formula = grid.formula(row, column);
        const cell = { sheet, top: row, bottom: row, left: column, right: column };
        const loses =
          formula &&
          referencesIn(formula, sheet).some((need) => areas.some((area) => overlaps(area, need))) &&
          !areas.some((area) => contains(area, cell));
        if (!loses) run = undefined;
        else if (run) {
          run.at = { ...run.at, bottom: row };
          run.entries.push([formula]);
        } else {
          run = { at: cell, entries: [[formula]], formats: [] };
          runs.push(run);
        }
      }
    }
  }
  return runs;
}

/** So many cells are read and written in one go. */
const MOST_AT_ONCE = 30_000;
const weight = (steps: Step[]) =>
  steps.reduce((sum, step) => {
    if (step.do !== 'cells' && step.do !== 'write' && step.do !== 'looks') return sum + 200;
    return sum + sizeOf(parseArea(step.range, step.sheet)!);
  }, 0);

export interface ApplyOptions {
  signal?: AbortSignal;
  /** Says how many of the changes are made. */
  progress?: (done: number, all: number) => void;
}
/**
 * Makes changes one after the other. When Excel refuses one, what was done of it is taken back,
 * and it stops there: those after it may need another place by then.
 */
export async function applyChanges(
  access: WorkbookAccess,
  changes: BookChange[],
  read: BookRead,
  { signal, progress }: ApplyOptions = {},
): Promise<Applied> {
  const applied: Applied = { done: [], left: [], shifts: [], undo: [] };
  const { id } = read.info;
  const draft = new Draft(read);
  const plans = changes.map((change) => ({ change, parts: partsOf(change, draft) }));
  const stepsOf = ({ parts }: (typeof plans)[number]) => parts.flatMap(({ steps }) => steps);
  for (let next = 0; next < plans.length;) {
    if (signal?.aborted) return { ...applied, left: changes.slice(next), stopped: true };
    progress?.(next, plans.length);
    // As many as go well at once.
    const some = [plans[next]];
    for (const one of plans.slice(next + 1)) {
      if (weight([...some, one].flatMap(stepsOf)) > MOST_AT_ONCE) break;
      some.push(one);
    }
    // Excel may be gone, or show another workbook, once some of it is done.
    const { replies, failed } = await access
      .run(some.flatMap(stepsOf), id)
      .catch((error: Error) => ({ replies: [], failed: error.message }));
    let from = 0;
    for (const { change, parts } of some) {
      const undo: Back[] = [];
      const shifts: Shift[] = [];
      const upTo = replies.length;
      const whole = from + stepsOf({ change, parts }).length <= upTo;
      for (const { steps, back, atOnce, partly } of parts) {
        const answers = replies.slice(from, (from += steps.length));
        const full = answers.length === steps.length;
        shifts.push(...steps.slice(0, answers.length).flatMap((step) => shiftOf(step) ?? []));
        const own =
          !whole && atOnce && full
            ? undoneBy(atOnce)
            : full || (partly && answers.length)
              ? back?.(answers)
              : undefined;
        // Lines and sheets go last: all else has its place by them.
        if (own?.kind === 'added' || own?.kind === 'sheet') undo.push(own);
        else if (own) undo.unshift(own);
      }
      if (!whole) {
        const refused = { change, why: failed ?? '' };
        const left = changes.slice(changes.indexOf(change) + 1);
        await takeBack(access, id, undo).catch(() => undefined);
        if (!undo.length) return { ...applied, refused, left };
        return {
          ...{ ...applied, refused: { ...refused, halfway: true }, left },
          ...{ undo: [...undo, ...applied.undo], shifts: [...applied.shifts, ...shifts] },
        };
      }
      applied.done.push(change);
      applied.shifts.push(...shifts);
      applied.undo.unshift(...undo);
      if (parts.some(({ final }) => final)) applied.final = true;
    }
    next += some.length;
  }
  progress?.(plans.length, plans.length);
  return applied;
}

/** What writes `before` back where `after` still is, and how many cells were changed since. */
function writeBack(
  before: Contents,
  after: Contents,
  now: Contents = after,
): { steps: Step[]; left: number } {
  const codeOf = codesOf(before);
  const { top, left: first } = now.at;
  let left = 0;
  let any = false;
  const entries = before.entries.map((row, r) =>
    row.map((was, c): Entry => {
      const [made, is] = [after.entries[r][c], now.entries[r][c]];
      if (was === made || is === was) return null;
      if (is !== made) {
        left++;
        return null;
      }
      any = true;
      return back(was, codeOf(before.at.top + r, before.at.left + c), isFormula(was));
    }),
  );
  const formats = JSON.stringify(before.formats) !== JSON.stringify(after.formats);
  // The cells may have another place than when they were read.
  const [down, right] = [top - before.at.top, first - before.at.left];
  const there = (range: string) => {
    const area = parseArea(range, now.at.sheet)!;
    return addressOf(
      {
        ...area,
        top: area.top + down,
        bottom: area.bottom + down,
        left: area.left + right,
        right: area.right + right,
      },
      false,
    );
  };
  return {
    left,
    steps: [
      ...(formats && before.formats.length
        ? formatsBack({
            ...before,
            formats: before.formats.map(({ range, code }) => ({ range: there(range), code })),
          })
        : []),
      ...(any ? [{ do: 'write' as const, ...stepOn(now.at), cells: entries }] : []),
    ],
  };
}

export interface TakenBack {
  /** Cells that were changed since, and stay as they are. */
  left: number;
  /** Lines and sheets that stay, since there is something else in them. */
  stays: string[];
}
/**
 * Takes back what was done, the last first. What is taken back is dropped from the list, so that a
 * second try goes on where the first one failed.
 */
export async function takeBack(
  access: Pick<WorkbookAccess, 'overview' | 'run'>,
  book: string,
  undo: Back[],
): Promise<TakenBack> {
  const result: TakenBack = { left: 0, stays: [] };
  const run = async (steps: Step[]) => {
    if (!steps.length) return [];
    const { replies, failed } = await access.run(steps, book);
    if (failed) throw new Error(failed);
    return replies;
  };
  const now = async (areas: Area[]) =>
    (await run(areas.map(cells))).map((reply, i) => contentsOf(areas[i], reply));
  const unchanged = (one: Contents, other: Contents) =>
    JSON.stringify(one.entries) === JSON.stringify(other.entries);
  while (undo.length) {
    const [one] = undo;
    let count = 1;
    if (one.kind === 'steps') {
      const other = undo.findIndex(({ kind }) => kind !== 'steps');
      const all = undo
        .slice(0, other < 0 ? undo.length : other)
        .map((next) => ('steps' in next ? next.steps : []));
      const steps = all.flat();
      const { replies, failed } = steps.length
        ? await access.run(steps, book)
        : { replies: [], failed: undefined };
      // Those before one that is refused are done.
      let done = replies.length;
      count = 0;
      while (count < all.length && (!failed || all[count].length <= done))
        done -= all[count++].length;
      if (failed) {
        undo.splice(0, count);
        throw new Error(failed);
      }
    } else if (one.kind === 'cells') {
      // Several that don’t touch each other are looked at together.
      const some = [one];
      for (const next of undo.slice(1)) {
        if (next.kind !== 'cells' || some.some((own) => overlaps(cellsOf(own), cellsOf(next))))
          break;
        some.push(next);
      }
      count = some.length;
      const found = await now(some.map(cellsOf));
      const all = some.map(({ before, after }, i) =>
        writeBack(before, after ?? found[i], found[i]),
      );
      await run(all.flatMap(({ steps }) => steps));
      result.left += all.reduce((sum, { left }) => sum + left, 0);
    } else if (one.kind === 'added') {
      const [found] = await now([one.after.at]);
      if (unchanged(found, one.after)) await run([one.step]);
      else {
        result.stays.push(addressOf(one.after.at));
        // All that comes next has its place as if these lines had gone.
        const stay = { ...shiftOf(one.step)!, added: true };
        undo.splice(1, undo.length, ...undo.slice(1).flatMap((next) => moved(next, stay)));
      }
    } else if (one.kind === 'sheet') {
      const { sheet } = one.after.at;
      const own = (await access.overview()).sheets.find(({ name }) => name === sheet);
      const used = own?.used ? parseArea(own.used, sheet)! : undefined;
      const [found] = own ? await now([one.after.at]) : [];
      // Its own charts are gone by now. Any other is somebody’s work.
      const same =
        found &&
        !own!.charts.length &&
        (!used || contains(one.after.at, used)) &&
        unchanged(found, one.after);
      if (same) await run([{ do: 'removeSheet', name: sheet }]);
      else if (own) result.stays.push(sheet);
    } else if (one.kind === 'deleted') {
      const hurt = one.hurt.filter(({ after }) => after);
      const found = await now(hurt.map(({ after }) => after!.at));
      await run([
        ...one.lines.flatMap(({ step, before, looks = [] }) => [
          step,
          ...looksBack(step.sheet, looks),
          ...(before ? writeBack(before, nothingIn(before)).steps : []),
        ]),
        // Formulas elsewhere are where they were again.
        ...one.hurt.flatMap(({ before, after }) => {
          const is = after && found[hurt.findIndex((other) => other.after === after)];
          const { steps, left } = writeBack(
            before,
            after ?? nothingIn(before),
            is && { ...is, at: before.at },
          );
          result.left += left;
          return steps;
        }),
      ]);
    } else {
      const [found] = await now([one.after.at]);
      const { steps, left } = unsorted(one, found);
      await run(steps);
      result.left += left;
    }
    undo.splice(0, count);
  }
  return result;
}
/** The same cells with nothing in them. */
const nothingIn = (contents: Contents): Contents => ({
  ...{ at: contents.at, formats: contents.formats },
  entries: contents.entries.map((row) => row.map(() => null)),
});

/** What is still to be taken back, once lines have come or gone that it knows nothing of. */
export function followed(undo: Back[], shifts: Shift[]): { undo: Back[]; left: number } {
  let all = undo;
  let left = 0;
  for (const shift of shifts) {
    if (shift.added) {
      all = all.flatMap((one) => moved(one, shift));
      continue;
    }
    // What stood in lines that are gone can’t be had back. The rest is as many lines further up.
    const kept = all.filter((one) => !placesOf(one).some((place) => overlaps(place, shift.area)));
    left += all.length - kept.length;
    all = kept.flatMap((one) => moved(one, shift));
  }
  return { undo: all, left };
}
/** Where cells are that get back what was in them. */
const cellsOf = ({ before, after = before }: Extract<Back, { kind: 'cells' }>): Area => after.at;
/** The cells that something is about that is to be taken back. */
const placesOf = (one: Back): Area[] => {
  switch (one.kind) {
    case 'cells':
      return [cellsOf(one)];
    case 'sorted':
    case 'added':
      return [one.after.at];
    case 'sheet':
      return [];
    case 'steps':
      return one.steps.flatMap((step) =>
        'range' in step && step.range ? (parseArea(step.range, step.sheet) ?? []) : [],
      );
    case 'deleted':
      return one.hurt.flatMap(({ after }) => after?.at ?? []);
  }
};

/** What is still to be taken back once lines have to stay that were to go. */
function moved(one: Back, stay: Shift): Back[] {
  const areaOf = (area: Area) => areaNow(area, [stay])!;
  const stepOf = <T extends Step>(step: T): T =>
    'range' in step && step.range
      ? { ...step, range: addressOf(areaOf(parseArea(step.range, step.sheet)!), false) }
      : step;
  // Cells that the lines have come between get theirs back row by row.
  const parts = <T extends Contents | undefined>(...all: T[]): T[][] => {
    const [{ at }] = all as Contents[];
    const down = stay.along === 'rows';
    const [first, last] = down ? [at.top, at.bottom] : [at.left, at.right];
    const cut = down ? stay.area.top : stay.area.left;
    const pieces =
      cut > first && cut <= last
        ? [
            [first, cut - 1],
            [cut, last],
          ]
        : [[first, last]];
    return pieces.map(([from, to]) => all.map((one) => one && (piece(one, down, from, to) as T)));
  };
  const piece = ({ at, entries, formats }: Contents, down: boolean, from: number, to: number) => {
    const part = down ? { ...at, top: from, bottom: to } : { ...at, left: from, right: to };
    const own = down
      ? entries.slice(from - at.top, to - at.top + 1)
      : entries.map((row) => row.slice(from - at.left, to - at.left + 1));
    return {
      at: areaOf(part),
      // What formulas refer to has moved as well.
      entries: own.map((row) =>
        row.map((entry) => (isFormula(entry) ? adjusted(entry, at.sheet, stay) : entry)),
      ),
      formats: formats.map(({ range, code }) => ({
        ...{ range: addressOf(areaOf(parseArea(range, at.sheet)!), false), code },
      })),
    };
  };
  switch (one.kind) {
    case 'steps':
      return [{ ...one, steps: one.steps.map(stepOf) }];
    case 'cells':
      return one.after
        ? parts(one.before, one.after).map(([before, after]) => ({ ...one, before, after }))
        : parts(one.before).map(([before]) => ({ ...one, before }));
    case 'added':
      return parts(one.after)
        .slice(0, 1)
        .map(([after]) => ({ ...one, step: stepOf(one.step), after }));
    case 'sheet':
      return [one];
    case 'deleted':
      return [
        {
          ...one,
          lines: one.lines.map(({ step, before, looks }) => ({
            step: stepOf(step),
            ...(before && { before: parts(before)[0][0] }),
            looks: looks?.map(({ range, look }) => ({
              ...{ range: addressOf(areaOf(parseArea(range, step.sheet)!), false), look },
            })),
          })),
          hurt: one.hurt.flatMap(({ before, after }) =>
            after
              ? parts(before, after).map(([was, made]) => ({ before: was, after: made }))
              : parts(before).map(([was]) => ({ before: was })),
          ),
        },
      ];
    case 'sorted':
      return parts(one.after).length > 1
        ? []
        : parts(one.before, one.after).map(([before, after]) => ({
            ...{ ...one, before, after },
            looks: one.looks.map(({ range, look }) => ({
              ...{ range: addressOf(areaOf(parseArea(range, before.at.sheet)!), false), look },
            })),
          }));
  }
}

/** Rows in their old order, each with what was changed in it since. */
function unsorted(
  { before, after, looks }: Extract<Back, { kind: 'sorted' }>,
  now: Contents,
): { steps: Step[]; left: number } {
  const { at } = before;
  // Where each row was. Rows that are the same can stand for each other.
  const places = new Map<string, number[]>();
  const keyOf = (row: Cell[], r: number) =>
    JSON.stringify(row.map((entry) => (isFormula(entry) ? shifted(entry, -r, 0) : entry)));
  before.entries.forEach((row, r) => {
    const own = places.get(keyOf(row, r));
    if (own) own.push(r);
    else places.set(keyOf(row, r), [r]);
  });
  const from = after.entries.map((row, r) => places.get(keyOf(row, r))?.shift());
  // Excel has put something else there: only what is untouched goes back.
  if (from.includes(undefined)) return writeBack(before, after, now);
  const entries = before.entries.map((row) => [...row]);
  now.entries.forEach((row, r) =>
    row.forEach((is, c) => {
      if (is === after.entries[r][c]) return;
      const to = from[r]!;
      entries[to][c] = isFormula(is) ? shifted(is, to - r, 0) : is;
    }),
  );
  // Looks go with their rows, and back to them where rows look different.
  const uneven = looks.some(({ range }) => {
    const area = parseArea(range, at.sheet)!;
    return area.top > at.top || area.bottom < at.bottom;
  });
  const codeOf = codesOf(before);
  return {
    left: 0,
    steps: [
      ...(uneven ? looksBack(at.sheet, looks) : []),
      {
        ...{ do: 'write', ...stepOn(at) },
        cells: entries.map((row, r) =>
          row.map((entry, c): Entry =>
            entry === now.entries[r][c]
              ? null
              : back(entry, codeOf(at.top + r, at.left + c), isFormula(entry)),
          ),
        ),
      },
    ],
  };
}
