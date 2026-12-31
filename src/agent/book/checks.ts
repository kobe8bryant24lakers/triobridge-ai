import { signOf } from '../../workbook/numbers';
import { addressOf, cellAt, sheetPrefix, shifted, type Area } from '../../workbook/refs';
import type { GivenAnswer } from '../shared/answer';
import { DONE } from '../shared/words';
import { touched, type Resolved } from './changes';
import { noted } from './noted';
import { selectedAreas, type BookRead } from './read';
import { brokenCells, idleFormulas, tellBroken, type Broken } from './review';
import { CURRENCIES, isUndo, leftIn, NO_CHART, type Wanted } from './wanted';

// What is wrong with the changes of an answer before any of them is made, in the model's terms.

/**
 * Why an answer goes back: something can't be done, it goes beyond the selected cells, there would
 * be new errors, formulas would become values, numbers have no source, there are no changes, or
 * something would be deleted that nobody asked for.
 */
export type Why =
  | ('cannot' | 'beyond' | 'errors' | 'values' | 'unknown' | 'empty' | 'gone')
  /** Repeated or empty rows that the request names are still there. */
  | 'left'
  /** A formula gives nothing in any row. */
  | 'idle'
  /** Instead of an answer it says what it is going to do, or has done. */
  | 'question'
  /** It is like that already. */
  | 'needless'
  /** The request wants a chart, or a column, and there is none. */
  | 'chart'
  | 'column'
  /** Something is only to be added, and it would be written over what is there. */
  | 'over'
  /** It is about another column than what the answer speaks of. */
  | 'other'
  /** It is about other cells than those that are selected, though the request names none. */
  | 'selection'
  /** Two labels that say different things would become one. */
  | 'labels'
  /** The request wants something on a new sheet, and there is none. */
  | 'sheet'
  /** One figure would stand in every row of a new column. */
  | 'single'
  /** Numbers of other sheets are written out on a new one, and won’t follow them. */
  | 'copied'
  /** A condition that nobody spoke of leaves a single group of a summary. */
  | 'narrow'
  /** A total was asked for, and nothing adds anything up. */
  | 'total'
  /** Empty cells would be filled, though nobody spoke of them. */
  | 'filled'
  /** What it says of its changes isn't what they come to. */
  | 'claim'
  /** Amounts were to have the sign of a currency, and don’t. */
  | 'sign';
/** What is wrong with an answer, in the model's terms. */
export interface Problem {
  why: Why;
  text: string;
  figures?: string[];
  /** It is only asked about once, however often the answer went back before. */
  once?: boolean;
  /** The changes it is about, by the place of their operation. */
  about?: number[];
}
export const operationsOf = ({ changes }: GivenAnswer): unknown[] =>
  Array.isArray(changes) ? changes : [];
/** Whether an answer meant to change something. */
export const asksForChanges = (answer: GivenAnswer) =>
  answer.broken.length > 0 || operationsOf(answer).length > 0;
/** Whether it only says that something was done. */
export const claims = (answer: GivenAnswer) => !asksForChanges(answer) && DONE.test(answer.say);
/** What a turn knows of its request, and what the model was asked about already. */
export interface Checking {
  words: string;
  wants: Wanted;
  read: BookRead;
  only?: Area[];
  /** What is left to be done for the request. */
  more?: string;
  /** Something was made for it already. */
  isMade: boolean;
  /** Charts that go with what is taken back. */
  lostCharts: string[];
  /** Whether the model wasn't asked about something yet. From then on it was. */
  firstTime: (about: Why) => boolean;
  hasAsked: (about: Why) => boolean;
  originOf: (operations: unknown[]) => string | undefined;
}

/** What is wrong with changes before any of them is made. */
export function foreseen(
  checking: Checking,
  resolved: Resolved,
  {
    answer,
    operations,
    question,
  }: { answer: GivenAnswer; operations: unknown[]; question: boolean },
): Problem[] {
  const { changes, refused, needless, beyond, before, after, shifts } = resolved;
  const { wants, only, more, lostCharts, firstTime, hasAsked } = checking;
  const problems: Problem[] = refused.map((text) => ({
    ...{ why: 'cannot', text },
    about: [parseInt(text, 10) - 1],
  }));
  if (only && beyond.length)
    problems.push({
      why: 'beyond',
      text: `Only the selected cells may change (${only.map((area) => addressOf(area)).join(', ')}), but these go further: ${beyond.map(noted).join('; ')}. Leave them out.`,
    });
  if (changes.length === 1 && changes.some(isUndo)) return problems;
  const isDone = !changes.length && !problems.length && needless.length > 0;
  if (isDone && !more && firstTime('needless'))
    problems.push({
      ...{ once: true, why: 'needless' },
      text: `There is nothing to do: ${needless.join('; ')}. Say so, and leave changes empty.`,
    });
  const broken = brokenCells(before, after, shifts);
  if (broken.length) {
    const cause = (one: Broken) =>
      changes.filter(
        ({ at }) =>
          at?.sheet === one.at.sheet &&
          at.left <= one.at.left &&
          at.right >= one.at.left &&
          at.top <= one.at.top &&
          at.bottom >= one.at.top,
      );
    problems.push({
      why: 'errors',
      about: broken.flatMap((one) => cause(one).map(({ op }) => op)),
      text: `There would be errors in cells: ${broken.slice(0, 8).map(tellBroken).join('; ')}. Put the formulas right, with IF or IFERROR where a cell can be empty or 0.`,
    });
  }
  if (!checking.isMade && claims(answer) && !hasAsked('needless') && firstTime('empty'))
    problems.push({
      once: true,
      why: 'empty',
      text: 'You say that something was done, but changes was empty. Give the operations, or say that nothing was changed.',
    });
  if (question) return problems;
  const idle = idleFormulas(changes, after);
  const aside = changes.flatMap((one) =>
    one.kind === 'highlight' && one.none ? [{ op: one.op, why: one.none }] : [],
  );
  if (idle.length + aside.length && firstTime('idle'))
    problems.push({
      ...{ once: true, why: 'idle', about: [...idle, ...aside].map(({ op }) => op) },
      text: [
        ...(idle.length
          ? [
              `This formula gives nothing in any row: ${idle.map(({ why }) => why).join('; ')}. Look whether it is about the right cells, such as the criterion it looks for. Keep it only if empty cells are right here, and say so.`,
            ]
          : []),
        ...aside.map(
          ({ why }) =>
            `The rule colors nothing: ${why}. Look whether it is about the right column. Call it by its name, such as Sales!Revenue. Keep it only if it is.`,
        ),
      ].join(' '),
    });
  const lost = wants.lostFormulas(changes);
  if (lost.length && firstTime('values'))
    problems.push({
      ...{ once: true, why: 'values', about: lost.map(({ op }) => op) },
      text: `Values would be written over formulas: ${lost.map(({ area, lost: count }) => `${count} in ${addressOf(area)}`).join(', ')}. Give formulas there or leave those cells out, unless the person wants values instead of formulas.`,
    });
  if (wants.lacksChart(changes, answer) && firstTime('chart'))
    problems.push({
      ...{ once: true, why: 'chart' },
      text: 'The request speaks of a chart, and no operation makes one. If one is wanted, add {"op":"chart","type":"column","data":"…","labels":"…","values":["…"],"title":"…"} to what you gave.',
    });
  const wantsNone = NO_CHART.test(checking.words);
  if (lostCharts.length && !answer.more && !wantsNone && firstTime('chart'))
    problems.push({
      ...{ once: true, why: 'chart' },
      text: `${lostCharts.map((title) => `The chart “${title}”`).join(' and ')} of the last request goes with what is taken back. Add one of what is made instead, unless it isn’t wanted any more.`,
    });
  const row = wants.rowsForColumn(changes);
  if (row && firstTime('column')) {
    const { area, columns } = checking.read.blocks.get(row.at!.sheet)?.[0] ?? {};
    const own = { op: 'column', table: area && addressOf(area), name: '…', formula: '=…' };
    const first = JSON.stringify({ ...own, before: columns?.[0].name });
    problems.push({
      ...{ once: true, why: 'column', about: [row.op] },
      text: `The request asks for a new column, and no operation makes one. Instead of one there is this: ${noted(row)}. A column at the front is ${first}, and without before it goes to the end. Numbers for the rows are "=ROW()-1".`,
    });
  }
  const other = wants.otherColumns(changes, operations, answer, before);
  const added = wants.writtenOver(changes);
  for (const { op, column, area } of wants.overwritten(changes, before))
    if (![...other, ...added].some((one) => one.op === op))
      other.push({
        op,
        text: `This writes over the column “${column}” (${addressOf(area)}), and nobody spoke of it. Something new goes into a column of its own, with column. Keep it only if “${column}” is meant.`,
      });
  if (other.length && firstTime('other'))
    problems.push({
      ...{ once: true, why: 'other', about: other.map(({ op }) => op) },
      text: other.map(({ text }) => text).join(' '),
    });
  if (wants.lacksTotal(changes, answer) && firstTime('total'))
    problems.push({
      ...{ once: true, why: 'total' },
      text: 'The request asks for a total, and no operation adds anything up. A row below a table with the sums of its columns is {"op":"total","table":"…"}. Give all operations again, with that one.',
    });
  const filled = wants.filledIn(changes);
  if (filled.length && firstTime('filled')) {
    const cells = filled.flatMap((one) => one.cells);
    const [first] = cells;
    problems.push({
      ...{ once: true, why: 'filled', about: filled.map(({ op }) => op) },
      text: `This fills ${cells.length} empty cell${cells.length > 1 ? 's' : ''}, such as ${addressOf(first.at, false)} “${String(first.to)}”, and nobody asked for that. Leave "empty" out, unless the request means it.`,
    });
  }
  const merged = wants.mergedLabels(changes);
  if (merged.length && firstTime('labels'))
    problems.push({
      ...{ once: true, why: 'labels', about: merged.map(({ op }) => op) },
      text: `${merged
        .slice(0, 6)
        .map(
          ({ from, to, column, count }) =>
            `“${from}” and “${to}” are two different values of that column (${column}), and this turns ${count} of the first into the second.`,
        )
        .join(
          ' ',
        )} Only make those alike that mean the same: other spellings, spaces and short forms. What is another thing stays as it is.`,
    });
  const beside = shifts.length ? [] : wants.besideSelection(changes);
  if (beside.length && firstTime('selection'))
    problems.push({
      ...{ once: true, why: 'selection', about: beside.map(({ op }) => op) },
      text: `${selectedAreas(checking.read)
        .map((area) => addressOf(area))
        .join(' and ')} is selected, and this is about other cells: ${beside
        .map((one) =>
          touched(one)
            .map((area) => addressOf(area))
            .join(', '),
        )
        .join(
          '; ',
        )}. A request that names no cells is about the selected ones, and only those. Keep the others only if it means them.`,
    });
  const rest = beside.length || shifts.length ? [] : wants.leftOfSelection(changes);
  if (rest.length && firstTime('selection'))
    problems.push({
      ...{ once: true, why: 'selection' },
      text: `${rest.map((area) => addressOf(area)).join(' and ')} is selected as well, and nothing changes there. The request is about all of the selected cells, unless it names some of them.`,
    });
  if (wants.lacksSheet(changes, operations, answer) && firstTime('sheet'))
    problems.push({
      ...{ once: true, why: 'sheet' },
      text: `The request wants something on a new sheet, and no operation makes one. Rows of a table are {"op":"copy","from":${JSON.stringify(checking.read.info.active)},"where":…,"to":"…"} there, sums and counts are summarize, and anything else is sheet. Give all operations again, with that one.`,
    });
  // It refers to nothing in its row, and isn't a number of it either.
  const single = changes.filter(
    (one) =>
      one.kind === 'column' &&
      one.formula !== undefined &&
      shifted(one.formula, 1, 0) === one.formula &&
      !/\b(?:ROWS?|RAND\w*)\s*\(/i.test(one.formula),
  );
  if (single.length && firstTime('single'))
    problems.push({
      ...{ once: true, why: 'single', about: single.map(({ op }) => op) },
      text: `${single
        .map(
          (one) =>
            one.kind === 'column' &&
            `“${one.name}” would say the same in every row: ${one.formula}.`,
        )
        .join(
          ' ',
        )} A single figure goes into one free cell, with its name in the cell before it: {"op":"set","range":"…","values":[["Total","=SUM([…])"]]}. Keep the column only if each row needs it.`,
    });
  const codes = changes.flatMap((one) =>
    one.kind === 'format' && one.look.number ? [{ op: one.op, code: one.look.number }] : [],
  );
  const [, sign] = CURRENCIES.find(([words]) => words.test(checking.words)) ?? [];
  if (sign && codes.length && !codes.some(({ code }) => signOf(code)) && firstTime('sign'))
    problems.push({
      ...{ once: true, why: 'sign', about: codes.map(({ op }) => op) },
      text: `The request asks for ${sign}, and ${codes[0].code} doesn’t show it. Write the sign into the code, such as "${sign}#,##0" or "${sign}#,##0.00".`,
    });
  if (added.length && firstTime('over')) {
    const places = added.map(({ area }) => {
      const own = before.grids.get(area.sheet)?.value(area.top, area.left);
      return `${addressOf(area)}${own === undefined || own === null ? '' : `, such as ${addressOf(cellAt(area.sheet, area.top, area.left), false)} “${String(own)}”`}`;
    });
    problems.push({
      ...{ once: true, why: 'over', about: added.map(({ op }) => op) },
      text: `The request only adds something, and this writes over what is there: ${places.join('; ')}. A new column is column, with before or after, new rows are append or insert, and anything else goes where the cells are free.`,
    });
  }
  const narrow = wants.narrowed(changes, operations, before);
  if (narrow.length && firstTime('narrow'))
    problems.push({
      ...{ once: true, why: 'narrow', about: narrow.map(({ op }) => op) },
      text: narrow
        .map(
          ({ to, column, is }) =>
            `“${to}” only takes the rows where ${column} is ${is}, which leaves a single group, and nobody asked for that. Leave where out.`,
        )
        .join(' '),
    });
  const out = wants.writtenOut(changes, operations);
  if (out.length && firstTime('copied'))
    problems.push({
      ...{ once: true, why: 'copied', about: out.map(({ op }) => op) },
      text: out
        .map(
          ({ name, from }) =>
            `“${name}” writes out numbers that are on ${from.join(' and ')}, and they won’t follow when those change. For sums or a comparison give summarize, with all of the tables in from; for rows copy; for single values formulas such as =${sheetPrefix(from[0])}B2. Keep the numbers only if they are to stay as they are.`,
        )
        .join(' '),
    });
  const left = wants.stillThere(changes, answer.say);
  if (left.length && firstTime('left'))
    problems.push({ once: true, why: 'left', text: left.map(leftIn).join(' ') });
  const gone = wants.unasked(changes, before);
  if (gone.length && firstTime('gone'))
    problems.push({
      ...{ once: true, why: 'gone', about: gone.map(({ op }) => op) },
      text: `Nobody asked to delete this: ${gone.map(noted).join('; ')}. Leave it in the workbook, unless the request means it.`,
    });
  const wrong = wants.misstated(answer.say, operations, resolved);
  if (wrong.length && firstTime('claim')) {
    const cells = changes.flatMap(({ preview }) => preview?.cells ?? []).slice(0, 8);
    const then = cells.map(
      ({ at, was, now }) => `${at}: ${was === undefined ? '' : `${was} → `}${now}`,
    );
    problems.push({
      ...{ once: true, why: 'claim' },
      text: `You say ${wrong.join(', ')}, and no cell shows that after these changes${then.length ? `. They give ${then.join(', ')}` : ''}. Look whether they do what you say, and put right what is wrong: the operations or the words.`,
    });
  }
  const origin = problems.length ? checking.originOf(operations) : undefined;
  if (origin) problems.push({ why: problems[0].why, text: origin, about: [] });
  const unknown = wants.fromNowhere(changes);
  if (unknown.length && firstTime('unknown'))
    problems.push({
      ...{ once: true, why: 'unknown', figures: unknown },
      text: `These numbers are in no cell, file or message: ${unknown.slice(0, 20).join(', ')}. What can be worked out goes in as a formula, not as its result. What the person hasn’t given is left empty, and say so. Keep them only if they asked you for numbers of your own.`,
    });
  return problems;
}
