// What the model asks to have done to the document, worked out one operation after the other. The
// reasons why something can't be done are for the model, which gets them back to correct itself.
import { levelsOf } from '../../document/noticed';
import {
  Draft,
  fieldsOf,
  paragraphsIn,
  sectionIn,
  tableIn,
  Refusal,
  refuse,
  type Change,
  type Desk,
  type DocAbilities,
  type DocChange,
  type Fields,
  type Only,
} from './desk';
import * as looks from './ops-looks';
import * as notes from './ops-notes';
import * as parts from './ops-parts';
import * as tables from './ops-tables';
import * as words from './ops-words';
import { headingAbove, type DocRead } from './read';

const OPERATIONS: Record<string, (desk: Desk, one: Fields) => Change | Change[]> = {
  ...{ edit: words.edit, rewrite: words.rewrite, replace: words.replace, tidy: words.tidy },
  ...{ renumber: words.renumber, insert: parts.insert, move: parts.move },
  delete: (desk, one) =>
    (one.comment ?? one.comments) !== undefined
      ? notes.uncomment(desk, one)
      : parts.remove(desk, one),
  ...{ style: looks.style, list: looks.list, format: looks.formats },
  ...{ cells: tables.cells, rows: tables.rows, columns: tables.columns },
  ...{ comment: notes.comment, reply: notes.reply, resolve: notes.resolve, settle: notes.settle },
};
/** Other names that models use for them. */
const ALSO: Record<string, string> = {
  ...{ add: 'insert', append: 'insert', remove: 'delete', set: 'rewrite', heading: 'style' },
  ...{ cell: 'cells', row: 'rows', column: 'columns', clean: 'tidy' },
};
/** What “table” does: a new one, or something in one that is there. */
const tableOperation = ({ set, rows: some, name, values }: Fields) =>
  set !== undefined
    ? 'cells'
    : name !== undefined || values !== undefined
      ? 'columns'
      : some !== undefined
        ? 'rows'
        : 'insert';
export const OPERATION_NAMES = [...Object.keys(OPERATIONS), 'undo'];

export interface Resolved {
  changes: DocChange[];
  /** What can’t be done, and why, for the model. */
  refused: string[];
  /** How many operations would change nothing. */
  same: number;
  /** Operations that go beyond what is selected. */
  beyond: { op: number }[];
  before: DocRead;
  /** The document with all of these changes, and what its paragraphs are called. */
  after: DocRead['info'];
  ids: string[];
}
/** The paragraphs that an operation takes out, by their ids, as far as they can be told before. */
function deletedBy(one: Fields, draft: Draft): string[] {
  const { op, p, section, table } = one;
  if (op !== 'delete' && op !== 'remove') return [];
  try {
    const desk = { draft, can: {} };
    const places =
      section !== undefined
        ? [sectionIn(section, desk)].flatMap(({ from, to }) =>
            Array.from({ length: to - from + 1 }, (_, i) => from + i),
          )
        : table !== undefined
          ? draft.paragraphs.flatMap(({ cell }, i) =>
              cell?.table === tableIn(table, desk).now ? [i + 1] : [],
            )
          : (paragraphsIn(p, desk) ?? []);
    return places.map((at) => draft.ids[at - 1]);
  } catch {
    return [];
  }
}
export function resolveChanges(
  operations: unknown,
  read: DocRead,
  {
    can = {},
    only,
    numbers,
    track,
  }: {
    can?: DocAbilities;
    /** Nothing but these words may change. */
    only?: Only;
    /** Where the paragraphs are now that the model was shown, by the numbers they had then. */
    numbers?: Map<number, number>;
    /** They will be tracked changes. */
    track?: boolean;
  } = {},
): Resolved {
  const given = [operations ?? []].flat();
  let draft = new Draft(read, { numbers, only, track });
  const changes: DocChange[] = [];
  const refused: string[] = [];
  const beyond: { op: number }[] = [];
  let same = 0;
  const goes = new Set(given.flatMap((one) => deletedBy(fieldsOf(one), draft)));
  given.forEach((operation, op) => {
    if (operation === undefined) return;
    const one = fieldsOf(operation);
    const asked = String(one.op ?? '');
    const isComment = /^(?:uncomment|(?:delete|remove)[ _-]?comments?)$/i.test(asked);
    if (isComment) one.comment ??= one.comments ?? one.id ?? 'all';
    const name = isComment
      ? 'delete'
      : asked === 'table'
        ? tableOperation(one)
        : (ALSO[asked] ?? asked);
    const id = (part: number) => `c${op + 1}${part ? String.fromCharCode(97 + part) : ''}`;
    try {
      if (name === 'undo') {
        if (!can.undo) refuse('there is nothing to take back');
        const requests = Math.max(1, Math.round(Number(one.requests)) || 1);
        changes.push({ id: id(0), op, kind: 'undo', requests, ids: [], steps: [] });
        return;
      }
      const run = Object.prototype.hasOwnProperty.call(OPERATIONS, name)
        ? OPERATIONS[name]
        : refuse('there is no such operation');
      const made = [run({ draft, can, goes }, one)].flat();
      changes.push(...made.map((change, part) => ({ ...change, id: id(part), op })));
    } catch (error) {
      const kind = error instanceof Refusal ? error.kind : 'cannot';
      if (kind === 'same') same++;
      else if (kind === 'beyond') beyond.push({ op });
      else
        refused.push(
          `${op + 1} ${asked || 'operation'}: ${(error as Error).message.replace(/([^.”?!:])$/, '$1.')}`,
        );
      // It may have been made in part: from the start again, without it.
      draft = new Draft(read, { numbers, only, track });
      for (const { steps } of changes) draft.make(...steps);
    }
  });
  const { after, ids } = draft;
  const [was, now] = [read.info.paragraphs, after.paragraphs];
  /** The first paragraph of a change that is there afterwards, or was before. */
  const placed = (change: DocChange): DocChange => {
    const present = change.ids.map((id) => ids.indexOf(id) + 1).filter((one) => one > 0);
    const before = change.ids.flatMap((id) => Number(/^p(\d+)$/.exec(id)?.[1] ?? 0) || []);
    const paragraphs = present.length ? now : was;
    const places = present.length ? present : before;
    if (!places.length) return change;
    const textAt = (one = 0) => paragraphs[one - 1]?.text.replace(/\s+/g, ' ').trim() ?? '';
    const [at] = places;
    // With a style it becomes one, or none: what it was before is what they know.
    const isStyle = change.kind === 'dress' && change.style && before.length;
    const isHeading = isStyle
      ? before.every((one) => levelsOf(was)[one - 1])
      : places.every((one) => levelsOf(paragraphs)[one - 1]);
    // What is new begins there. Anything else can be here and there.
    const headings = new Set(
      (change.kind === 'add' ? [at] : places).map((one) => headingAbove(paragraphs, one)),
    );
    const heading = !isHeading && headings.size === 1 ? textAt([...headings][0]) : '';
    const beside = change.kind === 'move' ? textAt(ids.indexOf(change.beside) + 1) : '';
    const tables = new Set(places.map((one) => paragraphs[one - 1]?.cell?.table));
    const [table] = change.kind === 'dress' && tables.size === 1 ? tables : [];
    return {
      ...change,
      place: {
        ...{ at, words: textAt(at) },
        ...(heading && { heading }),
        ...(isHeading && { isHeading }),
        ...(table && { table }),
        ...(beside && { beside }),
      },
    };
  };
  return {
    changes: changes.map(placed),
    refused,
    same,
    beyond,
    before: read,
    after,
    ids,
  };
}
export { fieldsOf } from './desk';
export type { Change, DocAbilities, DocChange, Fields, Only, TextChange } from './desk';
