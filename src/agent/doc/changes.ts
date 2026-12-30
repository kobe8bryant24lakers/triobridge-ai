// What the model asks to have done to the document, worked out one operation after the other. The
// reasons why something can't be done are for the model, which gets them back to correct itself.
import {
  Draft,
  fieldsOf,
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
  ...{ renumber: words.renumber, insert: parts.insert, delete: parts.remove, move: parts.move },
  ...{ style: looks.style, list: looks.list, format: looks.format },
  ...{ cells: tables.cells, rows: tables.rows, columns: tables.columns },
  ...{ comment: notes.comment, reply: notes.reply, resolve: notes.resolve, settle: notes.settle },
};
/** Other names that models use for them. */
const ALSO: Record<string, string> = {
  ...{ add: 'insert', append: 'insert', remove: 'delete', set: 'rewrite', heading: 'style' },
  ...{ cell: 'cells', row: 'rows', column: 'columns', clean: 'tidy', table: 'insert' },
};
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
  given.forEach((operation, op) => {
    if (operation === undefined) return;
    const one = fieldsOf(operation);
    const asked = String(one.op ?? '');
    const name = ALSO[asked] ?? asked;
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
      const made = [run({ draft, can }, one)].flat();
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
    const own = change.ids.map((id) => ids.indexOf(id) + 1).find((at) => at > 0);
    const at = own ?? Number(/^p(\d+)$/.exec(change.ids[0] ?? '')?.[1] ?? 0);
    if (!at) return change;
    const paragraphs = own ? now : was;
    const above = headingAbove(paragraphs, at);
    const textAt = (one: number) => paragraphs[one - 1]?.text.replace(/\s+/g, ' ').trim() ?? '';
    const heading = above && above !== at ? textAt(above) : '';
    const beside = change.kind === 'move' ? textAt(ids.indexOf(change.beside) + 1) : '';
    return {
      ...change,
      place: { at, words: textAt(at), ...(heading && { heading }), ...(beside && { beside }) },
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
