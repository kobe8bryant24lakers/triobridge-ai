// What the operations of an answer are worked out on, one after the other.
import type { Every } from '../../document/kinds';
import { MemoryDocument } from '../../document/memory';
import { levelsOf } from '../../document/noticed';
import type {
  CommentInfo,
  Look,
  NewParagraph,
  Paragraph,
  Side,
  Spot,
  Step,
  StyleName,
  TableInfo,
} from '../../document/types';
import { placeOf } from './map';
import { headingAbove, sectionAt, type DocRead, type Stretch } from './read';

export type Fields = Record<string, unknown>;
export const fieldsOf = (value: unknown): Fields =>
  value && typeof value === 'object' && !Array.isArray(value) ? (value as Fields) : {};

/** An operation that isn't done: it can't be, it would change nothing, or it goes beyond what is selected. */
export class Refusal extends Error {
  constructor(
    why: string,
    readonly kind: 'cannot' | 'same' | 'beyond' = 'cannot',
  ) {
    super(why);
  }
}
export const refuse = (why: string): never => {
  throw new Refusal(why);
};
export const same = (): never => {
  throw new Refusal('it is like that already', 'same');
};
export const outside = (): never => {
  throw new Refusal('it is outside the selection', 'beyond');
};

/** The words of a paragraph before and after a change. */
export interface TextChange {
  /** The paragraph, as the draft calls it. */
  id: string;
  was: string;
  now: string;
}
export type WordsKind = 'edit' | 'rewrite' | 'replace' | 'tidy' | 'renumber' | 'cells';
/** What is done to the document, for the person, the checks and Undo. */
export type Change = {
  /** The paragraphs it is about, as the draft calls them: p3 was there, n1 is new. */
  ids: string[];
  /** A step at a time, with the numbers that paragraphs have by then. */
  steps: Step[];
} & (
  | {
      kind: 'words';
      what: WordsKind;
      texts: TextChange[];
      /** One term in the place of another, and how often. */
      term?: { from: string; to: string; count: number };
      /** The cells of a table. */
      table?: number;
    }
  | {
      kind: 'add';
      /** What is new, in order: paragraphs and tables. */
      made: (NewParagraph | { rows: string[][] })[];
    }
  | { kind: 'remove'; texts: string[]; section?: string; table?: boolean; empty?: boolean }
  | { kind: 'move'; texts: string[]; section?: string; beside: string; side: Side }
  | {
      kind: 'dress';
      style?: StyleName;
      list?: 'bullets' | 'numbers' | 'none';
      look?: Look;
      /** The words it is about, where that isn't whole paragraphs, and how often they are there. */
      words?: string;
      /** Or all amounts, dates and the like. */
      every?: Every;
      count?: number;
      /** The paragraph whose look they get, or that of most of their kind. */
      like?: string;
      texts: TextChange[];
    }
  | { kind: 'rows'; table: number; added: string[][]; removed: string[][] }
  | { kind: 'columns'; table: number; added?: string; removed?: string; cells: string[] }
  | { kind: 'comment'; on: string; text: string }
  | { kind: 'reply'; comment: string; on: string; text: string }
  | { kind: 'resolve'; comments: string[] }
  | { kind: 'uncomment'; comments: CommentInfo[] }
  | { kind: 'settle'; how: 'accept' | 'reject'; count: number }
  | { kind: 'undo'; requests: number; bare?: boolean }
);
export interface Place {
  at: number;
  words: string;
  /** The heading above, where all it is about is under the same one. */
  heading?: string;
  /** It is about headings only. */
  isHeading?: boolean;
  /** It is about cells of this table only. */
  table?: number;
  beside?: string;
}
export type DocChange = Change & {
  id: string;
  /** Which operation of the answer it is, counted from 0. */
  op: number;
  /**
   * Where it is, once all changes are made: its first paragraph with its words, the heading above
   * that, and the words of what it was moved to.
   */
  place?: Place;
};

export interface DocAbilities {
  /** There is something of this conversation to take back. */
  undo?: boolean;
  /** Comments can only be written and taken out. */
  plainComments?: boolean;
}
/** The words that may change, when only some are selected. */
export interface Only {
  from: Spot;
  to: Spot;
}

export class Draft {
  private readonly doc: MemoryDocument;
  private readonly numbers?: Map<number, number>;
  private readonly count: number;
  private known?: { paragraphs: Paragraph[]; tables: TableInfo[]; ids: string[] };
  private only?: { first: string; from: number; last: string; to: number };
  /** The last paragraph that was put after one, by the id of that one: the next goes after it. */
  readonly tails = new Map<string, string>();
  /** What was before and behind the paragraphs that are gone. */
  private readonly gone = new Map<string, { above?: string; below?: string }>();

  constructor(
    readonly read: DocRead,
    {
      numbers,
      only,
      ids,
      track,
    }: {
      numbers?: Map<number, number>;
      only?: Only;
      ids?: string[];
      /** The changes will be tracked ones: what goes stays, where nobody sees it. */
      track?: boolean;
    } = {},
  ) {
    this.doc = MemoryDocument.of({ ...read.info, tracking: false, locked: false }, ids, track);
    this.numbers = numbers;
    this.count = read.info.paragraphs.length;
    if (only)
      this.only = {
        ...{ first: `p${only.from.at}`, from: only.from.offset },
        ...{ last: `p${only.to.at}`, to: only.to.offset },
      };
  }

  private get now() {
    if (!this.known) {
      const { paragraphs, tables } = this.doc.info();
      this.known = { paragraphs, tables, ids: this.doc.ids() };
    }
    return this.known;
  }
  /** The paragraphs as they are by now, and what they are called. */
  get paragraphs(): Paragraph[] {
    return this.now.paragraphs;
  }
  get tables(): TableInfo[] {
    return this.now.tables;
  }
  get ids(): string[] {
    return this.now.ids;
  }
  /** The document as it is by now. */
  get after(): DocRead['info'] {
    const { id, name } = this.read.info;
    return { ...this.doc.info(), id, name };
  }
  tableTexts(table: number): string[][] {
    return this.doc.tableTexts(table);
  }
  /** Where a paragraph is now, by its id. */
  numberOf(id: string): number {
    return this.ids.indexOf(id) + 1;
  }
  /** Where a paragraph is now that the model was shown with this number. */
  at(shown: number): number {
    const { numbers, count } = this;
    if (!Number.isInteger(shown) || shown < 1 || (!numbers && shown > count))
      refuse(`there is no ¶${shown}. The document has ${placeOf({ from: 1, to: count })}`);
    const present = numbers ? numbers.get(shown) : shown;
    if (!present) refuse(`¶${shown} has changed or gone in the meantime`);
    const at = this.numberOf(`p${present}`);
    return at || refuse(`¶${shown} is gone: an operation before this one deletes it`);
  }
  /**
   * Where something goes that is to be beside a paragraph the model was shown: also where an
   * operation before it took that one out.
   */
  beside(shown: number, side: Side): { at: number; side: Side } {
    const own = this.numbers ? this.numbers.get(shown) : shown;
    const id = `p${own ?? 0}`;
    if (!own || !this.gone.has(id) || this.numberOf(id)) return { at: this.at(shown), side };
    const next = (way: 'above' | 'below'): number => {
      let one = this.gone.get(id)?.[way];
      while (one && !this.numberOf(one)) one = this.gone.get(one)?.[way];
      return one ? this.numberOf(one) : 0;
    };
    const above = next('above');
    return above ? { at: above, side: 'after' } : { at: next('below') || 1, side: 'before' };
  }
  /** What a reader calls the paragraph with this number: by the heading it is under. */
  titleOf(shown: number): string | undefined {
    const { paragraphs } = this.read.info;
    const at = this.numbers ? this.numbers.get(shown) : shown;
    const own = paragraphs[(at ?? 0) - 1];
    if (!at || !own) return undefined;
    const isOne = levelsOf(paragraphs)[at - 1] > 0 || own.key === 'title';
    const heading = isOne ? at : headingAbove(paragraphs, at);
    const words = (heading ? paragraphs[heading - 1] : own).text.replace(/\s+/g, ' ').trim();
    return heading || words.length <= 40 ? words : `${words.slice(0, 40).trimEnd()}…`;
  }
  /** What a paragraph is called for the model: by the number it was shown with. */
  shown(at: number): string {
    const own = Number(/^p(\d+)$/.exec(this.ids[at - 1] ?? '')?.[1]);
    if (!own) return 'a new paragraph';
    const shown = this.numbers
      ? [...this.numbers].find(([, present]) => present === own)?.[0]
      : own;
    return `¶${shown ?? own}`;
  }

  /** Whether words of a paragraph, from one character to another, may change. */
  allows(at: number, from = 0, to = Infinity): boolean {
    if (!this.only) return true;
    const [first, last] = [this.numberOf(this.only.first), this.numberOf(this.only.last)];
    if (at < first || at > last) return false;
    const end = Math.min(to, this.paragraphs[at - 1].text.length);
    return (at > first || from >= this.only.from) && (at < last || end <= this.only.to);
  }
  /** Whether any of a paragraph is selected, or nothing is. */
  touches(at: number): boolean {
    if (!this.only) return true;
    return at >= this.numberOf(this.only.first) && at <= this.numberOf(this.only.last);
  }
  /** The selected words, where they are only a part of this one paragraph. */
  partOf(at: number): { from: number; to: number } | undefined {
    const { only } = this;
    if (!only || only.first !== only.last || this.numberOf(only.first) !== at) return undefined;
    const { length } = this.paragraphs[at - 1].text;
    return only.from > 0 || only.to < length ? { from: only.from, to: only.to } : undefined;
  }

  /** Calls a paragraph as one that was there before. */
  rename(at: number, id: string) {
    this.doc.rename(at, id);
    this.known = undefined;
  }

  /** Carries steps out on the draft, and gives them back. */
  make(...steps: Step[]): Step[] {
    for (const step of steps) {
      // The selection goes along with the words before it.
      if (step.do === 'words' && this.only) {
        const id = this.ids[step.at - 1];
        for (const { from, to, text } of step.edits) {
          const by = text.length - (to - from);
          if (id === this.only.first && to <= this.only.from && from < this.only.from)
            this.only.from += by;
          if (id === this.only.last && to <= this.only.to) this.only.to += by;
        }
      }
      const { ids } = this;
      this.doc.carryOut([step]);
      this.known = undefined;
      if (step.do !== 'remove' && step.do !== 'removeTable') continue;
      const left = new Set(this.ids);
      ids.forEach((id, i) => {
        if (!left.has(id)) this.gone.set(id, { above: ids[i - 1], below: ids[i + 1] });
      });
    }
    return steps;
  }
}

export interface Desk {
  draft: Draft;
  can: DocAbilities;
  /** Paragraphs that an operation of the same answer deletes, by their ids. */
  goes?: Set<string>;
}

const NUMBERS = /(\d+)(?:\s*(?:-|–|—|~|～|to|through|至|到)\s*[¶p]?\s*(\d+))?/gi;
/** The number of something else: a row, a table. */
const NO_PARAGRAPH = /row|column|table|cell|section|heading|行|列|表|格|节/i;
/** The numbers a model means by 12, "¶12", "12-15", [3, "5-7"] or "all". */
function shownIn(value: unknown, all: number): number[] {
  const numbers = [value].flat().flatMap((one): number[] => {
    if (typeof one === 'number') return [one];
    const { from, to } = fieldsOf(one);
    if (from !== undefined) return range(Number(from), Number(to ?? from));
    const text = String(one ?? '');
    if (/^\s*(?:all|everything|document|全文|全部|所有)\s*$/i.test(text)) return range(1, all);
    if (NO_PARAGRAPH.test(text)) return [];
    return [...text.matchAll(NUMBERS)].flatMap(([, first, last]) =>
      range(Number(first), Number(last ?? first)),
    );
  });
  return [...new Set(numbers)];
}
const range = (from: number, to: number): number[] =>
  // A slip of a million paragraphs would take all day.
  to - from > 100_000
    ? [from, to]
    : Array.from({ length: Math.max(0, to - from) + 1 }, (_, i) => from + i);
/** What an operation puts something beside: one of the paragraphs it was shown, by the last one. */
export function shownLast(value: unknown, { draft }: Desk): number {
  const shown = shownIn(value, draft.read.info.paragraphs.length);
  return shown.length
    ? Math.max(...shown)
    : refuse(`“${String(value)}” names no paragraph. Give its number, such as 12`);
}
/** The paragraphs that an operation names, where they are now; nothing when it names none. */
export function paragraphsIn(value: unknown, { draft }: Desk): number[] | undefined {
  if (value === undefined || value === null || value === '') return undefined;
  const shown = shownIn(value, draft.read.info.paragraphs.length);
  if (!shown.length)
    refuse(`“${String(value)}” names no paragraph. Give its number, such as 12 or "12-15"`);
  return shown.map((one) => draft.at(one)).sort((a, b) => a - b);
}
/** A single one: the last of several, or the first. */
export function paragraphIn(value: unknown, desk: Desk, which: 'first' | 'last' = 'first'): number {
  const all = paragraphsIn(value, desk) ?? refuse('say which paragraph, such as "p":12');
  return which === 'first' ? all[0] : all[all.length - 1];
}

/** Letters and signs that make no difference when something is called by its words. */
const plain = (words: string) =>
  words
    .toLowerCase()
    .replace(/[\s#*]+/g, ' ')
    .trim();
/** The heading that has these words, or at least has them in it. */
function headingNamed(text: string, { paragraphs }: Draft): number {
  const own = plain(text);
  const levels = levelsOf(paragraphs);
  const headings = paragraphs.flatMap((one, i) =>
    levels[i] ? [{ at: i + 1, words: plain(one.text) }] : [],
  );
  const found =
    headings.find(({ words }) => words === own) ??
    headings.find(({ words }) => own.length > 1 && words.includes(own));
  return found?.at ?? 0;
}
/** The only paragraph that is called so, or that begins with these words or has them in it. */
export function paragraphNamed(text: string, { draft }: Desk): number {
  const own = plain(text);
  const texts = draft.paragraphs.map((one) => plain(one.text));
  const ways = [
    (words: string) => words === own,
    (words: string) => own.length > 3 && words.startsWith(own),
    (words: string) => own.length > 7 && words.includes(own),
  ];
  for (const is of ways) {
    const at = texts.flatMap((words, i) => (is(words) ? [i + 1] : []));
    if (at.length === 1) return at[0];
  }
  return 0;
}
/** A heading with all under it, by its number or its words. */
export function sectionIn(value: unknown, { draft }: Desk): Stretch & { title: string } {
  const { paragraphs } = draft;
  const levels = levelsOf(paragraphs);
  const text = String(value ?? '').trim();
  let at = 0;
  if (typeof value === 'number' || /^[¶p]?\s*\d+$/i.test(text)) {
    const shown = Number(text.replace(/\D/g, ''));
    at = draft.at(shown);
    if (!levels[at - 1]) refuse(`¶${shown} is no heading. Name the paragraphs with p`);
  } else {
    at = headingNamed(text, draft);
    if (!at) refuse(`there is no heading “${text}”`);
  }
  return { ...sectionAt(paragraphs, at), title: paragraphs[at - 1].text.trim() };
}

/** A place that is called by its words: the heading of a section, or another paragraph. */
export function stretchNamed(text: string, desk: Desk): Stretch {
  const { paragraphs } = desk.draft;
  const heading = headingNamed(text, desk.draft);
  if (heading) return sectionAt(paragraphs, heading);
  const at = paragraphNamed(text, desk);
  return at
    ? { from: at, to: at }
    : refuse(`there is no heading and no paragraph “${text.trim()}”`);
}

/** A table by the number it was shown with, and the one it has now. */
export interface TableAt {
  shown: number;
  now: number;
}
export function tableIn(value: unknown, { draft }: Desk): TableAt {
  const { paragraphs, tables } = draft.read.info;
  const shown = Number(String(value ?? '1').replace(/\D/g, '') || 1);
  if (shown < 1 || shown > tables.length) {
    const there =
      tables.length === 1 ? 'There is table 1' : `There are tables 1 to ${tables.length}`;
    refuse(`there is no table ${shown}. ${tables.length ? there : 'The document has none'}`);
  }
  const first = paragraphs.findIndex(({ cell }) => cell?.table === shown) + 1;
  // Its first cell may be gone with a row or a column, and the others are still there.
  const ids = paragraphs.flatMap(({ cell }, i) => (cell?.table === shown ? [`p${i + 1}`] : []));
  const at = ids.map((id) => draft.numberOf(id)).find((one) => one > 0);
  if (!first || !at) refuse(`table ${shown} is gone: an operation before this one deletes it`);
  return { shown, now: draft.paragraphs[at! - 1].cell!.table };
}
/** Where a row or a column is now that had this number when the model saw it. */
export function lineNow(
  { shown }: TableAt,
  number: number,
  along: 'row' | 'column',
  { draft }: Desk,
): number {
  const { paragraphs } = draft.read.info;
  for (let i = 0; i < paragraphs.length; i++) {
    const { cell } = paragraphs[i];
    if (cell?.table !== shown || cell[along] !== number) continue;
    const at = draft.numberOf(`p${i + 1}`);
    if (at) return draft.paragraphs[at - 1].cell![along];
  }
  return refuse(
    `${along} ${number} of table ${shown} is gone: an operation before this one deletes it`,
  );
}

/** Paragraphs that follow each other, as stretches, the last one first. */
export function stretchesOf(at: number[]): Stretch[] {
  const stretches: Stretch[] = [];
  for (const one of at) {
    const last = stretches[stretches.length - 1];
    if (last && one === last.to + 1) last.to = one;
    else stretches.push({ from: one, to: one });
  }
  return stretches.reverse();
}
export const textIn = (value: unknown): string | undefined =>
  value === undefined || value === null ? undefined : String(value);
/**
 * Text that others are going to read, in which ¶12 says nothing: only the model is shown such
 * numbers. The heading takes their place.
 */
export function forReaders(text: string, { draft }: Desk): string {
  if (!text.includes('¶') || draft.read.info.paragraphs.some((one) => one.text.includes('¶')))
    return text;
  const place = '¶\\s*\\d+(?:\\s*[-–—~～]\\s*¶?\\s*\\d+)?';
  // In brackets it only says where something is from.
  const source = new RegExp(`\\s*[（(]\\s*${place}(?:\\s*[,，、;；]\\s*${place})*\\s*[）)]`, 'g');
  return text.replace(source, '').replace(new RegExp(place, 'g'), (all) => {
    const title = draft.titleOf(Number(/\d+/.exec(all)![0]));
    return title ? `“${title}”` : all;
  });
}
export const quoted = (text: string, most = 60) =>
  `“${text.length > most ? `${text.slice(0, most)}…` : text}”`;
