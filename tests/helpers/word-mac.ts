// A Word as macOS scripts it, over a text in which every character has its place: the ends of
// paragraphs, cells and rows, what tracked changes delete, and the code of fields. The helper of
// the separate window is run against it. What isn't documented about the real Word can be set.
import { readFileSync } from 'node:fs';
import { runInNewContext } from 'node:vm';
import type { Given, MemoryDocument } from '../../src/document/memory';
import type { DocumentAccess, DocumentInfo, Look, Reply, Step } from '../../src/document/types';
import { documentWith } from './document';

export interface MacUnknowns {
  /** It answers for all elements at once. */
  atOnce?: boolean;
  /** What a tracked change deletes is in the text it gives. */
  deletedInText?: boolean;
  /** The end of a row is one of the paragraphs. */
  rowEnds?: boolean;
  /** Formatted text comes with what is deleted in it. */
  copiesDeleted?: boolean;
  /** Colors go up to 65535. */
  fineColors?: boolean;
  /** Its own styles are constants, and not names. */
  styleConstants?: boolean;
}

interface Format {
  style: string;
  look: Look;
  item?: { depth: number; ordered: boolean; list: number };
}
interface Char {
  /** A paragraph ends with \r. */
  c: string;
  ends?: 'paragraph' | 'cell' | 'row';
  format?: Format;
  table?: Table;
  look: Look;
  added?: string;
  deleted?: string;
  was?: { look: Look; author: string };
  wasFormat?: { format: Format; author: string };
  /** The code of a field, which only has a place. */
  code?: 'begin' | 'code' | 'between' | 'end';
  link?: string;
}
interface Table {
  header: boolean;
  style: string;
}
interface Style {
  key?: string;
  level?: number;
  look: Look;
}
interface Note {
  first: Char;
  last: Char;
  text: string;
  author: string;
  date: Date;
}
interface Para {
  start: number;
  end: number;
  mark: Char;
}
type Scripted = Record<string, unknown>;

const PLAIN: Required<Look> = {
  ...{ bold: false, italic: false, underline: false, strike: false, color: '#000000' },
  ...{ highlight: 'none', size: 11, font: 'Calibri', align: 'left' },
  ...{ before: 0, after: 8, line: 1.15, left: 0, first: 0 },
};
const CONSTANTS: Record<string, string> = {
  ...{ normal: 'style normal', title: 'style title', subtitle: 'style subtitle' },
  ...{ quote: 'style quote', caption: 'style caption', 'list bullet': 'style list bullet' },
  'list number': 'style list number',
  ...Object.fromEntries(
    Array.from({ length: 9 }, (_, i) => [`heading ${i + 1}`, `style heading${i + 1}`]),
  ),
};
const PENS: Record<string, string> = {
  ...{ none: 'no highlight', yellow: 'yellow', green: 'bright green', turquoise: 'turquoise' },
  ...{ pink: 'pink', blue: 'blue', red: 'red', gray: 'gray25' },
};
const ALIGNS: Record<string, string> = {
  left: 'align paragraph left',
  center: 'align paragraph center',
  right: 'align paragraph right',
  justify: 'align paragraph justify',
};
const byValue = (all: Record<string, string>, value: unknown) => {
  const found = Object.keys(all).find((one) => all[one] === value);
  if (!found) throw new Error(`Word doesn’t know ${String(value)}.`);
  return found;
};
const copied = <T>(value: T): T => JSON.parse(JSON.stringify(value)) as T;
const refuse = (why: string): never => {
  throw Object.assign(new Error(`Word: ${why}`), { errorNumber: -1708 });
};

/** Something of Word: what it has is asked for by a call, and set by assignment. */
function scripted(
  own: Record<string, { get?: () => unknown; set?: (value: never) => void }>,
  parts: Scripted = {},
): Scripted {
  return new Proxy({} as Scripted, {
    get(_, key) {
      if (typeof key === 'symbol') return undefined;
      if (key in parts) {
        const part = Object.getOwnPropertyDescriptor(parts, key);
        return part?.get ? part.get.call(parts) : part?.value;
      }
      const { get } = own[key] ?? {};
      return get ?? refuse(`there is no ${key}`);
    },
    has: (_, key) => key in parts || key in own,
    set(_, key, value) {
      const { set } = own[String(key)] ?? {};
      if (!set) refuse(`${String(key)} can’t be set`);
      (set as (value: unknown) => void)(value);
      return true;
    },
  });
}
/** The same of many things: a call gives a list. */
function ofAll(all: () => unknown[], atOnce: boolean): unknown {
  return new Proxy(() => undefined, {
    apply() {
      if (!atOnce) refuse('it can’t be asked of all at once');
      return all().map((one) => (one as () => unknown)());
    },
    get(_, key) {
      if (typeof key === 'symbol') return undefined;
      return ofAll(() => all().map((one) => (one as Scripted)[key]), atOnce);
    },
  });
}
function elements(
  all: () => Scripted[],
  atOnce: boolean,
  byName?: (name: string) => Scripted,
): unknown {
  return new Proxy([], {
    get(_, key) {
      if (typeof key === 'symbol') return undefined;
      if (key === 'length') return all().length;
      if (key === 'byName') return byName ?? refuse('they have no names');
      if (/^\d+$/.test(key)) return all()[Number(key)] ?? refuse(`there is no element ${key}`);
      return (ofAll(all, atOnce) as Scripted)[key];
    },
  });
}

/** The inside of a document in memory. */
interface Inside {
  styles: Map<string, Style>;
  lists: number;
  body: (
    | InsidePara
    | {
        header: boolean;
        rows: { cells: InsidePara[][]; mark?: { kind: string; author: string } }[];
      }
  )[];
  notes: {
    para: InsidePara;
    on: string;
    text: string;
    author: string;
    replies: { author: string; text: string }[];
  }[];
}
interface InsidePara {
  runs: {
    text: string;
    look: Look;
    link?: string;
    object?: boolean;
    mark?: { kind: string; author: string };
    was?: { look: Look; author: string };
  }[];
  style: string;
  item?: { depth: number; ordered: boolean; list: number };
  look: Look;
  mark?: { kind: string; author: string };
  was?: { style: string; item?: InsidePara['item']; look: Look; author: string };
}

export class MacWord {
  chars: Char[] = [];
  notes: Note[] = [];
  tracking = false;
  author = 'You';
  readOnly = false;
  protection = 'no document protection';
  story = 'main text story';
  selected = { start: 0, end: 0 };
  header = '';
  name = 'Lease.docx';
  full = 'Disk:Lease.docx';
  /** Another one that is open, and which one is in front. */
  others: { name: string; full: string }[] = [];
  front = 0;
  /** What was asked of it, for tests that count. */
  readonly asked: string[] = [];
  private lists = 0;
  private readonly styles: Map<string, Style>;
  private readonly unknowns: Required<MacUnknowns>;

  constructor(given: Given[] | MemoryDocument, unknowns: MacUnknowns = {}) {
    this.unknowns = {
      ...{ atOnce: true, deletedInText: true, rowEnds: true, copiesDeleted: true },
      ...{ fineColors: false, styleConstants: false },
      ...unknowns,
    };
    const doc = Array.isArray(given) ? documentWith(given) : given;
    const inside = doc as unknown as Inside;
    this.styles = new Map(copied([...inside.styles]));
    for (const node of inside.body)
      if (!('rows' in node) && !this.styles.has(node.style))
        this.styles.set(node.style, { look: {} });
    this.lists = inside.lists;
    this.tracking = doc.tracking;
    this.author = doc.author;
    const paras = new Map<InsidePara, Char[]>();
    for (const node of inside.body) {
      if (!('rows' in node)) {
        const own = this.charsOf(node, 'paragraph');
        paras.set(node, own);
        this.chars.push(...own);
        continue;
      }
      const table: Table = { header: node.header, style: 'Table Grid' };
      for (const { cells, mark } of node.rows) {
        const row: Char[] = [];
        for (const cell of cells)
          cell.forEach((para, i) => {
            const own = this.charsOf(para, i === cell.length - 1 ? 'cell' : 'paragraph');
            paras.set(para, own);
            row.push(...own);
          });
        row.push({ c: '\r', ends: 'row', look: {} });
        for (const char of row) {
          char.table = table;
          if (mark && char.ends) char[mark.kind === 'added' ? 'added' : 'deleted'] = mark.author;
        }
        this.chars.push(...row);
      }
    }
    for (const { para, on, text, author, replies } of inside.notes) {
      const own = paras.get(para)!;
      const shown = own.filter((char) => !char.deleted && !char.code && !char.ends);
      const from = Math.max(
        0,
        shown
          .map(({ c }) => c)
          .join('')
          .indexOf(on),
      );
      const [first, last] = [shown[from] ?? own[0], shown[from + on.length - 1] ?? own[0]];
      for (const one of [{ author, text }, ...replies])
        this.notes.push({ first, last, ...one, date: new Date(1.8e12 + this.notes.length * 1000) });
    }
  }
  private charsOf(para: InsidePara, ends: 'paragraph' | 'cell'): Char[] {
    const { runs, style, item, look, mark, was } = para;
    const chars = runs.flatMap((run): Char[] => {
      const marks = {
        ...(run.mark && { [run.mark.kind]: run.mark.author }),
        ...(run.was && { was: copied(run.was) }),
      };
      const own = [...(run.object ? '\u0002' : run.text)].flatMap((sign) =>
        [...Array(sign.length).keys()].map((i): Char => ({
          ...{ c: sign[i], look: copied(run.look), ...marks },
          ...(run.link && { link: run.link }),
        })),
      );
      return run.link ? this.fieldOf(own, run.link) : own;
    });
    const format = copied({ style, look, ...(item && { item }) });
    chars.push({
      ...{ c: '\r', ends, format, look: {} },
      ...(mark && { [mark.kind]: mark.author }),
      ...(was && {
        wasFormat: copied({
          format: { style: was.style, look: was.look, ...(was.item && { item: was.item }) },
          author: was.author,
        }),
      }),
    });
    return chars;
  }
  private fieldOf(own: Char[], link: string): Char[] {
    const { look, added, deleted } = own[0];
    const marks = { ...(added && { added }), ...(deleted && { deleted }) };
    const hidden = (c: string, code: Char['code']): Char => ({ c, look, code, ...marks });
    return [
      hidden('\u0013', 'begin'),
      ...[...` HYPERLINK "${link}" `].map((c) => hidden(c, 'code')),
      hidden('\u0014', 'between'),
      ...own,
      hidden('\u0015', 'end'),
    ];
  }

  // The text, and what it is made of.

  private text(start: number, end: number): string {
    return this.chars
      .slice(start, end)
      .filter((char) => !char.code && (this.unknowns.deletedInText || !char.deleted))
      .map(({ c, ends }) => (ends === 'cell' || ends === 'row' ? '\r\u0007' : c))
      .join('');
  }
  private paras(from = 0, to = this.chars.length): Para[] {
    const found: Para[] = [];
    let start = 0;
    this.chars.forEach((mark, i) => {
      if (!mark.ends) return;
      if (start < to && i + 1 > from) found.push({ start, end: i + 1, mark });
      start = i + 1;
    });
    return found;
  }
  /** The paragraph a place is in. */
  private paraAt(place: number): Para {
    const all = this.paras();
    return all.find(({ end }) => place < end) ?? all[all.length - 1];
  }
  private tables(): { table: Table; start: number; end: number }[] {
    const found: { table: Table; start: number; end: number }[] = [];
    this.chars.forEach(({ table }, i) => {
      if (!table) return;
      const last = found[found.length - 1];
      if (last?.table === table) last.end = i + 1;
      else found.push({ table, start: i, end: i + 1 });
    });
    return found;
  }
  /** The cells of a table, row by row. */
  private cells({ start, end }: { start: number; end: number }) {
    const cells: { row: number; column: number; start: number; end: number }[] = [];
    let [row, column, from] = [1, 1, start];
    for (let i = start; i < end; i++) {
      const { ends } = this.chars[i];
      if (ends === 'cell') cells.push({ row, column: column++, start: from, end: i + 1 });
      if (ends === 'row') [row, column] = [row + 1, 1];
      if (ends === 'cell' || ends === 'row') from = i + 1;
    }
    return cells;
  }
  private rowsOf(table: { start: number; end: number }) {
    const rows: { start: number; end: number }[] = [];
    let from = table.start;
    for (let i = table.start; i < table.end; i++)
      if (this.chars[i].ends === 'row') {
        rows.push({ start: from, end: i + 1 });
        from = i + 1;
      }
    return rows;
  }

  // What is done to it.

  private get isTracked() {
    return this.tracking ? { added: this.author } : {};
  }
  /** Takes characters out, or marks them. The very last mark stays. */
  private cut(start: number, end: number): number {
    let last = Math.min(end, this.chars.length - 1);
    const some = this.chars.slice(start, last);
    if (some.some(({ ends }) => ends === 'cell' || ends === 'row')) {
      const whole = this.tables().filter((one) => one.start < last && one.end > start);
      if (whole.some((one) => one.start < start || one.end > last))
        refuse('a part of a table can’t go like this');
    }
    for (let i = last - 1; i >= start; i--) {
      const char = this.chars[i];
      if (this.tracking && !char.added) char.deleted ??= this.author;
      else {
        this.chars.splice(i, 1);
        last--;
      }
    }
    return last;
  }
  private write(start: number, end: number, words: string) {
    const from = this.chars[start];
    const isText = (char?: Char) => char && !char.ends && !char.code;
    const before = this.chars[start - 1];
    // Words look like those they take the place of, or like those before them.
    const like =
      end > start && isText(from)
        ? from
        : isText(before)
          ? before
          : isText(from)
            ? from
            : undefined;
    const { mark } = this.paraAt(start);
    const at = this.cut(start, end);
    const look = copied(like?.look ?? {});
    const added = [...words].flatMap((sign) =>
      sign === '\r'
        ? [
            {
              ...{ c: '\r', ends: 'paragraph' as const, look: {}, ...this.isTracked },
              format: copied(mark.format!),
              ...(mark.table && { table: mark.table }),
            },
          ]
        : [...Array(sign.length).keys()].map((i): Char => ({
            ...{ c: sign[i], look: copied(look), ...this.isTracked },
            ...(mark.table && { table: mark.table }),
          })),
    );
    this.chars.splice(at, 0, ...added);
  }
  private keep(char: Char) {
    if (this.tracking && !char.added) char.was ??= { look: copied(char.look), author: this.author };
  }
  private keepFormat(mark: Char) {
    if (this.tracking && !mark.added)
      mark.wasFormat ??= { format: copied(mark.format!), author: this.author };
  }
  private lookAt(char: Char, format: Format): Required<Look> {
    const style = this.styles.get(format.style)?.look;
    return { ...PLAIN, ...style, ...format.look, ...char.look };
  }
  /** What all of some words have, or nothing. */
  private common(start: number, end: number, key: keyof Look): unknown {
    const values = this.paras(start, end).flatMap((para) => {
      const { format } = para.mark;
      if (!format) return [];
      const some = this.chars
        .slice(Math.max(start, para.start), Math.min(end, para.end - 1))
        .filter((char) => !char.deleted && !char.code && char.c.trim());
      return some.length
        ? some.map((char) => this.lookAt(char, format)[key])
        : [this.lookAt({ c: '', look: {} }, format)[key]];
    });
    return values.every((value) => value === values[0]) ? values[0] : undefined;
  }
  private setLetters(start: number, end: number, key: keyof Look, value: unknown) {
    for (const para of this.paras(start, end)) {
      const isAll = start <= para.start && end >= para.end - 1;
      const own = this.chars.slice(Math.max(start, para.start), Math.min(end, para.end - 1));
      for (const char of own) {
        this.keep(char);
        char.look = { ...char.look, [key]: value };
      }
      // An empty paragraph has the look of its end.
      if (isAll && !own.length && para.mark.format) {
        this.keepFormat(para.mark);
        para.mark.format.look = { ...para.mark.format.look, [key]: value };
      }
    }
  }
  private setPlace(start: number, end: number, key: keyof Look, value: unknown) {
    for (const { mark } of this.paras(start, end)) {
      if (!mark.format) continue;
      this.keepFormat(mark);
      mark.format.look = { ...mark.format.look, [key]: value };
    }
  }
  private setStyle(start: number, end: number, value: unknown) {
    const given = String(value);
    const key = Object.keys(CONSTANTS).find((one) => CONSTANTS[one] === given);
    const name = key ? [...this.styles].find(([, one]) => one.key === key)?.[0] : given;
    if (!name || !this.styles.has(name)) refuse(`there is no style ${given}`);
    for (const { start: from, end: to, mark } of this.paras(start, end)) {
      if (!mark.format) continue;
      this.keepFormat(mark);
      const { item } = mark.format;
      mark.format = { style: name!, look: {}, ...(item && { item }) };
      // What more than half of the words have besides their style goes with it.
      const own = this.chars.slice(from, to - 1);
      const shown = own.filter((char) => !char.deleted && !char.code);
      for (const one of Object.keys(PLAIN) as (keyof Look)[]) {
        if (shown.filter((char) => one in char.look).length * 2 <= shown.length) continue;
        for (const char of own) {
          const { [one]: _, ...rest } = char.look;
          char.look = rest;
        }
      }
      const list = /^list (bullet|number)$/.exec(this.styles.get(name!)!.key ?? '');
      if (list) this.join(from, { depth: 0, ordered: list[1] === 'number' });
    }
  }
  /** Puts the paragraph at a place into a list: that of the one before it, if it is of its kind. */
  private join(
    place: number,
    { depth, ordered }: { depth: number; ordered: boolean },
    list?: number,
  ) {
    const { mark } = this.paraAt(place);
    const before = place ? this.paraAt(place - 1).mark.format?.item : undefined;
    const own = list ?? (before?.ordered === ordered ? before.list : ++this.lists);
    mark.format!.item = { depth, ordered, list: own };
  }

  // Tracked changes.

  private changes(start = 0, end = this.chars.length) {
    const found: {
      kind: string;
      author: string;
      start: number;
      end: number;
      chars: Char[];
      about?: 'look' | 'format';
    }[] = [];
    this.chars.forEach((char, i) => {
      for (const kind of ['added', 'deleted'] as const) {
        const author = char[kind];
        if (!author) continue;
        const last = [...found].reverse().find((one) => one.kind === kind && !one.about);
        if (last && last.end === i && last.author === author) {
          last.end++;
          last.chars.push(char);
        } else found.push({ kind, author, start: i, end: i + 1, chars: [char] });
      }
      if (char.was) {
        const last = [...found].reverse().find((one) => one.about === 'look');
        if (last && last.end === i) {
          last.end++;
          last.chars.push(char);
        } else {
          const { author } = char.was;
          found.push({ kind: 'looks', author, start: i, end: i + 1, chars: [char], about: 'look' });
        }
      }
      if (char.wasFormat) {
        const { start: from, end: to } = this.paraAt(i);
        const { author } = char.wasFormat;
        found.push({ kind: 'looks', author, start: from, end: to, chars: [char], about: 'format' });
      }
    });
    return found.filter((one) => one.start < end && one.end > start);
  }
  private settle(change: ReturnType<MacWord['changes']>[number], accept: boolean) {
    const { kind, chars, about } = change;
    for (const char of chars) {
      if (about === 'look') {
        if (!accept) char.look = char.was!.look;
        delete char.was;
      } else if (about === 'format') {
        if (!accept) char.format = char.wasFormat!.format;
        delete char.wasFormat;
      } else {
        const stays = (kind === 'added') === accept;
        delete char[kind as 'added' | 'deleted'];
        if (!stays) this.chars.splice(this.chars.indexOf(char), 1);
      }
    }
    if (!this.chars.length || !this.chars[this.chars.length - 1].ends)
      this.chars.push({
        c: '\r',
        ends: 'paragraph',
        look: {},
        format: { style: 'Normal', look: {} },
      });
    // A table can't be the last thing there is.
    if (this.chars[this.chars.length - 1].table)
      this.chars.push({
        c: '\r',
        ends: 'paragraph',
        look: {},
        format: { style: 'Normal', look: {} },
      });
  }

  // As scripts see it.

  private rgb(hex: string): number[] {
    const own = [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16));
    return this.unknowns.fineColors ? own.map((one) => one * 257) : own;
  }
  private hex(value: number[]): string {
    const own = this.unknowns.fineColors ? value.map((one) => Math.round(one / 257)) : value;
    return `#${own.map((one) => Math.min(255, one).toString(16).padStart(2, '0')).join('')}`.toUpperCase();
  }
  private font(start: number, end: number): Scripted {
    const plain = (key: keyof Look, none: unknown = null) => ({
      get: () => this.common(start, end, key) ?? none,
      set: (value: never) => this.setLetters(start, end, key, value),
    });
    return scripted({
      bold: plain('bold'),
      italic: plain('italic'),
      strikeThrough: plain('strike'),
      fontSize: plain('size', 9999999),
      name: plain('font', ''),
      eastAsianName: plain('font', ''),
      underline: {
        get: () => {
          const own = this.common(start, end, 'underline');
          return own === undefined ? null : own ? 'underline single' : 'underline none';
        },
        set: (value: never) => this.setLetters(start, end, 'underline', value !== 'underline none'),
      },
      color: {
        get: () => {
          const own = this.common(start, end, 'color') as string | undefined;
          return own === undefined ? null : this.rgb(own);
        },
        set: (value: never) => this.setLetters(start, end, 'color', this.hex(value)),
      },
    });
  }
  private placing(start: number, end: number, left: string): Scripted {
    const number = (key: keyof Look, by = 1) => ({
      get: () => Number(this.common(start, end, key) ?? 9999999) * by,
      set: (value: never) => this.setPlace(start, end, key, Math.round((value / by) * 100) / 100),
    });
    return scripted(
      {
        spaceBefore: number('before'),
        spaceAfter: number('after'),
        lineSpacing: number('line', 12),
        firstLineIndent: number('first'),
        [left]: number('left'),
        lineSpacingRule: { get: () => 'line space multiple', set: () => undefined },
        alignment: {
          get: () => ALIGNS[String(this.common(start, end, 'align'))] ?? null,
          set: (value: never) => this.setPlace(start, end, 'align', byValue(ALIGNS, value)),
        },
      },
      { place: { start, end } },
    );
  }
  private listing(start: number, end: number): Scripted {
    const itemAt = () => this.paraAt(start).mark.format?.item;
    return scripted(
      {
        listType: {
          get: () => {
            const item = itemAt();
            return !item
              ? 'list no numbering'
              : item.ordered
                ? 'list simple numbering'
                : 'list bullet';
          },
        },
        listString: { get: () => this.signAt(start) },
        listLevelNumber: {
          get: () => (itemAt()?.depth ?? 0) + 1,
          set: (value: never) => {
            for (const { mark } of this.paras(start, end))
              if (mark.format?.item) {
                this.keepFormat(mark);
                mark.format.item = { ...mark.format.item, depth: value - 1 };
              }
          },
        },
      },
      {
        get listTemplate() {
          return { list: itemAt()?.list };
        },
        place: { start, end },
      },
    );
  }
  private signAt(place: number): string {
    const target = this.paraAt(place).mark;
    if (!target.format?.item) return '';
    const counts = new Map<number, number[]>();
    for (const { mark } of this.paras()) {
      const { item } = mark.format ?? {};
      if (!item || mark.deleted) continue;
      const own = counts.get(item.list) ?? [];
      counts.set(item.list, own);
      own.length = Math.min(own.length, item.depth + 1);
      own[item.depth] = (own[item.depth] ?? 0) + 1;
      if (mark !== target) continue;
      if (!item.ordered) return ['\uf0b7', 'o', '\uf0a7'][item.depth % 3];
      const n = own[item.depth];
      const letter = String.fromCharCode(96 + ((n - 1) % 26) + 1);
      return `${[n, letter, ['i', 'ii', 'iii', 'iv', 'v', 'vi', 'vii', 'viii', 'ix', 'x'][n - 1] ?? n][item.depth % 3]}.`;
    }
    return '';
  }
  private styleName(start: number, end: number): string | null {
    const names = new Set(this.paras(start, end).map(({ mark }) => mark.format?.style));
    if (names.size !== 1) return null;
    const [name] = names;
    const { key } = this.styles.get(name!) ?? {};
    return this.unknowns.styleConstants && key && CONSTANTS[key] ? CONSTANTS[key] : name!;
  }
  range(start: number, end: number): Scripted {
    if (!(start >= 0 && end >= start && end <= this.chars.length))
      refuse(`there is nothing from ${start} to ${end}`);
    const { atOnce } = this.unknowns;
    const within = <T extends { start: number; end: number }>(all: T[]) =>
      all.filter((one) => one.start < end && one.end > start);
    // Everything is worked out when it is asked for.
    const parts: Scripted = {};
    const part = (name: string, get: () => unknown) =>
      Object.defineProperty(parts, name, { get, enumerable: true, configurable: true });
    part('fontObject', () => this.font(start, end));
    part('paragraphFormat', () => this.placing(start, end, 'paragraphFormatLeftIndent'));
    part('listFormat', () => this.listing(start, end));
    part('paragraphs', () =>
      elements(() => this.paras(start, end).map((one) => this.paragraph(one)), atOnce),
    );
    part('revisions', () =>
      elements(() => this.changes(start, end).map((one) => this.revision(one)), atOnce),
    );
    part('fields', () =>
      elements(() => within(this.fields()).map((one) => this.field(one)), atOnce),
    );
    part('cells', () =>
      elements(
        () => within(this.tables().flatMap((one) => this.cells(one))).map((one) => this.cell(one)),
        atOnce,
      ),
    );
    part('formattedText', () => ({ start, end }));
    part('place', () => ({ start, end }));
    const range = scripted(
      {
        content: {
          get: () => this.text(start, end),
          set: (value: never) => this.write(start, end, value),
        },
        startOfContent: { get: () => start },
        endOfContent: { get: () => end },
        storyType: { get: () => 'main text story' },
        style: {
          get: () => this.styleName(start, end),
          set: (value: never) => this.setStyle(start, end, value),
        },
        highlightColorIndex: {
          get: () => {
            const own = this.common(start, end, 'highlight') as string | undefined;
            return own === undefined ? null : PENS[own];
          },
          set: (value: never) => this.setLetters(start, end, 'highlight', byValue(PENS, value)),
        },
        formattedText: { set: (value: never) => this.paste(start, end, value) },
        paragraphFormat: { set: (value: never) => this.formatLike(start, end, value) },
      },
      parts,
    );
    return range;
  }
  /** Formatted text of another place. */
  private paste(start: number, end: number, from: { start: number; end: number }) {
    if (end > start) refuse('only a place can take formatted text here');
    const tables = new Map<Table, Table>();
    const lists = new Map<number, number>();
    const own = this.chars
      .slice(from.start, from.end)
      .filter((char) => this.unknowns.copiesDeleted || !char.deleted)
      .map((char): Char => {
        const { table, added: _, deleted: __, was: ___, wasFormat: ____, ...rest } = char;
        if (table && !tables.has(table)) tables.set(table, { ...table });
        const one: Char = { ...copied(rest), ...this.isTracked };
        if (one.format?.item) {
          const { list } = one.format.item;
          if (!lists.has(list)) lists.set(list, list);
        }
        return table ? { ...one, table: tables.get(table)! } : one;
      });
    this.chars.splice(start, 0, ...own);
  }
  private formatLike(start: number, end: number, from: { place?: { start: number } }) {
    // It is given another paragraph's format, by where that is.
    const other = this.paraAt((from as unknown as { place: { start: number } }).place.start).mark
      .format!;
    for (const { mark } of this.paras(start, end)) {
      this.keepFormat(mark);
      mark.format = copied(other);
    }
  }
  private paragraph({ start, end, mark }: Para): Scripted {
    const own = this.range(start, end);
    const { format } = mark;
    const { level } = this.styles.get(format?.style ?? '') ?? {};
    const place = this.placing(start, end, 'paragraphLeftIndent');
    return new Proxy(
      scripted(
        {
          style: {
            get: () => this.styleName(start, end),
            set: (value: never) => this.setStyle(start, end, value),
          },
          outlineLevel: {
            get: () => (level ? `outline level${level}` : 'outline level body text'),
          },
        },
        { textObject: own },
      ),
      {
        get: (one, key) =>
          ['style', 'outlineLevel', 'textObject'].includes(String(key))
            ? one[String(key)]
            : place[String(key)],
      },
    );
  }
  private revision(change: ReturnType<MacWord['changes']>[number]): Scripted {
    const { kind, author, start, end, about } = change;
    return scripted(
      {
        revisionType: {
          get: () =>
            about === 'format'
              ? 'revision paragraph property'
              : about
                ? 'revision property'
                : kind === 'added'
                  ? 'revision insert'
                  : 'revision delete',
        },
        author: { get: () => author },
      },
      { textObject: this.range(start, end), change },
    );
  }
  private fields() {
    const found: { start: number; end: number; between: number }[] = [];
    let start = 0;
    let between = 0;
    this.chars.forEach(({ code }, i) => {
      if (code === 'begin') start = i;
      if (code === 'between') between = i;
      if (code === 'end') found.push({ start, end: i + 1, between });
    });
    return found;
  }
  private field({
    start,
    end,
    between,
  }: {
    start: number;
    end: number;
    between: number;
  }): Scripted {
    return scripted(
      {},
      {
        fieldCode: this.range(start + 1, between),
        resultRange: this.range(between + 1, end - 1),
      },
    );
  }
  private cell({
    row,
    column,
    start,
    end,
  }: {
    row: number;
    column: number;
    start: number;
    end: number;
  }): Scripted {
    return scripted(
      {
        rowIndex: { get: () => row },
        columnIndex: { get: () => column },
      },
      { textObject: this.range(start, end) },
    );
  }
  private table(index: number): Scripted {
    const own = () => this.tables()[index] ?? refuse('there is no such table');
    const { atOnce } = this.unknowns;
    const word = this;
    return scripted(
      { style: { get: () => own().table.style } },
      {
        get textObject() {
          return word.range(own().start, own().end);
        },
        get rows() {
          return elements(
            () =>
              word.rowsOf(own()).map(({ start, end }, row) =>
                scripted(
                  {
                    headingFormat: {
                      get: () => (row ? false : own().table.header),
                      set: (value: never) => (own().table.header = value),
                    },
                  },
                  { textObject: word.range(start, end), row: { index, row } },
                ),
              ),
            atOnce,
          );
        },
        get columns() {
          const count = Math.max(...word.cells(own()).map(({ column }) => column));
          return elements(
            () =>
              Array.from({ length: count }, (_, column) =>
                scripted({}, { column: { index, column: column + 1 } }),
              ),
            atOnce,
          );
        },
        borderOptions: scripted({ enableBorders: { set: () => undefined } }),
        index,
      },
    );
  }
  private note(note: Note): Scripted {
    const at = (char: Char) => this.chars.indexOf(char);
    return scripted(
      { author: { get: () => note.author }, dateValue: { get: () => note.date } },
      {
        commentText: scripted({ content: { get: () => note.text } }),
        scope: scripted({
          startOfContent: { get: () => at(note.first) },
          endOfContent: { get: () => at(note.last) + 1 },
        }),
        note,
      },
    );
  }
  private newCell(table: Table, words = ''): Char[] {
    const format: Format = { style: this.normal, look: {} };
    return [
      ...[...words].map((c): Char => ({ c, look: {}, table, ...this.isTracked })),
      { c: '\r', ends: 'cell', format, look: {}, table, ...this.isTracked },
    ];
  }
  private get normal() {
    return [...this.styles].find(([, { key }]) => key === 'normal')![0];
  }
  private remove(what: Scripted) {
    // Each kind of thing only has what it has.
    const of = <T>(key: string): T | undefined => (key in what ? (what[key] as T) : undefined);
    const place = of<{ start: number; end: number }>('place');
    const row = of<{ index: number; row: number }>('row');
    const column = of<{ index: number; column: number }>('column');
    const note = of<Note>('note');
    const index = of<number>('index');
    if (note) return void this.notes.splice(this.notes.indexOf(note), 1);
    if (row) {
      const { start, end } = this.rowsOf(this.tables()[row.index])[row.row];
      return this.removeRow(start, end);
    }
    if (column) {
      const own = this.cells(this.tables()[column.index]).filter(
        (one) => one.column === column.column,
      );
      for (const { start, end } of own.reverse()) this.chars.splice(start, end - start);
      return;
    }
    if (index !== undefined) {
      const own = this.tables()[index];
      for (const { start, end } of this.rowsOf(own).reverse()) this.removeRow(start, end);
      return;
    }
    if (place) this.cut(place.start, place.end);
  }
  private removeRow(start: number, end: number) {
    const own = this.chars.slice(start, end);
    const isNew = own[own.length - 1].added;
    if (!this.tracking || isNew) return void this.chars.splice(start, end - start);
    for (const char of own) {
      if (char.added && !char.ends) this.chars.splice(this.chars.indexOf(char), 1);
      else char.deleted ??= this.author;
    }
  }

  private get document(): Scripted {
    const { atOnce } = this.unknowns;
    const word = this;
    return scripted(
      {
        name: { get: () => this.name },
        fullName: { get: () => this.full },
        readOnly: { get: () => this.readOnly },
        protectionType: { get: () => this.protection },
        trackRevisions: {
          get: () => this.tracking,
          set: (value: never) => (this.tracking = value),
        },
      },
      {
        get textObject() {
          return word.range(0, word.chars.length);
        },
        get paragraphs() {
          return elements(
            () =>
              word
                .paras()
                .filter(({ mark }) => word.unknowns.rowEnds || mark.ends !== 'row')
                .map((one) => word.paragraph(one)),
            atOnce,
          );
        },
        get tables() {
          return elements(() => word.tables().map((_, i) => word.table(i)), atOnce);
        },
        get wordComments() {
          return elements(() => word.notes.map((one) => word.note(one)), atOnce);
        },
        sections: [{}],
        ...{ footnotes: [], endnotes: [], shapes: [], inlineShapes: [] },
      },
    );
  }
  /** Word itself. */
  readonly app: Scripted = this.application();
  private application(): Scripted {
    const word = this;
    const other = ({ name, full }: { name: string; full: string }) =>
      scripted({ name: { get: () => name }, fullName: { get: () => full } });
    const documents = () => [this.document, ...this.others.map(other)];
    const place = (one: Scripted) => (one as { place: { start: number; end: number } }).place;
    const parts: Scripted = {
      get activeDocument() {
        return documents()[word.front];
      },
      get documents() {
        return elements(documents, word.unknowns.atOnce, (name) => {
          const own = documents().find((one) => (one.fullName as () => string)() === name);
          return own ?? refuse(`there is no document ${name}`);
        });
      },
      selection: scripted({
        selectionStart: {
          get: () => word.selected.start,
          set: (value: never) =>
            (word.selected = { start: value, end: Math.max(value, word.selected.end) }),
        },
        selectionEnd: {
          get: () => word.selected.end,
          set: (value: never) =>
            (word.selected = { start: Math.min(value, word.selected.start), end: value }),
        },
        storyType: { get: () => word.story },
      }),
      createRange: (_: Scripted, { start, end }: { start: number; end: number }) =>
        word.range(start, end),
      delete: (what: Scripted) => word.remove(what),
      accept: (one: { change: ReturnType<MacWord['changes']>[number] }) =>
        word.settle(one.change, true),
      reject: (one: { change: ReturnType<MacWord['changes']>[number] }) =>
        word.settle(one.change, false),
      getHeader: () => ({ textObject: scripted({ content: { get: () => `${word.header}\r` } }) }),
      getFooter: () => ({ textObject: scripted({ content: { get: () => '\r' } }) }),
      removeNumbers: (list: Scripted) => {
        const { start, end } = place(list);
        for (const { mark } of word.paras(start, end))
          if (mark.format) {
            word.keepFormat(mark);
            delete mark.format.item;
          }
      },
      applyBulletDefault: (list: Scripted) => word.startList(place(list), false),
      applyNumberDefault: (list: Scripted) => word.startList(place(list), true),
      applyListFormatTemplate: (
        list: Scripted,
        {
          listTemplate,
          continuePreviousList,
        }: { listTemplate: { list?: number }; continuePreviousList: boolean },
      ) => {
        const { start, end } = place(list);
        const from = [...word.paras()].find(
          ({ mark }) => mark.format?.item?.list === listTemplate.list,
        );
        if (!from || !continuePreviousList) refuse('there is no such list');
        const { ordered } = from!.mark.format!.item!;
        for (const { mark } of word.paras(start, end)) {
          word.keepFormat(mark);
          mark.format!.item = { depth: 0, ordered, list: listTemplate.list! };
        }
      },
      getCellFromTable: (table: Scripted, { row, column }: { row: number; column: number }) => {
        const own = word.tables()[(table as { index: number }).index];
        const cell = word.cells(own).find((one) => one.row === row && one.column === column);
        if (!cell) return refuse(`there is no cell ${row}, ${column}`);
        // Its text, without its end.
        return { textObject: word.range(cell.start, cell.end - 1) };
      },
      splitTable: (table: Scripted, { row }: { row: number }) => {
        const own = word.tables()[(table as { index: number }).index];
        if (row !== 1) refuse('only at the first row here');
        const format: Format = { style: word.normal, look: {} };
        word.chars.splice(own.start, 0, {
          c: '\r',
          ends: 'paragraph',
          format,
          look: {},
          ...word.isTracked,
        });
      },
      insertRows: (
        _: Scripted,
        { position, numberOfRows }: { position: string; numberOfRows: number },
      ) => {
        const table = word
          .tables()
          .find(({ start, end }) => word.selected.start >= start && word.selected.start < end);
        if (!table) return refuse('the cursor is in no table');
        const row = word.rowsOf(table).find(({ end }) => word.selected.start < end)!;
        const count = word.cells({ ...row }).length;
        const own = Array.from({ length: numberOfRows }, () => [
          ...Array.from({ length: count }, () => word.newCell(table.table)).flat(),
          { c: '\r', ends: 'row' as const, look: {}, table: table.table, ...word.isTracked },
        ]).flat();
        word.chars.splice(position === 'below' ? row.end : row.start, 0, ...own);
      },
      insertColumns: (_: Scripted, { position }: { position: string }) => {
        const table = word
          .tables()
          .find(({ start, end }) => word.selected.start >= start && word.selected.start < end);
        if (!table) return refuse('the cursor is in no table');
        const cells = word.cells(table);
        const { column } = cells.find(({ end }) => word.selected.start < end)!;
        for (const { start, end } of cells.filter((one) => one.column === column).reverse()) {
          const own = word.newCell(table.table).map(({ added: _added, ...char }) => char);
          word.chars.splice(position === 'insert on the right' ? end : start, 0, ...own);
        }
      },
      make: ({
        new: kind,
        at,
        withProperties,
      }: {
        new: string;
        at: Scripted;
        withProperties: Record<string, never>;
      }) => {
        if (kind === 'wordComment') {
          const { start, end } = place(at);
          const note: Note = {
            ...{ first: word.chars[start], last: word.chars[Math.max(start, end - 1)] },
            ...{ text: withProperties.commentText, author: word.author },
            date: new Date(1.9e12 + word.notes.length * 1000),
          };
          // They are counted by where they are.
          const before = word.notes.filter((one) => word.chars.indexOf(one.first) <= start).length;
          word.notes.splice(before, 0, note);
        } else if (kind === 'hyperlinkObject') {
          const { start, end } = place(at);
          const own = word.chars.slice(start, end);
          for (const char of own) char.link = withProperties.hyperlinkAddress;
          word.chars.splice(
            start,
            end - start,
            ...word.fieldOf(own, withProperties.hyperlinkAddress),
          );
        } else if (kind === 'table') {
          const { textObject, numberOfRows, numberOfColumns } = withProperties as unknown as {
            textObject: Scripted;
            numberOfRows: number;
            numberOfColumns: number;
          };
          const { start } = place(textObject);
          if (word.chars[start].table) refuse('a table can’t be made in a table here');
          if (start && !word.chars[start - 1].ends) refuse('a table begins a line here');
          // Two tables that touch are one.
          const { table = { header: false, style: 'Table Normal' } } = word.chars[start - 1] ?? {};
          const row = () => [
            ...Array.from({ length: numberOfColumns }, () => word.newCell(table)).flat(),
            { c: '\r', ends: 'row' as const, look: {}, table, ...word.isTracked },
          ];
          word.chars.splice(start, 0, ...Array.from({ length: numberOfRows }, row).flat());
        } else refuse(`it can’t make a ${kind}`);
      },
    };
    return new Proxy(scripted({}, parts), {
      get: (one, key) => {
        word.asked.push(String(key));
        return one[String(key)];
      },
    });
  }
  private startList({ start, end }: { start: number; end: number }, ordered: boolean) {
    const list = ++this.lists;
    for (const { mark } of this.paras(start, end))
      if (mark.format) {
        this.keepFormat(mark);
        mark.format.item = { depth: 0, ordered, list };
      }
  }
  /** What AppleScript is told: a style by its name. */
  say(script: string) {
    const [, start, end, name] =
      /^tell application "Microsoft Word" to set style of \(create range active document start (\d+) end (\d+)\) to "(.*)"$/.exec(
        script,
      ) ?? [];
    if (name) return this.setStyle(Number(start), Number(end), name.replace(/\\(.)/g, '$1'));
    const [, index, style] =
      /^tell application "Microsoft Word" to set style of table (\d+) of active document to "(.*)"$/.exec(
        script,
      ) ?? [];
    if (!style) return refuse(`it doesn’t understand ${script}`);
    this.tables()[Number(index) - 1].table.style = style;
  }

  /** The words of the paragraphs that are seen, with what is tracked in them. */
  markup(): string[] {
    return this.paras().flatMap(({ start, end, mark }) => {
      if (mark.ends === 'row') return [];
      const own = this.chars.slice(start, end - 1).filter(({ code }) => !code);
      let words = '';
      let open = '';
      for (const { c, added, deleted } of own) {
        const sign = deleted ? '-' : added ? '+' : '';
        if (sign !== open) {
          if (open) words += `${open}]`;
          if (sign) words += `[${sign}`;
          open = sign;
        }
        words += c;
      }
      return [`${words}${open ? `${open}]` : ''}${mark.deleted ? ' ¶-' : mark.added ? ' ¶+' : ''}`];
    });
  }
}

const source = (file: string) => {
  const text = readFileSync(`offline/mac/${file}`, 'utf8');
  // What the helper only calls a refusal: the reason, to find a mistake by.
  return process.env.WHY
    ? text.replace(': WD_REFUSED;', ": WD_REFUSED + ' ' + error.stack;")
    : text;
};
/** The helper of the separate window, put together as the build does, with this Word. */
export function macHelper(word: MacWord, clock = { now: () => Date.now() }) {
  const run = runInNewContext(`${source('office-mac.js')}\n${source('document-mac.js')}\nword`, {
    ObjC: { import: () => undefined },
    Date: { now: () => clock.now() },
    Application: {
      currentApplication: () => ({ runScript: (script: string) => word.say(script) }),
    },
  }) as (app: unknown, q: object) => unknown;
  /** What goes to it and comes from it is text. */
  return (q: object): unknown =>
    JSON.parse(
      JSON.stringify(run(word.app, JSON.parse(JSON.stringify(q)) as object) ?? null),
    ) as unknown;
}
interface Read {
  guard: unknown;
  open: unknown[];
  info: DocumentInfo;
  next: number | null;
}
const withoutNulls = <T>(value: T): T =>
  JSON.parse(JSON.stringify(value, (_, one: unknown) => (one === null ? undefined : one))) as T;
/** The document of this Word, by way of the helper. */
export function macDocument(word: MacWord): DocumentAccess & { read: () => DocumentInfo } {
  const helper = macHelper(word);
  const guard = [word.name, word.full];
  const read = () => {
    const first = helper({ op: 'document' }) as Read;
    for (let { next } = first; next;) {
      const more = helper({ op: 'document', from: next }) as Read;
      first.info.paragraphs.push(...more.info.paragraphs);
      ({ next } = more);
    }
    return withoutNulls({ ...first.info, id: 'mac' });
  };
  return {
    read,
    overview: () => Promise.resolve(read()),
    run: (steps: Step[], _: string, track: boolean) => {
      const replies: Reply[] = [];
      let failed: string | undefined;
      do {
        const own = helper({
          ...{ op: 'documentRun', guard, track },
          steps: steps.slice(replies.length),
        }) as { replies: Reply[]; failed: string | null };
        replies.push(...own.replies);
        failed = own.failed ?? undefined;
        if (!own.replies.length) break;
      } while (replies.length < steps.length && !failed);
      return Promise.resolve({ replies, ...(failed && { failed }) });
    },
  };
}
