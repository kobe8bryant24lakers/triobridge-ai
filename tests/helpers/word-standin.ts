// A Word over a text in which every character has its place: the ends of paragraphs, cells and rows,
// what tracked changes delete, and the code of fields. The helpers of the separate window are run
// against it, on a Mac in the words of its scripting and on Windows in those of its objects.
import type { Given, MemoryDocument } from '../../src/document/memory';
import type { Look } from '../../src/document/types';
import { documentWith } from './document';

/** What isn't documented about the real Word. */
export interface Unknowns {
  /** What a tracked change deletes is in the text it gives. The ends of cells and rows always are. */
  deletedInText?: boolean;
  /** The end of a row is one of the paragraphs. */
  rowEnds?: boolean;
  /** Formatted text comes with what is deleted in it. */
  copiesDeleted?: boolean;
  /** Tracked, new words stand before those whose place they take, as in Word 16.115 for Mac. */
  newFirst?: boolean;
  /** A paragraph whose mark is deleted is a part of the next one, as in Word 16.115 for Mac. */
  joinsDeleted?: boolean;
}

export interface Format {
  style: string;
  look: Look;
  item?: { depth: number; ordered: boolean; list: number };
}
export interface Char {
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
export interface Table {
  header: boolean;
  style: string;
  /** Its deletion is told as a change of its looks as well, until that is settled. */
  isSettled?: boolean;
}
export interface Style {
  key?: string;
  level?: number;
  look: Look;
}
export interface Note {
  first: Char;
  last: Char;
  text: string;
  author: string;
  date: Date;
  resolved?: boolean;
  /** The one it answers. */
  parent?: Note;
}
export interface Para {
  start: number;
  end: number;
  mark: Char;
}
const PLAIN: Required<Look> = {
  ...{ bold: false, italic: false, underline: false, strike: false, color: '#000000' },
  ...{ highlight: 'none', size: 11, font: 'Calibri', align: 'left' },
  ...{ before: 0, after: 8, line: 1.15, left: 0, first: 0 },
};
/** Its styles for lists. Each has a level of its own, and there are no others in it. */
const LIST_STYLES = ['List Bullet', 'List Number'].flatMap((name) =>
  ['', ' 2', ' 3', ' 4', ' 5'].map((level) => name + level),
);
export const copied = <T>(value: T): T => JSON.parse(JSON.stringify(value)) as T;
export const refuse = (why: string): never => {
  throw Object.assign(new Error(`Word: ${why}`), { errorNumber: -1708 });
};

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

/** From one place to another. */
export interface Place {
  start: number;
  end: number;
}

export class WordStandIn {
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
  lists = 0;
  /** Lists whose items all stand on one level: those of its styles, and of its ways of 1997. */
  readonly flat = new Set<number>();
  /** The one list of each of its styles, which goes on wherever they are used. */
  private readonly ofStyles = new Map<string, number>();
  readonly styles: Map<string, Style>;
  readonly known: Required<Unknowns>;

  constructor(given: Given[] | MemoryDocument, unknowns: Unknowns = {}) {
    this.known = {
      ...{ deletedInText: true, rowEnds: true, copiesDeleted: true, newFirst: true },
      joinsDeleted: true,
      ...unknowns,
    };
    const doc = Array.isArray(given) ? documentWith(given) : given;
    const inside = doc as unknown as Inside;
    this.styles = new Map(copied([...inside.styles]));
    for (const node of inside.body)
      if (!('rows' in node) && !this.styles.has(node.style))
        this.styles.set(node.style, { look: {} });
    for (const name of ['List Paragraph', ...LIST_STYLES])
      if (!this.styles.has(name)) this.styles.set(name, { look: {} });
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
      let parent: Note | undefined;
      for (const one of [{ author, text }, ...replies]) {
        const date = new Date(1.8e12 + this.notes.length * 1000);
        const note: Note = { first, last, ...one, date, ...(parent && { parent }) };
        this.notes.push(note);
        parent ??= note;
      }
    }
  }
  charsOf(para: InsidePara, ends: 'paragraph' | 'cell'): Char[] {
    const { runs, style, item = this.itemOf(para.style), look, mark, was } = para;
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
  fieldOf(own: Char[], link: string): Char[] {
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

  /** It shows the text as it was before all tracked changes. */
  showsOriginal = false;
  text(start: number, end: number, deletedInText = this.known.deletedInText): string {
    const isCell = ({ ends }: Char) => ends === 'cell' || ends === 'row';
    if (this.showsOriginal) deletedInText = true;
    return this.chars
      .slice(start, end)
      .filter((char) => !this.showsOriginal || !char.added)
      .filter((char) => !char.code && (deletedInText || !char.deleted || isCell(char)))
      .map(({ c, ends }) => (ends === 'cell' || ends === 'row' ? '\r\u0007' : c))
      .join('');
  }
  paras(from = 0, to = this.chars.length): Para[] {
    const found: Para[] = [];
    let start = 0;
    this.chars.forEach((mark, i) => {
      if (!mark.ends) return;
      if (start < to && i + 1 > from) found.push({ start, end: i + 1, mark });
      start = i + 1;
    });
    return found;
  }
  /** The paragraphs as Word counts them. */
  counted(from = 0, to = this.chars.length): Para[] {
    if (!this.known.joinsDeleted) return this.paras(from, to);
    let start: number | undefined;
    return this.paras().flatMap((one) => {
      start ??= one.start;
      if (one.mark.deleted && one.mark.ends === 'paragraph') return [];
      const own = { ...one, start };
      start = undefined;
      return own.start < to && own.end > from ? [own] : [];
    });
  }
  /** The paragraph a place is in. */
  paraAt(place: number): Para {
    const all = this.paras();
    return all.find(({ end }) => place < end) ?? all[all.length - 1];
  }
  tables(): { table: Table; start: number; end: number }[] {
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
  cells({ start, end }: { start: number; end: number }) {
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
  rowsOf(table: { start: number; end: number }) {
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

  get isTracked() {
    return this.tracking ? { added: this.author } : {};
  }
  /** Takes characters out, or marks them. The very last mark stays. */
  cut(start: number, end: number): number {
    let last = Math.min(end, this.chars.length - 1);
    const some = this.chars.slice(start, last);
    if (some.some(({ ends }) => ends === 'cell' || ends === 'row')) {
      const whole = this.tables().filter((one) => one.start < last && one.end > start);
      if (whole.some((one) => one.start < start || one.end > last))
        refuse('a part of a table can’t go like this');
    }
    // Of a table on its own only the words go.
    const isTable = this.tables().some((one) => one.start === start && one.end === end);
    // A paragraph with words, right before a table that stays, keeps its mark.
    const stuck = this.paras(start, last)
      .filter(({ start: from, end: to, mark }) => {
        const next = this.chars[to]?.table;
        return mark.ends === 'paragraph' && !mark.table && next && to <= last && from < to - 1;
      })
      .filter(({ end: to }) => {
        const next = this.tables().find((one) => one.start === to);
        return next && next.end > last;
      })
      .map(({ end: to }) => to - 1);
    // From one mark to another one, that one stays.
    const [from, to] = [this.chars[start], this.chars[last - 1]].map((char) => char?.ends);
    if (last - start > 1 && from === 'paragraph' && to === 'paragraph') stuck.push(last - 1);
    for (let i = last - 1; i >= start; i--) {
      if (stuck.includes(i) || (isTable && this.chars[i].ends)) continue;
      const char = this.chars[i];
      if (this.tracking && !char.added) {
        const isJoined = !char.deleted && last - start === 1;
        char.deleted ??= this.author;
        if (isJoined) this.joinAs(char, i);
      } else {
        this.chars.splice(i, 1);
        last--;
      }
    }
    // Two tables with nothing between them are one.
    const [table, next] = [this.chars[start - 1]?.table, this.chars[start]?.table];
    if (table && next) for (const char of this.chars) if (char.table === next) char.table = table;
    return last;
  }
  /**
   * Where only a mark is deleted, what follows goes on with the words before it, and looks like
   * them. An empty paragraph just goes.
   */
  private joinAs({ ends, format }: Char, at: number) {
    const isEmpty = at === 0 || Boolean(this.chars[at - 1].ends);
    if (ends !== 'paragraph' || isEmpty || !this.known.joinsDeleted) return;
    const next = this.chars.slice(at + 1).find((char) => char.ends && !char.deleted);
    if (next?.ends !== 'paragraph' || next.added) return;
    const was = next.wasFormat?.format ?? next.format!;
    next.format = copied(format!);
    if (JSON.stringify(was) === JSON.stringify(format)) delete next.wasFormat;
    else next.wasFormat = { format: was, author: this.author };
  }
  write(start: number, end: number, words: string) {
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
    // An empty cell keeps the look for what is written in it.
    const look = copied(like?.look ?? (from?.ends === 'cell' ? from.look : {}));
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
    this.chars.splice(this.known.newFirst ? start : at, 0, ...added);
  }
  keep(char: Char) {
    if (this.tracking && !char.added) char.was ??= { look: copied(char.look), author: this.author };
  }
  keepFormat(mark: Char) {
    if (this.tracking && !mark.added)
      mark.wasFormat ??= { format: copied(mark.format!), author: this.author };
  }
  lookAt(char: Char, format: Format): Required<Look> {
    const style = this.styles.get(format.style)?.look;
    return { ...PLAIN, ...style, ...format.look, ...char.look };
  }
  /** What all of some words have, or nothing. */
  common(start: number, end: number, key: keyof Look): unknown {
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
  setLetters(start: number, end: number, key: keyof Look, value: unknown) {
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
  setPlace(start: number, end: number, key: keyof Look, value: unknown) {
    for (const { mark } of this.paras(start, end)) {
      if (!mark.format) continue;
      this.keepFormat(mark);
      mark.format.look = { ...mark.format.look, [key]: value };
    }
  }
  /** Gives paragraphs a style: one of Word's by its key, or any by its name. */
  setStyle(start: number, end: number, style: { key?: string; name?: string }) {
    const { key } = style;
    const name = key ? [...this.styles].find(([, one]) => one.key === key)?.[0] : style.name;
    if (!name || !this.styles.has(name)) refuse(`there is no style ${key ?? style.name}`);
    for (const { start: from, end: to, mark } of this.paras(start, end)) {
      if (!mark.format) continue;
      this.keepFormat(mark);
      // A list that was given to it by hand goes as well.
      mark.format = { style: name!, look: {} };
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
      const item = this.itemOf(name!);
      if (item) mark.format.item = item;
    }
  }
  /** What a style for lists makes of a paragraph. */
  private itemOf(style: string) {
    if (!LIST_STYLES.includes(style)) return undefined;
    const list = this.ofStyles.get(style) ?? ++this.lists;
    this.ofStyles.set(style, list);
    this.flat.add(list);
    return { depth: 0, ordered: style.startsWith('List Number'), list };
  }
  // Tracked changes.

  changes(start = 0, end = this.chars.length) {
    const found: {
      kind: string;
      author: string;
      start: number;
      end: number;
      chars: Char[];
      about?: 'look' | 'format' | 'table';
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
        const own = { kind: 'looks', author: char.wasFormat.author, chars: [char] };
        // Of the mark that ends other words by now it is told in pieces, which go together.
        const [whole] = this.known.joinsDeleted ? this.counted(i, i + 1) : [];
        const first = whole && whole.start < from ? this.paraAt(whole.start).end : from;
        const pieces = first < from && !this.chars[first].table ? [first, from, to] : [from, to];
        for (let n = 1; n < pieces.length; n++)
          found.push({ ...own, start: pieces[n - 1], end: pieces[n], about: 'format' });
      }
    });
    for (const { table, start: from, end: to } of this.known.joinsDeleted ? this.tables() : []) {
      const own = this.chars.slice(from, to);
      if (table.isSettled || !own.every(({ deleted }) => deleted)) continue;
      const change = {
        kind: 'looks',
        author: own[0].deleted!,
        chars: own,
        about: 'table' as const,
      };
      found.push({ ...change, start: from, end: to });
    }
    return found
      .sort((one, other) => one.start - other.start)
      .filter((one) => one.start < end && one.end > start);
  }
  settleAll(accept: boolean) {
    // How the very last mark looked doesn't come back like that, but on its own.
    const left = () =>
      this.changes().filter(({ about, chars }) => {
        const last = this.chars.length - 1;
        const isEmpty = chars[0] === this.chars[last] && Boolean(this.chars[last - 1]?.ends);
        return accept || about !== 'format' || !isEmpty || !this.known.joinsDeleted;
      });
    for (let all = left(); all.length; all = left()) this.settle(all.pop()!, accept);
  }
  settle(change: ReturnType<WordStandIn['changes']>[number], accept: boolean) {
    const { kind, chars, about } = change;
    if (about === 'table') return void (chars[0].table!.isSettled = true);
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

  signAt(place: number): string {
    const { item } = this.paraAt(place).mark.format ?? {};
    if (!item) return '';
    if (!item.ordered) return ['\uf0b7', 'o', '\uf0a7'][item.depth % 3];
    const n = this.valueAt(place);
    const letter = String.fromCharCode(96 + ((n - 1) % 26) + 1);
    return `${[n, letter, ['i', 'ii', 'iii', 'iv', 'v', 'vi', 'vii', 'viii', 'ix', 'x'][n - 1] ?? n][item.depth % 3]}.`;
  }
  /** The how manieth item it is on its level. */
  valueAt(place: number): number {
    const target = this.paraAt(place).mark;
    const counts = new Map<number, number[]>();
    for (const { mark } of this.paras()) {
      const { item } = mark.format ?? {};
      if (!item || mark.deleted) continue;
      const own = counts.get(item.list) ?? [];
      counts.set(item.list, own);
      own.length = Math.min(own.length, item.depth + 1);
      own[item.depth] = (own[item.depth] ?? 0) + 1;
      if (mark === target) return own[item.depth];
    }
    return 0;
  }
  /** Formatted text of another place. */
  paste(start: number, end: number, from: { start: number; end: number }) {
    if (end > start) refuse('only a place can take formatted text here');
    const tables = new Map<Table, Table>();
    const lists = new Map<number, number>();
    const own = this.chars
      .slice(from.start, from.end)
      .filter((char) => this.known.copiesDeleted || !char.deleted)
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
  /** Paragraphs that get all of the format of another one. */
  formatLike(start: number, end: number, from: number) {
    // Words whose own mark is deleted have the format of the one that ends them by now.
    const [own] = this.known.joinsDeleted ? this.counted(from, from + 1) : [this.paraAt(from)];
    const other = own.mark.format!;
    for (const { mark } of this.paras(start, end)) {
      this.keepFormat(mark);
      mark.format = copied(other);
    }
  }
  fields() {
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
  newCell(table: Table, words = '', style = this.normal, look: Look = {}): Char[] {
    const format: Format = { style, look: {} };
    return [
      ...[...words].map((c): Char => ({ c, look: {}, table, ...this.isTracked })),
      { c: '\r', ends: 'cell', format, look, table, ...this.isTracked },
    ];
  }
  get normal() {
    return [...this.styles].find(([, { key }]) => key === 'normal')![0];
  }
  removeRow(start: number, end: number) {
    const own = this.chars.slice(start, end);
    delete own[0].table!.isSettled;
    const isNew = own[own.length - 1].added;
    if (!this.tracking || isNew) return void this.chars.splice(start, end - start);
    for (const char of own) {
      if (char.added && !char.ends) this.chars.splice(this.chars.indexOf(char), 1);
      else char.deleted ??= this.author;
    }
  }

  private giveItem({ start, end }: Place, ordered: boolean, list: number) {
    for (const { mark } of this.paras(start, end)) {
      if (!mark.format) continue;
      this.keepFormat(mark);
      // What is indented already, as this style is, goes one level further in.
      const depth = mark.format.style === 'List Paragraph' && !mark.format.item ? 1 : 0;
      if (mark.format.style === this.normal) mark.format.style = 'List Paragraph';
      mark.format.item = { depth, ordered, list };
    }
  }
  private itemAbove(start: number) {
    return start ? this.paraAt(start - 1).mark.format?.item : undefined;
  }
  /** What its buttons do: right below a list of the same kind they go on with that. */
  startList(place: Place, ordered: boolean, isFlat = false): void {
    // Words whose own mark is deleted are left out, or refused where there are no others.
    const last = this.paraAt(place.end - 1);
    if (this.known.joinsDeleted && last.mark.deleted) {
      if (last.start <= place.start) return refuse('it isn’t understood');
      return this.startList({ start: place.start, end: last.start }, ordered, isFlat);
    }
    const above = this.itemAbove(place.start);
    if (above?.ordered === ordered) return this.giveItem(place, ordered, above.list);
    // Numbers may go on with a list further up: Word doesn't say when.
    const before = this.paras(0, place.start).flatMap(({ mark }) => mark.format?.item ?? []);
    const other = before.reverse().find((one) => one.ordered && !this.flat.has(one.list));
    if (ordered && other && !isFlat) return this.giveItem(place, ordered, other.list);
    if (isFlat) this.flat.add(++this.lists);
    else this.lists++;
    this.giveItem(place, ordered, this.lists);
  }
  /** Paragraphs that are no items of a list any more. */
  endList({ start, end }: Place) {
    for (const { mark } of this.paras(start, end))
      if (mark.format) {
        this.keepFormat(mark);
        if (mark.format.style === 'List Paragraph') mark.format.style = this.normal;
        delete mark.format.item;
      }
  }
  /** Paragraphs that look like the items of a list. They only go on with it right below it. */
  giveList(place: Place, list: number | undefined, { goesOn, toWhole }: Record<string, boolean>) {
    const all = this.paras().filter(({ mark }) => mark.format?.item?.list === list);
    const [from] = all;
    if (!from || list === undefined) return refuse('there is no such list');
    // Given to a whole list, or behind one that has only one item, it begins at one again.
    const isBehind = this.itemAbove(place.start)?.list === list && all.length > 1;
    const isSame = goesOn && !toWhole && isBehind;
    this.giveItem(place, from.mark.format!.item!.ordered, isSame ? list : ++this.lists);
  }
  /** The first item takes its whole list along when it is moved in or out: nobody wants that. */
  moveItems({ start, end }: Place, by: number) {
    for (const { mark } of this.paras(start, end)) {
      const { item } = mark.format ?? {};
      if (!item || this.flat.has(item.list)) continue;
      const first = this.paras().find((one) => one.mark.format?.item?.list === item.list);
      if (first?.mark === mark) refuse('its whole list would move');
      this.keepFormat(mark);
      mark.format!.item = { ...item, depth: Math.min(8, Math.max(0, item.depth + by)) };
    }
  }
  setDepth({ start, end }: Place, depth: number) {
    for (const { mark } of this.paras(start, end)) {
      const { item } = mark.format ?? {};
      if (!item || this.flat.has(item.list)) continue;
      this.keepFormat(mark);
      mark.format!.item = { ...item, depth };
    }
  }

  // Tables, by their place among all of them, counted from 0.

  tableAt(index: number) {
    return this.tables()[index] ?? refuse('there is no such table');
  }
  /** Writes an empty paragraph before the first row. */
  splitTable(index: number) {
    const format: Format = { style: this.normal, look: {} };
    const mark: Char = { c: '\r', ends: 'paragraph', format, look: {}, ...this.isTracked };
    this.chars.splice(this.tableAt(index).start, 0, mark);
  }
  addTable(start: number, rows: number, columns: number) {
    if (this.chars[start].table) refuse('a table can’t be made in a table here');
    if (start && !this.chars[start - 1].ends) refuse('a table begins a line here');
    // Two tables that touch are one.
    const { table = { header: false, style: 'Table Normal' } } = this.chars[start - 1] ?? {};
    // Its cells have the style of the paragraph where it is made.
    const { style } = this.paraAt(start).mark.format!;
    const row = () => [
      ...Array.from({ length: columns }, () => this.newCell(table, '', style)).flat(),
      { c: '\r', ends: 'row' as const, look: {}, table, ...this.isTracked },
    ];
    this.chars.splice(start, 0, ...Array.from({ length: rows }, row).flat());
  }
  /** Rows beside one of a table, both counted from 0. */
  addRows(index: number, row: number, side: 'before' | 'after', count: number) {
    const own = this.tableAt(index);
    const beside = this.rowsOf(own)[row] ?? refuse('there is no such row');
    // They look like that row.
    const looks = this.cells(beside).map(({ start }) => copied(this.chars[start].look));
    const { table } = own;
    const rows = Array.from({ length: count }, () => [
      ...looks.flatMap((look) => this.newCell(table, '', this.normal, look)),
      { c: '\r', ends: 'row' as const, look: {}, table, ...this.isTracked },
    ]).flat();
    this.chars.splice(side === 'after' ? beside.end : beside.start, 0, ...rows);
  }
  /** A column beside one, counted from 1. Word tracks no columns. */
  addColumn(index: number, column: number, side: 'before' | 'after') {
    const own = this.tableAt(index);
    for (const { start, end } of this.cells(own)
      .filter((one) => one.column === column)
      .reverse()) {
      const cell = this.newCell(own.table).map(({ added: _, ...char }) => char);
      this.chars.splice(side === 'after' ? end : start, 0, ...cell);
    }
  }
  removeTable(index: number) {
    for (const { start, end } of this.rowsOf(this.tableAt(index)).reverse())
      this.removeRow(start, end);
  }
  removeColumn(index: number, column: number) {
    const own = this.cells(this.tableAt(index)).filter((one) => one.column === column);
    for (const { start, end } of own.reverse()) this.chars.splice(start, end - start);
  }

  addNote({ start, end }: Place, text: string, parent?: Note): Note {
    const note: Note = {
      ...{ first: this.chars[start], last: this.chars[Math.max(start, end - 1)] },
      ...{ text, author: this.author, date: new Date(1.9e12 + this.notes.length * 1000) },
      ...(parent && { parent }),
    };
    // They are counted by where they are.
    const before = this.notes.filter((one) => this.chars.indexOf(one.first) <= start).length;
    this.notes.splice(before, 0, note);
    return note;
  }
  removeNote(note: Note) {
    this.notes = this.notes.filter((one) => one !== note && one.parent !== note);
  }
  addLink({ start, end }: Place, link: string) {
    const own = this.chars.slice(start, end);
    for (const char of own) char.link = link;
    this.chars.splice(start, end - start, ...this.fieldOf(own, link));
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
