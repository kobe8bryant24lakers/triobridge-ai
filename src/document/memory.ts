// A document in memory that takes the same steps as Word, with Track Changes: for the browser demo
// and the tests.
import { HAS_OBJECTS, LOCKED, OTHER_DOCUMENT, PARAGRAPH_CHANGED, REFUSED } from './messages';
import {
  PARAGRAPH_LOOKS,
  type DocumentAccess,
  type DocumentInfo,
  type Look,
  type NewParagraph,
  type Paragraph,
  type Part,
  type Reply,
  type Spot,
  type Step,
  type StyleKey,
  type StyleName,
  type TrackedChange,
} from './types';

/** Who changed something while Word tracked it, and what. */
interface Mark {
  kind: 'added' | 'deleted';
  author: string;
}
interface Run extends Part {
  look: Look;
  mark?: Mark;
  /** Its look before a tracked change of it. */
  was?: { look: Look; author: string };
  /** It is a footnote, a picture or a field, and stands for no words. */
  object?: boolean;
}
interface ListItem {
  depth: number;
  ordered: boolean;
  list: number;
}
interface Para {
  /** Tells it apart from the others, wherever it is. */
  id: string;
  runs: Run[];
  style: string;
  item?: ListItem;
  /** What it has besides its style. */
  look: Look;
  /** It came or goes as a whole. */
  mark?: Mark;
  was?: { style: string; item?: ListItem; look: Look; looks: Look[]; author: string };
}
interface Row {
  cells: Para[][];
  mark?: Mark;
}
interface Table {
  rows: Row[];
  header: boolean;
}
type Node = Para | Table;
/** What a style is, and how it looks. */
interface Style {
  key?: Paragraph['key'];
  level?: number;
  look: Look;
}
const isTable = (node: Node): node is Table => 'rows' in node;

const NAMES: Record<StyleKey, [en: string, zh: string]> = {
  normal: ['Normal', '正文'],
  title: ['Title', '标题'],
  subtitle: ['Subtitle', '副标题'],
  quote: ['Quote', '引用'],
  caption: ['Caption', '题注'],
  'list bullet': ['List Bullet', '列表项目符号'],
  'list number': ['List Number', '列表编号'],
  ...(Object.fromEntries(
    Array.from({ length: 9 }, (_, i) => [
      `heading ${i + 1}`,
      [`Heading ${i + 1}`, `标题 ${i + 1}`],
    ]),
  ) as Record<`heading ${1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9}`, [string, string]>),
};
const PLAIN: Required<Look> = {
  ...{ bold: false, italic: false, underline: false, strike: false, color: '#000000' },
  ...{ highlight: 'none', size: 11, font: 'Calibri', align: 'left' },
  ...{ before: 0, after: 8, line: 1.15, left: 0, first: 0 },
};
/** How Word's own styles differ from plain text. */
function lookOfStyle(key: StyleKey | undefined): Look {
  if (key === 'title') return { size: 28, font: 'Calibri Light', after: 4 };
  if (key === 'subtitle') return { size: 14, color: '#595959' };
  if (key === 'quote') return { italic: true, color: '#404040', align: 'center' };
  if (key === 'caption') return { italic: true, size: 9 };
  const level = levelOf(key);
  if (!level) return {};
  const size = [16, 13, 12][level - 1] ?? 11;
  return { size, font: 'Calibri Light', color: '#2F5496', before: level === 1 ? 12 : 2, after: 0 };
}
const levelOf = (key?: string) => (key?.startsWith('heading ') ? Number(key.slice(8)) : undefined);
const SIGNS = {
  bullets: ['•', '◦', '▪'],
  ordered: [
    (n: number) => `${n}.`,
    (n: number) => `${String.fromCharCode(96 + ((n - 1) % 26) + 1)}.`,
    (n: number) => `${['i', 'ii', 'iii', 'iv', 'v', 'vi', 'vii', 'viii', 'ix', 'x'][n - 1] ?? n}.`,
  ],
};
const isParagraphLook = (key: string) => (PARAGRAPH_LOOKS as readonly string[]).includes(key);
/** What of a look is about the letters, and what about the paragraph. */
function split(look: Look): { letters: Look; whole: Look } {
  const entries = Object.entries(look);
  return {
    letters: Object.fromEntries(entries.filter(([key]) => !isParagraphLook(key))),
    whole: Object.fromEntries(entries.filter(([key]) => isParagraphLook(key))),
  };
}

/** A paragraph as it is shown, with what goes and what comes. */
export interface Shown {
  key?: Paragraph['key'];
  level?: number;
  sign?: string;
  depth?: number;
  mark?: Mark['kind'];
  runs: { text: string; look: Look; mark?: Mark['kind'] }[];
  /** The number it has now, unless it is gone. */
  at?: number;
}
/**
 * A paragraph as it is given: `# ` begins a heading, `- ` and `1. ` an item. An object is a
 * footnote or the like. Several rows are a table.
 */
export type Given =
  | string
  | string[][]
  | {
      text?: string;
      parts?: (Part & { object?: boolean })[];
      style?: StyleKey | (string & {});
      item?: { depth: number; ordered: boolean };
      look?: Look;
    };
export interface MemoryOptions {
  name?: string;
  /** The language of Word, which names its styles. */
  language?: 'en' | 'zh';
  /** Who changes the document here. */
  author?: string;
  tracking?: boolean;
  locked?: boolean;
  plainComments?: boolean;
  besides?: DocumentInfo['besides'];
}

let documents = 0;
export class MemoryDocument implements DocumentAccess {
  name: string;
  author: string;
  tracking: boolean;
  locked: boolean;
  selected?: { from: Spot; to: Spot } = { from: { at: 1, offset: 0 }, to: { at: 1, offset: 0 } };
  /** The steps that were carried out. */
  readonly log: Step[] = [];
  private readonly id = `document-${++documents}`;
  private readonly language: 0 | 1;
  private readonly styles = new Map<string, Style>();
  private readonly besides?: DocumentInfo['besides'];
  private readonly plainComments: boolean;
  private body: Node[] = [];
  private notes: {
    id: string;
    para: Para;
    on: string;
    text: string;
    author: string;
    resolved?: boolean;
    replies: { author: string; text: string }[];
  }[] = [];
  private lists = 0;
  private count = 0;
  private made = 0;
  /** What goes is only marked in the document this one stands for, and there may be some at its end. */
  private marksOnly = false;
  private endsHidden = false;
  private listeners = new Set<() => void>();

  constructor(given: Given[], options: MemoryOptions = {}) {
    const { name = 'Document.docx', language = 'en', author = 'You' } = options;
    this.name = name;
    this.language = language === 'zh' ? 1 : 0;
    this.author = author;
    this.tracking = options.tracking ?? false;
    this.locked = options.locked ?? false;
    this.besides = options.besides;
    this.plainComments = options.plainComments ?? false;
    for (const key of Object.keys(NAMES) as StyleKey[])
      this.styles.set(NAMES[key][this.language], {
        ...{ key, look: lookOfStyle(key) },
        ...(levelOf(key) && { level: levelOf(key) }),
      });
    for (const one of given) this.body.push(this.nodeOf(one));
    if (!this.body.length) this.body.push(this.para(''));
    this.made = 0;
  }

  /**
   * A copy of a document as it was read, to try things out on. Its paragraphs are p1, p2 and so
   * on, or as they are called in `ids`; new ones are n1 and so on. With `track` it is as if what
   * goes were only marked: nobody sees it, but it is there.
   */
  static of(
    { paragraphs, tables, name, comments, ...info }: DocumentInfo,
    ids: string[] = paragraphs.map((_, i) => `p${i + 1}`),
    track = false,
  ): MemoryDocument {
    const chinese = paragraphs.some(
      ({ style, key }) => key && key !== 'contents' && NAMES[key][1] === style,
    );
    const own = new MemoryDocument([], { name, language: chinese ? 'zh' : 'en' });
    own.body = [];
    paragraphs.forEach(({ text, style, key, level, item, cell, look }, i) => {
      const known = own.styles.get(style);
      if (!known || known.key !== key)
        own.styles.set(style, { ...(key && { key }), ...(level && { level }), look: {} });
      // One look stands for the style: that of the first paragraph that has it.
      if (!paragraphs.slice(0, i).some((one) => one.style === style)) {
        const { bold: _, italic: __, ...common } = look;
        own.styles.get(style)!.look = { ...own.styles.get(style)!.look, ...common };
      }
      const { letters, whole } = split(look);
      // What isn't said differs within it.
      const unknown = Object.keys(PLAIN).filter((one) => !(one in look) && !isParagraphLook(one));
      const looks = { ...Object.fromEntries(unknown.map((one) => [one, undefined])), ...letters };
      const para: Para = {
        ...{ id: ids[i], style, look: whole },
        runs: text ? [{ text, look: looks }] : [],
      };
      const last = own.body[own.body.length - 1];
      if (item) {
        const before = last && !isTable(last) && !cell ? last.item : undefined;
        const goesOn = before && (before.ordered === item.ordered || item.depth !== before.depth);
        para.item = {
          ...{ depth: item.depth, ordered: item.ordered },
          list: goesOn && !/^(?:1|a|i)[.)]?$/.test(item.sign) ? before.list : ++own.lists,
        };
      }
      if (!cell) return own.body.push(para);
      let table = last;
      if (!table || !isTable(table) || cell.table > own.body.filter(isTable).length)
        own.body.push((table = { rows: [], header: tables[cell.table - 1]?.header ?? false }));
      const row = (table.rows[cell.row - 1] ??= { cells: [] });
      (row.cells[cell.column - 1] ??= []).push(para);
    });
    own.notes = comments.map(({ at, ...one }) => ({
      ...{ ...one, replies: [...one.replies] },
      para: own.seen()[at - 1].para,
    }));
    if (!own.body.length) own.body.push(own.para(''));
    own.made = Math.max(0, ...ids.map((id) => Number(/^n(\d+)$/.exec(id)?.[1] ?? 0)));
    own.marksOnly = track;
    // A document that seems to end with a table has something deleted after it.
    own.endsHidden = Boolean(paragraphs[paragraphs.length - 1]?.cell);
    const { selected, tracking, locked } = info;
    return Object.assign(own, { selected, tracking, locked: locked ?? false });
  }
  /** Which paragraphs there are now, in order: those that were there and new ones. */
  ids(): string[] {
    return this.seen().map(({ para }) => para.id);
  }
  rename(at: number, id: string) {
    found(this.seen()[at - 1]).para.id = id;
  }

  /** Adds paragraphs and tables at the end, which the demo's other actions write. */
  append(given: Given[]) {
    const last = this.body[this.body.length - 1];
    if (!isTable(last) && !MemoryDocument.textOf(last)) this.body.pop();
    for (const one of given) this.body.push(this.nodeOf(one));
    this.tidyUp();
    this.listeners.forEach((listener) => listener());
  }
  /** Calls back after every change. */
  subscribe(listener: () => void): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  private nodeOf(given: Given): Node {
    if (Array.isArray(given))
      return {
        header: true,
        rows: given.map((cells) => ({ cells: cells.map((text) => [this.para(text)]) })),
      };
    if (typeof given === 'string') {
      const [, marks = '', text] = /^(#{1,9} |- |\d+\. )?([\s\S]*)$/.exec(given)!;
      if (marks.startsWith('#'))
        return this.para(text, { key: `heading ${marks.length - 1}` as StyleKey });
      const para = this.para(text);
      if (marks) this.join(para, { depth: 0, ordered: marks !== '- ' });
      return para;
    }
    const { text = '', parts = [{ text }], style = 'normal', item, look = {} } = given;
    const { letters, whole } = split(look);
    const para = this.para('', style in NAMES ? { key: style as StyleKey } : { name: style });
    para.look = whole;
    para.runs = parts.map(({ look: own, ...part }) => ({ ...part, look: { ...letters, ...own } }));
    if (item) this.join(para, item);
    return para;
  }
  private para(text: string, style: StyleName = { key: 'normal' }): Para {
    return {
      ...{ id: `n${++this.made}`, style: this.nameOf(style), look: {} },
      runs: text ? [{ text, look: {} }] : [],
    };
  }
  private nameOf(style: StyleName): string {
    return 'key' in style ? NAMES[style.key][this.language] : style.name;
  }

  /** All paragraphs in order, those that are deleted included. */
  private all() {
    const found: {
      para: Para;
      node: number;
      table?: number;
      row?: number;
      column?: number;
      hidden: boolean;
      /** The row it is in came or goes. */
      marked?: boolean;
    }[] = [];
    let tables = 0;
    this.body.forEach((one, node) => {
      if (!isTable(one))
        return found.push({ para: one, node, hidden: one.mark?.kind === 'deleted' });
      const gone = one.rows.every(({ mark }) => mark?.kind === 'deleted');
      if (!gone) tables++;
      let row = 0;
      for (const { cells, mark } of one.rows) {
        const hidden = mark?.kind === 'deleted';
        if (!hidden) row++;
        cells.forEach((paras, column) =>
          paras.forEach((para) =>
            found.push({
              ...{ para, node, table: tables, row, column: column + 1, hidden },
              marked: Boolean(mark),
            }),
          ),
        );
      }
    });
    return found;
  }
  /** What the reader sees. */
  private seen() {
    return this.all().filter(({ hidden }) => !hidden);
  }
  private static textOf({ runs }: Para): string {
    return runs
      .filter(({ mark }) => mark?.kind !== 'deleted')
      .map(({ text }) => text)
      .join('');
  }
  private lookOf({ runs, style, look }: Para): Look {
    const base = { ...PLAIN, ...this.styles.get(style)?.look, ...look };
    const now = runs.filter(({ mark, text }) => mark?.kind !== 'deleted' && text.trim());
    const own = Object.keys(PLAIN).flatMap((key) => {
      const values = now.map((run) => ({ ...base, ...run.look })[key as keyof Look]);
      if (!values.length) return [[key, base[key as keyof Look]]];
      return values.every((value) => value === values[0]) ? [[key, values[0]]] : [];
    });
    return Object.fromEntries(own) as Look;
  }

  info(): DocumentInfo {
    const seen = this.seen();
    const counts = new Map<number, number[]>();
    const paragraphs = seen.map(({ para, table, row, column, marked }): Paragraph => {
      const { style, item } = para;
      const { key, level } = this.styles.get(style) ?? {};
      let sign = '';
      if (item) {
        const own = counts.get(item.list) ?? [];
        counts.set(item.list, own);
        own.length = Math.min(own.length, item.depth + 1);
        own[item.depth] = (own[item.depth] ?? 0) + 1;
        sign = item.ordered
          ? SIGNS.ordered[item.depth % 3](own[item.depth])
          : SIGNS.bullets[item.depth % 3];
      }
      return {
        text: MemoryDocument.textOf(para),
        style,
        ...(key && { key }),
        ...(level && { level }),
        ...(item && { item: { depth: item.depth, ordered: item.ordered, sign } }),
        ...(table && { cell: { table, row: row!, column: column! } }),
        look: this.lookOf(para),
        ...((marked || para.mark || para.was || para.runs.some(({ mark, was }) => mark || was)) && {
          tracked: true,
        }),
      };
    });
    const tables = this.tables().map(({ rows, header }) => {
      const own = rows.filter(({ mark }) => mark?.kind !== 'deleted');
      return { rows: own.length, columns: own[0].cells.length, ...(header && { header }) };
    });
    return {
      id: this.id,
      name: this.name,
      paragraphs,
      tables,
      comments: this.notes.flatMap(({ para, resolved, ...one }) => {
        const at = seen.findIndex((own) => own.para === para) + 1;
        return at ? [{ ...one, at, ...(resolved && { resolved }) }] : [];
      }),
      ...(this.selected && { selected: this.selected }),
      tracking: this.tracking,
      tracked: this.changesIn(0, this.all().length).length,
      ...(this.locked && { locked: true }),
      ...(this.plainComments && { plainComments: true }),
      ...(this.besides && { besides: this.besides }),
    };
  }
  overview(): Promise<DocumentInfo> {
    return Promise.resolve(copied(this.info()));
  }

  run(steps: Step[], document: string, track: boolean) {
    const replies: Reply[] = [];
    let failed: string | undefined;
    if (document !== this.id) failed = OTHER_DOCUMENT;
    else if (this.locked && steps.some((step) => step.do !== 'select')) failed = LOCKED;
    else
      for (const step of steps) {
        try {
          replies.push(...this.following(step, track || this.tracking));
          this.log.push(step);
        } catch (error) {
          failed = error instanceof Refused ? error.message : REFUSED;
          break;
        }
      }
    if (replies.length) this.listeners.forEach((listener) => listener());
    return Promise.resolve({ replies, ...(failed && { failed }) });
  }

  /** The words of a paragraph with what is tracked in them. */
  markup(at: number): string {
    return this.seen()
      [at - 1].para.runs.map(({ text, mark }) =>
        mark ? (mark.kind === 'added' ? `[+${text}+]` : `[-${text}-]`) : text,
      )
      .join('');
  }
  /** Its words with the looks they have besides those of the paragraph. */
  /** The document as it is shown with its tracked changes: paragraphs, and tables by their rows. */
  view(): (Shown | { rows: { mark?: Mark['kind']; cells: Shown[][] }[] })[] {
    const seen = this.seen().map(({ para }) => para);
    const { paragraphs } = this.info();
    const shown = (para: Para): Shown => {
      const at = seen.indexOf(para) + 1;
      const { key, level } = this.styles.get(para.style) ?? {};
      const { item, mark, runs } = para;
      const sign =
        item &&
        (paragraphs[at - 1]?.item?.sign ?? (item.ordered ? '–' : SIGNS.bullets[item.depth % 3]));
      return {
        ...(key && { key }),
        ...(level && { level }),
        ...(item && { sign, depth: item.depth }),
        ...(mark && { mark: mark.kind }),
        ...(at && { at }),
        runs: runs.map(({ text, look, mark: own }) => ({
          text,
          look,
          ...(own && { mark: own.kind }),
        })),
      };
    };
    return this.body.map((node) =>
      isTable(node)
        ? {
            rows: node.rows.map(({ cells, mark }) => ({
              ...(mark && { mark: mark.kind }),
              cells: cells.map((paras) => paras.map(shown)),
            })),
          }
        : shown(node),
    );
  }
  partsAt(at: number): Part[] {
    const parts: Part[] = [];
    for (const { text, look, link, mark } of this.seen()[at - 1].para.runs) {
      if (mark?.kind === 'deleted') continue;
      const own = { ...(Object.keys(look).length && { look }), ...(link && { link }) };
      const last = parts[parts.length - 1];
      const { text: _, ...before } = last ?? { text: '' };
      if (last && JSON.stringify(before) === JSON.stringify(own)) last.text += text;
      else parts.push({ text, ...own });
    }
    return parts;
  }
  tableTexts(table: number): string[][] {
    return this.rowsOf(table).map(({ cells }) =>
      cells.map((paras) => paras.map((para) => MemoryDocument.textOf(para)).join('\n')),
    );
  }

  private tables(): Table[] {
    return this.body
      .filter(isTable)
      .filter(({ rows }) => rows.some(({ mark }) => mark?.kind !== 'deleted'));
  }
  private rowsOf(table: number, all = false): Row[] {
    const { rows } = found(this.tables()[table - 1]);
    return rows.filter(({ mark }) => all || mark?.kind !== 'deleted');
  }
  /** A paragraph by its number, if it reads as it should. */
  private at(at: number, was: string) {
    const one = found(this.seen()[at - 1]);
    if (MemoryDocument.textOf(one.para) !== was) throw new Refused(PARAGRAPH_CHANGED);
    return one;
  }
  private several(at: number, was: string[]) {
    const all = was.map((text, i) => this.at(at + i, text));
    if (all.some(({ table }) => table)) throw new Refused(REFUSED);
    return all;
  }
  /** Paragraphs and whole tables that follow each other. */
  private nodes(at: number, was: string[]): Node[] {
    const all = was.map((text, i) => this.at(at + i, text));
    const own = [...new Set(all.map(({ node }) => this.body[node]))];
    const cells = own
      .filter(isTable)
      .flatMap(({ rows }) => rows.filter(({ mark }) => mark?.kind !== 'deleted'))
      .flatMap((row) => row.cells.flat());
    if (cells.some((para) => !all.some((one) => one.para === para))) throw new Refused(REFUSED);
    return own;
  }
  /** What is there once more, as something that was added. */
  private copy(node: Node): Node {
    const added = this.mark('added', true);
    const own = (para: Para): Para => ({
      ...copied(para),
      id: `n${++this.made}`,
      runs: para.runs
        .filter(({ mark }) => mark?.kind !== 'deleted')
        .map((run) => ({ ...run, ...added })),
    });
    if (!isTable(node)) return { ...own(node), ...added };
    const rows = node.rows
      .filter(({ mark }) => mark?.kind !== 'deleted')
      .map(({ cells }) => ({ cells: cells.map((paras) => paras.map(own)), ...added }));
    return { header: node.header, rows };
  }
  private mark(kind: Mark['kind'], track: boolean): { mark?: Mark } {
    return track ? { mark: { kind, author: this.author } } : {};
  }

  /** Puts a paragraph into a list: that of the one before it, unless it is the first of its own. */
  private join(
    para: Para,
    item: { depth: number; ordered: boolean; first?: boolean },
    before?: Para,
  ) {
    const { depth, ordered, first } = item;
    const last = before ?? this.body[this.body.length - 1];
    const own =
      !first && last && !isTable(last) && last.item?.ordered === ordered ? last.item : undefined;
    para.item = { depth, ordered, list: own?.list ?? ++this.lists };
  }

  /** Does steps at once, and throws what can’t be done. */
  /** Carries a step out, and keeps the selection on the words it is on. */
  private following(step: Step, track: boolean): Reply[] {
    const { selected } = this;
    const before = this.seen();
    const spots = selected && [selected.from, selected.to];
    const paras = spots?.map(({ at }) => before[at - 1]?.para);
    const touching = this.touching();
    const replies = this.carryOut([step], track);
    this.joinTables(touching);
    if (!spots || !paras || step.do === 'select') return replies;
    const now = this.seen();
    const [from, to] = spots.map(({ at, offset }, i): Spot => {
      const own = now.findIndex(({ para }) => para === paras[i]) + 1;
      if (!own) return { at: Math.min(at, now.length), offset: 0 };
      if (step.do !== 'words' || step.at !== at) return { at: own, offset };
      const by = step.edits
        .filter((edit) => edit.to <= offset && (i || edit.from < offset))
        .reduce((sum, edit) => sum + edit.text.length - (edit.to - edit.from), 0);
      return { at: own, offset: offset + by };
    });
    this.selected = { from, to };
    return replies;
  }
  /** Tables with another one right before them. */
  private touching(): Table[] {
    return this.body.filter((one, i): one is Table => {
      const before = this.body[i - 1];
      return isTable(one) && before !== undefined && isTable(before);
    });
  }
  /** Tables that touch become one, as in Word, but for those that did so before. */
  private joinTables(before: Table[]) {
    for (const table of this.touching()
      .filter((one) => !before.includes(one))
      .reverse()) {
      const at = this.body.indexOf(table);
      (this.body[at - 1] as Table).rows.push(...table.rows);
      this.body.splice(at, 1);
    }
  }
  carryOut(steps: Step[], track = false): Reply[] {
    return steps.map((step) => {
      const last = this.body[this.body.length - 1];
      const reply = this.do(step, track);
      if (this.marksOnly && this.body[this.body.length - 1] !== last && !step.do.startsWith('add'))
        this.endsHidden = true;
      if (step.do !== 'tracked' && step.do !== 'select') this.tidyUp();
      return reply;
    });
  }
  private do(step: Step, track: boolean): Reply {
    switch (step.do) {
      case 'words':
        this.change(this.at(step.at, step.was).para, step, track);
        return {};
      case 'add': {
        const { node } = this.at(step.at, step.was);
        const at = step.side === 'after' ? node + 1 : node;
        const made: Para[] = [];
        for (const one of step.paragraphs) {
          const before = made[made.length - 1] ?? this.body[at - 1];
          made.push(this.making(one, before, track));
        }
        this.body.splice(at, 0, ...made);
        return {};
      }
      case 'remove':
        this.remove(
          this.several(step.at, step.was).map(({ para }) => para),
          track,
        );
        return {};
      case 'move': {
        const own = this.nodes(step.at, step.was);
        const { node } = this.at(step.to, step.beside);
        const target = this.body[node];
        if (own.includes(target)) throw new Refused(REFUSED);
        const put = (nodes: Node[]) => {
          const to = this.body.indexOf(target);
          this.body.splice(step.side === 'after' ? to + 1 : to, 0, ...nodes);
        };
        if (!track) {
          this.body = this.body.filter((one) => !own.includes(one));
          put(own);
          return {};
        }
        put(own.map((one) => this.copy(one)));
        for (const one of own)
          if (isTable(one)) this.removeRows(one, one.rows, true);
          else this.remove([one], true);
        return {};
      }
      case 'dress':
        this.dress(step, track);
        return {};
      case 'addTable': {
        const { node } = this.at(step.at, step.was);
        this.body.splice(step.side === 'after' ? node + 1 : node, 0, {
          header: true,
          rows: step.rows.map((cells) => this.row(cells, track)),
        });
        return {};
      }
      case 'removeTable': {
        const table = found(this.tables()[step.table - 1]);
        this.removeRows(table, table.rows, track);
        return {};
      }
      case 'addRows': {
        const table = found(this.tables()[step.table - 1]);
        const beside = table.rows.indexOf(found(this.rowsOf(step.table)[step.at - 1]));
        const rows = step.rows.map((cells) => this.row(cells, track));
        table.rows.splice(step.side === 'after' ? beside + 1 : beside, 0, ...rows);
        return {};
      }
      case 'removeRows': {
        const table = found(this.tables()[step.table - 1]);
        const rows = this.rowsOf(step.table).slice(step.at - 1, step.at - 1 + step.count);
        if (rows.length < step.count) throw new Refused(REFUSED);
        this.removeRows(table, rows, track);
        return {};
      }
      case 'addColumn':
        // A row that is deleted, but still there, gets a cell as well.
        this.rowsOf(step.table, true).forEach((row) => {
          const i = this.rowsOf(step.table).indexOf(row);
          row.cells.splice(step.side === 'after' ? step.at : step.at - 1, 0, [
            this.para(step.cells[i] ?? ''),
          ]);
        });
        return {};
      case 'removeColumn':
        for (const { cells } of this.rowsOf(step.table, true)) cells.splice(step.at - 1, 1);
        return {};
      case 'comment': {
        const { para } = this.at(step.at, step.was);
        const { from, to } = step.part ?? { from: 0, to: step.was.length };
        const id = `c${++this.count}`;
        const { text } = step;
        const { author } = this;
        this.notes.push({ id, para, on: step.was.slice(from, to), text, author, replies: [] });
        return { id };
      }
      case 'uncomment':
        this.notes.splice(this.notes.indexOf(this.note(step.id)), 1);
        return {};
      case 'reply':
        this.note(step.id).replies.push({ author: this.author, text: step.text });
        return {};
      case 'resolve':
        this.note(step.id).resolved = step.on;
        return {};
      case 'tracked':
        return {
          tracked: this.changesIn(...this.stretch(step)).map(({ things: _, ...one }) => one),
        };
      case 'settle': {
        const kept = [...(step.keep ?? [])];
        for (const { things, ...change } of this.changesIn(...this.stretch(step))) {
          const own = kept.findIndex(
            ({ kind, text }) => kind === change.kind && text === change.text,
          );
          if (own >= 0) kept.splice(own, 1);
          else things.forEach((thing) => this.settle(thing, step.how === 'accept'));
        }
        return {};
      }
      case 'select': {
        const { para } = found(this.seen()[step.to - 1]);
        const offset = MemoryDocument.textOf(para).length;
        this.selected = { from: { at: step.at, offset: 0 }, to: { at: step.to, offset } };
        return {};
      }
    }
  }
  private note(id: string) {
    return found(this.notes.find((one) => one.id === id));
  }

  /** Cuts the runs of a paragraph where its words, as they read now, are cut. */
  private cut(para: Para, offset: number): number {
    let at = 0;
    for (let i = 0; i < para.runs.length; i++) {
      const run = para.runs[i];
      if (run.mark?.kind === 'deleted') continue;
      if (at === offset) return i;
      const end = at + run.text.length;
      if (offset < end) {
        const text = run.text.slice(offset - at);
        para.runs.splice(i, 1, { ...run, text: run.text.slice(0, offset - at) }, { ...run, text });
        return i + 1;
      }
      at = end;
    }
    return para.runs.length;
  }
  private change(para: Para, { was, edits }: Extract<Step, { do: 'words' }>, track: boolean) {
    if (edits.some(({ from, to }) => from > to || to > was.length)) throw new Refused(REFUSED);
    for (const { from, to, text } of [...edits].reverse()) {
      const start = this.cut(para, from);
      const old = para.runs.slice(start, this.cut(para, to));
      if (old.some(({ object, mark }) => object && mark?.kind !== 'deleted'))
        throw new Refused(HAS_OBJECTS);
      const like =
        old.find(({ mark }) => mark?.kind !== 'deleted') ??
        para.runs[start - 1] ??
        para.runs[start];
      const { object: _, mark: __, was: ___, ...look } = like ?? { look: {} };
      para.runs.splice(
        start,
        old.length,
        ...old.flatMap((run) =>
          run.mark?.kind === 'deleted'
            ? [run]
            : !track || run.mark
              ? []
              : [{ ...run, ...this.mark('deleted', true) }],
        ),
        ...(text ? [{ ...look, text, ...this.mark('added', track) }] : []),
      );
    }
  }
  private making(
    { parts, style, item, look = {} }: NewParagraph,
    before: Node | undefined,
    track: boolean,
  ): Para {
    const { letters, whole } = split(look);
    const para: Para = {
      id: `n${++this.made}`,
      runs: parts.map((part) => ({
        ...part,
        look: { ...letters, ...part.look },
        ...this.mark('added', track),
      })),
      style: this.nameOf(style),
      look: whole,
      ...this.mark('added', track),
    };
    if (item) this.join(para, item, before && !isTable(before) ? before : this.para(''));
    return para;
  }
  private row(cells: string[], track: boolean): Row {
    const own = cells.map((text) => [this.para(text)]);
    for (const { runs } of own.flat())
      for (const run of runs) Object.assign(run, this.mark('added', track));
    return { cells: own, ...this.mark('added', track) };
  }
  private remove(paras: Para[], track: boolean) {
    for (const para of paras) {
      if (!track || para.mark) this.body.splice(this.body.indexOf(para), 1);
      else {
        this.strike(para);
        Object.assign(para, this.mark('deleted', true));
      }
    }
  }
  /** Marks all words of a paragraph as deleted. What was only added goes without a trace. */
  private strike(para: Para) {
    para.runs = para.runs.flatMap((run) =>
      run.mark?.kind === 'added' ? [] : [{ ...run, ...this.mark('deleted', true) }],
    );
  }
  private removeRows(table: Table, rows: Row[], track: boolean) {
    for (const row of rows)
      if (!track || row.mark) table.rows = table.rows.filter((one) => one !== row);
      else {
        for (const para of row.cells.flat()) this.strike(para);
        Object.assign(row, this.mark('deleted', true));
      }
  }

  private dress(step: Extract<Step, { do: 'dress' }>, track: boolean) {
    const { para } = this.at(step.at, step.was);
    const { style, item, look = {}, part } = step;
    const { author } = this;
    const { letters, whole } = split(look);
    if (part) {
      const start = this.cut(para, part.from);
      for (const run of para.runs.slice(start, this.cut(para, part.to))) {
        if (track && !run.mark) run.was ??= { look: run.look, author };
        run.look = { ...run.look, ...letters };
      }
      return;
    }
    if (track && !para.mark)
      para.was ??= {
        ...{ style: para.style, item: para.item, look: para.look, author },
        looks: para.runs.map((run) => run.look),
      };
    if (style) {
      para.style = this.nameOf(style);
      para.look = {};
      // So does a list that was given to it by hand.
      para.item = undefined;
      // What more than half of the words have goes with it, as in Word.
      const all = MemoryDocument.textOf(para).length;
      for (const key of Object.keys(PLAIN) as (keyof Look)[]) {
        const own = para.runs.filter((run) => run.look[key] !== undefined);
        if (own.reduce((sum, { text }) => sum + text.length, 0) * 2 <= all) continue;
        for (const run of own) {
          const { [key]: _, ...rest } = run.look;
          run.look = rest;
        }
      }
      const list = 'key' in style && /^list (bullet|number)$/.exec(style.key);
      if (list) this.join(para, { depth: 0, ordered: list[1] === 'number' }, this.beforeOf(para));
    }
    if (item === null) {
      para.item = undefined;
      // What a list had made of plain text goes with it.
      if (/^(?:List Paragraph|列表段落|列出段落)$/.test(para.style))
        para.style = this.nameOf({ key: 'normal' });
    } else if (item) this.join(para, item, this.beforeOf(para));
    para.look = { ...para.look, ...whole };
    for (const run of para.runs) run.look = { ...run.look, ...letters };
    if (!para.runs.length) para.look = { ...para.look, ...letters };
  }
  private beforeOf(para: Para): Para {
    const seen = this.seen();
    return seen[seen.findIndex((one) => one.para === para) - 1]?.para ?? this.para('');
  }

  /** From which to which of all paragraphs a step goes. */
  private stretch({ at, count }: { at: number; count: number }): [number, number] {
    const all = this.all();
    const seen = all.flatMap(({ hidden }, i) => (hidden ? [] : [i]));
    if (count) return [found(seen[at - 1]), found(seen[at + count - 2]) + 1];
    return [at > 1 ? found(seen[at - 2]) + 1 : 0, seen[at - 1] ?? all.length];
  }
  /** The tracked changes between two of all paragraphs, each with what it is about. */
  private changesIn(from: number, to: number): (TrackedChange & { things: Thing[] })[] {
    const found: (TrackedChange & { things: Thing[]; open: boolean })[] = [];
    const add = (mark: Mark | undefined, text: string, thing: Thing) => {
      const last = found[found.length - 1];
      if (!mark) {
        if (text && last) last.open = false;
        return;
      }
      const { kind, author } = mark;
      if (last?.open && last.kind === kind && last.author === author) {
        last.text += text;
        last.things.push(thing);
      } else found.push({ kind, text, author, things: [thing], open: true });
    };
    const looks: (TrackedChange & { things: Thing[] })[] = [];
    const rows = new Set<Row>();
    this.all()
      .slice(from, to)
      .forEach(({ para, node }) => {
        const own = this.body[node];
        const row = isTable(own)
          ? own.rows.find(({ cells }) => cells.some((c) => c.includes(para)))
          : undefined;
        if (row) {
          if (!rows.has(row)) {
            rows.add(row);
            const text = row.cells
              .map((c) => c.map((p) => MemoryDocument.textOf(p)).join(' '))
              .join('\t');
            add(row.mark, `${text}\n`, { row, table: own as Table });
          }
        }
        for (const run of para.runs) {
          add(run.mark, run.text, { run, para });
          if (run.was)
            looks.push({
              kind: 'looks',
              text: '',
              author: run.was.author,
              things: [{ run, para, looks: true }],
            });
        }
        // The end of a paragraph that stays is something between two changes.
        add(para.mark, '\n', { para });
        if (para.was)
          looks.push({
            kind: 'looks',
            text: '',
            author: para.was.author,
            things: [{ para, looks: true }],
          });
      });
    return [
      ...found.map(({ open: _, ...one }) => ({ ...one, text: one.text.replace(/\n$/, '') })),
      ...looks,
    ];
  }
  private settle({ run, para, row, looks }: Thing, accept: boolean) {
    if (looks) {
      const own = run ?? para!;
      if (!accept && run) run.look = run.was!.look;
      else if (!accept && para) {
        const { style, item, look, looks: runs } = para.was!;
        Object.assign(para, { style, item, look });
        para.runs.forEach((one, i) => (one.look = runs[i] ?? one.look));
      }
      delete own.was;
      return;
    }
    const own = run ?? row ?? para!;
    const stays = (own.mark?.kind === 'added') === accept;
    delete own.mark;
    if (stays) return;
    if (run) para!.runs = para!.runs.filter((one) => one !== run);
    else if (row) row.cells = [];
    else this.body = this.body.filter((one) => one !== para);
  }
  /** Tables without rows are none, and a document ends with a paragraph, however empty. */
  private tidyUp() {
    for (const one of this.body)
      if (isTable(one)) one.rows = one.rows.filter(({ cells }) => cells.length);
    this.body = this.body.filter((one) => !isTable(one) || one.rows.length);
    const last = this.body[this.body.length - 1];
    const isOpen = !last || (isTable(last) && !this.endsHidden);
    if (isOpen || !this.seen().length) this.body.push(this.para(''));
  }
}
/** What a tracked change is about: words, a row or a whole paragraph, or how one of them looks. */
interface Thing {
  run?: Run;
  para?: Para;
  row?: Row;
  table?: Table;
  looks?: boolean;
}
const copied = <T>(value: T): T => JSON.parse(JSON.stringify(value)) as T;
class Refused extends Error {}
function found<T>(one: T | undefined): T {
  if (one === undefined) throw new Refused(REFUSED);
  return one;
}

export const memoryDocument = (given: Given[], options?: MemoryOptions): MemoryDocument =>
  new MemoryDocument(given, options);
