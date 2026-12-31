// The open document through Office.js, for the pane inside Word. What is done is worked out
// elsewhere (agent/doc): here each step is only carried out.
//
// Two things Word doesn't make easy. A place in a paragraph can only be had by looking for its
// words, so each is looked for by its words and by how often they came before. And a paragraph
// that a tracked change deletes stays in the text: nobody sees it, and it isn't counted here.
import { t } from '../i18n';
import {
  HAS_OBJECTS,
  LOCKED,
  OTHER_DOCUMENT,
  PARAGRAPH_CHANGED,
  REFUSED,
} from '../document/messages';
import { applyEdits } from '../document/edits';
import type {
  CommentInfo,
  DocumentAccess,
  DocumentInfo,
  Look,
  NewParagraph,
  Paragraph,
  Part,
  Reply,
  Spot,
  Step,
  StyleName,
  TableInfo,
  TrackedChange,
} from '../document/types';
import {
  builtIn,
  differing,
  FONT,
  fontLook,
  keyOf,
  PLACE,
  placeLook,
  setFont,
  setPlace,
} from './document-looks';

/** What this needs of Word: older versions keep the single actions. */
export const NEEDED_API = '1.6';
const has = (version: string) => Office.context.requirements.isSetSupported('WordApi', version);
/** The pane belongs to one document: no other can be in front of it. */
const ID = 'pane';
/** Word looks for no more than 255 characters at once. */
const MOST_SOUGHT = 80;
/** What stands around some words, to tell them from others like them. */
const AROUND = 16;

class Refused extends Error {}
/** Signs in Word's texts that stand for a footnote, a picture, a field, a page break and the like. */
const SIGNS = /[\u0000-\u0008\u000c\u000e-\u001f\ufffc]/g;
const plain = (text: string) => text.replace(SIGNS, '').replace(/[\r\n]+$/, '');
/** Whether what stands before an item is a number. Word's bullet of the second level is the letter o. */
const isNumber = (sign: string) =>
  sign !== 'o' && /[\p{L}\p{N}]/u.test(sign.replace(/[\ue000-\uf8ff]/g, ''));
const each = (from: number, to: number) =>
  Array.from({ length: to - from + 1 }, (_, i) => from + i);

/** A paragraph of the text, as it is by now. */
interface Own {
  para: Word.Paragraph;
  text: string;
  /** Some of its words are tracked changes. */
  tracked?: boolean;
  /** A tracked change deletes it. */
  hidden: boolean;
  nesting: number;
}
interface Cell {
  table: number;
  row: number;
  column: number;
}
type StepOf<K extends Step['do']> = Extract<Step, { do: K }>;
type Beside = Pick<Word.Paragraph & Word.Table, 'insertParagraph' | 'insertTable'>;

/** One go over to Word, with what is known of the text from step to step. */
class Page {
  private list?: Own[];
  /** Something may be deleted by a tracked change: texts have to be asked for as they read now. */
  private deletes = false;
  private readonly looks = new Map<string, Look>();

  constructor(private readonly context: Word.RequestContext) {}
  private get body() {
    return this.context.document.body;
  }
  private forget() {
    this.list = undefined;
  }

  /** All paragraphs of the main text, those that are deleted included, with more of each if asked. */
  async all(more: string[] = []): Promise<Own[]> {
    if (this.list) return this.list;
    const { context, body } = this;
    // A collection of its own each time: what was read before stays as it is.
    const { paragraphs } = body.getRange('Whole');
    paragraphs.load(['text', 'tableNestingLevel', ...more].map((one) => `items/${one}`));
    const tracked = body.getTrackedChanges();
    tracked.load('items/type');
    await context.sync();
    const { items } = paragraphs;
    this.deletes = tracked.items.length > 0;
    const now = this.deletes ? items.map((one) => one.getReviewedText('Current')) : [];
    const was = this.deletes ? items.map((one) => one.getReviewedText('Original')) : [];
    if (this.deletes) await context.sync();
    const list = items.map((para, i): Own => {
      const text = plain(now[i]?.value ?? para.text);
      const before = this.deletes ? plain(was[i].value) : text;
      return {
        ...{ para, text, nesting: para.tableNestingLevel, tracked: before !== text },
        hidden: !text && Boolean(before),
      };
    });
    // Of an empty one the texts don't tell whether it is still there.
    const empty = list.filter(({ text, hidden }) => !text && !hidden);
    if (empty.length && tracked.items.some(({ type }) => type === 'Deleted')) {
      const changes = empty.map(({ para }) => {
        const own = para.getTrackedChanges();
        own.load('items/type');
        return own;
      });
      await context.sync();
      changes.forEach(({ items: own }, i) => {
        empty[i].hidden = own.some(({ type }) => type === 'Deleted');
      });
    }
    // The words of a cell can go while the cell stays: only a whole row does.
    const cells = list.filter(({ nesting }) => nesting);
    if (cells.some(({ hidden }) => hidden)) {
      const places = await this.rawCells(cells, list);
      const stays = new Set(
        places.filter((_, i) => !cells[i].hidden).map(({ table, row }) => `${table} ${row}`),
      );
      places.forEach(({ table, row }, i) => (cells[i].hidden &&= !stays.has(`${table} ${row}`)));
    }
    return (this.list = list);
  }
  /** In which table, row and column paragraphs are, with the rows that are deleted. */
  private async rawCells(own: Own[], list: Own[]): Promise<Cell[]> {
    const cells = own.map(({ para }) => {
      const cell = para.parentTableCellOrNullObject;
      cell.load('rowIndex,cellIndex');
      return cell;
    });
    await this.context.sync();
    // Tables have no name. A new one begins where the first cell comes again, or text was between.
    let table = 0;
    return own.map((one, i): Cell => {
      const { rowIndex: row, cellIndex: column } = cells[i];
      const before = cells[i - 1];
      const isNext = i > 0 && list.indexOf(one) === list.indexOf(own[i - 1]) + 1;
      const goesBack =
        !before || row < before.rowIndex || (row === before.rowIndex && column < before.cellIndex);
      if (goesBack || !isNext || one.nesting !== own[i - 1].nesting) table++;
      return { table, row, column };
    });
  }
  /** The paragraphs that are there for the reader. */
  async seen(): Promise<Own[]> {
    return (await this.all()).filter(({ hidden }) => !hidden);
  }
  /** Their cells, counted as they are seen. */
  async cells(): Promise<Map<Own, Cell>> {
    const all = await this.all();
    const inTables = all.filter(({ nesting }) => nesting);
    if (!inTables.length) return new Map();
    const raw = await this.rawCells(inTables, all);
    const found = new Map<Own, Cell>();
    const tables: number[] = [];
    const rows = new Map<number, number[]>();
    inTables.forEach((own, i) => {
      if (own.hidden) return;
      const { table, row, column } = raw[i];
      if (!tables.includes(table)) tables.push(table);
      const known = rows.get(table) ?? [];
      rows.set(table, known);
      if (!known.includes(row)) known.push(row);
      found.set(own, {
        ...{ table: tables.indexOf(table) + 1, row: known.indexOf(row) + 1 },
        column: column + 1,
      });
    });
    return found;
  }
  /** The paragraph with this number, if it still reads as it was to. */
  private async at(number: number, was?: string): Promise<Own> {
    const own = (await this.seen())[number - 1];
    if (!own || (was !== undefined && own.text !== plain(was)))
      throw new Refused(PARAGRAPH_CHANGED);
    return own;
  }

  // Places within a paragraph.

  /** The words between some characters of paragraphs, or the place between two. */
  private async spans(
    wanted: { own: Own; from: number; to: number }[],
  ): Promise<(Word.Range | undefined)[]> {
    const { context } = this;
    /** Where some words are to be looked for, and which of them it is. */
    const seek = ({ own, from, to }: (typeof wanted)[number]) => {
      const { para, text } = own;
      if (from === to && !from) return { found: para.getRange('Start') };
      if (!from && to === text.length) {
        const range = para.getRange('Content');
        this.askFor(range);
        return { found: range, whole: true };
      }
      // A place is right after the words before it.
      const start = from === to ? Math.max(0, from - AROUND) : from;
      const pieces =
        to - start <= MOST_SOUGHT
          ? [[start, to]]
          : [
              [start, start + MOST_SOUGHT / 2],
              [to - MOST_SOUGHT / 2, to],
            ];
      return { pieces: pieces.map(([a, b]) => this.sought(own, para, text, a, b)) };
    };
    const asked = wanted.map(seek);
    await context.sync();
    const now = asked.flatMap(({ pieces = [] }) => pieces.map((one) => this.reviewed(one)));
    if (now.some((one) => one.length)) await context.sync();
    const ranges: (Word.Range | undefined)[] = [];
    let piece = 0;
    for (const [i, { found, whole, pieces = [] }] of asked.entries()) {
      const { own, from, to } = wanted[i];
      if (found) {
        ranges.push(whole && this.hasObjects(found) ? undefined : found);
        continue;
      }
      const ends: (Word.Range | undefined)[] = [];
      for (const one of pieces)
        ends.push(this.pick(one, now[piece++]) ?? (await this.near(own, one, from === to)));
      const [first, last = first] = ends;
      if (!first || !last) ranges.push(undefined);
      else if (from === to) ranges.push(first.getRange('End'));
      else if (pieces.length === 1) ranges.push(first);
      else {
        const all = first.expandTo(last);
        this.askFor(all);
        await context.sync();
        ranges.push(this.hasObjects(all) ? undefined : all);
      }
    }
    return ranges;
  }
  /** Looks for the words between two characters of a text, in the place that has that text. */
  private sought(
    own: Own,
    place: Word.Paragraph | Word.Range,
    text: string,
    from: number,
    to: number,
  ) {
    const words = text.slice(from, to);
    const at: number[] = [];
    for (let i = text.indexOf(words); i >= 0; i = text.indexOf(words, i + words.length)) at.push(i);
    const items = place.search(words.replace(/\^/g, '^^'), { matchCase: true });
    items.load('items/text');
    return { own, words, from, to, nth: at.indexOf(from), count: at.length, items };
  }
  /** Asks how what was found reads now: it may be deleted. */
  private reviewed({ items }: ReturnType<Page['sought']>) {
    return this.deletes ? items.items.map((one) => one.getReviewedText('Current')) : [];
  }
  /** The one that is meant among those that were found, if that is certain. */
  private pick(
    { words, nth, count, items }: ReturnType<Page['sought']>,
    now: OfficeExtension.ClientResult<string>[],
  ): Word.Range | undefined {
    // Word takes “ for ", and finds what is deleted.
    const all = items.items.filter(
      (one, i) => plain(one.text) === words && (!now.length || plain(now[i].value) === words),
    );
    return nth >= 0 && all.length === count ? all[nth] : undefined;
  }
  /** Looks for words by what is around them, where they can't be counted. */
  private async near(
    { para, text }: Own,
    { own, from, to }: ReturnType<Page['sought']>,
    isPlace: boolean,
  ): Promise<Word.Range | undefined> {
    const { context } = this;
    /** The first of some stretches that can be told from others like them. */
    const firstOf = async (stretches: [number, number][]) => {
      for (const [a, b] of stretches) {
        const one = this.sought(own, para, text, a, b);
        await context.sync();
        const now = this.reviewed(one);
        if (now.length) await context.sync();
        const found = this.pick(one, now);
        if (found) return found;
      }
      return undefined;
    };
    const lengths = [6, 2, 1].filter((length) => length < to - from);
    // For a place the last few characters before it do: a footnote may be among the others.
    const last = () => firstOf(lengths.map((length) => [to - length, to]));
    const found = isPlace ? await last() : undefined;
    if (found) return found;
    const [start, end] = [Math.max(0, from - AROUND), Math.min(text.length, to + AROUND)];
    for (const [a, b] of [
      [start, end],
      [start, to],
      [from, end],
    ]) {
      if (b - a > MOST_SOUGHT * 2 || (a === from && b === to)) continue;
      const around = this.sought(own, para, text, a, b);
      await this.context.sync();
      const now = this.reviewed(around);
      if (now.length) await this.context.sync();
      const place = around.count === 1 ? this.pick(around, now) : undefined;
      if (!place) continue;
      const inside = this.sought(own, place, text.slice(a, b), from - a, to - a);
      await this.context.sync();
      const reads = this.reviewed(inside);
      if (reads.length) await this.context.sync();
      const one = this.pick(inside, reads);
      if (one) return one;
    }
    // Something that is deleted may be between its words: from the first of them to the last.
    if (isPlace) return undefined;
    const first = await firstOf(lengths.map((length) => [from, from + length]));
    const until = first && (await last());
    if (!first || !until) return undefined;
    const all = first.expandTo(until);
    this.askFor(all);
    await context.sync();
    return this.hasObjects(all) ? undefined : all;
  }
  private askFor(range: Word.Range) {
    range.footnotes.load('items');
    range.endnotes.load('items');
    range.inlinePictures.load('items');
    range.fields.load('items');
  }
  private hasObjects({ footnotes, endnotes, inlinePictures, fields }: Word.Range): boolean {
    return [footnotes, endnotes, inlinePictures, fields].some(({ items }) => items.length > 0);
  }
  private async span(own: Own, from: number, to: number): Promise<Word.Range> {
    const [range] = await this.spans([{ own, from, to }]);
    if (!range) throw new Refused(HAS_OBJECTS);
    return range;
  }

  /**
   * Changes words of paragraphs, as many as follow each other in the steps. It says how many are
   * done, and why the next one isn't.
   */
  async words(steps: StepOf<'words'>[]): Promise<{ done: number; failed?: string }> {
    const ready: { own: Own; edits: StepOf<'words'>['edits']; now: string }[] = [];
    let failed: string | undefined;
    for (const { at, was, edits } of steps) {
      try {
        // Twice in one paragraph: by the second time its words are others.
        const there = (await this.seen())[at - 1];
        if (ready.some(({ own }) => own === there)) break;
        const own = await this.at(at, was);
        ready.push({ own, edits, now: applyEdits(own.text, edits) });
      } catch (error) {
        if (!(error instanceof Refused)) throw error;
        failed = error.message;
        break;
      }
    }
    const ranges = await this.spans(
      ready.flatMap(({ own, edits }) => edits.map(({ from, to }) => ({ own, from, to }))),
    );
    let next = 0;
    let done = 0;
    for (const { own, edits } of ready) {
      const mine = ranges.slice(next, (next += edits.length));
      if (mine.some((one) => !one)) {
        failed = HAS_OBJECTS;
        break;
      }
      // From the last to the first: what comes before stays where it is.
      for (let i = edits.length - 1; i >= 0; i--) {
        const { from, to, text } = edits[i];
        // A line break within a paragraph has a sign of its own.
        const words = text.replace(/\n/g, '\u000b');
        if (!words) mine[i]!.delete();
        else if (from < to) mine[i]!.insertText(words, 'Replace');
        else if (from) mine[i]!.insertText(words, 'End');
        else own.para.insertText(words, 'Start');
      }
      done++;
    }
    try {
      await this.context.sync();
    } catch {
      // What came before the one that Word refused is done.
      this.forget();
      const now = await this.seen();
      const at = ready.findIndex(({ now: text }, i) => now[steps[i].at - 1]?.text !== text);
      return { done: at < 0 ? done : at, failed: REFUSED };
    }
    for (const { own, now } of ready.slice(0, done)) own.text = plain(now);
    if (steps.length) this.deletes = true;
    return { done, ...(failed && { failed }) };
  }

  // New paragraphs, their styles, lists and looks.

  /** What a paragraph is beside: a table goes as a whole. */
  private async beside({ para, nesting }: Own): Promise<Beside> {
    if (!nesting) return para as Beside;
    let table = para.parentTableOrNullObject;
    for (let depth = nesting; depth > 1; depth--) table = table.parentTableOrNullObject;
    return table as unknown as Beside;
  }
  /** Where what is new goes in the list of what there is. */
  private async placeOf(own: Own, side: 'before' | 'after'): Promise<number> {
    const all = await this.all();
    const at = all.indexOf(own);
    if (!own.nesting) return side === 'after' ? at + 1 : at;
    let edge = at;
    const by = side === 'after' ? 1 : -1;
    while (all[edge + by]?.nesting) edge += by;
    return side === 'after' ? edge + 1 : edge;
  }
  async add({ at, side, was, paragraphs }: StepOf<'add'>) {
    const own = await this.at(at, was);
    const place = await this.placeOf(own, side);
    const beside = await this.beside(own);
    const where = side === 'after' ? 'After' : 'Before';
    const made: Own[] = [];
    let last: Word.Paragraph | undefined;
    let before: NewParagraph | undefined;
    let base: Look = {};
    for (const one of paragraphs) {
      const para: Word.Paragraph = last
        ? last.insertParagraph('', 'After')
        : beside.insertParagraph('', where);
      const isSame =
        before &&
        JSON.stringify([before.style, before.item, before.look]) ===
          JSON.stringify([one.style, one.item, one.look]);
      if (!isSame) base = await this.dressNew(para, one);
      this.fill(para, one.parts, base);
      await this.context.sync();
      const text = plain(one.parts.map(({ text: words }) => words).join(''));
      made.push({ para, text, hidden: false, nesting: 0 });
      last = para;
      before = one;
    }
    (await this.all()).splice(place, 0, ...made);
  }
  /** Writes the words of a new paragraph. Each part looks as it is to, whatever is before it. */
  private fill(para: Word.Paragraph, parts: Part[], base: Look) {
    const keys = [
      ...new Set(parts.flatMap(({ look = {} }) => Object.keys(look))),
    ] as (keyof Look)[];
    const links: [Word.Range, string][] = [];
    for (const { text, look = {}, link } of parts) {
      if (!text) continue;
      const range = para.insertText(text.replace(/\n/g, '\u000b'), 'End');
      const own = Object.fromEntries(
        keys.map((key) => [key, look[key] ?? base[key] ?? (key === 'color' ? '#000000' : false)]),
      ) as Look;
      if (keys.length) setFont(range.font, own);
      if (link) links.push([range, link]);
    }
    // At last: what is written behind a link would become a part of it.
    for (const [range, link] of links) range.hyperlink = link;
  }
  /** Makes a new paragraph what it is to be, whatever the one is beside which it was put. */
  private async dressNew(para: Word.Paragraph, { style, item, look = {} }: NewParagraph) {
    const kind = 'key' in style ? /^list (bullet|number)$/.exec(style.key)?.[1] : undefined;
    const own = item ?? (kind ? { depth: 0, ordered: kind === 'number' } : undefined);
    if (!kind) this.setStyle(para, style);
    await this.setItem(para, own ?? null);
    const wanted = { ...(await this.styleLook(para)), ...look };
    await this.setLook(para, wanted);
    return wanted;
  }
  private setStyle(para: Word.Paragraph, style: StyleName) {
    if ('name' in style) para.style = style.name;
    else {
      const name = builtIn(style.key);
      if (name) para.styleBuiltIn = name;
    }
  }
  /** How the style of a paragraph looks. */
  private async styleLook(para: Word.Paragraph): Promise<Look> {
    para.load('style');
    await this.context.sync();
    const known = this.looks.get(para.style);
    if (known) return known;
    const style = this.context.document.getStyles().getByNameOrNullObject(para.style);
    style.load('isNullObject');
    style.font.load(FONT);
    style.paragraphFormat.load(PLACE);
    let look: Look = {};
    try {
      await this.context.sync();
      if (!style.isNullObject)
        look = { ...fontLook(style.font), ...placeLook(style.paragraphFormat as never) };
    } catch {
      // Then it keeps what it has.
    }
    this.looks.set(para.style, look);
    return look;
  }
  /** Sets what of a look a paragraph doesn't have yet. Words that stand out in it stay so. */
  private async setLook(para: Word.Paragraph, wanted: Look, mixed = false) {
    para.load(PLACE);
    para.font.load(FONT);
    await this.context.sync();
    const now = { ...fontLook(para.font), ...placeLook(para) };
    const own = differing(now, wanted, mixed);
    setPlace(para, own);
    setFont(para.font, own);
  }
  /** Puts a paragraph into a list, or takes it out of one. */
  private async setItem(
    para: Word.Paragraph,
    item: { depth: number; ordered: boolean; first?: boolean } | null,
    above?: Word.Paragraph,
  ) {
    const now = para.listItemOrNullObject;
    now.load('level,listString');
    const other = above?.listItemOrNullObject;
    other?.load('listString');
    const list = above?.listOrNullObject;
    list?.load('id');
    await this.context.sync();
    const fits =
      !now.isNullObject && item && !item.first && isNumber(now.listString) === item.ordered;
    if (!now.isNullObject && !fits) para.detachFromList();
    if (!item) return;
    if (!fits) {
      const joins =
        list &&
        other &&
        !list.isNullObject &&
        !item.first &&
        isNumber(other.listString) === item.ordered;
      if (joins) return void para.attachToList(list.id, item.depth);
      const made = para.startNewList();
      if (item.ordered) made.setLevelNumbering(item.depth, 'Arabic', [item.depth, '.']);
      else made.setLevelBullet(item.depth, 'Solid');
      if (item.depth) para.listItem.level = item.depth;
    } else if (now.level !== item.depth) para.listItem.level = item.depth;
  }
  async dress({ at, was, style, item, look = {}, part }: StepOf<'dress'>) {
    const own = await this.at(at, was);
    const { para } = own;
    if (part) {
      const range = await this.span(own, part.from, part.to);
      setFont(range.font, look);
      return this.context.sync();
    }
    const kind =
      style && 'key' in style ? /^list (bullet|number)$/.exec(style.key)?.[1] : undefined;
    const wanted = kind ? { depth: 0, ordered: kind === 'number' } : item;
    if (style && !kind) {
      this.setStyle(para, style);
      // What it had besides its style goes, but for words that stand out.
      await this.setLook(para, await this.styleLook(para));
    }
    if (wanted !== undefined) {
      const all = await this.seen();
      await this.setItem(para, wanted, all[at - 2]?.para);
    }
    if (Object.keys(look).length) await this.setLook(para, look, true);
    return this.context.sync();
  }

  // Taking out and moving.

  private async several(at: number, was: string[]): Promise<Own[]> {
    const all: Own[] = [];
    for (const [i, text] of was.entries()) all.push(await this.at(at + i, text));
    return all;
  }
  async remove({ at, was }: StepOf<'remove'>, track: boolean) {
    const own = await this.several(at, was);
    this.strike(own);
    await this.context.sync();
    await this.gone(own, track);
  }
  /**
   * Deletes paragraphs, and the tables among them as a whole. The first ones first: a text that
   * ends with a table would get another paragraph.
   */
  private strike(own: Own[]) {
    own.forEach(({ para, nesting }, i) => {
      if (!nesting) para.delete();
      else if (!own[i - 1]?.nesting) para.parentTableOrNullObject.delete();
    });
  }
  /** What is left of paragraphs that were deleted. */
  private async gone(own: Own[], track: boolean) {
    // One that was new with a tracked change goes without a trace, and a text ends with a
    // paragraph, however empty: only Word knows which there are.
    const all = await this.all();
    this.deletes ||= track;
    if (track || own.includes(all[all.length - 1])) return this.forget();
    this.list = all.filter((one) => !own.includes(one));
  }
  /** Markup carries all of it over: words that stand out, links, footnotes. */
  async move({ at, was, to, side, beside: text }: StepOf<'move'>, track: boolean) {
    const { context } = this;
    const own = await this.several(at, was);
    const target = await this.at(to, text);
    if (own.includes(target)) throw new Refused(REFUSED);
    // What is deleted among them stays where it is.
    const groups: Own[][] = [];
    let list = await this.all();
    for (const one of list.slice(list.indexOf(own[0]), list.indexOf(own[own.length - 1]) + 1)) {
      if (one.hidden && !one.nesting) groups.push([]);
      else (groups[groups.length - 1] ?? groups[groups.push([]) - 1]).push(one);
    }
    const some = groups.filter((group) => group.length);
    const markup = some.map((group) => this.rangeOf(group).getOoxml());
    await context.sync();
    const isBefore = side === 'before';
    // Beside a table there has to be a paragraph to put it next to, for as long as it takes.
    const helper = target.nesting
      ? (await this.beside(target)).insertParagraph('', isBefore ? 'Before' : 'After')
      : undefined;
    if (helper) await context.sync();
    const place = (helper ?? target.para).getRange('Whole');
    let next = await this.placeOf(target, side);
    this.forget();
    list = await this.all();
    // Each goes right beside the place: before it from the first to the last, or the other way.
    const order = some.map((group, i) => ({ group, markup: markup[i].value }));
    for (const one of isBefore ? order : order.reverse()) {
      place.insertOoxml(one.markup, isBefore ? 'Before' : 'After');
      await context.sync();
      this.forget();
      const now = await this.all();
      // Word puts an empty paragraph behind markup now and then.
      const extra = now[next + one.group.length + (helper && !isBefore ? 1 : 0)];
      if (now.length > list.length + one.group.length && extra && !extra.text) {
        extra.para.delete();
        await context.sync();
        this.forget();
      }
      if (isBefore) next += one.group.length;
      list = await this.all();
    }
    helper?.delete();
    this.strike(own);
    await context.sync();
    this.deletes ||= track;
    this.forget();
  }

  // Tables.

  /** A cell of a row or a column, by the numbers that are seen. */
  private async cellAt(table: number, row?: number, column?: number): Promise<Own> {
    for (const [own, cell] of await this.cells())
      if (
        cell.table === table &&
        cell.row === (row ?? cell.row) &&
        cell.column === (column ?? cell.column)
      )
        return own;
    throw new Refused(PARAGRAPH_CHANGED);
  }
  async addTable({ at, side, was, rows }: StepOf<'addTable'>) {
    const own = await this.at(at, was);
    const first = this.body.tables;
    first.load('items/style');
    await this.context.sync();
    const beside = await this.beside(own);
    const where = side === 'after' ? 'After' : 'Before';
    const table = beside.insertTable(rows.length, rows[0].length, where, rows);
    table.headerRowCount = 1;
    // Like the others there are.
    const [other] = first.items;
    if (other?.style) table.style = other.style;
    else table.styleBuiltIn = 'GridTable1Light';
    await this.context.sync();
    this.forget();
  }
  async removeTable({ table }: StepOf<'removeTable'>) {
    const { para } = await this.cellAt(table);
    para.parentTableOrNullObject.delete();
    await this.context.sync();
    this.forget();
  }
  async addRows({ table, at, side, rows }: StepOf<'addRows'>) {
    const { para } = await this.cellAt(table, at);
    const cell = para.parentTableCellOrNullObject;
    cell.insertRows(side === 'after' ? 'After' : 'Before', rows.length, rows);
    await this.context.sync();
    this.forget();
  }
  async removeRows({ table, at, count }: StepOf<'removeRows'>) {
    const cells: Own[] = [];
    for (const row of each(at, at + count - 1)) cells.push(await this.cellAt(table, row));
    for (const { para } of cells.reverse()) para.parentTableCellOrNullObject.deleteRow();
    await this.context.sync();
    this.forget();
  }
  async addColumn({ table, at, side, cells }: StepOf<'addColumn'>) {
    const { para } = await this.cellAt(table, 1, at);
    // A row that is deleted, but still there, gets a cell as well.
    const all = await this.all();
    const inTables = all.filter(({ nesting }) => nesting);
    const raw = await this.rawCells(inTables, all);
    const own = raw[inTables.findIndex((one) => one.para === para)].table;
    const rows = [...new Set(raw.flatMap((one) => (one.table === own ? [one.row] : [])))];
    const seen = rows.filter((row) =>
      inTables.some((one, i) => raw[i].table === own && raw[i].row === row && !one.hidden),
    );
    const values = rows.map((row) => [cells[seen.indexOf(row)] ?? '']);
    const cell = para.parentTableCellOrNullObject;
    cell.insertColumns(side === 'after' ? 'After' : 'Before', 1, values);
    await this.context.sync();
    this.forget();
  }
  async removeColumn({ table, at }: StepOf<'removeColumn'>) {
    const { para } = await this.cellAt(table, undefined, at);
    para.parentTableCellOrNullObject.deleteColumn();
    await this.context.sync();
    this.forget();
  }

  // Comments and tracked changes.

  async comment({ at, was, part, text }: StepOf<'comment'>): Promise<Reply> {
    const own = await this.at(at, was);
    const range = part
      ? await this.span(own, part.from, part.to)
      : own.para.getRange(own.text ? 'Content' : 'Whole');
    const comment = range.insertComment(text);
    comment.load('id');
    await this.context.sync();
    return { id: comment.id };
  }
  private async commentWith(id: string): Promise<Word.Comment> {
    const comments = this.body.getComments();
    comments.load('items/id');
    await this.context.sync();
    const own = comments.items.find((one) => one.id === id);
    if (!own) throw new Refused(REFUSED);
    return own;
  }
  async note(step: StepOf<'uncomment' | 'reply' | 'resolve'>) {
    const own = await this.commentWith(step.id);
    if (step.do === 'uncomment') own.delete();
    else if (step.do === 'reply') own.reply(step.text);
    else own.resolved = step.on;
    await this.context.sync();
  }

  /** Some paragraphs, or, with a count of 0, those that are deleted right before one. */
  private async stretch({ at, count }: { at: number; count: number }): Promise<Own[]> {
    const all = await this.all();
    const seen = await this.seen();
    if (count) {
      const [first, last] = [seen[at - 1], seen[at + count - 2]];
      if (!first || !last) throw new Refused(PARAGRAPH_CHANGED);
      return all.slice(all.indexOf(first), all.indexOf(last) + 1);
    }
    const from = at > 1 ? all.indexOf(seen[at - 2]) + 1 : 0;
    const to = seen[at - 1] ? all.indexOf(seen[at - 1]) : all.length;
    return all.slice(from, to);
  }
  /** The text from the first of some paragraphs to the last. */
  private rangeOf(own: Own[]): Word.Range {
    return own[0].para.getRange('Whole').expandTo(own[own.length - 1].para.getRange('Whole'));
  }
  private async changesIn(range: Word.Range) {
    const changes = range.getTrackedChanges();
    changes.load('items/type,items/text,items/author');
    await this.context.sync();
    const KINDS = { Added: 'added', Deleted: 'deleted', Formatted: 'looks' } as const;
    const found = changes.items.flatMap((item) => {
      const kind = KINDS[item.type as keyof typeof KINDS];
      if (!kind) return [];
      const text = kind === 'looks' ? '' : plain(item.text.replace(/\r\n?/g, '\n'));
      return [{ item, change: { kind, text, author: item.author } satisfies TrackedChange }];
    });
    return { all: changes, found };
  }
  async tracked(step: StepOf<'tracked'>): Promise<Reply> {
    const own = await this.stretch(step);
    if (!own.length) return { tracked: [] };
    const { found } = await this.changesIn(this.rangeOf(own));
    return { tracked: found.map(({ change }) => change) };
  }
  async settle(step: StepOf<'settle'>) {
    const isSame = (a: TrackedChange, b: TrackedChange) => a.kind === b.kind && a.text === b.text;
    const { how, keep = [] } = step;
    const own = await this.stretch(step);
    if (!own.length) return;
    const range = this.rangeOf(own);
    this.forget();
    // One after the other, since with one of them others may go as well, unless all of them go.
    for (let left = Infinity; ;) {
      const { all, found } = await this.changesIn(range);
      const kept = [...keep];
      const open = found.filter(({ change }) => {
        const at = kept.findIndex((one) => isSame(one, change));
        if (at >= 0) kept.splice(at, 1);
        return at < 0;
      });
      if (!open.length || open.length >= left) return;
      left = open.length;
      const [{ item }] = open;
      if (how === 'accept') {
        if (keep.length) item.accept();
        else all.acceptAll();
      } else if (keep.length) item.reject();
      else all.rejectAll();
      try {
        await this.context.sync();
      } catch (error) {
        // The text it was about is gone with it.
        if ((error as { code?: unknown }).code !== 'ItemNotFound') throw error;
        return;
      }
    }
  }
  async select({ at, to }: StepOf<'select'>) {
    const [first, last] = [await this.at(at), await this.at(to)];
    first.para.getRange('Start').expandTo(last.para.getRange('Content')).select();
    await this.context.sync();
  }

  // Reading all of it.

  async overview(): Promise<DocumentInfo> {
    const { context, body } = this;
    const { document } = context;
    document.load('changeTrackingMode');
    const all = await this.all([
      ...['style', 'styleBuiltIn', 'outlineLevel', 'isListItem', ...PLACE.split(',')],
      ...FONT.split(',').map((one) => `font/${one}`),
    ]);
    const seen = all.filter(({ hidden }) => !hidden);
    const tracked = body.getTrackedChanges();
    tracked.load('items/type');
    const comments = body.getComments();
    comments.load('items/id');
    const { footnotes, endnotes, inlinePictures } = body;
    for (const one of [footnotes, endnotes, inlinePictures]) one.load('items');
    const { sections } = document;
    sections.load('items');
    await context.sync();
    const margins = sections.items.slice(0, 1).flatMap((section) => {
      const own = [section.getHeader('Primary'), section.getFooter('Primary')];
      for (const one of own) one.load('text');
      return own;
    });
    const items = seen.map(({ para }) => {
      if (!para.isListItem) return undefined;
      const item = para.listItemOrNullObject;
      item.load('level,listString');
      return item;
    });
    const notes = comments.items.length
      ? seen.map(({ para }) => {
          const own = para.getComments();
          own.load('items/id');
          return own;
        })
      : [];
    const texts = comments.items.map((one) => {
      one.load('content,authorName,resolved');
      one.replies.load('items/content,items/authorName');
      return one.getRange().getReviewedText('Current');
    });
    await context.sync();
    const cells = await this.cells();
    const info: CommentInfo[] = comments.items.flatMap((one, i) => {
      const at = notes.findIndex((own) => own.items.some(({ id }) => id === one.id)) + 1;
      return at
        ? [
            {
              ...{ id: one.id, at, on: plain(texts[i].value), text: one.content },
              author: one.authorName,
              ...(one.resolved && { resolved: true }),
              replies: one.replies.items.map(({ authorName: author, content: text }) => ({
                author,
                text,
              })),
            },
          ]
        : [];
    });
    const paragraphs = seen.map((own, i): Paragraph => {
      const { para, text } = own;
      const { style } = para;
      const key = keyOf(String(para.styleBuiltIn));
      const level = key
        ? Number(/^heading (\d)$/.exec(key)?.[1] ?? 0)
        : para.outlineLevel >= 1 && para.outlineLevel <= 9
          ? para.outlineLevel
          : 0;
      const item = items[i];
      const sign =
        item && !item.isNullObject ? item.listString.replace(/[\ue000-\uf8ff]/g, '•') : '';
      const cell = cells.get(own);
      return {
        ...{ text, style },
        ...(key && { key }),
        ...(level && { level }),
        ...(item &&
          !item.isNullObject && {
            item: {
              ...{ depth: item.level, sign: sign || '•' },
              ordered: isNumber(sign),
            },
          }),
        ...(cell && { cell }),
        look: { ...fontLook(para.font), ...placeLook(para) },
        ...(own.tracked && { tracked: true }),
      };
    });
    // That only the looks were changed can't be told from the words.
    if (tracked.items.some(({ type }) => type === 'Formatted')) {
      const own = seen.map(({ para }) => {
        const changes = para.getTrackedChanges();
        changes.load('items/type');
        return changes;
      });
      await context.sync();
      own.forEach(({ items: some }, i) => {
        if (some.length) paragraphs[i].tracked = true;
      });
    }
    const selected = await this.selection();
    const headers = margins.some(({ text }) => plain(text).trim());
    const [marks, pictures] = [
      footnotes.items.length + endnotes.items.length,
      inlinePictures.items.length,
    ];
    return {
      ...{ id: ID, name: nameOf(), paragraphs, comments: info },
      tables: await this.tables(cells),
      ...(selected && { selected }),
      tracking: document.changeTrackingMode !== 'Off',
      tracked: tracked.items.length,
      ...(isReadOnly() && { locked: true }),
      ...((headers || marks || pictures) && {
        besides: {
          ...(headers && { headers }),
          ...(marks && { notes: marks }),
          ...(pictures && { pictures }),
        },
      }),
    };
  }
  private async tables(cells: Map<Own, Cell>): Promise<TableInfo[]> {
    const first = new Map<number, { own: Own; rows: number; columns: number }>();
    for (const [own, { table, row, column }] of cells) {
      const known = first.get(table) ?? { own, rows: 0, columns: 0 };
      first.set(table, known);
      known.rows = Math.max(known.rows, row);
      known.columns = Math.max(known.columns, column);
    }
    const all = [...first.values()].map(({ own, ...size }) => {
      const table = own.para.parentTableOrNullObject;
      table.load('headerRowCount');
      return { table, size };
    });
    if (all.length) await this.context.sync();
    return all.map(({ table, size }) => ({
      ...size,
      ...(table.headerRowCount > 0 && { header: true }),
    }));
  }
  /** What is selected, by paragraphs and characters. In a header or a note it is nowhere. */
  private async selection(): Promise<DocumentInfo['selected']> {
    const { context, body } = this;
    try {
      const selection = context.document.getSelection();
      const start = body.getRange('Start');
      const ends = [selection.getRange('Start'), selection.getRange('End')];
      const before = ends.map((end) => {
        const { paragraphs } = start.expandTo(end);
        paragraphs.load('items/tableNestingLevel');
        return paragraphs;
      });
      await context.sync();
      const all = await this.all();
      const rests = ends.map((end, i) => {
        const own = all[before[i].items.length - 1];
        return { own, text: own.para.getRange('Start').expandTo(end).getReviewedText('Current') };
      });
      await context.sync();
      const [from, to] = rests.map(({ own, text }): Spot => {
        const seen = all.filter((one) => !one.hidden || one === own);
        const at = seen.indexOf(own) + 1;
        const offset = Math.min(plain(text.value).length, own.text.length);
        // In what is deleted it is at the end of what is before that.
        if (own.hidden) return { at: Math.max(1, at - 1), offset: seen[at - 2]?.text.length ?? 0 };
        return { at, offset };
      });
      return { from, to };
    } catch {
      return undefined;
    }
  }
}

const isReadOnly = () =>
  String((Office.context.document as { mode?: unknown }).mode).toLowerCase() === 'readonly';
/** The name of the file, which only its address tells. */
function nameOf(): string {
  const { url = '' } = Office.context.document ?? {};
  const [last = ''] = (url ?? '').split(/[?#]/)[0].split(/[\\/]/).slice(-1);
  try {
    return decodeURIComponent(last) || t('文档', 'Document');
  } catch {
    return last;
  }
}

const isRefusal = (error: unknown) =>
  error instanceof Refused ||
  /AccessDenied|NotAllowed|GeneralException|InvalidArgument|ItemNotFound|SearchString/.test(
    String((error as { code?: unknown }).code),
  );

async function run(steps: Step[], document: string, track: boolean) {
  const replies: Reply[] = [];
  const failure = (failed?: string) => ({ replies, ...(failed && { failed }) });
  if (document !== ID) return failure(OTHER_DOCUMENT);
  if (!steps.length) return failure();
  if (isReadOnly() && steps.some((step) => step.do !== 'select')) return failure(LOCKED);
  return Word.run(async (context) => {
    const page = new Page(context);
    const { document: own } = context;
    own.load('changeTrackingMode');
    await context.sync();
    const mode = own.changeTrackingMode;
    const wanted = track ? 'TrackAll' : 'Off';
    const writes = steps.some(({ do: kind }) => kind !== 'select' && kind !== 'tracked');
    if (writes && mode !== wanted) own.changeTrackingMode = wanted;
    let failed: string | undefined;
    try {
      while (replies.length < steps.length && !failed) {
        const step = steps[replies.length];
        try {
          if (step.do === 'words') {
            const some = steps.slice(replies.length);
            const next = some.findIndex((one) => one.do !== 'words');
            const all = (next < 0 ? some : some.slice(0, next)) as StepOf<'words'>[];
            const { done, failed: why } = await page.words(all);
            replies.push(...all.slice(0, done).map(() => ({})));
            failed = why;
            if (!done && !why) failed = REFUSED;
          } else replies.push(await carryOut(page, step, track));
        } catch (error) {
          if (!isRefusal(error)) throw error;
          failed = error instanceof Refused ? error.message : REFUSED;
        }
      }
    } finally {
      if (writes && mode !== wanted) {
        own.changeTrackingMode = mode;
        await context.sync().catch(() => undefined);
      }
    }
    return failure(failed);
  });
}
async function carryOut(
  page: Page,
  step: Exclude<Step, { do: 'words' }>,
  track: boolean,
): Promise<Reply> {
  switch (step.do) {
    case 'add':
      await page.add(step);
      return {};
    case 'remove':
      await page.remove(step, track);
      return {};
    case 'move':
      await page.move(step, track);
      return {};
    case 'dress':
      await page.dress(step);
      return {};
    case 'addTable':
      await page.addTable(step);
      return {};
    case 'removeTable':
      await page.removeTable(step);
      return {};
    case 'addRows':
      await page.addRows(step);
      return {};
    case 'removeRows':
      await page.removeRows(step);
      return {};
    case 'addColumn':
      await page.addColumn(step);
      return {};
    case 'removeColumn':
      await page.removeColumn(step);
      return {};
    case 'comment':
      return page.comment(step);
    case 'uncomment':
    case 'reply':
    case 'resolve':
      await page.note(step);
      return {};
    case 'tracked':
      return page.tracked(step);
    case 'settle':
      await page.settle(step);
      return {};
    case 'select':
      await page.select(step);
      return {};
  }
}

/** The document that the pane is in, where Word is new enough for it. */
export function createDocumentAccess(): DocumentAccess | undefined {
  if (!has(NEEDED_API)) return undefined;
  return {
    overview: () => Word.run((context) => new Page(context).overview()),
    run,
  };
}
