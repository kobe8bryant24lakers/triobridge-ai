// A Word as macOS scripts it. The helper of the separate window is run against it. What isn't
// documented about the real Word can be set.
import { readFileSync } from 'node:fs';
import { runInNewContext } from 'node:vm';
import type { Given, MemoryDocument } from '../../src/document/memory';
import type { DocumentAccess, DocumentInfo, Look, Reply, Step } from '../../src/document/types';
// @ts-expect-error It is plain JavaScript.
import * as documentSteps from '../../offline/app/document-steps.mjs';
import {
  refuse,
  WordStandIn,
  type Char,
  type Note,
  type Para,
  type Place,
  type Unknowns,
} from './word-standin';

export interface MacUnknowns extends Unknowns {
  /** It answers for all elements at once. */
  atOnce?: boolean;
  /** Colors go up to 65535. */
  fineColors?: boolean;
  /** Its own styles are constants, and not names. */
  styleConstants?: boolean;
}

type Scripted = Record<string, unknown>;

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
/** The colors of the theme, and what Word says of letters in two that are made of them. */
const THEME = {
  ...{ dark1: '#000000', light1: '#FFFFFF', dark2: '#0E2841', light2: '#E8E8E8' },
  ...{ accent1: '#156082', accent2: '#E97132' },
};
const THEMED: Record<string, { name: string; color: string }> = {
  '#0F4761': { name: 'first accent theme color', color: '#FFBF00' },
  '#404040': { name: 'first text theme color', color: '#BFFF00' },
};
const holds = ({ start, end }: Place, ...places: number[]) =>
  places.every((one) => one >= start && one < end);
const byValue = (all: Record<string, string>, value: unknown) => {
  const found = Object.keys(all).find((one) => all[one] === value);
  if (!found) throw new Error(`Word doesn’t know ${String(value)}.`);
  return found;
};
/** How often it was asked something: each time takes a sixtieth of a second. */
export const asked = { times: 0 };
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
      if (!get) return refuse(`there is no ${key}`);
      const ask = () => {
        asked.times++;
        return get();
      };
      return Object.assign(ask, get);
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
/**
 * The same of many things: a call gives a list. Of what is inside of them, such as the text of all
 * paragraphs, Word 16.115 only gives a list of nothing.
 */
function ofAll(all: () => unknown[], atOnce: boolean, isInside = false): unknown {
  return new Proxy(() => undefined, {
    apply() {
      if (!atOnce) refuse('it can’t be asked of all at once');
      return all().map((one) => (isInside ? null : (one as () => unknown)()));
    },
    get(_, key) {
      if (typeof key === 'symbol') return undefined;
      return ofAll(() => all().map((one) => (one as Scripted)[key]), atOnce, true);
    },
  });
}
/** All that is said of something in one answer. */
const altogether = (own: Record<string, () => unknown>) => ({
  properties: {
    get: () => Object.fromEntries(Object.entries(own).map(([key, value]) => [key, value()])),
  },
});
/** `isMany`: asked of all at once it takes minutes. `isInside`: how many there are isn't known. */
function elements(
  all: () => Scripted[],
  atOnce: boolean,
  { byName, isMany, isInside }: Elements = {},
): unknown {
  return new Proxy([], {
    get(_, key) {
      if (typeof key === 'symbol') return undefined;
      if (key === 'length') {
        asked.times++;
        return isInside ? 0 : all().length;
      }
      if (key === 'byName') return byName ?? refuse('they have no names');
      if (/^\d+$/.test(key)) return all()[Number(key)] ?? refuse(`there is no element ${key}`);
      if (isMany) throw new Error(`This asks for the ${key} of all at once.`);
      return (ofAll(all, atOnce) as Scripted)[key];
    },
  });
}
interface Elements {
  byName?: (name: string) => Scripted;
  isMany?: boolean;
  isInside?: boolean;
}

type Change = ReturnType<WordStandIn['changes']>[number];
interface Behavior {
  defaultListBehavior?: string;
}
interface Template {
  listTemplate: { list?: number };
  continuePreviousList: boolean;
  applyTo: string;
}
/** Without it a list has one level. */
const LEVELS = 'word10 list behavior';
const keyOf = (value: string) => Object.keys(CONSTANTS).find((one) => CONSTANTS[one] === value);
const styleOf = (value: string) => {
  const key = keyOf(value);
  return key ? { key } : { name: value };
};

export class MacWord extends WordStandIn {
  /** What was asked of it, for tests that count. */
  readonly asked: string[] = [];
  /** Lists that something has joined. */
  private readonly outlines = new Set<number>();
  private readonly unknowns: Required<MacUnknowns>;
  constructor(given: Given[] | MemoryDocument, unknowns: MacUnknowns = {}) {
    super(given, unknowns);
    this.unknowns = {
      ...{ atOnce: true, fineColors: false, styleConstants: false },
      ...this.known,
      ...unknowns,
    };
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
  /** Letters that differ aren’t bold, aren’t italic and aren’t struck out, and have any color. */
  private font(start: number, end: number): Scripted {
    const plain = (key: keyof Look, none: unknown) => ({
      get: () => this.common(start, end, key) ?? none,
      set: (value: never) => this.setLetters(start, end, key, value),
    });
    const color = () => this.common(start, end, 'color') as string | undefined;
    const own = {
      bold: plain('bold', false),
      italic: plain('italic', false),
      strikeThrough: plain('strike', false),
      fontSize: plain('size', null),
      name: plain('font', ''),
      eastAsianName: {
        get: () => '+Body Asian ()',
        // Only a font that has such signs.
        set: (value: never) =>
          /^(?:Aptos|Arial|Calibri|Times)/.test(value)
            ? refuse('it doesn’t understand the message')
            : this.setLetters(start, end, 'font', value),
      },
      underline: {
        get: () => this.underlined(start, end),
        set: (value: never) => this.setLetters(start, end, 'underline', value !== 'underline none'),
      },
      color: {
        get: () => this.rgb(THEMED[color() ?? '']?.color ?? color() ?? '#7F9698'),
        set: (value: never) => this.setLetters(start, end, 'color', this.hex(value)),
      },
      colorIndex: { get: () => (color() === undefined ? null : 'auto') },
      colorThemeIndex: { get: () => THEMED[color() ?? '']?.name ?? 'no theme color' },
    };
    const gets = Object.entries(own).map(([key, { get }]) => [key, get] as const);
    return scripted({ ...own, ...altogether(Object.fromEntries(gets)) });
  }
  private underlined(start: number, end: number) {
    const own = this.common(start, end, 'underline');
    return own === undefined ? null : own ? 'underline single' : 'underline none';
  }
  private placing(start: number, end: number, left: string): Scripted {
    const number = (key: keyof Look, by = 1) => ({
      get: () => Number(this.common(start, end, key) ?? 9999999) * by,
      set: (value: never) => this.setPlace(start, end, key, Math.round((value / by) * 100) / 100),
    });
    const own = {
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
      outlineLevel: {
        get: () => {
          const all = this.paras(start, end).map(({ mark }) => mark.format?.style ?? '');
          const levels = new Set(all.map((style) => this.styles.get(style)?.level));
          const [level] = levels;
          if (levels.size > 1) return null;
          return level ? `outline level${level}` : 'outline level body text';
        },
      },
    };
    const gets = Object.entries(own).map(([key, { get }]) => [key, get] as const);
    return scripted(
      {
        ...{ ...own, ...altogether(Object.fromEntries(gets)) },
        style: { get: this.styled(start, end) },
      },
      { place: { start, end } },
    );
  }
  private listing(start: number, end: number): Scripted {
    const word = this;
    const itemAt = () => this.paraAt(start).mark.format?.item;
    // Once something has joined a list, all of it is an outline, also one of bullets.
    const kindOf = (item: ReturnType<typeof itemAt>) =>
      !item
        ? 'list no numbering'
        : this.outlines.has(item.list)
          ? 'list outline numbering'
          : item.ordered
            ? 'list simple numbering'
            : 'list bullet';
    const listType = () => {
      const kinds = new Set(
        this.paras(start, end).map(
          ({ mark }) => `${kindOf(mark.format?.item)} ${mark.format?.item?.depth}`,
        ),
      );
      return kinds.size > 1 ? 'list mixed numbering' : kindOf(itemAt());
    };
    const listString = () => this.signAt(start);
    const listLevelNumber = () => (itemAt()?.depth ?? 0) + 1;
    return scripted(
      {
        ...altogether({ listType, listString, listLevelNumber }),
        listType: { get: listType },
        listString: { get: listString },
        // It can’t be set, whatever is written about it.
        listLevelNumber: { get: listLevelNumber },
        listValue: { get: () => this.valueAt(start) },
      },
      {
        get listTemplate() {
          const list = itemAt()?.list;
          const outlineNumbered = () => list !== undefined && !word.flat.has(list);
          return { list, outlineNumbered };
        },
        place: { start, end },
      },
    );
  }
  private styleName(start: number, end: number): string | null {
    const names = new Set(this.paras(start, end).map(({ mark }) => mark.format?.style));
    if (names.size !== 1) return null;
    const [name] = names;
    const { key } = this.styles.get(name!) ?? {};
    return this.unknowns.styleConstants && key && CONSTANTS[key] ? CONSTANTS[key] : name!;
  }
  /** A style itself says nothing, and has its name. */
  private styled(start: number, end: number) {
    return Object.assign(() => null, { nameLocal: () => this.styleName(start, end) });
  }
  /** That of a text is the one of its table, as long as its paragraphs have none of their own. */
  private styledText(start: number, end: number) {
    const nameLocal = () => {
      const own = this.styleName(start, end);
      const { table } = this.chars[start] ?? {};
      const isPlain = own === this.normal || own === CONSTANTS.normal;
      return isPlain && table && table.style !== 'Table Normal' ? table.style : own;
    };
    return Object.assign(() => null, { nameLocal });
  }
  /** `isChange`: what a tracked change is about, which is in its own text, also when it is deleted. */
  range(start: number, end: number, isChange = false): Scripted {
    const text = () => this.text(start, end, isChange || this.known.deletedInText);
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
    const [many, inside] = [{ isMany: true }, { isMany: true, isInside: true }];
    part('paragraphs', () =>
      elements(() => this.counted(start, end).map((one) => this.paragraph(one)), atOnce, many),
    );
    part('revisions', () =>
      elements(
        () => this.changes(start, end).map((one) => this.revision(one, start)),
        atOnce,
        inside,
      ),
    );
    part('fields', () =>
      elements(() => within(this.fields()).map((one) => this.field(one)), atOnce, inside),
    );
    part('cells', () =>
      elements(
        () => within(this.tables().flatMap((one) => this.cells(one))).map((one) => this.cell(one)),
        atOnce,
      ),
    );
    part('formattedText', () => ({ start, end }));
    part('place', () => ({ start, end }));
    const highlightColorIndex = () => {
      const own = this.common(start, end, 'highlight') as string | undefined;
      return own === undefined ? null : PENS[own];
    };
    const range = scripted(
      {
        ...altogether({
          ...{ content: text, startOfContent: () => start },
          ...{ endOfContent: () => end, highlightColorIndex },
          bold: () => this.common(start, end, 'bold') ?? null,
          italic: () => this.common(start, end, 'italic') ?? null,
          underline: () => this.underlined(start, end),
        }),
        content: { get: text, set: (value: never) => this.write(start, end, value) },
        startOfContent: { get: () => start },
        endOfContent: { get: () => end },
        storyType: { get: () => 'main text story' },
        style: {
          get: this.styledText(start, end),
          set: (value: never) => this.setStyle(start, end, styleOf(value)),
        },
        highlightColorIndex: {
          get: highlightColorIndex,
          set: (value: never) => this.setLetters(start, end, 'highlight', byValue(PENS, value)),
        },
        formattedText: { set: (value: never) => this.paste(start, end, value) },
        // It is given another paragraph's format, by where that is.
        paragraphFormat: {
          set: ({ place }: { place: Place }) => this.formatLike(start, end, place.start),
        },
      },
      parts,
    );
    return range;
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
            get: this.styled(start, end),
            set: (value: never) => this.setStyle(start, end, styleOf(value)),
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
  /** `asked`: from where on it is told of. */
  private revision(change: Change, asked = 0): Scripted {
    const { kind, author, start, end, about } = change;
    const type = () => {
      if (about === 'format') return 'revision paragraph property';
      // Behind the first row of a table that is deleted it is a deletion like the others.
      const rows = about === 'table' ? this.chars.slice(start, asked) : [];
      if (rows.some(({ ends }) => ends === 'row')) return 'revision delete';
      if (about === 'table') return 'revision table property';
      if (about) return 'revision property';
      return kind === 'added' ? 'revision insert' : 'revision delete';
    };
    return scripted(
      {
        revisionType: { get: type },
        author: { get: () => author },
      },
      { textObject: this.range(start, end, true), change },
    );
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
      {
        // Like that of a text it says nothing itself.
        style: { get: Object.assign(() => null, { nameLocal: () => own().table.style }) },
        ...altogether({
          uniform: () =>
            new Set(word.rowsOf(own()).map((row) => word.cells(row).length)).size === 1,
          numberOfRows: () => word.rowsOf(own()).length,
          numberOfColumns: () => Math.max(...word.cells(own()).map(({ column }) => column)),
        }),
      },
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
        scope: scripted(
          altogether({
            startOfContent: () => at(note.first),
            endOfContent: () => at(note.last) + 1,
          }),
        ),
        note,
      },
    );
  }
  private remove(what: Scripted) {
    // Each kind of thing only has what it has.
    const of = <T>(key: string): T | undefined => (key in what ? (what[key] as T) : undefined);
    const place = of<Place>('place');
    const row = of<{ index: number; row: number }>('row');
    const column = of<{ index: number; column: number }>('column');
    const note = of<Note>('note');
    const index = of<number>('index');
    // An answer is a comment like any other to a script.
    if (note) this.notes = this.notes.filter((one) => one !== note);
    else if (row) {
      const { start, end } = this.rowsOf(this.tableAt(row.index))[row.row];
      this.removeRow(start, end);
    } else if (column) this.removeColumn(column.index, column.column);
    else if (index !== undefined) this.removeTable(index);
    else if (place) this.cut(place.start, place.end);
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
                .counted()
                .filter(({ mark }) => word.unknowns.rowEnds || mark.ends !== 'row')
                .map((one) => word.paragraph(one)),
            ...([atOnce, { isMany: true }] as const),
          );
        },
        get tables() {
          return elements(() => word.tables().map((_, i) => word.table(i)), atOnce);
        },
        get revisions() {
          const all = () => word.changes().map((one) => word.revision(one));
          return elements(all, atOnce, { isMany: true });
        },
        get fields() {
          const all = () => word.fields().map((one) => word.field(one));
          return elements(all, atOnce, { isMany: true });
        },
        documentTheme: {
          themeColorScheme: {
            themeColors: Object.values(THEME).map((color) =>
              scripted({ rgb: { get: () => word.rgb(color) } }),
            ),
          },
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
    const place = (one: Scripted) => (one as { place: Place }).place;
    const parts: Scripted = {
      get activeDocument() {
        return documents()[word.front];
      },
      get documents() {
        const byName = (name: string) =>
          documents().find((one) => (one.fullName as () => string)() === name) ??
          refuse(`there is no document ${name}`);
        return elements(documents, word.unknowns.atOnce, { byName });
      },
      activeWindow: {
        view: scripted({
          revisionsView: {
            get: () => (word.showsOriginal ? 'revisions view original' : 'revisions view final'),
            set: (value: never) => (word.showsOriginal = value === 'revisions view original'),
          },
        }),
      },
      selection: scripted({
        selectionStart: {
          get: () => word.selected.start,
          set: (value: never) => {
            const { start, end } = word.selected;
            // Within a table what is selected already stays so when the start goes behind its end.
            const isKept = value > end && word.tables().some((one) => holds(one, start, value));
            word.selected = isKept
              ? { start, end: value }
              : { start: value, end: Math.max(value, end) };
          },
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
      accept: (one: { change: Change }) => word.settle(one.change, true),
      reject: (one: { change: Change }) => word.settle(one.change, false),
      acceptAllRevisions: () => word.settleAll(true),
      rejectAllRevisions: () => word.settleAll(false),
      getHeader: () => ({ textObject: scripted({ content: { get: () => `${word.header}\r` } }) }),
      getFooter: () => ({ textObject: scripted({ content: { get: () => '\r' } }) }),
      removeNumbers: (list: Scripted) => word.endList(place(list)),
      applyBulletDefault: (list: Scripted, how?: Behavior) =>
        word.startList(place(list), false, how?.defaultListBehavior !== LEVELS),
      applyNumberDefault: (list: Scripted, how?: Behavior) =>
        word.startList(place(list), true, how?.defaultListBehavior !== LEVELS),
      applyListFormatTemplate: (
        list: Scripted,
        { listTemplate, continuePreviousList: goesOn, applyTo }: Template,
      ) => {
        word.giveList(place(list), listTemplate.list, {
          ...{ goesOn, toWhole: applyTo !== 'list apply to selection' },
        });
        word.outlines.add(word.paraAt(place(list).start).mark.format!.item!.list);
      },
      listIndent: (list: Scripted) => word.moveItems(place(list), 1),
      listOutdent: (list: Scripted) => word.moveItems(place(list), -1),
      getCellFromTable: (table: Scripted, { row, column }: { row: number; column: number }) => {
        const own = word.tables()[(table as { index: number }).index];
        const cell = word.cells(own).find((one) => one.row === row && one.column === column);
        if (!cell) return refuse(`there is no cell ${row}, ${column}`);
        // Its text, without its end.
        return { textObject: word.range(cell.start, cell.end - 1) };
      },
      splitTable: (table: Scripted, { row }: { row: number }) => {
        if (row !== 1) refuse('only at the first row here');
        word.splitTable((table as { index: number }).index);
      },
      insertRows: (
        _: Scripted,
        { position, numberOfRows }: { position: string; numberOfRows: number },
      ) => {
        const { index, row } = word.cursor();
        word.addRows(index, row, position === 'below' ? 'after' : 'before', numberOfRows);
      },
      // Word 16.115 knows no other side than the right one there.
      insertColumns: (_: Scripted, { position }: { position: string }) => {
        if (position !== 'insert on the right') refuse('it doesn’t understand the message');
        const { index, column } = word.cursor();
        word.addColumn(index, column, 'after');
      },
      insertCells: (_: Scripted, { shiftCells }: { shiftCells: string }) => {
        if (shiftCells !== 'insert cells entire column') refuse(`it can’t do ${shiftCells}`);
        const { index, column } = word.cursor();
        word.addColumn(index, column, 'before');
      },
      make: ({
        new: kind,
        at,
        withProperties: own,
      }: {
        new: string;
        at: Scripted;
        withProperties: Record<string, never>;
      }) => {
        if (kind === 'wordComment') word.addNote(place(at), own.commentText);
        // A link is made in the document, and its place is one of its properties.
        else if (kind === 'hyperlinkObject' && own.textObject && !('place' in at))
          word.addLink(place(own.textObject), own.hyperlinkAddress);
        else if (kind === 'table')
          word.addTable(place(own.textObject).start, own.numberOfRows, own.numberOfColumns);
        else refuse(`it can’t make a ${kind}`);
      },
    };
    return new Proxy(scripted({}, parts), {
      get: (one, key) => {
        word.asked.push(String(key));
        return one[String(key)];
      },
    });
  }
  /** The table, the row, counted from 0, and the column that the cursor is in, or the last one. */
  private cursor() {
    const { start, end: until } = this.selected;
    const index = this.tables().findIndex((one) => start >= one.start && start < one.end);
    if (index < 0) return refuse('the cursor is in no table');
    const cells = this.cells(this.tables()[index]);
    const cell = cells.find(({ end }) => Math.max(start, until - 1) < end)!;
    return { index, row: cell.row - 1, column: cell.column };
  }
  /** What AppleScript is told: a style by its name. */
  say(script: string) {
    const [, start, end, name] =
      /^tell application "Microsoft Word" to set style of \(create range active document start (\d+) end (\d+)\) to "(.*)"$/.exec(
        script,
      ) ?? [];
    if (name)
      return this.setStyle(Number(start), Number(end), { name: name.replace(/\\(.)/g, '$1') });
    const [, index, style] =
      /^tell application "Microsoft Word" to set style of table (\d+) of active document to "(.*)"$/.exec(
        script,
      ) ?? [];
    if (!style) return refuse(`it doesn’t understand ${script}`);
    this.tables()[Number(index) - 1].table.style = style;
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
const withoutNulls = <T>(value: T): T =>
  JSON.parse(JSON.stringify(value, (_, one: unknown) => (one === null ? undefined : one))) as T;
/** The document of this Word, by way of the helper. */
export function macDocument(
  word: MacWord,
  spent: (op: string, questions: number) => void = () => undefined,
): DocumentAccess {
  const helper = macHelper(word);
  const guard = [word.name, word.full];
  // As the session of the separate window does.
  const { readAll, runSteps } = documentSteps as unknown as {
    readAll: (office: Office, told: unknown) => Promise<{ info: DocumentInfo; known: unknown }>;
    runSteps: (...all: unknown[]) => Promise<{ replies: Reply[]; failed?: string; known: unknown }>;
  };
  const office: Office = (op, data) => {
    const { times } = asked;
    const own = helper({ op, ...data });
    spent(op, asked.times - times);
    return Promise.resolve(own);
  };
  let told: unknown;
  return {
    overview: async () => {
      const { info, known } = await readAll(office, told);
      told = known;
      return withoutNulls({ ...info, id: 'mac' });
    },
    run: async (steps: Step[], _: string, track: boolean) => {
      const { known, ...done } = await runSteps(office, guard, steps, track, told);
      told = known;
      return done;
    },
  };
}
type Office = (op: string, data: object) => Promise<unknown>;
