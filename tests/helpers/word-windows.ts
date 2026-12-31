// Word as programs on Windows see it: objects with properties, methods and parts that are counted
// from 1. The connector for Windows (offline/windows/Document.cs) is run against it. It is another
// program, so what it asks of Word comes as text (tests/native-remote.cs).
import { spawn, type ChildProcessWithoutNullStreams } from 'node:child_process';
import { createInterface } from 'node:readline';
import type { Given, MemoryDocument } from '../../src/document/memory';
import type { DocumentAccess, DocumentInfo, Look, Reply, Step } from '../../src/document/types';
import {
  refuse,
  WordStandIn,
  type Char,
  type Note,
  type Para,
  type Place,
  type Unknowns,
} from './word-standin';

export interface WindowsUnknowns extends Unknowns {
  /** Footnotes and the like are pictures, which read as a slash. */
  pictures?: boolean;
  /** Its tables have merged cells, as far as it says. */
  merged?: boolean;
  /** Word 2010 has no answers to comments. */
  version?: string;
}
/** An object: what it has, what can be set, what it does, and its parts. */
interface Thing {
  get?: Record<string, () => unknown>;
  set?: Record<string, (value: never) => void>;
  call?: Record<string, (...args: never[]) => unknown>;
  items?: () => Thing[];
  /** A part by its name, or by a constant of Word's. */
  named?: (name: string | number) => Thing;
  /** What it stands for, where it is given back. */
  own?: unknown;
}
/** What the other program asks. */
export interface Question {
  id: number;
  get?: string;
  set?: string;
  value?: unknown;
  call?: string;
  args?: unknown[];
  item?: (string | number)[];
  each?: boolean;
}

const MIXED = 9999999;
const KEYS: Record<number, string> = {
  ...{ [-1]: 'normal', [-63]: 'title', [-75]: 'subtitle', [-181]: 'quote', [-35]: 'caption' },
  ...{ [-49]: 'list bullet', [-50]: 'list number' },
  ...Object.fromEntries(Array.from({ length: 9 }, (_, i) => [-2 - i, `heading ${i + 1}`])),
};
const PENS = ['none', '', 'blue', 'turquoise', 'green', 'pink', 'red', 'yellow'];
const ALIGNS = ['left', 'center', 'right', 'justify'];
const PROTECTIONS: Record<string, number> = {
  ...{ 'no document protection': -1, 'allow only revisions': 0 },
};
/** Red comes last. */
const turned = (hex: string) =>
  parseInt(`${hex.slice(5, 7)}${hex.slice(3, 5)}${hex.slice(1, 3)}`, 16);
const hexOf = (color: number) =>
  `#${[color, color >> 8, color >> 16].map((one) => (one & 255).toString(16).padStart(2, '0')).join('')}`.toUpperCase();

export class WindowsWord extends WordStandIn {
  readonly version: string;
  private readonly merged: boolean;
  private things: Thing[] = [];
  /** What is done to Word itself, for tests that look at it. */
  readonly settings = { ScreenUpdating: true, SmartCutPaste: true, record: '' };
  /** What it was asked, for tests that count. */
  asked = 0;

  constructor(given: Given[] | MemoryDocument, unknowns: WindowsUnknowns = {}) {
    const { pictures, merged = false, version = '16.0', ...known } = unknowns;
    super(given, known);
    this.full = 'C:\\Work\\Lease.docx';
    this.merged = merged;
    this.version = version;
    if (pictures)
      for (const char of this.chars)
        if (char.c === '\u0002') Object.assign(char, { c: '/', picture: true });
    this.start();
  }
  /** Forgets what the program before knew. */
  start() {
    this.things = [this.application];
  }
  /** Answers a question of the other program. */
  answer(question: Question): object {
    this.asked++;
    const thing = this.things[question.id];
    try {
      return { value: this.told(this.done(thing, question)) };
    } catch (error) {
      return { error: (error as Error).message, code: -2146822295 };
    }
  }
  private done(thing: Thing, { get, set, value, call, args = [], item, each }: Question): unknown {
    if (get) return (thing.get?.[get] ?? thing.call?.[get] ?? refuse(`there is no ${get}`))();
    if (set) {
      const own = thing.set?.[set] ?? refuse(`${set} can’t be set`);
      return void (own as (one: unknown) => void)(this.given(value));
    }
    if (call) {
      const own = (thing.call?.[call] ?? refuse(`there is no ${call}`)) as (
        ...all: unknown[]
      ) => unknown;
      return own.apply(
        thing,
        args.map((one) => this.given(one)),
      );
    }
    if (each) return thing.items?.() ?? refuse('it has no parts');
    const [number] = item!;
    const parts = thing.items?.() ?? [];
    if (thing.named && (typeof number === 'string' || number < 1)) return thing.named(number);
    return parts[Number(number) - 1] ?? refuse(`there is no part ${number}`);
  }
  private given(value: unknown): unknown {
    const { ref } = (value ?? {}) as { ref?: number };
    return ref === undefined ? value : this.things[ref];
  }
  private told(value: unknown): unknown {
    if (value === undefined || value === null) return null;
    if (Array.isArray(value)) return { list: value.map((one) => this.told(one)) };
    if (value instanceof Date) return { date: value.getTime() };
    if (typeof value !== 'object') return value;
    return { ref: this.things.push(value as Thing) - 1 };
  }

  // What there is.

  private get application(): Thing {
    const { settings } = this;
    const other = ({ full }: { full: string }): Thing => ({ get: { FullName: () => full } });
    const documents = () => [this.document, ...this.others.map(other)];
    const plain = (key: 'ScreenUpdating' | 'SmartCutPaste') => ({
      get: { [key]: () => settings[key] },
      set: { [key]: (value: never) => void (settings[key] = value) },
    });
    const screen = plain('ScreenUpdating');
    return {
      get: {
        ...screen.get,
        ActiveDocument: () => documents()[this.front],
        Documents: () => this.many(documents),
        Options: () => plain('SmartCutPaste'),
        ProtectedViewWindows: () => this.many(() => []),
        Version: () => this.version,
        ActiveWindow: () => ({
          get: {
            View: () => ({
              get: { RevisionsView: () => (this.showsOriginal ? 1 : 0) },
              set: { RevisionsView: (value: never) => void (this.showsOriginal = value === 1) },
            }),
          },
          call: { ScrollIntoView: () => undefined },
        }),
        UndoRecord: () => ({
          call: {
            StartCustomRecord: (name: never) => void (settings.record = name),
            EndCustomRecord: () => void (settings.record = ''),
          },
        }),
        Selection: () => ({
          get: {
            StoryType: () => (this.story === 'main text story' ? 1 : 7),
            Start: () => this.selected.start,
            End: () => this.selected.end,
          },
        }),
      },
      set: screen.set,
    };
  }
  private many(items: () => Thing[], more: Thing = {}): Thing {
    return { items, ...more, get: { Count: () => items().length, ...more.get } };
  }
  private get document(): Thing {
    const styles = (name: string | number): Thing => {
      const own =
        typeof name === 'string'
          ? this.styles.has(name) && name
          : [...this.styles].find(([, { key }]) => key === KEYS[name])?.[0];
      return own ? { get: { NameLocal: () => own } } : refuse(`there is no style ${name}`);
    };
    const nothing = () => this.many(() => []);
    const margin = (words: string) =>
      this.many(() => [{ get: { Range: () => ({ get: { Text: () => `${words}\r` } }) } }]);
    return {
      get: {
        Name: () => this.name,
        FullName: () => this.full,
        ReadOnly: () => this.readOnly,
        ProtectionType: () => PROTECTIONS[this.protection] ?? 3,
        TrackRevisions: () => this.tracking,
        Content: () => this.range(0, this.chars.length),
        Paragraphs: () => this.paragraphs(0, this.chars.length),
        Tables: () =>
          this.many(() => this.tables().map((_, i) => this.table(i)), {
            call: {
              Add: ({ own }: { own: Place }, rows: number, columns: number) => {
                this.addTable(own.start, rows, columns);
                return this.table(this.tables().findIndex((one) => one.end > own.start));
              },
            },
          }),
        Styles: () => ({ named: styles }),
        Sections: () =>
          this.many(() => [
            { get: { Headers: () => margin(this.header), Footers: () => margin('') } },
          ]),
        Footnotes: nothing,
        Endnotes: nothing,
        Shapes: nothing,
        InlineShapes: () => this.pictures(0, this.chars.length),
        Hyperlinks: () => ({
          call: { Add: ({ own }: { own: Place }, link: string) => this.addLink(own, link) },
        }),
        Comments: () =>
          this.many(() => this.notes.map((one) => this.note(one)), {
            call: {
              Add: ({ own }: { own: Place }, words: string) => this.note(this.addNote(own, words)),
            },
          }),
      },
      set: { TrackRevisions: (value: never) => void (this.tracking = value) },
      call: { Range: (start: number, end: number) => this.range(start, end) },
    };
  }
  private paragraphs(start: number, end: number): Thing {
    return this.many(() => {
      // A place between two characters is in the paragraph that goes on there.
      const all = this.counted(start, Math.max(start + 1, end));
      return all
        .filter(({ mark }) => this.known.rowEnds || mark.ends !== 'row')
        .map((one) => this.paragraph(one));
    });
  }
  private paragraph({ start, end, mark }: Para): Thing {
    const { style = this.normal } = mark.format ?? {};
    return {
      get: {
        Range: () => this.range(start, end),
        Style: () => ({ get: { NameLocal: () => style } }),
        OutlineLevel: () => this.styles.get(style)?.level ?? 10,
      },
    };
  }
  private pictures(start: number, end: number): Thing {
    return this.many(() =>
      this.chars.flatMap((char, i) =>
        (char as Char & { picture?: boolean }).picture && i >= start && i < end
          ? [{ get: { Range: () => this.range(i, i + 1) } }]
          : [],
      ),
    );
  }
  /** `isChange`: what a tracked change is about, which is in its own text, also when it is deleted. */
  private range(start: number, end: number, isChange = false): Thing {
    if (!(start >= 0 && end >= start && end <= this.chars.length))
      refuse(`there is nothing from ${start} to ${end}`);
    const style = (value: Thing | string | number) => {
      const own = typeof value === 'object' ? String(value.get!.NameLocal()) : value;
      this.setStyle(start, end, typeof own === 'number' ? { key: KEYS[own] } : { name: own });
    };
    const light = () => {
      const own = this.common(start, end, 'highlight') as string | undefined;
      return own === undefined ? MIXED : own === 'gray' ? 16 : PENS.indexOf(own);
    };
    const fields = () => this.fields().filter((one) => one.start < end && one.end > start);
    return {
      own: { start, end },
      get: {
        Start: () => start,
        End: () => end,
        StoryType: () => 1,
        Text: () => this.text(start, end, isChange || this.known.deletedInText) || null,
        Font: () => this.font(start, end),
        ParagraphFormat: () => {
          const { get, set } = this.placing(start, end);
          const styles = new Set(this.paras(start, end).map(({ mark }) => mark.format?.style));
          const NameLocal = () => (styles.size === 1 ? [...styles][0] : null);
          return {
            get: { ...get, Style: () => ({ get: { NameLocal } }) },
            set,
            own: { start, end },
          };
        },
        ListFormat: () => this.listing(start, end),
        HighlightColorIndex: light,
        FormattedText: () => ({ own: { start, end } }),
        Paragraphs: () => this.paragraphs(start, end),
        InlineShapes: () => this.pictures(start, end),
        ContentControls: () => this.many(() => []),
        Revisions: () => this.many(() => this.changes(start, end).map((one) => this.revision(one))),
        Fields: () =>
          this.many(() =>
            fields().map((one) => ({
              get: {
                Code: () => this.range(one.start + 1, one.between),
                Result: () => this.range(one.between + 1, one.end - 1),
              },
            })),
          ),
        Cells: () =>
          this.many(() =>
            this.tables()
              .flatMap((one) => this.cells(one))
              .filter((one) => one.start < end && one.end > start)
              .map((one) => ({
                get: {
                  RowIndex: () => one.row,
                  ColumnIndex: () => one.column,
                  Range: () => this.range(one.start, one.end),
                },
              })),
          ),
      },
      set: {
        // The end of a cell stays, whatever its text is.
        Text: (value: never) =>
          this.write(
            start,
            end > start && this.chars[end - 1].ends === 'cell' ? end - 1 : end,
            value,
          ),
        Style: style,
        HighlightColorIndex: (value: never) =>
          this.setLetters(start, end, 'highlight', value === 16 ? 'gray' : PENS[value]),
        FormattedText: ({ own }: { own: Place }) => this.paste(start, end, own),
        ParagraphFormat: ({ own }: { own: Place }) => this.formatLike(start, end, own.start),
      },
      call: {
        // Without anything in it, it deletes what comes next.
        Delete: () => void this.cut(start, Math.max(end, start + 1)),
        Select: () => void (this.selected = { start, end }),
      },
    };
  }
  private font(start: number, end: number): Thing {
    const get: Thing['get'] = {};
    const set: Thing['set'] = {};
    const has = (
      name: string,
      key: keyof Look,
      told: (value: never) => unknown,
      meant: (value: never) => unknown,
      mixed: unknown = MIXED,
    ) => {
      get[name] = () => {
        const own = this.common(start, end, key);
        return own === undefined ? mixed : told(own as never);
      };
      set[name] = (value) => this.setLetters(start, end, key, meant(value));
    };
    const yes = [(value: boolean) => (value ? -1 : 0), (value: number) => value !== 0] as const;
    has('Bold', 'bold', ...yes);
    has('Italic', 'italic', ...yes);
    has('StrikeThrough', 'strike', ...yes);
    has('Underline', 'underline', (value: boolean) => (value ? 1 : 0), yes[1]);
    has(
      'Size',
      'size',
      (value) => value,
      (value) => value,
    );
    has(
      'Name',
      'font',
      (value) => value,
      (value) => value,
      '',
    );
    has(
      'NameFarEast',
      'font',
      (value) => value,
      (value) => value,
      '',
    );
    has('Color', 'color', turned, hexOf);
    return { get, set };
  }
  private placing(start: number, end: number): Thing {
    const get: Thing['get'] = {
      Alignment: () => {
        const own = this.common(start, end, 'align') as string | undefined;
        return own === undefined ? MIXED : ALIGNS.indexOf(own);
      },
    };
    const set: Thing['set'] = {
      Alignment: (value: never) => this.setPlace(start, end, 'align', ALIGNS[value]),
      LineSpacingRule: () => undefined,
    };
    const numbers = [
      ...(['SpaceBefore before', 'SpaceAfter after', 'LineSpacing line'] as const),
      ...(['LeftIndent left', 'FirstLineIndent first'] as const),
    ].map((pair) => pair.split(' ') as [string, keyof Look]);
    for (const [name, key] of numbers) {
      const by = key === 'line' ? 12 : 1;
      get[name] = () => Number(this.common(start, end, key) ?? MIXED / by) * by;
      set[name] = (value: never) =>
        this.setPlace(start, end, key, Math.round((value / by) * 100) / 100);
    }
    return { get, set };
  }
  private listing(start: number, end: number): Thing {
    const place = { start, end };
    const item = () => this.paraAt(start).mark.format?.item;
    return {
      get: {
        ListType: () => (item() ? (item()!.ordered ? 3 : 2) : 0),
        ListString: () => this.signAt(start),
        ListLevelNumber: () => (item()?.depth ?? 0) + 1,
        ListValue: () => (item() ? this.valueAt(start) : 0),
        ListTemplate: () => ({
          own: item()?.list,
          get: { OutlineNumbered: () => item() !== undefined && !this.flat.has(item()!.list) },
        }),
      },
      set: { ListLevelNumber: (value: never) => this.setDepth(place, value - 1) },
      call: {
        RemoveNumbers: () => this.endList(place),
        ApplyBulletDefault: (behavior?: number) => this.startList(place, false, behavior !== 2),
        ApplyNumberDefault: (behavior?: number) => this.startList(place, true, behavior !== 2),
        // To a whole list, to all from there on, or only to what is given.
        ApplyListTemplate: ({ own }: { own?: number }, goesOn: boolean, to: number) =>
          this.giveList(place, own, { goesOn, toWhole: to !== 2 }),
      },
    };
  }
  private revision(change: ReturnType<WordStandIn['changes']>[number]): Thing {
    const { kind, author, start, end, about } = change;
    return {
      get: {
        Type: () => {
          if (about) return { format: 10, look: 3, table: 11 }[about];
          return kind === 'added' ? 1 : 2;
        },
        Author: () => author,
        Range: () => this.range(start, end, true),
      },
      call: {
        Accept: () => this.settle(change, true),
        Reject: () => this.settle(change, false),
      },
    };
  }
  private table(index: number): Thing {
    const own = () => this.tableAt(index);
    const rows = () => this.rowsOf(own());
    const columns = () => Math.max(...this.cells(own()).map(({ column }) => column));
    const row = (at: number): Thing => ({
      own: at,
      get: {
        HeadingFormat: () => (at === 0 && own().table.header ? -1 : 0),
        Range: () => this.range(rows()[at].start, rows()[at].end),
      },
      set: { HeadingFormat: (value: never) => void (own().table.header = value !== 0) },
      call: { Delete: () => this.removeRow(rows()[at].start, rows()[at].end) },
    });
    const cell = (at: number, column: number): Thing => {
      const one = this.cells(own()).find((other) => other.row === at && other.column === column);
      if (!one) return refuse(`there is no cell ${at}, ${column}`);
      return { get: { Range: () => this.range(one.start, one.end) } };
    };
    return {
      get: {
        Range: () => this.range(own().start, own().end),
        Uniform: () => !this.merged,
        Style: () => ({ get: { NameLocal: () => own().table.style } }),
        Borders: () => ({ set: { Enable: () => undefined } }),
        Rows: () =>
          this.many(() => rows().map((_, i) => row(i)), {
            call: {
              Add: (before?: { own: number }) =>
                before
                  ? this.addRows(index, before.own, 'before', 1)
                  : this.addRows(index, rows().length - 1, 'after', 1),
            },
          }),
        Columns: () =>
          this.many(
            () =>
              Array.from({ length: columns() }, (_, i) => ({
                own: i + 1,
                call: { Delete: () => this.removeColumn(index, i + 1) },
              })),
            {
              call: {
                Add: (before?: { own: number }) =>
                  before
                    ? this.addColumn(index, before.own, 'before')
                    : this.addColumn(index, columns(), 'after'),
              },
            },
          ),
      },
      set: {
        Style: (value: never) => void (own().table.style = value),
        PreferredWidthType: () => undefined,
        PreferredWidth: () => undefined,
      },
      call: {
        Cell: cell,
        Delete: () => this.removeTable(index),
        Split: (at: number) => {
          if (at !== 1) refuse('only at the first row here');
          this.splitTable(index);
        },
      },
    };
  }
  private note(note: Note): Thing {
    const at = (char: Char) => this.chars.indexOf(char);
    const place = () => ({ start: at(note.first), end: at(note.last) + 1 });
    const answers = () => this.notes.filter(({ parent }) => parent === note);
    const isOld = Number(this.version.split('.')[0]) < 15;
    return {
      get: {
        Author: () => note.author,
        Date: () => note.date,
        Scope: () => this.range(place().start, place().end),
        Range: () => ({ own: place(), get: { Text: () => note.text } }),
        ...(!isOld && {
          Done: () => note.resolved ?? false,
          Ancestor: () => note.parent && this.note(note.parent),
          Replies: () =>
            this.many(() => answers().map((one) => this.note(one)), {
              call: {
                Add: (_: Thing, words: string) => this.note(this.addNote(place(), words, note)),
              },
            }),
        }),
      },
      set: isOld ? {} : { Done: (value: never) => void (note.resolved = value) },
      call: { Delete: () => this.removeNote(note) },
    };
  }
}

/** The connector, running, with the document of a Word that is in this program. */
export class WindowsConnector {
  private readonly child: ChildProcessWithoutNullStreams;
  private word?: WindowsWord;
  private waiting?: { resolve: (value: unknown) => void; reject: (error: Error) => void };
  constructor(command: string, args: string[] = []) {
    this.child = spawn(command, args);
    createInterface({ input: this.child.stdout }).on('line', (line) => {
      const said = JSON.parse(line) as Question & { done?: boolean; value?: unknown; why?: string };
      if (!said.done) return this.say(this.word!.answer(said));
      const { resolve, reject } = this.waiting!;
      if (said.why === undefined) resolve(said.value);
      else reject(new Error(said.why));
    });
    this.child.stderr.on('data', (words) => process.stderr.write(words as Buffer));
    this.child.on('exit', () => this.waiting?.reject(new Error('The connector has ended.')));
  }
  private say(what: object) {
    this.child.stdin.write(`${JSON.stringify(what)}\n`);
  }
  ask<T>(word: WindowsWord, request: object, seconds = 40): Promise<T> {
    this.word = word;
    word.start();
    return new Promise<unknown>((resolve, reject) => {
      this.waiting = { resolve, reject };
      this.say({ request: { host: 'word', ...request }, seconds });
    }) as Promise<T>;
  }
  /** Windows keeps the file of a program that is still running. */
  end(): Promise<void> {
    this.child.removeAllListeners('exit');
    return new Promise((done) => {
      if (this.child.exitCode !== null) return done();
      this.child.once('exit', () => done());
      this.child.stdin.end();
    });
  }
}
interface Read {
  guard: string;
  open: string[];
  info: DocumentInfo;
  next: number | null;
}
const withoutNulls = <T>(value: T): T =>
  JSON.parse(JSON.stringify(value, (_, one: unknown) => (one === null ? undefined : one))) as T;
/** The document of a Word on Windows, by way of the connector. */
export function windowsDocument(
  word: WindowsWord,
  connector: WindowsConnector,
  seconds?: number,
): DocumentAccess {
  return {
    async overview() {
      const first = await connector.ask<Read>(word, { op: 'document' }, seconds);
      for (let { next } = first; next;) {
        const more = await connector.ask<Read>(word, { op: 'document', from: next }, seconds);
        first.info.paragraphs.push(...more.info.paragraphs);
        ({ next } = more);
      }
      return withoutNulls({ ...first.info, id: 'windows' });
    },
    async run(steps: Step[], _: string, track: boolean) {
      const replies: Reply[] = [];
      let failed: string | undefined;
      do {
        const own = await connector.ask<{ replies: Reply[]; failed: string | null }>(
          word,
          { op: 'documentRun', guard: word.full, track, steps: steps.slice(replies.length) },
          seconds,
        );
        replies.push(...own.replies);
        failed = own.failed ?? undefined;
        if (!own.replies.length) break;
      } while (replies.length < steps.length && !failed);
      return { replies: withoutNulls(replies), ...(failed && { failed }) };
    },
  };
}
