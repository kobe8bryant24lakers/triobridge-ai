// A Word behind Office.js, over a document in memory: what the pane asks for is queued until
// `sync`, nothing can be read that wasn't loaded, and a failure ends the batch. What isn't
// documented about the real one can be set, and the tests run with either answer.
import { vi } from 'vitest';
import type { MemoryDocument } from '../../src/document/memory';
import type { Look } from '../../src/document/types';

interface Run {
  text: string;
  look: Look;
  link?: string;
  mark?: { kind: 'added' | 'deleted'; author: string };
  was?: { look: Look; author: string };
  object?: boolean;
}
interface Para {
  id: string;
  runs: Run[];
  style: string;
  item?: { depth: number; ordered: boolean; list: number };
  look: Look;
  mark?: { kind: 'added' | 'deleted'; author: string };
}
interface Row {
  cells: Para[][];
  mark?: { kind: 'added' | 'deleted'; author: string };
}
interface Table {
  rows: Row[];
  header: boolean;
}
type Node = Para | Table;
/** What a document in memory has inside. */
interface Inside {
  body: Node[];
  author: string;
  made: number;
  lists: number;
  notes: {
    id: string;
    para: Para;
    on: string;
    text: string;
    author: string;
    resolved?: boolean;
    replies: { author: string; text: string }[];
  }[];
  styles: Map<string, { key?: string; level?: number; look: Look }>;
  all(): { para: Para; node: number; row?: number; column?: number; hidden: boolean }[];
  lookOf(para: Para): Look;
  para(text: string, style?: object): Para;
  row(cells: string[], track: boolean): Row;
  removeRows(table: Table, rows: Row[], track: boolean): void;
  remove(paras: Para[], track: boolean): void;
  strike(para: Para): void;
  copy(node: Node): Node;
  nameOf(style: object): string;
  dress(step: object, track: boolean): void;
  changesIn(
    from: number,
    to: number,
  ): { kind: 'added' | 'deleted' | 'looks'; text: string; author: string; things: object[] }[];
  settle(thing: object, accept: boolean): void;
  tidyUp(): void;
  mark(kind: 'added' | 'deleted', track: boolean): object;
  listeners: Set<() => void>;
}
export interface Unknowns {
  /** `text` has what tracked changes delete as well. */
  deletedInText?: boolean;
  /** Texts have a character for a footnote or a picture. */
  objectsInText?: boolean;
  /** `search` finds words in what is deleted. */
  searchesDeleted?: boolean;
  /** Markup that is put in brings an empty paragraph along. */
  extraParagraph?: boolean;
}
const isTable = (node: Node): node is Table => 'rows' in node;
const OBJECT = '\u0002';
const textOf = (run: Run) => (run.object ? OBJECT : run.text);
const fail = (code: string, message = code) => Object.assign(new Error(message), { code });
const PLAIN = { size: 11, font: 'Calibri' };

const BUILT_IN: Record<string, string> = {
  ...{ normal: 'Normal', title: 'Title', subtitle: 'Subtitle', quote: 'Quote' },
  ...{ caption: 'Caption', 'list bullet': 'ListBullet', 'list number': 'ListNumber' },
  ...Object.fromEntries(
    Array.from({ length: 9 }, (_, i) => [`heading ${i + 1}`, `Heading${i + 1}`]),
  ),
  contents: 'Toc1',
};
function keyOf(builtIn: string): string {
  const key = Object.keys(BUILT_IN).find((one) => BUILT_IN[one] === builtIn);
  if (!key || key.startsWith('list ')) throw fail('InvalidArgument', `There is no ${builtIn}`);
  return key;
}

export interface FakeWord {
  /** How often the pane went over to Word. */
  syncs: number;
  mode: 'Off' | 'TrackAll';
  /** The next call of this name fails, as Word does now and then. */
  breaks?: string;
}
/** Puts a Word with this document behind Office.js, until `vi.unstubAllGlobals()`. */
export function wordWith(
  doc: MemoryDocument,
  {
    deletedInText = true,
    objectsInText = true,
    searchesDeleted = true,
    extraParagraph = true,
    url = 'https://x.test/files/Lease%20draft.docx',
    readOnly = false,
    version = '1.6',
  }: Unknowns & { url?: string; readOnly?: boolean; version?: string } = {},
): FakeWord {
  const inside = doc as unknown as Inside;
  const state: FakeWord = { syncs: 0, mode: doc.tracking ? 'TrackAll' : 'Off' };
  const queue: (() => void)[] = [];
  const later = (act: () => void) => void queue.push(act);
  const track = () => state.mode !== 'Off';
  const changed = () => {
    inside.tidyUp();
    inside.listeners.forEach((listener) => listener());
  };

  /** An object of Word's. What is read has to be loaded, and what is set comes with the next sync. */
  interface Parts {
    props?: Record<string, () => unknown>;
    set?: Record<string, (value: never) => void>;
    /** Other objects it has, which needn't be loaded. */
    has?: Record<string, () => unknown>;
    does?: Record<string, (...args: never[]) => unknown>;
    /** There is none. */
    none?: () => boolean;
  }
  function client({ props = {}, set = {}, has = {}, does = {}, none }: Parts): object {
    const values = new Map<string, unknown>();
    const others = new Map<string, unknown>();
    /** With one call the items of a collection are read once, whatever is asked of them. */
    const loadOne = (path: string, once = new Map<string, unknown>()) => {
      const [first, ...rest] = path.trim().split('/');
      if (none) values.set('isNullObject', none());
      if (none?.()) return;
      if (first in has) {
        if (!others.has(first)) others.set(first, has[first]());
        const other = others.get(first) as { loadNow(path: string): void };
        if (rest.length) other.loadNow(rest.join('/'));
        return;
      }
      if (!(first in props)) throw fail('InvalidArgument', `There is no ${first}`);
      const value = once.has(first) ? once.get(first) : props[first]();
      once.set(first, value);
      values.set(first, value);
      if (rest.length)
        for (const one of value as { loadNow(path: string): void }[]) one.loadNow(rest.join('/'));
    };
    const own: object = new Proxy(
      {},
      {
        get(_, key) {
          if (typeof key === 'symbol' || key === 'then') return undefined;
          if (key === 'loadNow') return loadOne;
          if (key === 'load')
            return (names: string | string[]) => {
              later(() => {
                const once = new Map<string, unknown>();
                for (const path of [names].flat().flatMap((one) => one.split(',')))
                  loadOne(path, once);
              });
              return own;
            };
          if (key in does)
            return (...args: never[]) => {
              if (state.breaks === key) {
                state.breaks = undefined;
                later(() => {
                  throw fail('GeneralException');
                });
              }
              return does[key](...args);
            };
          if (key in has) {
            if (!others.has(key)) others.set(key, has[key]());
            return others.get(key);
          }
          if (values.has(key)) return values.get(key);
          throw fail('PropertyNotLoaded', `${key} wasn’t loaded`);
        },
        set(_, key, value) {
          if (!(String(key) in set)) throw fail('InvalidArgument', `${String(key)} can’t be set`);
          later(() => {
            set[String(key)](value as never);
            changed();
          });
          values.set(String(key), value);
          return true;
        },
      },
    );
    return own;
  }
  const result = <T>(get: () => T) => {
    const own: { value?: T } = {};
    later(() => (own.value = get()));
    return own;
  };
  const collection = (items: () => object[], more: Parts['does'] = {}) =>
    client({ props: { items: () => items() }, does: more });
  const none = client({ none: () => true });

  // Places in the text: a paragraph, and how many characters into it, with all that is deleted.
  interface Place {
    para: Para;
    at: number;
  }
  interface Span {
    from: Place;
    to: Place;
  }
  const order = () => inside.all().map(({ para }) => para);
  const lengthOf = (para: Para) => para.runs.reduce((sum, run) => sum + textOf(run).length, 0);
  const isThere = (para: Para) => {
    if (!order().includes(para)) throw fail('ItemNotFound');
    return para;
  };
  const whole = (para: Para): Span => ({ from: { para, at: 0 }, to: { para, at: lengthOf(para) } });
  /** The runs of a paragraph between two places, cut there. */
  function runsIn(para: Para, from: number, to: number): Run[] {
    for (const cut of [from, to]) {
      let at = 0;
      for (let i = 0; i < para.runs.length; i++) {
        const { length } = textOf(para.runs[i]);
        if (cut > at && cut < at + length) {
          const run = para.runs[i];
          const [text, rest] = [run.text.slice(0, cut - at), run.text.slice(cut - at)];
          para.runs.splice(i, 1, { ...run, text }, { ...run, text: rest });
        }
        at += textOf(para.runs[i]).length;
      }
    }
    let at = 0;
    return para.runs.filter((run) => {
      const start = at;
      at += textOf(run).length;
      return start >= from && at <= to && at > start;
    });
  }
  type Version = 'Original' | 'Current' | 'text';
  function read(runs: Run[], version: Version): string {
    return runs
      .filter(({ mark }) =>
        version === 'Current'
          ? mark?.kind !== 'deleted'
          : version === 'Original'
            ? mark?.kind !== 'added'
            : deletedInText || mark?.kind !== 'deleted',
      )
      .map((run) => (run.object ? (objectsInText ? OBJECT : '') : run.text))
      .join('');
  }
  const parasIn = ({ from, to }: Span) => {
    const all = order();
    return all.slice(all.indexOf(from.para), all.indexOf(to.para) + 1);
  };
  const runsOf = (span: Span) =>
    parasIn(span).map((para) =>
      runsIn(
        para,
        para === span.from.para ? span.from.at : 0,
        para === span.to.para ? span.to.at : lengthOf(para),
      ),
    );
  const before = (one: Place, other: Place) => {
    const all = order();
    const [a, b] = [all.indexOf(one.para), all.indexOf(other.para)];
    return a === b ? one.at < other.at : a < b;
  };

  /** Puts words in the place of others, as a tracked change or not. */
  function write({ from, to }: Span, text: string, like?: Look): Span {
    if (from.para !== to.para) throw fail('InvalidArgument', 'More than one paragraph');
    const { para } = from;
    const old = runsIn(para, from.at, to.at);
    if (old.some(({ object }) => object)) throw fail('GeneralException', 'An object got lost');
    const start = old.length
      ? para.runs.indexOf(old[0])
      : (() => {
          let at = 0;
          let i = 0;
          runsIn(para, from.at, from.at);
          while (i < para.runs.length && at < from.at) at += textOf(para.runs[i++]).length;
          return i;
        })();
    const beside = old[0] ?? para.runs[start - 1] ?? para.runs[start];
    const look = like ?? { ...beside?.look };
    const stays = old.flatMap((run) =>
      !track() || run.mark
        ? run.mark?.kind === 'deleted'
          ? [run]
          : []
        : [{ ...run, ...inside.mark('deleted', true) } as Run],
    );
    const added: Run[] = text
      ? [
          {
            ...{ text, look },
            ...(beside?.link && { link: beside.link }),
            ...inside.mark('added', track()),
          },
        ]
      : [];
    para.runs.splice(start, old.length, ...stays, ...added);
    changed();
    const at = from.at + stays.reduce((sum, run) => sum + run.text.length, 0);
    return { from: { para, at }, to: { para, at: at + text.length } };
  }

  const markupOf = new Map<string, Node[]>();
  const objects = (span: () => Span, kind: string) =>
    collection(() =>
      kind === 'footnotes'
        ? runsOf(span())
            .flat()
            .filter(({ object }) => object)
            .map(() => client({}))
        : [],
    );
  const LOOKS = {
    bold: 'bold',
    italic: 'italic',
    strikeThrough: 'strike',
    color: 'color',
    size: 'size',
    name: 'font',
  } as const;
  const NAMES: Record<string, string> = {
    ...{ yellow: '#FFFF00', green: '#00FF00', turquoise: '#00FFFF', pink: '#FF00FF' },
    ...{ blue: '#0000FF', red: '#FF0000', gray: '#C0C0C0' },
  };
  /** The letters of some words. What isn't the same for all of them is null, or empty. */
  function font(runs: () => { para: Para; own: Run[] }[], set: (look: Look) => void): object {
    const read = (key: keyof Look) => {
      const values = runs().flatMap(({ para, own }) => {
        const base = { ...inside.lookOf({ ...para, runs: [] } as Para) };
        const now = own.filter(({ mark, text }) => mark?.kind !== 'deleted' && text.trim());
        return now.length ? now.map((run) => ({ ...base, ...run.look })[key]) : [base[key]];
      });
      return values.every((value) => value === values[0]) ? values[0] : undefined;
    };
    return client({
      props: {
        ...Object.fromEntries(
          Object.entries(LOOKS).map(([name, key]) => [
            name,
            () => read(key) ?? (key === 'font' || key === 'color' ? '' : null),
          ]),
        ),
        underline: () => {
          const own = read('underline');
          return own === undefined ? 'Mixed' : own ? 'Single' : 'None';
        },
        highlightColor: () => {
          const own = read('highlight');
          return own === undefined ? '' : own === 'none' ? null : NAMES[String(own)];
        },
      },
      set: {
        ...Object.fromEntries(
          Object.entries(LOOKS).map(([name, key]) => [
            name,
            (value: never) => set({ [key]: value }),
          ]),
        ),
        underline: (value: string) => set({ underline: value !== 'None' }),
        highlightColor: (value: string | null) =>
          set({
            highlight: value
              ? (Object.keys(NAMES).find(
                  (one) => NAMES[one] === value.toUpperCase() || one === value.toLowerCase(),
                ) as Look['highlight'])
              : 'none',
          }),
      },
    });
  }

  /** Words of the text. Where they are is only known when it is their turn. */
  function range(place: () => Span): object {
    let known: Span | undefined;
    const span = () => (known ??= place());
    const acting = (act: () => Span) => {
      const made = range(() => {
        throw fail('GeneralException', 'Not yet');
      }) as { settleAt(span: Span): void };
      later(() => made.settleAt(act()));
      return made;
    };
    return client({
      props: {
        text: () =>
          runsOf(span())
            .map((runs) => read(runs, 'text'))
            .join('\r'),
        isEmpty: () => {
          const { from, to } = span();
          return from.para === to.para && from.at === to.at;
        },
        hyperlink: () =>
          runsOf(span())
            .flat()
            .find(({ link }) => link)?.link ?? '',
      },
      set: {
        hyperlink: (value: string) =>
          runsOf(span())
            .flat()
            .forEach((run) => (run.link = value)),
      },
      has: {
        font: () =>
          font(
            () => {
              const paras = parasIn(span());
              return runsOf(span()).map((runs, i) => ({ para: paras[i], own: runs }));
            },
            (look) =>
              runsOf(span())
                .flat()
                .forEach((run) => {
                  if (track() && !run.mark) run.was ??= { look: run.look, author: inside.author };
                  run.look = { ...run.look, ...look };
                }),
          ),
        paragraphs: () => collection(() => parasIn(span()).map(paragraph)),
        ...Object.fromEntries(
          ['footnotes', 'endnotes', 'inlinePictures', 'fields'].map((kind) => [
            kind,
            () => objects(span, kind),
          ]),
        ),
      },
      does: {
        settleAt: (at: Span) => void (known = at),
        getRange: (where: string = 'Whole') =>
          range(() => {
            const { from, to } = span();
            if (where === 'Start') return { from, to: from };
            if (where === 'End' || where === 'After') return { from: to, to };
            return { from, to };
          }),
        expandTo: (other: { spanNow(): Span }) =>
          range(() => {
            const [a, b] = [span(), other.spanNow()];
            return {
              from: before(a.from, b.from) ? a.from : b.from,
              to: before(a.to, b.to) ? b.to : a.to,
            };
          }),
        spanNow: () => span(),
        getReviewedText: (version: Version = 'Current') =>
          result(() =>
            runsOf(span())
              .map((runs) => read(runs, version))
              .join('\r'),
          ),
        insertText: (text: string, where: string) =>
          acting(() => {
            const { from, to } = span();
            if (where === 'Replace') return write({ from, to }, text);
            const at = where === 'Start' || where === 'Before' ? from : to;
            return write({ from: at, to: at }, text);
          }),
        delete: () =>
          later(() => {
            write(span(), '');
          }),
        search: (words: string, options?: { matchCase?: boolean }) =>
          search(() => span(), words, options),
        select: () =>
          later(() => {
            const { from, to } = span();
            const seen = inside
              .all()
              .filter(({ hidden }) => !hidden)
              .map(({ para }) => para);
            const spot = ({ para, at }: Place) => ({
              at: seen.indexOf(para) + 1,
              offset: read(runsIn(para, 0, at), 'Current').replace(/\u0002/g, '').length,
            });
            doc.selected = { from: spot(from), to: spot(to) };
            inside.listeners.forEach((listener) => listener());
          }),
        insertComment: (text: string) => {
          const own = { id: '', made: undefined as Inside['notes'][number] | undefined };
          later(() => {
            const { from } = span();
            const on = read(runsOf(span()).flat(), 'Current');
            own.made = {
              ...{ id: `{${inside.notes.length + 1}-ABC}`, para: from.para, on, text },
              ...{ author: inside.author, replies: [] },
            };
            inside.notes.push(own.made);
            inside.listeners.forEach((listener) => listener());
          });
          return comment(() => own.made!);
        },
        getTrackedChanges: () => trackedIn(() => parasIn(span())),
        getOoxml: () =>
          result(() => {
            const all = parasIn(span());
            const nodes = inside.body.filter((node) =>
              isTable(node)
                ? node.rows.some(({ cells }) => cells.flat().some((one) => all.includes(one)))
                : all.includes(node),
            );
            const key = `<pkg:package n="${markupOf.size + 1}"/>`;
            markupOf.set(
              key,
              nodes.map((node) => inside.copy(node)),
            );
            return key;
          }),
        insertOoxml: (markup: string, where: string) => {
          const at = () => {
            const { from, to } = span();
            const beside = where === 'After' || where === 'End' ? to.para : from.para;
            const i = inside.body.indexOf(beside);
            if (i < 0) throw fail('GeneralException', 'Not in a table');
            return where === 'After' || where === 'End' ? i + 1 : i;
          };
          later(() => {
            const nodes = markupOf.get(markup);
            if (!nodes) throw fail('InvalidArgument');
            const own = nodes.map((node) => inside.copy(node));
            if (!track())
              for (const row of own.filter(isTable).flatMap(({ rows }) => rows)) {
                delete row.mark;
                for (const run of row.cells.flat().flatMap(({ runs }) => runs)) delete run.mark;
              }
            for (const node of own)
              if (!isTable(node)) {
                node.id = `n${++inside.made}`;
                delete node.mark;
                Object.assign(node, inside.mark('added', track()));
                node.runs = node.runs
                  .filter(({ mark }) => mark?.kind !== 'deleted')
                  .map(
                    (run) => ({ ...run, mark: undefined, ...inside.mark('added', track()) }) as Run,
                  );
              }
            const extra = extraParagraph ? [inside.para('')] : [];
            for (const one of extra) Object.assign(one, inside.mark('added', track()));
            inside.body.splice(at(), 0, ...own, ...extra);
            changed();
          });
          return none;
        },
      },
    });
  }
  function search(place: () => Span, words: string, { matchCase = false } = {}) {
    if (words.length > 255) throw fail('SearchStringInvalidOrTooLong');
    // ^p is a paragraph mark, ^^ the sign itself. Straight and curly quotes are the same to Word.
    const plain = (text: string) => {
      const own = text.replace(/[“”]/g, '"').replace(/[‘’]/g, "'");
      return matchCase ? own : own.toLowerCase();
    };
    const wanted = plain(words.replace(/\^\^/g, '^'));
    if (/\^[^^]/.test(words.replace(/\^\^/g, ''))) throw fail('SearchStringInvalidOrTooLong');
    return collection(() => {
      const { from, to } = place();
      const found: Span[] = [];
      for (const para of parasIn({ from, to })) {
        const start = para === from.para ? from.at : 0;
        const end = para === to.para ? to.at : lengthOf(para);
        // Every character with its place.
        const letters: { letter: string; at: number }[] = [];
        let at = 0;
        for (const run of para.runs)
          for (const letter of textOf(run)) {
            const isSeen = searchesDeleted || run.mark?.kind !== 'deleted';
            if (at >= start && at + letter.length <= end && isSeen) letters.push({ letter, at });
            at += letter.length;
          }
        const text = plain(letters.map(({ letter }) => letter).join(''));
        for (
          let i = text.indexOf(wanted);
          i >= 0 && wanted;
          i = text.indexOf(wanted, i + wanted.length)
        ) {
          const [first, last] = [letters[i], letters[i + wanted.length - 1]];
          found.push({
            from: { para, at: first.at },
            to: { para, at: last.at + last.letter.length },
          });
        }
      }
      return found.map((span) => range(() => span));
    });
  }

  function comment(get: () => Inside['notes'][number]): object {
    return client({
      props: {
        id: () => get().id,
        content: () => get().text,
        authorName: () => get().author,
        resolved: () => Boolean(get().resolved),
      },
      set: { resolved: (value: boolean) => (get().resolved = value) },
      has: {
        replies: () =>
          collection(() =>
            get().replies.map(({ author, text }) =>
              client({ props: { authorName: () => author, content: () => text } }),
            ),
          ),
      },
      does: {
        reply: (text: string) =>
          later(() => void get().replies.push({ author: inside.author, text })),
        delete: () => later(() => void inside.notes.splice(inside.notes.indexOf(get()), 1)),
        getRange: () =>
          client({
            props: { text: () => get().on },
            does: { getReviewedText: () => result(() => get().on) },
          }),
      },
    });
  }
  function trackedIn(paras: () => Para[]) {
    const changes = () => {
      const all = order();
      const own = paras();
      const [first, last] = [all.indexOf(own[0]), all.indexOf(own[own.length - 1])];
      return first < 0 ? [] : inside.changesIn(first, last + 1);
    };
    const all = (accept: boolean) => () =>
      later(() => {
        for (const { things } of changes()) things.forEach((thing) => inside.settle(thing, accept));
        changed();
      });
    return collection(
      () => {
        return changes().map(({ kind, text, author, things }) =>
          client({
            props: {
              type: () => ({ added: 'Added', deleted: 'Deleted', looks: 'Formatted' })[kind],
              text: () => text,
              author: () => author,
            },
            does: Object.fromEntries(
              (['accept', 'reject'] as const).map((how) => [
                how,
                () =>
                  later(() => {
                    const isLeft = things.some((thing) => {
                      const { run, para, row } = thing as { run?: Run; para?: Para; row?: Row };
                      return run
                        ? para!.runs.includes(run)
                        : para
                          ? order().includes(para)
                          : Boolean(row?.mark);
                    });
                    if (!isLeft) throw fail('ItemNotFound');
                    things.forEach((thing) => inside.settle(thing, how === 'accept'));
                    changed();
                  }),
              ]),
            ),
          }),
        );
      },
      { acceptAll: all(true), rejectAll: all(false) },
    );
  }

  const placeOfCell = (para: Para) => {
    for (const node of inside.body) {
      if (!isTable(node)) continue;
      for (const [row, { cells }] of node.rows.entries()) {
        const column = cells.findIndex((own) => own.includes(para));
        if (column >= 0) return { table: node, row, column };
      }
    }
    return undefined;
  };
  function tableClient(get: () => Table): object {
    const beside = (where: string, node: Node) =>
      inside.body.splice(inside.body.indexOf(get()) + (where === 'After' ? 1 : 0), 0, node);
    return client({
      props: {
        rowCount: () => get().rows.length,
        headerRowCount: () => (get().header ? 1 : 0),
        styleBuiltIn: () => 'GridTable1Light',
        style: () => 'Grid Table 1 Light',
        nestingLevel: () => 1,
      },
      set: {
        headerRowCount: (value: number) => (get().header = value > 0),
        styleBuiltIn: () => undefined,
        style: () => undefined,
      },
      has: { parentTableOrNullObject: () => none },
      does: {
        delete: () =>
          later(() => {
            const table = get();
            inside.removeRows(table, table.rows, track());
            changed();
          }),
        insertParagraph: (text: string, where: string) => {
          const own = inside.para(text);
          later(() => {
            Object.assign(own, inside.mark('added', track()));
            beside(where, own);
            changed();
          });
          return paragraph(own);
        },
        insertTable: (_rows: number, _columns: number, where: string, values: string[][]) =>
          newTable(values, (table) => beside(where, table)),
      },
    });
  }
  function newTable(values: string[][], put: (table: Table) => void): object {
    const table: Table = { rows: [], header: false };
    later(() => {
      table.rows = values.map((cells) => inside.row(cells, track()));
      put(table);
      changed();
    });
    return tableClient(() => table);
  }
  function cellClient(get: () => NonNullable<ReturnType<typeof placeOfCell>>): object {
    return client({
      props: { rowIndex: () => get().row, cellIndex: () => get().column },
      does: {
        insertRows: (where: string, count: number, values: string[][]) =>
          later(() => {
            const { table, row } = get();
            if (values.length !== count) throw fail('InvalidArgument');
            const rows = values.map((cells) => inside.row(cells, track()));
            table.rows.splice(where === 'After' ? row + 1 : row, 0, ...rows);
            changed();
          }),
        deleteRow: () =>
          later(() => {
            const { table, row } = get();
            inside.removeRows(table, [table.rows[row]], track());
            changed();
          }),
        insertColumns: (where: string, _count: number, values: string[][]) =>
          later(() => {
            const { table, column } = get();
            if (values.length !== table.rows.length) throw fail('InvalidArgument');
            table.rows.forEach(({ cells }, i) =>
              cells.splice(where === 'After' ? column + 1 : column, 0, [inside.para(values[i][0])]),
            );
            changed();
          }),
        deleteColumn: () =>
          later(() => {
            const { table, column } = get();
            for (const { cells } of table.rows) cells.splice(column, 1);
            changed();
          }),
      },
    });
  }

  /** Every time it is another object, as in Word: only what it stands for is the same. */
  function paragraph(para: Para): object {
    const at = () => isThere(para);
    const look = (key: keyof Look) => inside.lookOf(at())[key];
    const set = (own: Look) => {
      inside.dress({ do: 'dress', at: numberOf(para), was: wordsOf(para), look: own }, track());
    };
    const numberOf = (one: Para) =>
      inside
        .all()
        .filter(({ hidden }) => !hidden)
        .findIndex((own) => own.para === one) + 1;
    const wordsOf = (one: Para) =>
      one.runs
        .filter(({ mark }) => mark?.kind !== 'deleted')
        .map(({ text }) => text)
        .join('');
    const style = () => inside.styles.get(at().style);
    const listed = (item: Para['item'] | undefined) => {
      const own = at();
      if (track() && !own.mark)
        (own as unknown as { was?: object }).was ??= {
          ...{ style: own.style, item: own.item, look: own.look, author: inside.author },
          looks: own.runs.map((run) => run.look),
        };
      own.item = item;
      changed();
    };
    const beside = (where: string, node: Node) => {
      const i = inside.body.indexOf(at());
      if (i < 0) {
        const cell = placeOfCell(para)!;
        const own = cell.table.rows[cell.row].cells[cell.column];
        own.splice(own.indexOf(para) + (where === 'After' ? 1 : 0), 0, node as Para);
        return;
      }
      inside.body.splice(where === 'After' ? i + 1 : i, 0, node);
    };
    const number = (key: keyof Look) => () => (look(key) as number | undefined) ?? 0;
    const own = client({
      props: {
        text: () => read(at().runs, 'text'),
        style: () => at().style,
        styleBuiltIn: () => {
          const { key = '' } = style() ?? {};
          return key.startsWith('list ') ? 'Other' : (BUILT_IN[key] ?? 'Other');
        },
        outlineLevel: () => style()?.level ?? 10,
        isListItem: () => Boolean(at().item),
        tableNestingLevel: () => (placeOfCell(at()) ? 1 : 0),
        alignment: () =>
          ({ left: 'Left', center: 'Centered', right: 'Right', justify: 'Justified' })[
            String(look('align') ?? 'left') as 'left'
          ],
        spaceBefore: number('before'),
        spaceAfter: number('after'),
        lineSpacing: () => Number(look('line') ?? 1) * 12,
        leftIndent: number('left'),
        firstLineIndent: number('first'),
      },
      set: {
        style: (name: string) =>
          inside.dress(
            { do: 'dress', at: numberOf(para), was: wordsOf(para), style: { name } },
            track(),
          ),
        styleBuiltIn: (name: string) =>
          inside.dress(
            {
              ...{ do: 'dress', at: numberOf(para), was: wordsOf(para) },
              style: { key: keyOf(name) },
            },
            track(),
          ),
        alignment: (value: string) =>
          set({
            align: (
              { Left: 'left', Centered: 'center', Right: 'right', Justified: 'justify' } as const
            )[value as 'Left'],
          }),
        spaceBefore: (value: number) => set({ before: value }),
        spaceAfter: (value: number) => set({ after: value }),
        lineSpacing: (value: number) => set({ line: value / 12 }),
        leftIndent: (value: number) => set({ left: value }),
        firstLineIndent: (value: number) => set({ first: value }),
      },
      has: {
        font: () => font(() => [{ para: at(), own: at().runs }], set),
        listItemOrNullObject: () =>
          client({
            none: () => !at().item,
            props: {
              level: () => at().item!.depth,
              listString: () => {
                const item = doc.info().paragraphs[numberOf(para) - 1]?.item;
                // Word's bullets: signs of a font that has only such ones, and the letter o.
                if (!item?.ordered) return ['\uf0b7', 'o', '\uf0a7'][(item?.depth ?? 0) % 3];
                return item.sign;
              },
            },
            set: { level: (value: number) => listed({ ...at().item!, depth: value }) },
          }),
        listItem: () =>
          client({
            set: {
              level: (value: number) => {
                if (!at().item) throw fail('ItemNotFound');
                listed({ ...at().item!, depth: value });
              },
            },
          }),
        listOrNullObject: () =>
          client({ none: () => !at().item, props: { id: () => at().item!.list } }),
        parentTableCellOrNullObject: () => {
          const own = cellClient(() => placeOfCell(at())!);
          return client({
            none: () => !placeOfCell(at()),
            props: {
              rowIndex: () => placeOfCell(at())!.row,
              cellIndex: () => placeOfCell(at())!.column,
            },
            does: Object.fromEntries(
              ['insertRows', 'deleteRow', 'insertColumns', 'deleteColumn'].map((name) => [
                name,
                (...args: never[]) =>
                  (own as Record<string, (...all: never[]) => unknown>)[name](...args),
              ]),
            ),
          });
        },
        parentTableOrNullObject: () => {
          const cell = placeOfCell(para);
          return cell ? tableClient(() => cell.table) : none;
        },
      },
      does: {
        getReviewedText: (version: Version = 'Current') => result(() => read(at().runs, version)),
        getRange: (where: string = 'Whole') =>
          range(() => {
            const { from, to } = whole(at());
            if (where === 'Start') return { from, to: from };
            if (where === 'End' || where === 'After') return { from: to, to };
            return { from, to };
          }),
        search: (words: string, options?: { matchCase?: boolean }) =>
          search(() => whole(at()), words, options),
        insertText: (text: string, where: string) =>
          (
            range(() => whole(at())) as { insertText(text: string, where: string): object }
          ).insertText(text, where),
        insertParagraph: (text: string, where: string) => {
          const made = inside.para(text);
          later(() => {
            // It looks like the one beside it, with all that this one has of its own.
            const { style: name, item, look: base } = at();
            Object.assign(made, { style: name, look: { ...base } }, inside.mark('added', track()));
            if (item) made.item = { ...item };
            const letters = para.runs[para.runs.length - 1]?.look ?? {};
            for (const run of made.runs)
              Object.assign(run, { look: { ...letters } }, inside.mark('added', track()));
            if (!made.runs.length) (made as Para & { letters?: Look }).letters = letters;
            beside(where, made);
            changed();
          });
          return paragraph(made);
        },
        insertTable: (_rows: number, _columns: number, where: string, values: string[][]) =>
          newTable(values, (table) => beside(where, table)),
        delete: () =>
          later(() => {
            inside.remove([at()], track());
            changed();
          }),
        startNewList: () => {
          later(() => {
            if (at().item) throw fail('GeneralException', 'It is an item already');
            listed({ depth: 0, ordered: false, list: ++inside.lists });
          });
          const levels = (ordered: boolean) => () =>
            later(() => listed({ ...at().item!, ordered }));
          return client({
            does: { setLevelBullet: levels(false), setLevelNumbering: levels(true) },
          });
        },
        attachToList: (list: number, depth: number) =>
          later(() => {
            if (at().item) throw fail('GeneralException', 'It is an item already');
            const other = order().find(({ item }) => item?.list === list);
            if (!other) throw fail('ItemNotFound');
            listed({ depth, ordered: other.item!.ordered, list });
          }),
        detachFromList: () => later(() => at().item && listed(undefined)),
        getTrackedChanges: () => trackedIn(() => [at()]),
        getComments: () =>
          collection(() =>
            inside.notes.filter((one) => one.para === at()).map((one) => comment(() => one)),
          ),
      },
    });
    return own;
  }

  const styleClient = (name: string) =>
    client({
      none: () => !inside.styles.has(name),
      has: {
        font: () => {
          const own = () => ({ ...PLAIN, ...inside.styles.get(name)?.look });
          return client({
            props: {
              bold: () => own().bold ?? false,
              italic: () => own().italic ?? false,
              strikeThrough: () => false,
              underline: () => 'None',
              color: () => own().color ?? '#000000',
              size: () => own().size,
              name: () => own().font,
              highlightColor: () => null,
            },
          });
        },
        paragraphFormat: () => {
          const own = () => inside.styles.get(name)?.look ?? {};
          return client({
            props: {
              alignment: () => (own().align === 'center' ? 'Centered' : 'Left'),
              spaceBefore: () => own().before ?? 0,
              spaceAfter: () => own().after ?? 8,
              lineSpacing: () => (own().line ?? 1.15) * 12,
              leftIndent: () => own().left ?? 0,
              firstLineIndent: () => own().first ?? 0,
            },
          });
        },
      },
    });
  const body = client({
    has: {
      paragraphs: () => collection(() => order().map(paragraph)),
      tables: () =>
        collection(() => inside.body.filter(isTable).map((one) => tableClient(() => one))),
      ...Object.fromEntries(
        [
          ['footnotes', 'notes'],
          ['inlinePictures', 'pictures'],
          ['endnotes', ''],
        ].map(([name, own]) => [
          name,
          () =>
            collection(() =>
              Array.from({ length: Number(doc.info().besides?.[own as 'notes'] ?? 0) }, () =>
                client({}),
              ),
            ),
        ]),
      ),
    },
    does: {
      getTrackedChanges: () => trackedIn(order),
      getComments: () => collection(() => inside.notes.map((one) => comment(() => one))),
      getRange: (where: string = 'Whole') =>
        range(() => {
          const all = order();
          const last = all[all.length - 1];
          const from = { para: all[0], at: 0 };
          const to = { para: last, at: lengthOf(last) };
          if (where === 'Start') return { from, to: from };
          return where === 'End' ? { from: to, to } : { from, to };
        }),
    },
  });
  const word = client({
    props: { changeTrackingMode: () => state.mode },
    set: { changeTrackingMode: (value: 'Off' | 'TrackAll') => (state.mode = value) },
    has: {
      body: () => body,
      sections: () =>
        collection(() => [
          client({
            does: {
              getHeader: () =>
                client({ props: { text: () => (doc.info().besides?.headers ? 'Page' : '') } }),
              getFooter: () => client({ props: { text: () => '' } }),
            },
          }),
        ]),
    },
    does: {
      getStyles: () => client({ does: { getByNameOrNullObject: styleClient } }),
      getSelection: () =>
        range(() => {
          const { selected } = doc.info();
          if (!selected) throw fail('GeneralException', 'Not in the text');
          const seen = inside
            .all()
            .filter(({ hidden }) => !hidden)
            .map(({ para }) => para);
          /** The place after so many characters that aren't deleted. */
          const spot = ({ at, offset }: { at: number; offset: number }): Place => {
            const para = seen[at - 1];
            let left = offset;
            let own = 0;
            for (const run of para.runs) {
              const { length } = textOf(run);
              const counts = run.mark?.kind !== 'deleted' && !run.object;
              if (counts && left <= length) return { para, at: own + left };
              if (counts) left -= length;
              own += length;
            }
            return { para, at: own };
          };
          return { from: spot(selected.from), to: spot(selected.to) };
        }),
    },
  });
  const context = {
    document: word,
    sync: async () => {
      state.syncs++;
      const now = queue.splice(0);
      for (const act of now) act();
    },
  };
  vi.stubGlobal('Word', {
    run: async (batch: (own: typeof context) => unknown) => {
      queue.length = 0;
      const value = await batch(context);
      await context.sync();
      return value;
    },
  });
  vi.stubGlobal('Office', {
    context: {
      requirements: {
        isSetSupported: (_: string, needed: string) => Number(needed) <= Number(version),
      },
      document: { url, mode: readOnly ? 'readOnly' : 'readWrite' },
    },
    DocumentMode: { ReadOnly: 'readOnly', ReadWrite: 'readWrite' },
  });
  return state;
}
