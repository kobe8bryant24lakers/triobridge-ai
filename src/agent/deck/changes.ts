import { list, object, text } from '../../presentation/validation';
import { parseDeck } from '../../presentation/content';
import { DEFAULT_THEME } from '../../presentation/design-themes';
import { validateEdit } from '../../presentation/editing';
import { parseFill } from '../../presentation/page-edits';
import { redesignOf } from '../../presentation/redesign';
import { WIDE } from '../../presentation/render';
import { joiningLook } from '../../presentation/slide-look';
import { layoutSlide } from '../../presentation/slide-scene';
import type {
  BackgroundFill,
  DeckSlide,
  Material,
  MaterialContext,
  MaterialTable,
  PresentationTheme,
  ShapePatch,
  SlideState,
} from '../../presentation/types';
import type { DeckRead } from './map';

// What the model asks to have done to the deck, checked one by one against the slides as they
// were read. The reasons are for the model, which gets them back to correct itself.

/** New slides, with the figures and pictures they show and the look they are drawn in. */
export interface NewSlides {
  slides: DeckSlide[];
  context: MaterialContext;
  theme: PresentationTheme;
}
export type DeckChange = { id: string } & (
  | { kind: 'edit'; patch: ShapePatch }
  | { kind: 'background'; slideId: string; fill: BackgroundFill }
  /** Slides made again. With `keep` the old ones stay before them. */
  | { kind: 'rebuild'; slideIds: string[]; keep: boolean; made: NewSlides }
  /** New slides after one, or at the front. */
  | { kind: 'add'; afterId?: string; made: NewSlides }
  /** An exact copy of a slide as it was read, after one, or at the front. */
  | { kind: 'copy'; slideId: string; afterId?: string }
  | { kind: 'delete'; slideIds: string[] }
  | { kind: 'move'; slideIds: string[]; afterId?: string }
);
/** What this PowerPoint can do. */
export interface DeckAbilities {
  insert: boolean;
  remove: boolean;
  reorder: boolean;
  backgrounds: boolean;
  copy: boolean;
}
/** The objects a request is about, when some are selected: nothing else changes. */
export interface Only {
  slideId: string;
  shapeIds: string[];
}
export interface Resolved {
  changes: DeckChange[];
  /** What can't be made: its place in the list, its op and why. */
  refused: string[];
  /** Changes to more than the objects a request is about, which are not in the list. */
  beyond: DeckChange[];
  /** A deck of its own, for the deck builder. */
  deck?: { pages: number; brief: string };
}
type Op = Record<string, unknown>;

const ALIGN = { left: 'Left', center: 'Center', centre: 'Center', right: 'Right' } as const;
/** The model's names for what a change can set, and ours. */
const LOOKS: Record<string, keyof ShapePatch> = {
  font: 'fontName',
  size: 'fontSize',
  color: 'fontColor',
  bold: 'bold',
  align: 'alignment',
  fill: 'fillColor',
  line: 'lineColor',
};
const PLACES: Record<string, keyof ShapePatch> = { x: 'left', y: 'top', w: 'width', h: 'height' };

function asked(op: Op, names: Record<string, keyof ShapePatch>): Partial<ShapePatch> {
  return Object.fromEntries(
    Object.entries(names)
      .filter(([name]) => op[name] !== undefined && op[name] !== null)
      .map(([name, key]) => {
        const value = op[name];
        const word = typeof value === 'string' ? value.toLowerCase() : '';
        return [key, name === 'align' ? (ALIGN[word as keyof typeof ALIGN] ?? value) : value];
      }),
  );
}

/** `find` replaced throughout; a word that starts a sentence keeps its capital. */
function replaced(value: string, find: string, next: string): string {
  const pattern = new RegExp(find.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi');
  return value.replace(pattern, (found) =>
    found !== find && found[0] !== find[0] && found.slice(1) === find.slice(1)
      ? next.charAt(0).toUpperCase() + next.slice(1)
      : found === find
        ? next
        : found,
  );
}

/**
 * The slides that new ones beside slide `at` look like: the nearest with text. The cover rarely
 * looks like the rest, so it only counts in a very short deck.
 */
function lookFrom({ snapshot: { slides } }: DeckRead, at: number): SlideState[] {
  const texts = slides.filter(
    ({ shapes, index }) =>
      (index > 0 || slides.length < 4) &&
      shapes.some(({ role, text }) => role === 'body' && text?.trim()),
  );
  const near = [...texts].sort((a, b) => Math.abs(a.index - at) - Math.abs(b.index - at));
  return near.length ? near.slice(0, 3) : slides.slice(0, 1);
}
export function lookAt(read: DeckRead, at: number): PresentationTheme {
  const { size } = read.snapshot;
  const { details } = read;
  const from = lookFrom(read, at);
  if (!from.some(({ shapes }) => shapes.some(({ text }) => text?.trim()))) return DEFAULT_THEME;
  return joiningLook(from, DEFAULT_THEME, details?.colors, size);
}

const count = (n: number, noun: string) => `${n} ${noun}${n === 1 ? '' : 's'}`;

/** The slides, by number, whose looks the model's changes depend on: they have to be in full. */
export function slidesNeeded(value: unknown, read: DeckRead): number[] {
  const { slides } = read.snapshot;
  const needed = new Set<number>();
  for (const one of Array.isArray(value) ? value : []) {
    const { op, slide, slides: some, after, find } = (one ?? {}) as Op;
    const named =
      (some === undefined && slide === undefined) || some === 'all'
        ? slides.map(({ index }) => index + 1)
        : [some ?? slide].flat().map(Number);
    if (op === 'set' || op === 'style' || op === 'rebuild') named.forEach((n) => needed.add(n));
    if (op === 'replace')
      for (const n of named)
        if (
          slides[n - 1]?.shapes.some(({ text: words }) =>
            words?.toLowerCase().includes(String(find ?? '').toLowerCase()),
          )
        )
          needed.add(n);
    if (op === 'add' || op === 'deck') {
      const at = op === 'deck' || after === undefined ? slides.length : Number(after);
      for (const { index } of lookFrom(read, at - 1)) needed.add(index + 1);
    }
  }
  return [...needed];
}

export function resolveChanges(
  value: unknown,
  read: DeckRead,
  { context, can, only }: { context: MaterialContext; can: DeckAbilities; only?: Only },
): Resolved {
  const { snapshot } = read;
  const { slides } = snapshot;
  const patches = new Map<string, ShapePatch>();
  const fills = new Map<string, BackgroundFill>();
  const whole: DeckChange[] = [];
  const refused: string[] = [];
  let deck: Resolved['deck'];
  let last = 0;
  const id = () => `c${++last}`;

  function slideAt(number: unknown): SlideState {
    const slide = slides[Number(number) - 1];
    if (!Number.isInteger(Number(number)) || !slide)
      throw new Error(`there is no slide ${String(number)}; the deck has ${slides.length}`);
    return slide;
  }
  /** The slides that new ones take the place of, so far. */
  const remade = () =>
    new Set(whole.flatMap((one) => (one.kind === 'rebuild' && !one.keep ? one.slideIds : [])));
  const slidesOf = (numbers: unknown): SlideState[] => {
    if (numbers === undefined || numbers === 'all') return slides;
    const found = (Array.isArray(numbers) ? numbers : [numbers]).map(slideAt);
    if (!found.length) throw new Error('name at least one slide');
    return [...new Set(found)];
  };
  /** Checks a change by the rules for all edits, and adds it to what the object gets already. */
  function edit(patch: ShapePatch) {
    const key = `${patch.slideId}/${patch.shapeId}`;
    const [checked] = validateEdit(
      { summary: '-', changes: [{ ...patches.get(key), ...patch }] },
      snapshot,
    ).changes;
    if (checked) patches.set(key, checked);
    else patches.delete(key);
  }

  /** New slides as the model writes them: a chart's or a table's figures are in the slide. */
  function newSlides(written: unknown, theme: PresentationTheme, source?: Material): NewSlides {
    const specs = list(written, 20, 'as').map((one) => ({ ...object(one, 'a slide in "as"') }));
    if (!specs.length) throw new Error('"as" needs at least one slide');
    const tables: MaterialTable[] = [];
    const table = (headers: string[], rows: MaterialTable['rows'], name: unknown) => {
      const made = { id: `given-${tables.length + 1}`, name: String(name ?? ''), headers, rows };
      tables.push(made);
      return made.id;
    };
    for (const slide of specs) {
      const { chart, table: cells } = slide as { chart?: Op; table?: Op };
      if (chart && !chart.tableId) {
        const names = list(chart.categories, 30, 'chart.categories').map(String);
        const series = list(chart.series, 6, 'chart.series').map((one) => {
          const { name, values } = object(one, 'chart.series');
          if (!Array.isArray(values) || values.length !== names.length)
            throw new Error('each of chart.series needs one value for every category');
          return { name: String(name ?? ''), values: values as number[] };
        });
        const measures = series.map(({ name }) => name);
        slide.chart = {
          type: chart.type,
          // A chart of several says what it measures: the slide's title says the point.
          tableId: table(
            ['', ...measures],
            names.map((name, i) => [name, ...series.map(({ values }) => values[i])]),
            measures.join(/[\u3400-\u9fff]/.test(measures.join('')) ? '、' : ', '),
          ),
          category: 0,
          series: series.map((_, i) => i + 1),
          ...(chart.unit ? { unit: chart.unit } : {}),
        };
      }
      if (cells) {
        slide.tableId = table(
          list(cells.headers, 6, 'table.headers').map(String),
          list(cells.rows, 10, 'table.rows') as MaterialTable['rows'],
          slide.title,
        );
        delete slide.table;
      }
    }
    const given: Material = { id: 'given', name: '', kind: 'text', text: '', tables };
    const own: MaterialContext = {
      ...context,
      materials: [
        ...context.materials,
        ...(source ? [source] : []),
        ...(tables.length ? [given] : []),
      ],
    };
    const parsed = parseDeck(JSON.stringify({ title: '-', slides: specs }), own);
    const made = parsed.slides.map((slide): DeckSlide => ({ ...slide, sources: [] }));
    const size = snapshot.size ?? WIDE;
    made.forEach((slide, i) => {
      const [problem] = layoutSlide(slide, i, made.length, own, theme, size).problems;
      if (problem) throw new Error(`slide “${slide.title}”: ${problem}`);
    });
    return { slides: made, context: own, theme };
  }
  const ops: { [name: string]: ((op: Op) => void) | undefined } = {
    set(op) {
      const slide = slideAt(op.slide);
      const wanted = String(op.object ?? '').replace(/^#/, '');
      const shape = slide.shapes.find((one) => one.id === wanted);
      if (!shape) throw new Error(`slide ${String(op.slide)} has no object ${wanted}`);
      const patch = {
        slideId: slide.id,
        shapeId: shape.id,
        ...(op.text !== undefined && op.text !== null && { text: op.text as string }),
        ...asked(op, LOOKS),
        ...asked(op, PLACES),
      };
      if (Object.keys(patch).length === 2) throw new Error('it says nothing to set');
      edit(patch);
    },
    style(op) {
      const looks = asked(op, LOOKS);
      if (!Object.keys(looks).length) throw new Error('it says nothing to set');
      const role = op.role ?? 'all';
      if (!['title', 'text', 'all'].includes(String(role)))
        throw new Error('role is title, text or all');
      for (const slide of slidesOf(op.slides))
        for (const shape of slide.shapes) {
          const title = shape.role === 'title';
          if (!shape.text?.trim() || shape.role === 'footer') continue;
          if (role !== 'all' && title !== (role === 'title')) continue;
          const own = { ...looks };
          // One without an outline or a fill to change still takes the rest.
          if (shape.fill === undefined) delete own.fillColor;
          if (shape.line === undefined) delete own.lineColor;
          edit({ slideId: slide.id, shapeId: shape.id, ...own });
        }
    },
    replace(op) {
      const find = text(op.find, 300, 'find');
      const next = text(op.with, 600, 'with', true);
      let found = false;
      for (const slide of slidesOf(op.slides))
        for (const shape of slide.shapes) {
          const now = patches.get(`${slide.id}/${shape.id}`)?.text ?? shape.text;
          const changed = now && replaced(now, find, next);
          if (!changed || changed === now) continue;
          found = true;
          edit({ slideId: slide.id, shapeId: shape.id, text: changed });
        }
      if (!found) throw new Error(`“${find}” is on none of these slides`);
    },
    background(op) {
      if (!can.backgrounds) throw new Error('this PowerPoint can’t change backgrounds');
      const fill = parseFill(op.fill);
      if (fill.kind === 'image') throw new Error('a picture can’t be set as a background here');
      for (const slide of slidesOf(op.slides)) fills.set(slide.id, fill);
    },
    rebuild(op) {
      if (!can.insert) throw new Error('this PowerPoint can’t insert slides');
      const old = slidesOf(op.slides ?? op.slide);
      if (op.slides === undefined && op.slide === undefined) throw new Error('name the slides');
      const twice = old.find((slide) => remade().has(slide.id));
      if (twice)
        throw new Error(
          `slide ${twice.index + 1} is made again already: give all that takes its place in one "as"`,
        );
      const { source, left } = redesignOf(
        { ...snapshot, slides: old },
        '',
        DEFAULT_THEME,
        read.details,
      );
      const look = joiningLook(old, DEFAULT_THEME, read.details?.colors, snapshot.size);
      const made = newSlides(op.as, look, source);
      const lost = Object.entries({
        ...left,
        table: made.slides.some(({ tableId, chart }) => tableId || chart)
          ? 0
          : source.tables.length,
      })
        .filter(([, n]) => n)
        .map(([kind, n]) => count(n!, kind));
      const keep = op.keep === true;
      if (!keep && can.remove && lost.length)
        throw new Error(
          `slide ${old.map(({ index }) => index + 1).join(', ')} has ${lost.join(' and ')} that the new one would lose. Change it with set instead, or add "keep": true to leave it there before the new one`,
        );
      whole.push({
        id: id(),
        kind: 'rebuild',
        slideIds: old.map((slide) => slide.id),
        keep: keep || !can.remove,
        made,
      });
    },
    add(op) {
      if (!can.insert) throw new Error('this PowerPoint can’t insert slides');
      const after = op.after === undefined || op.after === null ? slides.length : Number(op.after);
      const anchor = after === 0 ? undefined : slides.length ? slideAt(after) : undefined;
      whole.push({
        id: id(),
        kind: 'add',
        ...(anchor && { afterId: anchor.id }),
        made: newSlides(op.as ?? op.slides, lookAt(read, after - 1)),
      });
    },
    duplicate(op) {
      if (!can.copy) throw new Error('slides can’t be copied here; say so');
      if (op.slides === undefined && op.slide === undefined) throw new Error('name the slides');
      const anchor =
        op.after === undefined || op.after === null
          ? undefined
          : Number(op.after) === 0
            ? null
            : slideAt(op.after);
      for (const slide of slidesOf(op.slides ?? op.slide))
        whole.push({
          id: id(),
          kind: 'copy',
          slideId: slide.id,
          ...(anchor !== null && { afterId: (anchor ?? slide).id }),
        });
    },
    delete(op) {
      if (!can.remove) throw new Error('slides can’t be deleted here; say so');
      if (op.slides === undefined && op.slide === undefined) throw new Error('name the slides');
      const gone = slidesOf(op.slides ?? op.slide);
      whole.push({ id: id(), kind: 'delete', slideIds: gone.map((slide) => slide.id) });
    },
    move(op) {
      if (!can.reorder) throw new Error('slides can’t be moved here; say so');
      const moved = slidesOf(op.slides ?? op.slide);
      const anchor = Number(op.after) === 0 ? undefined : slideAt(op.after);
      if (anchor && moved.includes(anchor)) throw new Error('a slide can’t go after itself');
      whole.push({
        id: id(),
        kind: 'move',
        slideIds: moved.map((slide) => slide.id),
        ...(anchor && { afterId: anchor.id }),
      });
    },
    deck(op) {
      const pages = Number(op.pages);
      if (!Number.isInteger(pages) || pages < 1 || pages > 20)
        throw new Error('pages is a number from 1 to 20');
      deck = { pages, brief: text(op.brief, 6000, 'brief') };
    },
  };

  const wanted = value === undefined || value === null ? [] : value;
  if (!Array.isArray(wanted))
    return { changes: [], refused: ['"changes" must be a list'], beyond: [] };
  wanted.forEach((one, i) => {
    let name = 'change';
    try {
      const op = object(one, 'a change');
      name = String(op.op ?? '?');
      const make = Object.prototype.hasOwnProperty.call(ops, name) ? ops[name] : undefined;
      if (!make) throw new Error('there is no such op');
      make(op);
    } catch (error) {
      refused.push(`${i + 1}. ${name}: ${(error as Error).message}`);
    }
  });

  // A slide goes once: one that is made again, or was named before, has gone by then.
  const gone = remade();
  const once = whole.flatMap((one): DeckChange[] => {
    if (one.kind !== 'delete') return [one];
    const slideIds = one.slideIds.filter((slideId) => !gone.has(slideId));
    slideIds.forEach((slideId) => gone.add(slideId));
    return slideIds.length ? [{ ...one, slideIds }] : [];
  });
  // What is done to a slide that goes, or is made again, is no longer needed.
  const all: DeckChange[] = [
    ...[...patches.values()]
      .filter(({ slideId }) => !gone.has(slideId))
      .sort(
        (a, b) =>
          slides.findIndex((s) => s.id === a.slideId) - slides.findIndex((s) => s.id === b.slideId),
      )
      .map((patch): DeckChange => ({ id: id(), kind: 'edit', patch })),
    ...[...fills]
      .filter(([slideId]) => !gone.has(slideId))
      .map(([slideId, fill]): DeckChange => ({ id: id(), kind: 'background', slideId, fill })),
    ...once,
  ];
  const within = (one: DeckChange) =>
    !only ||
    (one.kind === 'edit' &&
      one.patch.slideId === only.slideId &&
      only.shapeIds.includes(one.patch.shapeId));
  return {
    changes: all.filter(within),
    refused,
    beyond: all.filter((one) => !within(one)),
    ...(deck && { deck }),
  };
}
