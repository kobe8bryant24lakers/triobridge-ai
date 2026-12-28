import { t } from '../../i18n';
import { list, object, text } from '../../presentation/validation';
import { LAYOUT_FIELDS, parseDeck } from '../../presentation/content';
import { contrast, DEFAULT_THEME, readableOn } from '../../presentation/design-themes';
import { shapeOf } from '../../presentation/apply-check';
import { validateEdit } from '../../presentation/editing';
import { parseFill } from '../../presentation/page-edits';
import { contentsOf, kindOf } from '../../presentation/redesign';
import { WIDE } from '../../presentation/render';
import { joiningLook } from '../../presentation/slide-look';
import { layoutSlide } from '../../presentation/slide-scene';
import type {
  BackgroundFill,
  DeckSlide,
  Material,
  MaterialContext,
  MaterialTable,
  NewText,
  PresentationTheme,
  ShapePatch,
  ShapeState,
  SlideState,
} from '../../presentation/types';
import { asksForPicture, speaksOfNumbers } from '../../core/intent';
import { arrange, type Arrangement } from './arrange';
import { fitText } from './fit';
import { edgeIn, marginOf, placeText, type Spot } from './place';
import type { DeckRead } from './map';
import {
  filledIn,
  isNumberName,
  isNumbering,
  isPlaced,
  newName,
  numberFor,
  numberOf,
  onMost,
  pageNumbers,
  repeatedKeys,
} from './repeated';
import { lostFigures, overlap, slideText, solid } from './review';
import { fieldsOf, saysNothing, settleSlide } from './settle';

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
  /**
   * An exact copy of a slide as it was read, after one, or at the front. `patches` change the copy
   * and name its objects as they are called on the slide.
   */
  | { kind: 'copy'; slideId: string; afterId?: string; patches?: ShapePatch[] }
  /** A text box on slides. `text` is how it was given, with {page} for the number of each. */
  | { kind: 'text'; text: string; boxes: { slideId: string; box: NewText }[] }
  /** Objects taken off a slide: pictures, charts and what goes with them. */
  | { kind: 'erase'; slideId: string; shapeIds: string[] }
  | { kind: 'delete'; slideIds: string[] }
  | { kind: 'move'; slideIds: string[]; afterId?: string }
  /** What so many requests before this one changed is taken back. */
  | { kind: 'undo'; requests: number }
);
/** All that new slides say, in their notes, charts and tables too. */
export function wordsOf(made: NewSlides): string {
  const { slides } = made;
  const texts = slides.flatMap((slide) => [
    slide.title,
    slide.subtitle,
    ...(slide.bullets ?? []),
    ...(slide.columns ?? []).flatMap(({ heading, bullets }) => [heading, ...bullets]),
    ...(slide.metrics ?? []).flatMap(({ label, value, detail }) => [label, value, detail]),
    ...(slide.steps ?? []).flatMap(({ title, detail }) => [title, detail]),
    slide.notes,
  ]);
  const names = tablesOf(made).flatMap(({ headers, rows }) => [
    ...headers,
    ...rows.map(([one]) => one),
  ]);
  return [...texts, ...names, dataOf(made)].filter(Boolean).join('\n');
}
/** The charts' and tables' data that came with new slides. */
const tablesOf = ({ context }: NewSlides) =>
  context.materials.filter(({ id }) => id === 'given').flatMap(({ tables }) => tables);
/** What a new slide states, besides its title, its headings and its data. */
export const statementsOf = ({ subtitle, bullets, columns, metrics, steps }: DeckSlide): string[] =>
  [
    subtitle,
    ...(bullets ?? []),
    ...(columns ?? []).flatMap((column) => column.bullets),
    ...(metrics ?? []).map(({ detail }) => detail),
    ...(steps ?? []).map(({ detail }) => detail),
  ].filter((one): one is string => Boolean(one));
/** The values in their charts and tables: “Session 4” names a row, and isn't one of them. */
export const dataOf = (made: NewSlides): string =>
  tablesOf(made)
    .flatMap(({ rows }) => rows.flatMap((row) => row.slice(1)))
    .filter((one) => one !== null)
    .join('\n');
/** As much as the notes of a slide hold. */
const MOST_NOTES = 2500;

/** What this PowerPoint can do. */
export interface DeckAbilities {
  insert: boolean;
  remove: boolean;
  reorder: boolean;
  backgrounds: boolean;
  copy: boolean;
  /** A text can be put on a slide, and objects can be taken off one. */
  write?: boolean;
  erase?: boolean;
  /** Something that was changed in this conversation can be taken back. */
  undo?: boolean;
}
/** The objects a request is about, when some are selected: nothing else changes. */
export interface Only {
  slideId: string;
  shapeIds: string[];
}
export interface Resolved {
  changes: DeckChange[];
  /** Texts that got the largest size that fits, not the one that was asked for. */
  held: number;
  /** Slides made again whose old words are kept in the notes, since the new ones lack some. */
  saved: number;
  /** What can't be made: its place in the list, its op and why. */
  refused: string[];
  /** Changes to more than the objects a request is about, which are not in the list. */
  beyond: DeckChange[];
  /** A deck of its own, for the deck builder. */
  deck?: { pages: number; brief: string };
}
type Op = Record<string, unknown>;
/** What a request gives word for word. */
const quotesIn = (text: string) =>
  [...text.matchAll(/“([^”]+)”|"([^"]+)"|「([^」]+)」|‘([^’]+)’/g)].map((found) =>
    spaced(found.slice(1).find(Boolean)!).toLowerCase(),
  );
/** Words that say that a picture belongs there. */
const PICTURE = /\b(?:logo|picture|photo|image|icon)s?\b|标志|徽标|图片|照片|图标/i;
const FEW_WORDS =
  'a few words of a text can’t get looks of their own here, and markup would be seen on the slide. Give the whole text the look, make the slide again with the figure on a card, or say that it can’t be done';
const CHARTS = /column|bar|line|pie|dou?gh?nut|ring|area/i;
/** What objects get, by slide and object. */
type Patches = Map<string, ShapePatch>;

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
/** PowerPoint's standard colors, for a model that gives a name. */
const COLORS: Record<string, string> = {
  white: '#FFFFFF',
  black: '#000000',
  gray: '#7F7F7F',
  grey: '#7F7F7F',
  red: '#FF0000',
  darkred: '#C00000',
  orange: '#FFC000',
  yellow: '#FFFF00',
  lightgreen: '#92D050',
  green: '#00B050',
  lightblue: '#00B0F0',
  blue: '#0070C0',
  darkblue: '#002060',
  navy: '#002060',
  purple: '#7030A0',
  transparent: 'none',
};
/** A color however it is given: as #RRGGBB, #RGB, a name, or in the form of a background. */
function colorOf(value: unknown): unknown {
  const { color, kind } = fieldsOf(value);
  const given = color ?? kind ?? value;
  if (typeof given !== 'string') return given;
  const short = /^#([0-9a-f])([0-9a-f])([0-9a-f])$/i.exec(given.trim());
  if (short)
    return `#${short
      .slice(1)
      .map((one) => one + one)
      .join('')}`;
  return COLORS[given.toLowerCase().replace(/[\s_-]/g, '')] ?? given.trim();
}

function asked(op: Op, names: Record<string, keyof ShapePatch>): Partial<ShapePatch> {
  return Object.fromEntries(
    Object.entries(names)
      .filter(([name]) => op[name] !== undefined && op[name] !== null)
      .map(([name, key]) => {
        const value = ['color', 'fill', 'line'].includes(name) ? colorOf(op[name]) : op[name];
        const word = typeof value === 'string' ? value.toLowerCase() : '';
        return [key, name === 'align' ? (ALIGN[word as keyof typeof ALIGN] ?? value) : value];
      }),
  );
}

const MARKUP =
  /<\/?(?:b|i|u|s|strong|em|font|span|mark|big|small|sub|sup|del|ins|p|div|ul|ol|li|color)(?:\s[^<>]*)?>/gi;
/** Texts, wherever they are in an answer, without the markup that would be seen on a slide. */
function withoutMarkup(value: unknown): unknown {
  if (typeof value === 'string')
    return value
      .replace(/<br\s*\/?>/gi, '\n')
      .replace(MARKUP, '')
      .replace(/\*\*(?=\S)([^*\n]+?)\*\*/g, '$1');
  if (Array.isArray(value)) return value.map(withoutMarkup);
  if (!value || typeof value !== 'object') return value;
  return Object.fromEntries(
    Object.entries(value).map(([key, one]) => [key, withoutMarkup(one)] as const),
  );
}
/** Whether a figure is a whole one there: 5 isn't in 15, 1.5, 1,500 or Q5, but a year is in FY2025. */
function isWhole(text: string, at: number, { length }: string): boolean {
  const [before, figure, after] = [
    text.slice(0, at),
    text.slice(at, at + length),
    text.slice(at + length),
  ];
  if (/^\d/.test(figure) && /\d[.,]?$/.test(before)) return false;
  if (/\d$/.test(figure) && /^[.,]?\d/.test(after)) return false;
  return !(/^\d{1,2}$/.test(figure) && /[a-z]$/i.test(before));
}
/** The slides of an operation. Some models name the layout there, with the rest beside it. */
function slidesIn({
  op: _op,
  slide: _slide,
  slides: _slides,
  after: _after,
  keep: _keep,
  ...own
}: Op) {
  const { as, ...spec } = own;
  return typeof as === 'string' && Object.keys(spec).length ? [{ layout: as, ...spec }] : as;
}
/** Texts that differ in their spaces only: models write a plain one for any. */
const spaced = (text: string) => text.replace(/\s+/g, ' ');
/** `find` replaced throughout. Where its first letter is written the other way, so is that of `next`. */
function replaced(value: string, find: string, next: string): string {
  const words = find.split(/\s+/).map((one) => one.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'));
  return value.replace(new RegExp(words.join('\\s+'), 'gi'), (match, at: number) => {
    if (!isWhole(value, at, match)) return match;
    const [found, wanted] = [spaced(match), spaced(find)];
    if (found === wanted) return next;
    if (found.slice(1) !== wanted.slice(1)) return match;
    if (!next) return next;
    const [first] = next;
    const as = found[0] === found[0].toUpperCase() ? first.toUpperCase() : first.toLowerCase();
    return as + next.slice(1);
  });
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

/** A row of a table, given as a list or by the names of its columns. */
function rowOf(row: unknown, headers: string[]): MaterialTable['rows'][number] {
  const cells = Array.isArray(row) ? row : headers.map((name) => fieldsOf(row)[name]);
  if (cells.length > headers.length || cells.every((cell) => cell === undefined || cell === null))
    throw new Error(
      'each of table.rows is a list with one cell for every header, such as ["Q1", 10, 7]',
    );
  return headers.map((_, i) => {
    const cell = cells[i] as unknown;
    return typeof cell === 'number' || typeof cell === 'boolean'
      ? cell
      : cell === undefined || cell === null
        ? null
        : String(cell);
  });
}
/** What a slide can't do without and has not, by the names that the model knows. */
function missingFrom(spec: Record<string, unknown>): string | undefined {
  if (!spec.title) return 'it has no "title"';
  if (!saysNothing(spec)) return undefined;
  const layout = spec.layout as DeckSlide['layout'];
  const [needed] = LAYOUT_FIELDS[layout];
  return `its layout ${layout} needs "${needed === 'tableId' ? 'table' : needed}", and that is missing`;
}
const count = (n: number, noun: string) => `${n} ${noun}${n === 1 ? '' : 's'}`;

/** The slides, by number, whose looks the model's changes depend on: they have to be in full. */
export function slidesNeeded(value: unknown, read: DeckRead): number[] {
  const { slides } = read.snapshot;
  const needed = new Set<number>();
  for (const one of Array.isArray(value) ? value : []) {
    const { op, slide, slides: some, after, find, set, title } = (one ?? {}) as Op;
    const named =
      (some === undefined && slide === undefined) || some === 'all'
        ? slides.map(({ index }) => index + 1)
        : [some ?? slide].flat().map(Number);
    const changed = op === 'duplicate' && (set !== undefined || title !== undefined);
    if (op === 'set' || op === 'style' || op === 'rebuild' || changed)
      named.forEach((n) => needed.add(n));
    if (op === 'replace') {
      const wanted = spaced(String(find ?? '')).toLowerCase();
      for (const n of named)
        if (
          slides[n - 1]?.shapes.some(({ text = '' }) => spaced(text).toLowerCase().includes(wanted))
        )
          needed.add(n);
    }
    if (op === 'add' || op === 'deck') {
      // “end”, or no place at all, is after the last one.
      const at =
        op === 'deck' || !Number.isFinite(Number(after ?? NaN)) ? slides.length : Number(after);
      for (const { index } of lookFrom(read, at - 1)) needed.add(index + 1);
    }
  }
  return [...needed];
}

export function resolveChanges(
  value: unknown,
  read: DeckRead,
  {
    context,
    can,
    only,
    titles = false,
    looks: onlyLooks = false,
    named,
    swap,
    beside,
    clears = false,
    turns = false,
    said,
    alike = false,
  }: {
    context: MaterialContext;
    can: DeckAbilities;
    only?: Only;
    /** The request speaks of titles: one that is replaced as a whole is meant alone. */
    titles?: boolean;
    /** It is about looks only: words stay as they are. */
    looks?: boolean;
    /** The slides it names, by number. */
    named?: number[];
    /** Two of them that are to change places. */
    swap?: number[];
    /** A slide that is to go right before or after another one, by number. */
    beside?: { slide: number; to: number; before: boolean };
    /** It wants something on a slide to go, and not the slide. */
    clears?: boolean;
    /** It says whether objects are to stand beside or below each other. */
    turns?: boolean;
    /** Its words. */
    said?: string;
    /** It is about page numbers, and names none: what is asked for some is meant for all. */
    alike?: boolean;
  },
): Resolved {
  const { snapshot } = read;
  const { slides } = snapshot;
  const patches: Patches = new Map();
  const fills = new Map<string, BackgroundFill>();
  const whole: DeckChange[] = [];
  const erased = new Map<string, DeckChange & { kind: 'erase' }>();
  const repeated = repeatedKeys(snapshot);
  const numbers = pageNumbers(snapshot);
  const numberIds = new Set([...numbers.values()].map((shape) => shape.id));
  /** Those that get another form or place in this answer: with new ones there, the old ones go. */
  const renewed = new Set<ShapeState>();
  /** Where new texts are to go, by their change. */
  const spots = new Map<string, Spot>();
  /** What can't be made, by its place in the list. */
  const refused: string[] = [];
  /** Moves, by their place in the list. */
  const moves: { change: DeckChange & { kind: 'move' }; i: number }[] = [];
  /** The one that is looked at, and as it was given. */
  let place = 0;
  let given: Op = {};
  /** Copies, and what is set on each. */
  const copies: { change: DeckChange & { kind: 'copy' }; from: SlideState; on: Patches }[] = [];
  let deck: Resolved['deck'];
  let [held, saved] = [0, 0];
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
  /** The number that a place names: “end” is after the last slide that isn't on its way there. */
  const placeOf = (after: unknown, moved: SlideState[] = []): unknown => {
    if (typeof after !== 'string' || !/^(?:the\s+)?end$|^last$/i.test(after.trim())) return after;
    const stay = slides.filter((slide) => !moved.includes(slide));
    return stay.length ? stay[stay.length - 1].index + 1 : 0;
  };
  const slidesOf = (numbers: unknown): SlideState[] => {
    if (numbers === undefined || numbers === 'all') return slides;
    const found = (Array.isArray(numbers) ? numbers : [numbers]).map(slideAt);
    if (!found.length) throw new Error('name at least one slide');
    return [...new Set(found)];
  };
  /**
   * An object of a slide, by its id. The number of the slide is found by that name as well; and
   * where the id is that of another slide's number, this one's own is meant.
   */
  function objectOn(slide: SlideState, given: unknown): ShapeState | undefined {
    if (isNumberName(given)) return numberOf(slide, numbers);
    const wanted = String(given ?? '').replace(/^#/, '');
    return (
      slide.shapes.find((one) => one.id === wanted) ??
      (numberIds.has(wanted) ? numbers.get(slide.id) : undefined)
    );
  }
  /** The slides of an operation on objects when it is for several: all of them for the numbers. */
  function several(op: Op): SlideState[] | undefined {
    const given = op.slides ?? op.slide;
    if (given === undefined)
      return [op.objects ?? op.object].flat().some(isNumberName) ? slides : undefined;
    return given === 'all' || (Array.isArray(given) && given.length > 1)
      ? slidesOf(given)
      : undefined;
  }
  /**
   * An object on each of several slides. An id counts for one slide only: where it is that of the
   * number on most of those that have it, their numbers are meant.
   */
  function onEach(some: SlideState[], given: unknown): [SlideState, ShapeState][] {
    const by = (find: (slide: SlideState) => ShapeState | undefined) =>
      some.flatMap((slide): [SlideState, ShapeState][] => {
        const shape = find(slide);
        return shape ? [[slide, shape]] : [];
      });
    const found = by((slide) => objectOn(slide, given));
    const own = found.filter(([slide, shape]) => shape === numberOf(slide, numbers));
    return own.length > found.length / 2 ? by((slide) => numberOf(slide, numbers)) : found;
  }
  /**
   * The objects that an operation names, with their slides. For several slides the ids may be a
   * list beside that of the slides, one for each.
   */
  function targets(
    some: SlideState[],
    op: Op,
  ): { found: [SlideState, ShapeState][]; paired: boolean } {
    const given = [op.objects ?? op.object ?? []].flat() as unknown[];
    const pairs = some.flatMap((slide, i): [SlideState, ShapeState][] => {
      const shape = given.length === some.length ? objectOn(slide, given[i]) : undefined;
      return shape ? [[slide, shape]] : [];
    });
    const everywhere = given.every((one) => some.every((slide) => objectOn(slide, one)));
    return some.length > 1 && pairs.length === some.length && !everywhere
      ? { found: pairs, paired: true }
      : { found: given.flatMap((one) => onEach(some, one)), paired: false };
  }
  /** Checks a change by the rules for all edits, and adds it to what the object gets already. */
  function edit(patch: ShapePatch, on = patches) {
    const key = `${patch.slideId}/${patch.shapeId}`;
    const [checked] = validateEdit(
      { summary: '-', changes: [{ ...on.get(key), ...patch }] },
      snapshot,
    ).changes;
    if (checked) on.set(key, checked);
    else on.delete(key);
  }
  /** What an operation sets on one object of a slide. */
  function patchFor(slide: SlideState, op: Op): ShapePatch {
    const wanted = String(op.object ?? '').replace(/^#/, '');
    const shape = objectOn(slide, op.object);
    if (!shape && isNumberName(op.object))
      throw new Error(`there is no page number on slide ${slide.index + 1}`);
    if (!shape) {
      const there = slide.shapes.slice(0, 12).map(({ id: own, text: words, type }) => {
        const said = words?.replace(/\s+/g, ' ').trim();
        return `#${own} ${said ? `“${said.length > 40 ? `${said.slice(0, 40)}…` : said}”` : `(${type})`}`;
      });
      throw new Error(
        `slide ${slide.index + 1} has no object ${wanted}, only ${there.join(', ')}. A text with several paragraphs is one object. Nothing can be put on a slide with set: ${can.write ? 'use text for more words, or ' : ''}make the slide again with all that is on it, or say that this can’t be done here and change nothing`,
      );
    }
    // A color given as the text is that of the text.
    const ink = typeof op.text === 'string' && /^#(?:[0-9a-f]{3}){1,2}$/i.test(op.text.trim());
    // Marks around a few of the words that are there: that is no new text.
    const marked =
      typeof op.text === 'string' &&
      op.text !== given.text &&
      typeof given.text === 'string' &&
      spaced(op.text) === spaced(shape.text ?? '');
    const own =
      typeof op.text === 'string' && shape === numbers.get(slide.id)
        ? filledIn(op.text, slide.index + 1, slides.length)
        : op.text;
    const others = { ...asked(op, LOOKS), ...asked(op, PLACES) };
    // Nothing for the text beside something else says that it stays.
    const none = op.text === null || (op.text === '' && Object.keys(others).length > 0);
    const words = ink || onlyLooks || marked || none ? undefined : own;
    const patch = {
      slideId: slide.id,
      shapeId: shape.id,
      ...(words !== undefined && { text: words as string }),
      ...(ink && { fontColor: colorOf(op.text) as string }),
      ...others,
    };
    if (Object.keys(patch).length > 2) return patch;
    if (marked) throw new Error(FEW_WORDS);
    throw new Error(
      op.chart || op.table || op.layout || op.type || op.chartType
        ? `a chart, a table or a layout isn’t set on an object: make slide ${slide.index + 1} again with rebuild, with all that is on it`
        : 'it says nothing to set',
    );
  }
  /** The copy that has a number only once it is there: the first one at the end of nine is 10. */
  function copyAt(number: unknown) {
    if (!(Number(number) > slides.length)) return undefined;
    const after = (id?: string) => copies.filter(({ change }) => change.afterId === id);
    const order = [after(), ...slides.map((slide) => [slide, ...after(slide.id)])].flat();
    const found = order[Number(number) - 1];
    return copies.find((copy) => copy === found);
  }
  /**
   * A slide that was made here with its chart in another form, or with another chart, and all else
   * that is on it. Nothing when it isn't about a chart, or somebody has changed the words since.
   */
  function withChart(slide: SlideState, op: Op): Op | undefined {
    const asked = fieldsOf(op.chart);
    const made = read.known?.get(slide.id);
    if (!made?.chart || !made.slide) return undefined;
    const type = op.type ?? op.chartType ?? asked.type ?? (op.chart ? made.chart.type : '');
    const named = String(op.object ?? '').replace(/^#/, '');
    const shape = slide.shapes.find((one) => one.id === named);
    if (!CHARTS.test(String(type)) || (shape && kindOf(shape) !== 'chart')) return undefined;
    const there = slideText(slide);
    const { layout, metrics, bullets, notes } = made.slide;
    const said = [
      ...(metrics ?? []).flatMap(({ label, value, detail }) => [label, value, detail]),
      ...(bullets ?? []),
    ];
    if (!said.every((text) => there.includes(text))) return undefined;
    const [[, ...names], ...rows] = made.chart.rows;
    const chart = {
      unit: made.chart.unit,
      categories: rows.map(([name]) => name),
      series: names.map((name, i) => ({ name, values: rows.map((row) => row[i + 1]) })),
      ...asked,
      type,
    };
    return { title: slide.title, layout, metrics, bullets, notes, chart };
  }
  /**
   * Changes of the slide that is where a copy will be are meant for the copy, when nothing else
   * changes and the request doesn't name that slide: a model counts as if the copy were there.
   */
  function meantForCopy() {
    const [copy, ...others] = copies;
    if (!copy || others.length || copy.on.size || !patches.size || fills.size) return;
    const { afterId } = copy.change;
    const at = slides[afterId ? slides.findIndex((slide) => slide.id === afterId) + 1 : 0];
    const all = [...patches.values()];
    if (!at || named?.includes(at.index + 1) || all.some(({ slideId }) => slideId !== at.id))
      return;
    const own = all.map((patch) => {
      const { role } = at.shapes.find((shape) => shape.id === patch.shapeId)!;
      const same = copy.from.shapes.find((shape) =>
        role === 'title' ? shape.role === role : shape.id === patch.shapeId && shape.role === role,
      );
      return same && { ...patch, slideId: copy.from.id, shapeId: same.id };
    });
    if (own.includes(undefined)) return;
    patches.clear();
    for (const patch of own) edit(patch!, copy.on);
  }
  /** Two slides change places: the later one goes to where the earlier one is, and the other way. */
  function exchange(pair: string[]): DeckChange[] {
    const order = slides.map((slide) => slide.id);
    const [first, last] = pair.map((own) => order.indexOf(own)).sort((x, y) => x - y);
    const move = (from: number, afterId?: string): DeckChange => ({
      id: id(),
      kind: 'move',
      slideIds: [order[from]],
      ...(afterId && { afterId }),
    });
    return last > first + 1
      ? [move(last, order[first - 1]), move(first, order[last - 1])]
      : [move(first, order[last])];
  }
  /**
   * The two slides that a request wants to change places do, however the model goes about it: with
   * moves, or with copies and deletions.
   */
  function swapPlaces(pair: string[]) {
    const titles = slides.filter((slide) => pair.includes(slide.id)).map(({ title }) => title);
    const about = (one: DeckChange) =>
      one.kind === 'copy'
        ? pair.includes(one.slideId)
        : one.kind === 'add'
          ? one.made.slides.every(({ title }) => titles.includes(title))
          : (one.kind === 'move' || one.kind === 'delete') &&
            one.slideIds.every((own) => pair.includes(own));
    const at = whole.findIndex(about);
    if (at < 0) return;
    const rest = whole.filter((one) => !about(one));
    copies.splice(0, copies.length, ...copies.filter(({ change }) => !about(change)));
    whole.splice(0, whole.length, ...rest.slice(0, at), ...exchange(pair), ...rest.slice(at));
  }
  /**
   * Two slides that each go after the other change places, too: one after the other, those moves
   * would bring them back. And a move to where a slide is is none.
   */
  function settleMoves() {
    const order = slides.map((slide) => slide.id);
    if (swap) return swapPlaces(swap.map((number) => order[number - 1]));
    if (!moves.length || whole.length > moves.length) return;
    const [{ change: a, i }, two] = moves;
    const b = two?.change;
    if (moves.length === 2 && a.slideIds.length === 1 && b.slideIds.length === 1) {
      const pair = [a.slideIds[0], b.slideIds[0]];
      if (a.afterId === pair[1] && b.afterId === pair[0])
        whole.splice(0, whole.length, ...exchange(pair));
      return;
    }
    const { slideIds, afterId } = a;
    const rest = order.filter((slideId) => !slideIds.includes(slideId));
    rest.splice(afterId ? rest.indexOf(afterId) + 1 : 0, 0, ...slideIds);
    if (moves.length > 1 || rest.join() !== order.join()) return;
    whole.length = 0;
    const at = order.indexOf(slideIds[0]);
    refused[i] = `${i + 1}. move: ${
      at && slideIds.length === 1
        ? `slide ${at + 1} is behind slide ${at} already. "after":${at - 1} puts it before that`
        : 'the slides are in that order already'
    }`;
  }
  /** Page numbers look the same, and go together, though an answer may name only some of them. */
  function forAllNumbers() {
    const all = [...numbers].map(([slideId, shape]) => ({
      slideId,
      shapeId: shape.id,
      page: slides.findIndex((slide) => slide.id === slideId) + 1,
      patch: patches.get(`${slideId}/${shape.id}`),
    }));
    const from = all.find(({ patch }) => patch);
    if (!from) return;
    const { slideId: _slide, shapeId: _shape, text: words, ...looks } = from.patch!;
    for (const { slideId, shapeId, page, patch } of all) {
      if (patch) continue;
      const own = words && numberFor(words, from.page, page, slides.length);
      edit({ slideId, shapeId, ...looks, ...(own !== undefined && { text: own }) });
    }
  }
  /** Makes texts fit that would run out of their boxes. */
  function fit(on: Patches) {
    for (const [key, patch] of on) {
      const slide = slides.find(({ id: slideId }) => slideId === patch.slideId)!;
      const shape = slide.shapes.find((one) => one.id === patch.shapeId)!;
      if (isPlaced(shape) && !shape.text?.trim() && !patch.text) {
        // It was taken away before, and can't be seen.
        on.delete(key);
        continue;
      }
      if (
        shape === numbers.get(slide.id) &&
        patch.left !== undefined &&
        patch.alignment === undefined
      ) {
        // At the other side of the slide it is flush with that one.
        const { width: across } = snapshot.size ?? WIDE;
        const middle = (patch.left + (patch.width ?? shape.width) / 2) / across;
        const side = middle < 0.35 ? 'Left' : middle > 0.65 ? 'Right' : 'Center';
        if (side !== shape.alignment) patch.alignment = side;
      }
      const fitted = fitText(patch, slide, snapshot.size);
      if (fitted.held) held++;
      if (Object.keys(fitted.patch).length > 2) on.set(key, fitted.patch);
      else on.delete(key);
    }
  }

  /** A text that can't be read on the fill it gets is black or white instead. */
  function readable(on: Patches) {
    for (const [key, patch] of on) {
      const shape = shapeOf(snapshot, patch);
      const ink = patch.fontColor ?? shape?.font?.color;
      const { fillColor: fill } = patch;
      if (!fill || !ink || ![fill, ink].every((one) => /^#[0-9a-f]{6}$/i.test(one))) continue;
      if (!(patch.text ?? shape?.text)?.trim() || contrast(fill, ink) >= 2.5) continue;
      on.set(key, { ...patch, fontColor: readableOn(fill, ink) });
    }
  }

  /** New slides as the model writes them: a chart's or a table's figures are in the slide. */
  function newSlides(written: unknown, theme: PresentationTheme, source?: Material): NewSlides {
    if (typeof written === 'string')
      throw new Error('"as" is a list of slides, such as [{"title":"…","layout":"statement"}]');
    const parts = list(Array.isArray(written) ? written : [written], 20, 'as').map((one) => ({
      ...object(one, 'a slide in "as"'),
    }));
    const meant: Op[] = [];
    for (const one of parts) {
      const before = meant[meant.length - 1];
      const { notes, ...own } = one;
      // A chart or notes that stand alone, without a title, belong to the slide before.
      const loose =
        before &&
        own.title === undefined &&
        own.layout === undefined &&
        Object.keys(own).every((key) => before[key] === undefined);
      if (!loose) meant.push(one);
      else
        Object.assign(before, own, {
          ...(notes !== undefined && { notes: [before.notes, notes].filter(Boolean).join('\n') }),
        });
    }
    const drafts = meant.map(settleSlide);
    const specs = drafts.map(({ slide }) => slide);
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
        const headers = list(cells.headers, 6, 'table.headers').map(String);
        const rows = list(cells.rows, 10, 'table.rows').map((row) => rowOf(row, headers));
        slide.tableId = table(headers, rows, slide.title);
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
    const size = snapshot.size ?? WIDE;
    const made = specs.map((spec, i): DeckSlide => {
      // One by one, and by its title: “slide 1” would be taken for the first one of the deck.
      const wrong = (problem: string) =>
        new Error(
          `slide “${String(spec.title ?? '')}” in "as": ${problem.replace(/第 \d+ 页|Slide \d+/g, t('这一页', 'it'))}`,
        );
      const lacks = missingFrom(spec);
      if (lacks && (source || !spec.title)) throw wrong(lacks);
      // Nothing is known of what it is to say. That is on it, for the person to fill in.
      if (lacks) {
        const chinese = /[\u3400-\u9fff]/.test(String(spec.title));
        delete spec.columns;
        Object.assign(spec, { layout: 'bullets', bullets: [chinese ? '待补充' : 'To be added'] });
      }
      let slide: DeckSlide;
      try {
        [slide] = parseDeck(JSON.stringify({ title: '-', slides: [spec] }), own).slides;
      } catch (error) {
        throw wrong((error as Error).message);
      }
      const notes = [slide.notes, ...drafts[i].left].filter(Boolean).join('\n');
      const whole = { ...slide, notes: notes.slice(0, MOST_NOTES), sources: [] };
      const [problem] = layoutSlide(whole, i, specs.length, own, theme, size).problems;
      if (problem) throw wrong(problem);
      return whole;
    });
    return { slides: made, context: own, theme };
  }
  /** Takes objects off a slide: texts by emptying them, and others from a copy of it. */
  function takeOff(slide: SlideState, some: ShapeState[]) {
    // One that was put there and has no words any more can't be seen: it is gone already.
    const named = some.filter(
      (shape) => (!isPlaced(shape) || shape.text?.trim()) && !renewed.has(shape),
    );
    if (!named.length) return;
    const says = (shape: ShapeState) =>
      shape.role !== 'footer' && !repeated.has(`${slide.id}/${shape.id}`);
    const left = slide.shapes.filter(
      (shape) => solid(shape) && says(shape) && !named.includes(shape),
    );
    if (!left.length && !clears && named.some(says)) {
      // Nobody wants an empty slide, unless what is on it is all that should go.
      if (!can.remove)
        throw new Error(
          `that would leave slide ${slide.index + 1} empty, and slides can’t be deleted here`,
        );
      whole.push({ id: id(), kind: 'delete', slideIds: [slide.id] });
      return;
    }
    const others = named.filter((shape) => !shape.text?.trim());
    if (others.length && can.erase) {
      const change = erased.get(slide.id) ?? {
        id: id(),
        kind: 'erase' as const,
        slideId: slide.id,
        shapeIds: [],
      };
      if (!erased.has(slide.id)) whole.push(change);
      erased.set(slide.id, change);
      change.shapeIds = [...new Set([...change.shapeIds, ...named.map((shape) => shape.id)])];
      return;
    }
    for (const shape of named) {
      if (!shape.text?.trim()) continue;
      const box = (value?: string | null) => value !== undefined && value !== 'none';
      edit({
        slideId: slide.id,
        shapeId: shape.id,
        text: '',
        ...(box(shape.fill) && { fillColor: 'none' }),
        ...(box(shape.line) && { lineColor: 'none' }),
      });
    }
    if (others.length)
      throw new Error(
        `only texts can be taken away here, and ${others.map((shape) => `#${shape.id}`).join(', ')} is none. Say that the person can click it and press Delete`,
      );
  }
  const ops: { [name: string]: ((op: Op) => void) | undefined } = {
    set(op) {
      const some = several(op);
      if (some) {
        const { slide: _slide, slides: _slides, objects: _objects, ...rest } = op;
        const { found } = targets(some, op);
        if (!found.length) throw new Error('none of these slides has such an object');
        if (typeof op.text === 'string' && found.length > 1 && !/\{page\}/.test(op.text))
          throw new Error('that would put one text on several slides. Set each by itself');
        for (const [slide, shape] of found) edit(patchFor(slide, { ...rest, object: shape.id }));
        return;
      }
      const number = op.slide ?? [op.slides].flat()[0];
      const copy = copyAt(number);
      if (copy) return edit(patchFor(copy.from, op), copy.on);
      const slide = slideAt(number);
      const again = withChart(slide, op);
      if (again) ops.rebuild!({ slides: [slide.index + 1], as: [again] });
      else edit(patchFor(slide, op));
    },
    style(op) {
      const looks = asked(op, LOOKS);
      if (!Object.keys(looks).length) throw new Error('it says nothing to set');
      const role = op.role ?? 'all';
      // With objects in it, it isn't about all texts.
      const objects = [op.objects ?? op.object ?? (isNumberName(role) ? role : [])].flat();
      if (objects.length) {
        const named = op.slides ?? op.slide;
        if (named === undefined && !objects.every(isNumberName)) throw new Error('name the slides');
        const { found } = targets(slidesOf(named), { objects });
        if (!found.length) throw new Error('none of these slides has such an object');
        for (const [slide, shape] of found)
          edit(patchFor(slide, { ...op, text: undefined, object: shape.id }));
        return;
      }
      if (!['title', 'text', 'all'].includes(String(role)))
        throw new Error('role is title, text, number or all');
      let found = false;
      const styled = slidesOf(op.slides);
      for (const slide of styled)
        for (const shape of slide.shapes) {
          // With objects selected, a look for their slide is meant for them.
          if (only?.slideId === slide.id && !only.shapeIds.includes(shape.id)) continue;
          const title = shape.role === 'title';
          if (!shape.text?.trim() || shape.role === 'footer') continue;
          // Nor are the numbers of slides, and what else is on each of them, what they say.
          if (repeated.has(`${slide.id}/${shape.id}`)) continue;
          if (role !== 'all' && title !== (role === 'title')) continue;
          found = true;
          const own = { ...looks };
          // One without an outline or a fill to change still takes the rest.
          if (shape.fill === undefined) delete own.fillColor;
          if (shape.line === undefined) delete own.lineColor;
          edit({ slideId: slide.id, shapeId: shape.id, ...own });
        }
      if (!found)
        throw new Error(
          `${styled.length === slides.length && slides.length > 1 ? 'the deck' : `slide ${styled.map(({ index }) => index + 1).join(', ')}`} has no ${role === 'title' ? 'title' : `text${role === 'text' ? ' besides its title' : ''}`} to change; the words in charts, tables and pictures can’t be styled`,
        );
    },
    text(op) {
      if (!can.write) throw new Error('a text can’t be put on a slide here; say so');
      const words = text(op.text, 2000, 'text');
      const template = words.includes('{page}');
      if (
        PICTURE.test(words) &&
        asksForPicture(said ?? '') &&
        !quotesIn(said!).some((one) => one.includes(spaced(words).trim().toLowerCase())) &&
        !context.materials.some(({ image }) => image)
      )
        throw new Error(
          'words in place of a picture are of no use. Leave them out, and say that Insert > Pictures in PowerPoint does it',
        );
      const looks = asked(op, LOOKS);
      const placed = /top|bottom|left|right|cent/i.test(String(op.place ?? ''));
      const size = snapshot.size ?? WIDE;
      // Where nothing is said of it, a number goes where the others are, and looks like them.
      const [usual] = template ? [...numbers.values()] : [];
      const spot: Spot = {
        ...(template && { place: edgeIn(said ?? '') ?? 'bottom right' }),
        ...(usual && {
          place: `${usual.top > size.height / 2 ? 'bottom' : 'top'} ${usual.alignment ?? 'Left'}`,
          ...(usual.font?.size && { size: usual.font.size }),
          ...(usual.font?.color && { color: usual.font.color }),
        }),
        ...(op.under !== undefined && { under: String(op.under).replace(/^#/, '') }),
        ...(placed && { place: String(op.place) }),
        ...(typeof op.font === 'string' && op.font.trim() && { font: op.font.trim() }),
        ...(Number(op.size) > 0 && { size: Number(op.size) }),
        ...(typeof looks.fontColor === 'string' && { color: looks.fontColor }),
        ...(op.bold !== undefined && { bold: op.bold === true }),
        ...(looks.alignment && { align: looks.alignment as NewText['alignment'] }),
        ...(Number(op.w) > 0 && { width: Number(op.w) }),
      };
      const given = op.slides ?? op.slide;
      if (given === undefined) throw new Error('name the slides');
      // A slide that is only coming gets its number by itself, like all new ones.
      const there =
        template && numbers.size && Array.isArray(given)
          ? given.filter((one) => !(Number(one) > slides.length))
          : given;
      if (Array.isArray(there) && !there.length && Array.isArray(given) && given.length) return;
      const on = slidesOf(there);
      const all = on.length > 1;
      // On several slides it is where most of them have it.
      const margins = on.map(marginOf).sort((a, b) => a - b);
      const margin = all ? margins[Math.floor(margins.length / 2)] : undefined;
      /** Puts it on a slide that has `shapes` and nothing else in its way. */
      const at = (slide: SlideState, shapes: ShapeState[], anywhere: boolean, own = spot) =>
        placeText({ ...slide, shapes }, words, own, {
          ...{ size, margin, slides: slides.length },
          all: anywhere,
        });
      // A slide has one number. Another one takes its place, and a wrong one is put right.
      const changed = on.filter((slide) => {
        const number = template ? numbers.get(slide.id) : undefined;
        if (!number) return false;
        renewed.add(number);
        const others = slide.shapes.filter((shape) => shape !== number);
        const own = { ...spot, size: looks.fontSize ?? number.font?.size ?? undefined };
        const { left, top, width, height, alignment } = at(slide, others, true, own);
        const before = patches.get(`${slide.id}/${number.id}`);
        edit({
          slideId: slide.id,
          shapeId: number.id,
          text: filledIn(words, slide.index + 1, slides.length),
          // Where nothing is said of its place, it stays there.
          ...(placed && { left, top, width, height, alignment }),
          ...(looks.fontSize && { fontSize: looks.fontSize }),
          ...(looks.fontColor && { fontColor: looks.fontColor }),
        });
        return patches.get(`${slide.id}/${number.id}`) !== before;
      });
      // Where most slides have a number, one without it is meant to have none, unless the request
      // is about just that.
      const listed = Array.isArray(there) && there.length < slides.length;
      const alone = listed && !on.some((slide) => numbers.has(slide.id));
      const most = numbers.size > 1 && onMost(numbers.size, slides.length);
      const lacking =
        template &&
        most &&
        !alone &&
        said !== undefined &&
        (!speaksOfNumbers(said) || (changed.length > 0 && !listed));
      const boxes = on.flatMap((slide) => {
        if (template && (numbers.has(slide.id) || lacking)) return [];
        // What the same answer does counts, and a number is no text to go below, but like a footer.
        const put = whole.flatMap((one) =>
          one.kind === 'text' ? one.boxes.filter(({ slideId }) => slideId === slide.id) : [],
        );
        const mine = put.map(({ box }): ShapeState => {
          const { fontName = null, fontSize, fontColor, bold: heavy = false, ...own } = box;
          const font = { name: fontName, size: fontSize, color: fontColor, bold: heavy };
          return { ...own, id: box.name, type: 'TextBox', role: 'body', font };
        });
        const shapes = slide.shapes.map((shape): ShapeState => {
          const key = `${slide.id}/${shape.id}`;
          const { left, top, width, height, text: next } = { ...shape, ...patches.get(key) };
          const now = { ...shape, left, top, width, height, text: next };
          return repeated.has(key) ? { ...now, role: 'footer' } : now;
        });
        const like = at(slide, shapes, true);
        // It is there already, or was given twice: a model may count the slides once more.
        const near = (one: { text?: string; left: number; top: number }) =>
          one.text === like.text &&
          Math.abs(one.left - like.left) < 24 &&
          // The new one would be above it.
          Math.abs(one.top - like.top) < 48;
        // Or it came with an earlier request, and this one says nothing of it.
        const earlier =
          said !== undefined &&
          !said.includes(words) &&
          slide.shapes.some((one) => isPlaced(one) && one.text === like.text);
        if (earlier || [...slide.shapes, ...mine].some(near)) return [];
        const moved = shapes.filter((shape) => patches.has(`${slide.id}/${shape.id}`));
        const over = { ...like, id: '', name: '', type: 'TextBox' };
        const taken =
          spot.place &&
          [...mine, ...moved].find(
            (one) => one.text?.trim() && overlap(over as ShapeState, one) > 0.3,
          );
        if (taken)
          throw new Error(
            `“${taken.text}” is at the ${spot.place} of slide ${slide.index + 1} already. Give this one another place, or leave it out`,
          );
        const box = at(slide, spot.place ? shapes : [...shapes, ...mine], all);
        return [{ slideId: slide.id, box: { name: newName(), ...box } }];
      });
      if (!boxes.length) return;
      const change = { id: id(), kind: 'text' as const, text: words, boxes };
      spots.set(change.id, spot);
      whole.push(change);
    },
    /** One without its text isn't seen. Deleting objects needs a copy of the slide to undo it. */
    remove(op) {
      const wanted = [op.objects ?? op.object ?? []].flat() as unknown[];
      const some = several(op) ?? [slideAt(op.slide ?? [op.slides].flat()[0])];
      if (wanted.length === 1 && /^(?:all|everything|\*)$/i.test(String(wanted[0]))) {
        for (const slide of some) takeOff(slide, slide.shapes);
        return;
      }
      const { found, paired } = targets(some, op);
      const own = some.flatMap((slide) => numberOf(slide, numbers) ?? []);
      const ids = wanted.map((one) => String(one).replace(/^#/, ''));
      // What goes is gone: an id that is meant for one slide mustn't take anything off another.
      if (
        some.length > 1 &&
        !paired &&
        !wanted.every(isNumberName) &&
        !(ids.every((one) => numberIds.has(one)) && own.every((shape) => ids.includes(shape.id)))
      )
        throw new Error('an id counts for one slide only. Give one remove for each slide');
      if (!found.length)
        throw new Error(
          some.length > 1
            ? 'none of these slides has such an object'
            : wanted.length && wanted.every(isNumberName)
              ? `there is no page number on slide ${some[0].index + 1}`
              : `name the objects on slide ${some[0].index + 1}: ${some[0].shapes.map((shape) => `#${shape.id}`).join(', ')}`,
        );
      let failed: Error | undefined;
      for (const slide of some) {
        const named = slide.shapes.filter((shape) => found.some((one) => one[1] === shape));
        try {
          if (named.length) takeOff(slide, named);
        } catch (error) {
          failed = error as Error;
        }
      }
      if (failed) throw failed;
    },
    arrange(op) {
      const slide = slideAt(op.slide ?? [op.slides].flat()[0]);
      const named = [op.objects ?? op.object ?? []].flat() as unknown[];
      const texts = slide.shapes.filter(
        ({ role, text: words }) => role === 'body' && words?.trim(),
      );
      const ids = named.length
        ? named.map((one) => String(one).replace(/^#/, ''))
        : only?.slideId === slide.id
          ? only.shapeIds
          : texts.map((shape) => shape.id);
      const { as, align, gap } = op;
      const how: Arrangement = {
        // Without a word on it they stay as they are: three lines aren't put in a row.
        ...(as !== undefined &&
          turns && {
            as: /row|horiz|beside|across/i.test(String(as)) ? 'row' : 'column',
          }),
        align: String(align ?? 'left')
          .toLowerCase()
          .replace('centre', 'center') as Arrangement['align'],
        ...(gap !== undefined && Number(gap) >= 0 && { gap: Number(gap) }),
      };
      // What is set before counts: a box that gets higher needs more room.
      const shapes = slide.shapes.map((shape) => {
        const { left, top, width, height } = {
          ...shape,
          ...patches.get(`${slide.id}/${shape.id}`),
        };
        return { ...shape, left, top, width, height };
      });
      for (const { id: shapeId, ...place } of arrange(
        { ...slide, shapes },
        ids,
        how,
        snapshot.size ?? WIDE,
      ))
        edit({ slideId: slide.id, shapeId, ...place });
    },
    replace(op) {
      // A new text for an object is set, whatever it is called. Nothing for nothing is no change.
      if (!op.find && op.object !== undefined && op.text !== undefined) return ops.set!(op);
      if (!op.find && !op.with) return;
      const find = text(op.find, 300, 'find');
      const next = text(op.with, 600, 'with', true);
      if (spaced(next).trim() === spaced(find).trim()) {
        const { with: was } = given;
        if (was !== op.with || Object.keys(asked(op, LOOKS)).length) throw new Error(FEW_WORDS);
        return;
      }
      const some = slidesOf(op.slides);
      let found = false;
      // {page} is about the numbers of slides, and so is a figure that gets their form: “2 of 9”
      // for 2. Any other figure is about what the slides say.
      const figure = /^\d{1,3}$/.test(find.trim());
      const form = /\{pages?\}/.test(find) || (figure && isNumbering(find.trim(), next));
      if (numbers.size && (form || figure)) {
        for (const slide of some) {
          const number = numbers.get(slide.id);
          const own = (one: string) => filledIn(one, slide.index + 1, slides.length);
          const now = number && (patches.get(`${slide.id}/${number.id}`)?.text ?? number.text);
          if (!form || !number || !now) continue;
          const changed = replaced(now, own(find), own(next));
          if (changed !== now && (!figure || now.trim() === find.trim()))
            edit({ slideId: slide.id, shapeId: number.id, text: changed });
        }
        // A model goes through the numbers one by one, those that no slide has among them.
        if (form) return;
      }
      // A whole title that gets longer is a new title, not another word for the same thing.
      const same = (one?: string) =>
        spaced(one ?? '')
          .trim()
          .toLowerCase() === spaced(find).trim().toLowerCase();
      const retitled =
        (titles ||
          next.toLowerCase().includes(find.trim().toLowerCase()) ||
          next.length > 1.6 * find.length) &&
        some.some(({ shapes }) => shapes.some((one) => same(one.text)));
      for (const slide of some)
        for (const shape of slide.shapes) {
          if (figure && shape === numbers.get(slide.id)) continue;
          const now = patches.get(`${slide.id}/${shape.id}`)?.text ?? shape.text;
          // An earlier change of the same answer may have done it.
          if (shape.text && replaced(shape.text, find, next) !== shape.text) found = true;
          if (retitled && !same(now)) continue;
          const changed = now ? replaced(now, find, next) : undefined;
          if (changed === undefined || changed === now) continue;
          found = true;
          edit({ slideId: slide.id, shapeId: shape.id, text: changed });
        }
      if (!found) throw new Error(`“${find}” is on none of these slides`);
    },
    background(op) {
      if (!can.backgrounds) throw new Error('this PowerPoint can’t change backgrounds');
      const { kind, color } = fieldsOf(op.fill);
      // Without a background of its own, a slide shows the one of its master.
      const none = [op.fill, kind, color].includes('none');
      const fill = parseFill(
        none
          ? { kind: 'master' }
          : typeof op.fill === 'string'
            ? { kind: 'solid', color: op.fill }
            : op.fill,
      );
      if (fill.kind === 'image') throw new Error('a picture can’t be set as a background here');
      // Where the background couldn't be read it can't be changed, or brought back.
      const some = slidesOf(op.slides ?? op.slide).filter(({ background }) => background);
      if (!some.length) throw new Error('the background of these slides can’t be changed here');
      for (const slide of some) fills.set(slide.id, fill);
    },
    rebuild(op) {
      if (!can.insert) throw new Error('this PowerPoint can’t insert slides');
      // The number of a slide isn't what it says: the new one gets its own.
      const old = slidesOf(op.slides ?? op.slide).map((slide) => ({
        ...slide,
        shapes: slide.shapes.filter(
          ({ id: own }) =>
            !repeated.has(`${slide.id}/${own}`) &&
            // Nor is what is to go from it.
            !erased.get(slide.id)?.shapeIds.includes(own),
        ),
      }));
      if (op.slides === undefined && op.slide === undefined) throw new Error('name the slides');
      const twice = old.find((slide) => remade().has(slide.id));
      if (twice)
        throw new Error(
          `slide ${twice.index + 1} is made again already: give all that takes its place in one "as"`,
        );
      const { source, left } = contentsOf({ ...snapshot, slides: old }, read.details);
      // A chart that was made here can be made again: its figures are known.
      const ours = old.filter((slide) => read.known?.get(slide.id)?.chart).length;
      const look = joiningLook(old, DEFAULT_THEME, read.details?.colors, snapshot.size);
      // A slide that stays may come along after the ones made again. It is there already.
      const name = (title: unknown) =>
        String(title ?? '')
          .trim()
          .toLowerCase();
      const others = new Set(
        slides
          .filter(({ id: own }) => !old.some((one) => one.id === own))
          .map((one) => name(one.title)),
      );
      others.delete('');
      const as = slidesIn(op);
      const written = [as ?? []].flat() as unknown[];
      const own = written.filter((one) => !others.has(name(fieldsOf(one).title)));
      const made = newSlides(own.length ? own : as, look, source);
      // A slide that makes one point drops figures. They don't go: they are in the notes.
      const before = { ...snapshot, slides: old };
      if (lostFigures(before, { ...snapshot, slides: [] }, wordsOf(made)).length) {
        const said = old.flatMap(({ shapes }) =>
          shapes.filter(({ role }) => role !== 'footer').map(({ text: words }) => words?.trim()),
        );
        const [first, ...others] = made.slides;
        const kept = [t('原页内容：', 'From the original slide:'), ...said]
          .filter(Boolean)
          .join('\n');
        const notes = [first.notes, kept].filter(Boolean).join('\n').slice(0, MOST_NOTES);
        made.slides = [{ ...first, notes }, ...others];
        saved++;
      }
      const lost = Object.entries({
        ...left,
        table: made.slides.some(({ tableId, chart }) => tableId || chart)
          ? 0
          : source.tables.length,
        chart: Math.max(0, (left.chart ?? 0) - ours),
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
      const at = placeOf(op.after);
      const after = at === undefined || at === null ? slides.length : Number(at);
      const anchor = after === 0 ? undefined : slides.length ? slideAt(after) : undefined;
      whole.push({
        id: id(),
        kind: 'add',
        ...(anchor && { afterId: anchor.id }),
        made: newSlides(slidesIn(op) ?? op.slides, lookAt(read, after - 1)),
      });
    },
    duplicate(op) {
      if (!can.copy) throw new Error('slides can’t be copied here; say so');
      if (op.slides === undefined && op.slide === undefined) throw new Error('name the slides');
      const at = placeOf(op.after);
      const anchor =
        at === undefined || at === null ? undefined : Number(at) === 0 ? null : slideAt(at);
      const copied = slidesOf(op.slides ?? op.slide);
      const wanted = ([op.set ?? []].flat() as unknown[]).filter((one) => {
        // One that names an object and nothing for it leaves the copy as it is.
        const {
          op: _op,
          object: _object,
          objects: _objects,
          slide: _slide,
          ...rest
        } = fieldsOf(one);
        return Object.values(rest).some((value) => value !== undefined && value !== null);
      });
      if (op.title !== undefined) {
        const [heading] = copied[0].shapes.filter(({ role }) => role === 'title');
        wanted.unshift({ object: heading?.id, text: op.title });
      }
      if (wanted.length && copied.length > 1)
        throw new Error('copy one slide at a time to change the copy');
      const on: Patches = new Map();
      for (const one of wanted) edit(patchFor(copied[0], object(one, '"set"')), on);
      for (const from of copied) {
        const afterId = anchor === null ? undefined : (anchor ?? from).id;
        const change = { id: id(), kind: 'copy' as const, slideId: from.id, afterId };
        copies.push({ change, from, on: copied.length > 1 ? new Map() : on });
        whole.push(change);
      }
    },
    delete(op) {
      if (!can.remove) throw new Error('slides can’t be deleted here; say so');
      if (op.slides === undefined && op.slide === undefined) throw new Error('name the slides');
      const gone = slidesOf(op.slides ?? op.slide);
      whole.push({ id: id(), kind: 'delete', slideIds: gone.map((slide) => slide.id) });
    },
    move(op) {
      if (!can.reorder) throw new Error('slides can’t be moved here; say so');
      if (beside) {
        // The request says where: a model takes “after 5” for “to place 5”.
        if (whole.some(({ kind }) => kind === 'move')) return;
        const moved = slideAt(beside.slide);
        const rest = slides.filter((slide) => slide !== moved);
        const at = rest.indexOf(slideAt(beside.to)) - (beside.before ? 1 : 0);
        if (at === moved.index - 1) throw new Error(`slide ${beside.slide} is there already`);
        const afterId = rest[at]?.id;
        whole.push({
          id: id(),
          kind: 'move',
          slideIds: [moved.id],
          ...(afterId && { afterId }),
        });
        return;
      }
      // A copy goes to its place as it is made.
      const named = op.slides ?? op.slide;
      const some = Array.isArray(named) ? named : [named];
      const there = some.filter((number) => !copyAt(number));
      if (!there.length) return;
      const moved = slidesOf(there.length < some.length ? there : named);
      const at = placeOf(op.after, moved);
      const anchor = Number(at) === 0 ? undefined : slideAt(at);
      if (anchor && moved.includes(anchor)) throw new Error('a slide can’t go after itself');
      const change = {
        id: id(),
        kind: 'move' as const,
        slideIds: moved.map((slide) => slide.id),
        ...(anchor && { afterId: anchor.id }),
      };
      moves.push({ change, i: place });
      whole.push(change);
    },
    undo(op) {
      if (!can.undo) throw new Error('nothing is left to take back');
      const requests = Number(op.requests ?? 1);
      if (!Number.isInteger(requests) || requests < 1)
        throw new Error('requests is a number from 1');
      whole.push({ id: id(), kind: 'undo', requests });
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
    return { changes: [], refused: ['"changes" must be a list'], beyond: [], held, saved };
  // A deck about markup shows some.
  const tagged = slides.some((slide) => slideText(slide).search(MARKUP) >= 0);
  const later = (one: unknown) => {
    const { op, slide } = fieldsOf(one);
    return op === 'set' && Number(slide) > slides.length;
  };
  // What is for a slide that comes about here waits until it is there.
  const order = wanted.map((one, i) => ({ one: one as unknown, i }));
  for (const { one, i } of [
    ...order.filter(({ one }) => !later(one)),
    ...order.filter(({ one }) => later(one)),
  ]) {
    let name = 'change';
    place = i;
    try {
      given = object(one, 'a change');
      const op = tagged ? given : (withoutMarkup(given) as Op);
      name = String(op.op ?? '?');
      const make = Object.prototype.hasOwnProperty.call(ops, name) ? ops[name] : undefined;
      if (!make) throw new Error('there is no such op');
      make(op);
    } catch (error) {
      // What the code stumbles over says nothing to a model.
      const why =
        error instanceof TypeError
          ? 'it isn’t in the form that was asked for'
          : (error as Error).message;
      refused[i] = `${i + 1}. ${name}: ${why}`;
    }
  }

  settleMoves();
  if (named) meantForCopy();
  if (alike) forAllNumbers();
  fit(patches);
  readable(patches);
  for (const { change, on } of copies) {
    fit(on);
    readable(on);
    if (on.size) change.patches = [...on.values()];
    if (!change.afterId) delete change.afterId;
  }

  // A slide goes once: one that is made again, or was named before, has gone by then.
  const gone = remade();
  const made = new Set(gone);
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
    ...once.flatMap((one): DeckChange[] => {
      if (one.kind === 'erase') return gone.has(one.slideId) ? [] : [one];
      if (one.kind !== 'text') return [one];
      const boxes = one.boxes.flatMap(({ slideId, box }) => {
        if (!gone.has(slideId)) return [{ slideId, box }];
        if (!made.has(slideId)) return [];
        // The slide that is made in its place has other objects: only its edges are known.
        const { under: _under, place: edge = 'bottom left', ...spot } = spots.get(one.id)!;
        const bare = { ...slides.find((slide) => slide.id === slideId)!, shapes: [] };
        const size = snapshot.size ?? WIDE;
        const placed = placeText(
          bare,
          one.text,
          { ...spot, place: edge },
          { size, slides: slides.length },
        );
        return [{ slideId, box: { ...placed, name: box.name } }];
      });
      return boxes.length ? [{ ...one, boxes }] : [];
    }),
  ];
  const within = (one: DeckChange) =>
    !only ||
    one.kind === 'undo' ||
    (one.kind === 'text' && one.boxes.every(({ slideId }) => slideId === only.slideId)) ||
    (one.kind === 'erase' &&
      one.slideId === only.slideId &&
      one.shapeIds.every((shapeId) => only.shapeIds.includes(shapeId))) ||
    (one.kind === 'edit' &&
      one.patch.slideId === only.slideId &&
      only.shapeIds.includes(one.patch.shapeId));
  return {
    changes: all.filter(within),
    refused: refused.filter(Boolean),
    beyond: all.filter((one) => !within(one)),
    held,
    saved,
    ...(deck && { deck }),
  };
}
