import { kindOf } from '../../presentation/redesign';
import type {
  DeckSlide,
  MaterialTable,
  PresentationAccess,
  PresentationSnapshot,
  ShapeState,
  SlideDetails,
  SlideLayout,
  SlideState,
} from '../../presentation/types';

/** A slide made in this conversation. PowerPoint doesn't say what is in a chart; we know. */
export interface KnownSlide {
  layout: SlideLayout;
  chart?: { type: string; unit?: string; rows: MaterialTable['rows'] };
  /** Its notes: they hold what the slide it was made from said besides. */
  notes?: string;
  /** The slide as it was made, to make it again with another chart. */
  slide?: DeckSlide;
}
/** How much of the notes of a slide the model sees. */
const MOST_NOTES = 1500;

/** The open presentation as it was read for a request. */
export interface DeckRead {
  /** Every slide. A connection knows its own reads again, so this one is passed on as it is. */
  snapshot: PresentationSnapshot;
  selectedSlides: string[];
  /** Objects selected on the one selected slide. */
  selectedObjects: string[];
  /** The text the cursor is in, which is no selection: it can be there from before. */
  cursorIn?: string;
  details?: SlideDetails;
  /** Slides that were made in this conversation, by ID. */
  known?: ReadonlyMap<string, KnownSlide>;
}

/** What PowerPoint says at most about the tables of so many slides at once. */
const DETAILS_AT_ONCE = 5;
async function detailsOf(
  access: PresentationAccess,
  snapshot: PresentationSnapshot,
  ids: string[],
): Promise<SlideDetails | undefined> {
  if (!access.details) return undefined;
  let found: SlideDetails | undefined;
  for (let i = 0; i < ids.length; i += DETAILS_AT_ONCE) {
    const some = await access
      .details(snapshot, ids.slice(i, i + DETAILS_AT_ONCE))
      .catch(() => undefined);
    if (some) found = found ? { ...found, tables: [...found.tables, ...some.tables] } : some;
  }
  return found;
}
const withTables = (slides: SlideState[]) =>
  slides.filter(({ shapes }) => shapes.some(isTable)).map(({ id }) => id);

/** Reads the whole deck and what is selected in it. A presentation without slides is one too. */
export async function readDeck(access: PresentationAccess): Promise<DeckRead> {
  let selected: Pick<PresentationSnapshot, 'selectedShapeIds' | 'typing'> | undefined;
  let selectedSlides: string[] = [];
  let snapshot: PresentationSnapshot;
  try {
    if (access.overview) {
      const quick = await access.overview();
      snapshot = selected = quick.snapshot;
      selectedSlides = quick.selected;
    } else {
      const read = access.capabilities.selected
        ? await access.read('selected').catch(() => undefined)
        : undefined;
      selected = read;
      selectedSlides = read?.slides.map(({ id }) => id) ?? [];
      snapshot = await access.read('all');
    }
  } catch (error) {
    const place = await access.prepareInsert().catch(() => undefined);
    if (!place || place.slideIds.length) throw error;
    snapshot = {
      scope: 'all',
      slides: [],
      slideIds: [],
      selectedShapeIds: [],
      size: place.size,
      skipped: 0,
    };
  }
  // Tables' cells, and the presentation's own colors for slides that join it.
  const { slides } = snapshot;
  const tables = withTables(slides.filter((slide) => !slide.brief));
  const asked = tables.length ? tables : slides.slice(0, 1).map(({ id }) => id);
  const details = await detailsOf(access, snapshot, asked);
  const objects = selectedSlides.length === 1 ? (selected?.selectedShapeIds ?? []) : [];
  return {
    snapshot,
    selectedSlides,
    selectedObjects: selected?.typing ? [] : objects,
    ...(selected?.typing && objects.length === 1 && { cursorIn: objects[0] }),
    ...(details && { details }),
  };
}
const isTable = ({ type }: ShapeState) => /table|^19$/i.test(type);

/** The deck with these slides, by number, in full: what a quick read left out of them. */
export async function completeSlides(
  access: PresentationAccess,
  read: DeckRead,
  numbers: number[],
): Promise<DeckRead> {
  const wanted = read.snapshot.slides.filter(
    ({ brief, index }) => brief && numbers.includes(index + 1),
  );
  if (!wanted.length || !access.complete) return read;
  const snapshot = await access.complete(
    read.snapshot,
    wanted.map(({ id }) => id),
  );
  const more = await detailsOf(access, snapshot, withTables(wanted));
  return {
    ...read,
    snapshot,
    ...(more && {
      details: { ...more, tables: [...(read.details?.tables ?? []), ...more.tables] },
    }),
  };
}

/** Slides that words name by number: 第 5 到 8 页, slides 2-4. Only those the deck has. */
export function slidesNamed(words: string, count: number): number[] {
  const found = new Set<number>();
  const range = String.raw`(\d{1,3})(?:\s*(?:-|–|—|~|～|到|至|to|and|和|、|,)\s*第?\s*(\d{1,3}))?`;
  for (const pattern of [
    new RegExp(String.raw`第\s*${range}\s*(?:页|张)`, 'g'),
    new RegExp(String.raw`\bslides?\s+${range}`, 'gi'),
  ])
    for (const [all, from, to] of words.matchAll(pattern)) {
      const [first, last] = [Number(from), Number(to ?? from)];
      const both = /和|、|,|\band\b/.test(all.replace(/^\D*\d+/, ''));
      if (both) [first, last].forEach((n) => found.add(n));
      else for (let n = first; n <= Math.min(last, count); n++) found.add(n);
    }
  return [...found].filter((n) => n >= 1 && n <= count).sort((a, b) => a - b);
}

/** What is most common among the texts, counted by length: the deck's own font. */
function commonFont(slides: SlideState[]): string | undefined {
  const lengths = new Map<string, number>();
  for (const { text, font } of slides.flatMap(({ shapes }) => shapes))
    if (text && font?.name) lengths.set(font.name, (lengths.get(font.name) ?? 0) + text.length);
  return [...lengths].sort((a, b) => b[1] - a[1])[0]?.[0];
}

const round = Math.round;
const place = ({ left, top, width, height }: ShapeState) =>
  `${round(left)},${round(top)} ${round(width)}×${round(height)}`;

function objectLine(
  shape: ShapeState,
  font: string | undefined,
  picked: boolean,
  rows?: string[][],
  chart?: KnownSlide['chart'],
) {
  const { text } = shape;
  const words: string[] = [`#${shape.id}`];
  words.push(
    text === undefined ? shape.type : shape.role === 'body' ? 'text' : (shape.role ?? 'text'),
  );
  words.push(place(shape));
  if (text !== undefined && shape.font) {
    const { name, size, color, bold } = shape.font;
    if (name && name !== font) words.push(name);
    // Several sizes or colors within one text can't be told.
    if (size === null || color === null) words.push('mixed');
    if (size !== null) words.push(`${round(size * 10) / 10}pt`);
    if (bold) words.push('bold');
    if (color !== null) words.push(color);
    if (shape.alignment && shape.alignment !== 'Left') words.push(shape.alignment.toLowerCase());
  }
  if (shape.fill && shape.fill !== 'none') words.push(`fill ${shape.fill}`);
  if (shape.fill === null) words.push('fill gradient or picture');
  if (shape.line && shape.line !== 'none') words.push(`line ${shape.line}`);
  if (picked) words.push('(selected)');
  if (text === undefined) words.push(`(${shape.name})`);
  else words.push(JSON.stringify(text));
  if (rows) words.push(JSON.stringify(rows));
  if (chart) {
    const { type, unit, rows: figures } = chart;
    words.push(`${type}${unit ? `, in ${unit}` : ''}`, JSON.stringify(figures));
  }
  return words.join(' ');
}

/** One slide in full: all that a change to it needs. */
export function slideListing(
  slide: SlideState,
  { snapshot, details, selectedSlides, selectedObjects, known }: DeckRead,
  font = commonFont(snapshot.slides),
): string {
  const picked = selectedSlides.includes(slide.id);
  const fill = slide.background;
  const own =
    fill?.kind === 'solid'
      ? `, background ${fill.color}`
      : fill && fill.kind !== 'master'
        ? `, background ${fill.kind === 'other' ? fill.label : fill.kind}`
        : '';
  const made = known?.get(slide.id);
  return [
    `Slide ${slide.index + 1}${made ? `, made by you with the layout ${made.layout}` : ''}${own}${
      picked ? ' (selected)' : ''
    }${slide.brief ? ' (without fonts and colors)' : ''}`,
    ...slide.shapes.map((shape) =>
      objectLine(
        shape,
        font,
        picked && selectedSlides.length === 1 && selectedObjects.includes(shape.id),
        details?.tables.find((one) => one.slideId === slide.id && one.shapeId === shape.id)?.rows,
        kindOf(shape) === 'chart' ? made?.chart : undefined,
      ),
    ),
    ...(made?.notes ? [`notes: ${JSON.stringify(made.notes.slice(0, MOST_NOTES))}`] : []),
  ].join('\n');
}

/** A slide by its title and first words, for a deck that is too long to go whole. */
function shortListing({ index, title, shapes }: SlideState): string {
  const words = shapes
    .filter(({ text, role }) => text?.trim() && role !== 'footer' && text.trim() !== title.trim())
    .map(({ text }) => text!.replace(/\s+/g, ' ').trim())
    .join(' / ');
  const others = shapes.filter(({ text }) => text === undefined).map(({ type }) => type);
  return [
    `Slide ${index + 1} (in short) ${JSON.stringify(title)}`,
    words && `· ${words.length > 160 ? words.slice(0, 160) + '…' : words}`,
    others.length && `· ${others.slice(0, 6).join(', ')}`,
  ]
    .filter(Boolean)
    .join(' ');
}

/** How much of a request the deck may take, in characters. */
export const DECK_ROOM = 60_000;

/**
 * The deck as text: whole when it fits in `most` characters. Otherwise the selected slides and
 * the `wanted` ones are in full, then as many others as fit, and the rest in short.
 */
export function deckListing(
  read: DeckRead,
  { most = DECK_ROOM, wanted = [] as number[] } = {},
): { text: string; full: number[] } {
  const { slides, size } = read.snapshot;
  const font = commonFont(slides);
  const about = [
    `${slides.length} slide${slides.length === 1 ? '' : 's'}`,
    size ? `, ${round(size.width)}×${round(size.height)} pt` : '',
    '.',
    font ? ` Font: ${font}.` : '',
  ].join('');
  const long = slides.map((slide) => slideListing(slide, read, font));
  const short = slides.map(shortListing);
  const first = slides
    .map((slide) => slide.index)
    .filter((i) => read.selectedSlides.includes(slides[i]?.id) || wanted.includes(i + 1));
  const rest = slides.map((_, i) => i).filter((i) => !first.includes(i));
  let room = most - about.length - short.reduce((total, line) => total + line.length + 2, 0);
  const full = new Set<number>();
  for (const i of [...first, ...rest]) {
    const more = long[i].length - short[i].length;
    // The ones asked for come first, but even they can't take more than there is.
    if (more > room) continue;
    room -= more;
    full.add(i);
  }
  const parts = slides.map((_, i) => (full.has(i) ? long[i] : short[i]));
  return {
    text: [about, ...parts].join('\n\n').replace(/^([^\n]*)\n\n$/, '$1'),
    full: [...first.filter((i) => full.has(i)), ...rest.filter((i) => full.has(i))].map(
      (i) => i + 1,
    ),
  };
}
