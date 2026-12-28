import { extractFigures, figuresInWords } from '../../core/figures';
import { t } from '../../i18n';
import { contrast } from '../../presentation/design-themes';
import { textUnits } from '../../presentation/text-width';
import type {
  Material,
  PresentationSnapshot,
  ShapePatch,
  ShapeState,
  SlideState,
} from '../../presentation/types';
import type { DeckChange } from './changes';
import { isPlaced } from './repeated';

// Looks at slides after a change, or as they would be after it, for what a person would see at
// once. Only what the change brought about counts: a slide that was crowded before may stay so.

export interface Issue {
  kind: 'overflow' | 'overlap' | 'outside' | 'small' | 'contrast';
  slideId: string;
  shapeId: string;
  /** The other object, of two that overlap. */
  other?: string;
}

/** How high a text is in its box, in points, as nearly as can be told without drawing it. */
export function textHeight({ text, font, width }: ShapeState): number {
  const size = font?.size;
  if (!text?.trim() || !size) return 0;
  // PowerPoint's own margins inside a text box.
  const room = Math.max(size, width - 14.4);
  const lines = text
    .split(/\r\n?|[\n\v]/)
    .reduce((n, line) => n + Math.max(1, Math.ceil((textUnits(line) * size) / room)), 0);
  return lines * size * 1.2 + 7.2;
}
/** How wide a text is, in points, when each of its lines is on one line. */
export const textWidth = ({ text, font }: ShapeState): number =>
  Math.max(...(text ?? '').split(/\r\n?|[\n\v]/).map(textUnits)) * (font?.size ?? 0) + 14.4;
/** By how much a text is higher than its box: 0 when it fits. */
export const overflow = (shape: ShapeState) => {
  const over = textHeight(shape) / Math.max(1, shape.height);
  return over > 1.15 ? over : 0;
};

/** Objects that hide what is under them, or can't be read when something lies over them. */
export const solid = ({ text, type }: ShapeState) =>
  Boolean(text?.trim()) || /image|picture|table|chart|smart|media|graphic/i.test(type);
/** How much of the free space beside a text is before it: all of it, half of it, or none. */
export const beforeText = ({ alignment }: ShapeState) =>
  /right/i.test(alignment ?? '') ? 1 : /cent/i.test(alignment ?? '') ? 0.5 : 0;
/** Where the words of a text are, in a box that isn't seen. A title's box is as wide as the slide. */
function seen(shape: ShapeState): ShapeState {
  const { text, font, fill, line, left, width } = shape;
  const bare = [fill, line].every((one) => one === undefined || one === 'none');
  if (!bare || !text?.trim() || !font?.size) return shape;
  const longest = textWidth(shape);
  if (longest >= width) return shape;
  return { ...shape, left: left + (width - longest) * beforeText(shape), width: longest };
}
/** How much of the smaller of two objects lies under or over the other. */
export function overlap(one: ShapeState, other: ShapeState): number {
  const [a, b] = [seen(one), seen(other)];
  const width = Math.min(a.left + a.width, b.left + b.width) - Math.max(a.left, b.left);
  const height = Math.min(a.top + a.height, b.top + b.height) - Math.max(a.top, b.top);
  if (width <= 0 || height <= 0) return 0;
  const smaller = Math.max(1, Math.min(a.width * a.height, b.width * b.height));
  return (width * height) / smaller;
}

function outside(shape: ShapeState, size: PresentationSnapshot['size']): boolean {
  if (!size) return false;
  const { left, top, width, height } = shape;
  return left < -1 || top < -1 || left + width > size.width + 1 || top + height > size.height + 1;
}
const isColor = (value: string | null | undefined): value is string =>
  /^#[0-9a-f]{6}$/i.test(value ?? '');
function unreadable(shape: ShapeState, slide: SlideState): boolean {
  const ink = shape.font?.color;
  const page = slide.background?.kind === 'solid' ? slide.background.color : undefined;
  const under = shape.fill === 'none' || shape.fill === undefined ? page : shape.fill;
  return (
    Boolean(shape.text?.trim()) && isColor(ink) && isColor(under) && contrast(under, ink) < 2.5
  );
}

/** What is wrong on `slideIds` now that wasn't before. */
export function reviewDeck(
  before: PresentationSnapshot,
  after: PresentationSnapshot,
  slideIds: string[],
): Issue[] {
  const issues: Issue[] = [];
  for (const slide of after.slides) {
    if (!slideIds.includes(slide.id)) continue;
    const old = before.slides.find(({ id }) => id === slide.id);
    const was = (id: string) => old?.shapes.find((shape) => shape.id === id);
    const add = (kind: Issue['kind'], shape: ShapeState, other?: ShapeState) =>
      issues.push({
        kind,
        slideId: slide.id,
        shapeId: shape.id,
        ...(other && { other: other.id }),
      });
    slide.shapes.forEach((shape, i) => {
      const earlier = was(shape.id);
      const over = overflow(shape);
      if (over && over > (earlier ? overflow(earlier) * 1.1 : 0)) add('overflow', shape);
      if (outside(shape, after.size) && !(earlier && outside(earlier, before.size)))
        add('outside', shape);
      const size = shape.font?.size;
      if (shape.text?.trim() && size && size < 9 && !((earlier?.font?.size ?? 9) < 9))
        add('small', shape);
      if (unreadable(shape, slide) && !(earlier && old && unreadable(earlier, old)))
        add('contrast', shape);
      if (!solid(shape)) return;
      for (const other of slide.shapes.slice(0, i)) {
        if (!solid(other) || overlap(shape, other) < 0.12) continue;
        const [one, two] = [earlier, was(other.id)];
        // What is around a text that was just put there was looked at then.
        if ((!one && isPlaced(shape)) || (!two && isPlaced(other))) continue;
        if (one && two && overlap(one, two) >= overlap(shape, other) - 0.05) continue;
        // The one that moved is the one to look at.
        const changed = (now: ShapeState, then?: ShapeState) =>
          JSON.stringify(now) !== JSON.stringify(then);
        if (changed(shape, one) || !changed(other, two)) add('overlap', shape, other);
        else add('overlap', other, shape);
      }
    });
  }
  return issues;
}

/** An issue in the model's terms, and in the person's. */
export function tellIssue(
  { kind, slideId, shapeId, other }: Issue,
  { slides }: PresentationSnapshot,
): { model: string; person: () => string } {
  const slide = slides.find(({ id }) => id === slideId);
  const number = (slide?.index ?? 0) + 1;
  const called = (id: string) => {
    const shape = slide?.shapes.find((one) => one.id === id);
    const words = shape?.text?.replace(/\s+/g, ' ').trim() || shape?.name || id;
    return words.length > 24 ? `${words.slice(0, 24)}…` : words;
  };
  const what = {
    overflow: 'has more text than fits its box',
    outside: 'reaches beyond the slide',
    small: 'has text under 9 pt',
    contrast: 'has text that can hardly be read on its fill',
    overlap: `lies over #${other}`,
  }[kind];
  return {
    model: `slide ${number} #${shapeId} ${what}`,
    person: () => {
      const name = called(shapeId);
      const zh = {
        overflow: '的文字可能放不下',
        outside: '超出了页面',
        small: '的字号小于 9 磅',
        contrast: '的文字和底色太接近',
        overlap: `和“${called(other ?? '')}”重叠`,
      }[kind];
      const en = {
        overflow: 'may have more text than fits',
        outside: 'reaches beyond the slide',
        small: 'has text under 9 pt',
        contrast: 'is hard to read on its fill',
        overlap: `overlaps “${called(other ?? '')}”`,
      }[kind];
      return t(`第 ${number} 页“${name}”${zh}`, `Slide ${number}: “${name}” ${en}`);
    },
  };
}

/** What a change sets on objects, of a slide or of the copy it makes. */
export const patchesOf = (change: DeckChange): ShapePatch[] =>
  change.kind === 'edit' ? [change.patch] : change.kind === 'copy' ? (change.patches ?? []) : [];

/** The deck as it will be once the copies, under the IDs of their changes, and the edits are made. */
export function afterChanges(
  snapshot: PresentationSnapshot,
  changes: DeckChange[],
): PresentationSnapshot {
  const next = structuredClone(snapshot);
  for (const { id, ...change } of changes)
    if (change.kind === 'copy') {
      const slide = snapshot.slides.find((one) => one.id === change.slideId);
      if (slide) next.slides.push({ ...structuredClone(slide), id });
    }
  for (const change of changes) {
    if (change.kind !== 'background') continue;
    const slide = next.slides.find(({ id }) => id === change.slideId);
    if (slide) slide.background = change.fill;
  }
  const patches = changes.flatMap((change) =>
    patchesOf(change).map((patch) =>
      change.kind === 'copy' ? { ...patch, slideId: change.id } : patch,
    ),
  );
  for (const patch of patches) {
    const { slideId, shapeId, fontName, fontSize, fontColor, bold, fillColor, lineColor, ...own } =
      patch;
    const shape = next.slides
      .find(({ id }) => id === slideId)
      ?.shapes.find(({ id }) => id === shapeId);
    if (!shape) continue;
    Object.assign(shape, own);
    if (shape.font)
      Object.assign(shape.font, {
        ...(fontName !== undefined && { name: fontName }),
        ...(fontSize !== undefined && { size: fontSize }),
        ...(fontColor !== undefined && { color: fontColor }),
        ...(bold !== undefined && { bold }),
      });
    if (fillColor !== undefined) shape.fill = fillColor;
    if (lineColor !== undefined) shape.line = lineColor;
  }
  for (const change of changes) {
    if (change.kind === 'erase') {
      const slide = next.slides.find(({ id }) => id === change.slideId);
      if (slide) slide.shapes = slide.shapes.filter(({ id }) => !change.shapeIds.includes(id));
    }
    if (change.kind !== 'text') continue;
    for (const { slideId, box } of change.boxes) {
      const { fontName = null, fontSize, fontColor, bold = false, ...own } = box;
      const font = { name: fontName, size: fontSize, color: fontColor, bold };
      next.slides
        .find(({ id }) => id === slideId)
        ?.shapes.push({ ...own, id: box.name, type: 'TextBox', role: 'body', font });
    }
  }
  return next;
}

/** All the words on a slide. */
export const slideText = ({ shapes }: SlideState): string =>
  shapes.map(({ text = '' }) => text).join('\n');

/** 15 万 is 150,000, and 12% is 0.12. */
const UNITS = [10, 100, 1e3, 1e4, 1e6, 1e8, 1e-2, 1e-3, 1e-4, 1e-6];
const inUnits = (value: number, given: number[]) =>
  given.some((a) => UNITS.some((by) => Math.abs(value - a * by) <= 1e-9 * value));

/** Figures that the deck had and has no more, wherever they were, and in no other unit. */
export function lostFigures(
  before: PresentationSnapshot,
  after: PresentationSnapshot,
  more = '',
): string[] {
  const words = ({ slides }: PresentationSnapshot) =>
    slides.flatMap(({ shapes }) => shapes.map(({ text }) => text ?? '')).join('\n');
  const now = `${words(after)}\n${more}`;
  const figures = extractFigures(now).map(({ key }) => key);
  const there = new Set([...figures, ...figuresInWords(now)]);
  // Not for small ones: 9 isn't there because 90 is.
  const large = figures.map(Number).filter((value) => value >= 1000);
  return extractFigures(words(before))
    .filter(({ key }) => !there.has(key) && !inUnits(Number(key), large))
    .map(({ shown }) => shown);
}

/** A table in parts whose figures belong together: its rows, and its columns. */
export const tableParts = (rows: unknown[][]): string[] => [
  ...rows.map((row) => row.join('\n')),
  ...(rows[0] ?? []).map((_, at) => rows.map((row) => row[at] ?? '').join('\n')),
];
/** What files say, in such parts: the lines of a text, and of a table its rows and columns. */
export const partsOf = (materials: Material[]): string[] =>
  materials.flatMap(({ text, tables }) => [
    ...text.split('\n'),
    ...tables.flatMap(({ headers, rows }) => tableParts([headers, ...rows])),
  ]);

/**
 * How far apart two figures of a source may stand to belong together: next to each other, or with
 * one between, as the revenue of two quarters with a cost. Of all the figures on a full slide,
 * some two make any share.
 */
const NEAR = 2;
/**
 * Figures in new words that are in none of the `sources`, and can't be worked out from two in one
 * of them either: as a share or a rate, a sum or a difference. A source is a slide, a message or a
 * part of a file. Small whole numbers count things on the slide. On a `slide` the two have to
 * stand close together; in a `talk` about it, where it is said what was worked out, they may be
 * any two. The figures of a chart or a table are `data`: they have to be given as they are.
 */
export function unknownFigures(
  words: string,
  sources: string[],
  where: 'slide' | 'talk' | 'data' = 'slide',
): string[] {
  const data = where === 'data';
  const near = where === 'talk' ? Infinity : NEAR;
  // Below ten, a number in words is mostly a place: the third quarter.
  const numbers = (text: string) => [
    ...extractFigures(text).map(({ key }) => Number(key)),
    ...figuresInWords(text)
      .map(Number)
      .filter((one) => one >= 10),
  ];
  const given = numbers(sources.join('\n'));
  const pairs = (data ? [] : sources).flatMap((source) => {
    const all = numbers(source);
    return all.flatMap((a, i) =>
      all.slice(Math.max(0, i - near), i + near + 1).map((b): [number, number] => [a, b]),
    );
  });
  return extractFigures(words)
    .filter(({ key, shown }) => {
      const value = Number(key);
      if (given.includes(value)) return false;
      if (inUnits(value, given)) return false;
      const share = /[%％]$/.test(shown);
      if (!data && !share && Number.isInteger(value) && value <= 10) return false;
      const step = 0.51 / 10 ** (key.split('.')[1]?.length ?? 0);
      const is = (exact: number) => Math.abs(value - Math.abs(exact)) <= step;
      return !pairs.some(([a, b]) =>
        share ? b !== 0 && (is((a / b) * 100) || is(((a - b) / b) * 100)) : is(a - b) || is(a + b),
      );
    })
    .map(({ shown }) => shown);
}

const CJK = /[\u3400-\u9fff]/g;
/** What a clause is made of: pairs of characters in Chinese, the beginnings of words in English. */
function pieces(clause: string): string[] {
  const chars = clause.match(CJK) ?? [];
  if (chars.length > 3) return chars.slice(1).map((one, i) => chars[i] + one);
  if (chars.length) return [];
  const words = clause.toLowerCase().match(/[a-zà-öø-ÿ]{4,}/g) ?? [];
  return words.length > 2 ? words.map((one) => one.slice(0, 5)) : [];
}
/**
 * Clauses that say something new altogether: hardly a piece of them is in the `sources`. Other
 * words for the same share some. Where the sources are in another script, it is a translation.
 */
export function unheardOf(texts: string[], sources: string[]): string[] {
  const all = sources.join('\n').toLowerCase();
  const chinese = (all.match(CJK) ?? []).length > all.length / 10;
  return texts
    .flatMap((text) => text.split(/[，,；;：:。.!！?？（）()\n]+(?!\d)/))
    .map((clause) => clause.trim())
    .filter((clause) => {
      const parts = pieces(clause);
      if (!parts.length || chinese !== CJK_ONE.test(clause)) return false;
      return parts.filter((one) => all.includes(one)).length <= parts.length / 5;
    });
}
const CJK_ONE = /[\u3400-\u9fff]/;

const [KANA, HANGUL] = [/[\u3040-\u30ff]/, /[\uac00-\ud7af]/];
const count = (text: string, script: RegExp) => text.match(new RegExp(script, 'g'))?.length ?? 0;
/** Whether a text still has to be translated into a language, as far as its script tells. */
export function isForeign(text: string, into: string): boolean {
  const own = into === '日语' ? KANA : into === '韩语' ? HANGUL : undefined;
  if (own?.test(text)) return false;
  const ideographs = count(text, CJK);
  const words = text.match(/[a-zà-öø-ÿ]{2,}/gi)?.length ?? 0;
  if (/中文/.test(into)) return !ideographs && words >= 3;
  // Names in Japanese can do without kana, but hardly a sentence.
  if (own) return ideographs >= (own === KANA ? 8 : 2) || (!ideographs && words >= 3);
  const others = ideographs + count(text, KANA) + count(text, HANGUL);
  return others >= 2 && others > words;
}
