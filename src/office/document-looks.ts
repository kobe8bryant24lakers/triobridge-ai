// How words and paragraphs look, in Office.js's terms and in ours.
import type { Highlight, Look, Paragraph, StyleKey } from '../document/types';

/** Word's own styles that every language has. */
const BUILT_IN = {
  normal: 'Normal',
  title: 'Title',
  subtitle: 'Subtitle',
  quote: 'Quote',
  caption: 'Caption',
  'heading 1': 'Heading1',
  'heading 2': 'Heading2',
  'heading 3': 'Heading3',
  'heading 4': 'Heading4',
  'heading 5': 'Heading5',
  'heading 6': 'Heading6',
  'heading 7': 'Heading7',
  'heading 8': 'Heading8',
  'heading 9': 'Heading9',
} as const;
export type BuiltIn = (typeof BUILT_IN)[keyof typeof BUILT_IN];
/** What Word calls a style of its own; the two for lists have no name that every language has. */
export const builtIn = (key: StyleKey): BuiltIn | undefined =>
  (BUILT_IN as Partial<Record<StyleKey, BuiltIn>>)[key];
export function keyOf(name: string): Paragraph['key'] {
  if (/^Toc(?:\d|Heading)$/.test(name)) return 'contents';
  return (Object.keys(BUILT_IN) as (keyof typeof BUILT_IN)[]).find((key) => BUILT_IN[key] === name);
}

/** The colors a pen has, as Word shows them and as it is told. */
const LIGHTS: [Highlight, hex: string, name: string][] = [
  ['yellow', '#FFFF00', 'Yellow'],
  ['green', '#00FF00', 'Lime'],
  ['turquoise', '#00FFFF', 'Turquoise'],
  ['pink', '#FF00FF', 'Pink'],
  ['blue', '#0000FF', 'Blue'],
  ['red', '#FF0000', 'Red'],
  ['gray', '#C0C0C0', 'LightGray'],
];
const partsOf = (hex: string) => [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16));
/** The one of these colors that is nearest: Word has a few darker ones as well. */
function lightOf(color: string): Highlight {
  const named = LIGHTS.find(([, , name]) => name.toLowerCase() === color.toLowerCase());
  if (named || !/^#[0-9a-f]{6}$/i.test(color)) return named?.[0] ?? 'yellow';
  const own = partsOf(color);
  const distance = (hex: string) =>
    partsOf(hex).reduce((sum, one, i) => sum + (one - own[i]) ** 2, 0);
  return [...LIGHTS].sort(([, a], [, b]) => distance(a) - distance(b))[0][0];
}

export const FONT = 'bold,italic,underline,strikeThrough,color,highlightColor,size,name';
export const PLACE =
  'alignment,spaceBefore,spaceAfter,lineSpacing,leftIndent,firstLineIndent' as const;
type Font = Pick<
  Word.Font,
  'bold' | 'italic' | 'underline' | 'strikeThrough' | 'color' | 'highlightColor' | 'size' | 'name'
>;
type Place = Pick<
  Word.Paragraph,
  'alignment' | 'spaceBefore' | 'spaceAfter' | 'lineSpacing' | 'leftIndent' | 'firstLineIndent'
>;
const ALIGNS = { Left: 'left', Centered: 'center', Right: 'right', Justified: 'justify' } as const;
const rounded = (value: number) => Math.round(value * 100) / 100;

/** What isn't the same for all of its words is left out. */
export function fontLook(font: Font): Look {
  const { bold, italic, strikeThrough: strike, size, name, color } = font;
  const underline = String(font.underline ?? 'Mixed');
  // Nothing is null here, and several are an empty text.
  const light = font.highlightColor as string | null;
  return {
    ...(typeof bold === 'boolean' && { bold }),
    ...(typeof italic === 'boolean' && { italic }),
    ...(underline !== 'Mixed' && { underline: underline !== 'None' }),
    ...(typeof strike === 'boolean' && { strike }),
    ...(color && { color: /^#/.test(color) ? color.toUpperCase() : '#000000' }),
    ...(light !== '' && { highlight: light ? lightOf(light) : ('none' as const) }),
    ...(size && size > 0 && { size: rounded(size) }),
    ...(name && { font: name }),
  };
}
export function placeLook(place: Place): Look {
  const align = ALIGNS[place.alignment as keyof typeof ALIGNS];
  const { spaceBefore, spaceAfter, lineSpacing, leftIndent, firstLineIndent } = place;
  return {
    ...(align && { align }),
    before: rounded(spaceBefore ?? 0),
    after: rounded(spaceAfter ?? 0),
    // Word counts in points here: twelve are a single line.
    line: rounded((lineSpacing || 12) / 12),
    left: rounded(leftIndent ?? 0),
    first: rounded(firstLineIndent ?? 0),
  };
}

/** Sets how words look. */
export function setFont(font: Word.Font, look: Look) {
  const { bold, italic, underline, strike, color, highlight, size } = look;
  if (bold !== undefined) font.bold = bold;
  if (italic !== undefined) font.italic = italic;
  if (underline !== undefined) font.underline = underline ? 'Single' : 'None';
  if (strike !== undefined) font.strikeThrough = strike;
  if (color !== undefined) font.color = color;
  if (highlight !== undefined)
    font.highlightColor = (LIGHTS.find(([own]) => own === highlight)?.[2] ?? null) as string;
  if (size !== undefined) font.size = size;
  if (look.font !== undefined) font.name = look.font;
}
/** And how a paragraph is placed. */
export function setPlace(paragraph: Word.Paragraph, look: Look) {
  const { align, before, after, line, left, first } = look;
  if (align !== undefined)
    paragraph.alignment = (Object.keys(ALIGNS) as (keyof typeof ALIGNS)[]).find(
      (one) => ALIGNS[one] === align,
    )!;
  if (before !== undefined) paragraph.spaceBefore = before;
  if (after !== undefined) paragraph.spaceAfter = after;
  if (line !== undefined) paragraph.lineSpacing = line * 12;
  if (left !== undefined) paragraph.leftIndent = left;
  if (first !== undefined) paragraph.firstLineIndent = first;
}
/** What of a look isn't so yet. What differs within it now counts as not so, if `mixed`. */
export const differing = (now: Look, wanted: Look, mixed = true): Look =>
  Object.fromEntries(
    Object.entries(wanted).filter(([key, value]) => {
      const own = now[key as keyof Look];
      return own === undefined ? mixed : own !== value;
    }),
  );
