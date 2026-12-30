// What a person sees of a change before and after it is made: the words as they will be marked,
// and new text as it will look.
import { editsBetween } from '../../document/edits';
import type { NewParagraph } from '../../document/types';
import type { DocChange } from './desk';

/** Words of a paragraph: those without `how` stay. */
export interface Marked {
  text: string;
  how?: 'gone' | 'new';
}
export type Made =
  | {
      /** 1 to 9 for a heading; a title has 0. */
      level?: number;
      item?: { depth: number; ordered: boolean };
      quote?: boolean;
      parts: { text: string; bold?: boolean; italic?: boolean; strike?: boolean }[];
    }
  /** The first rows of a table, and how many more there are. */
  | { rows: string[][]; more: number };
export interface Preview {
  marked?: Marked[][];
  made?: Made[];
  /** How many paragraphs there are besides those that are shown. */
  more: number;
}
const MOST_PARAGRAPHS = 4;
const MOST_MADE = 12;
const MOST_ROWS = 7;
/** So much of what stays is shown on each side of a change. */
const AROUND = 40;
/** A paragraph that goes is shown up to here. */
const MOST_GONE = 240;

/** The end of some words, or their beginning, cut where a word ends. */
function lastOf(text: string): string {
  if (text.length <= AROUND) return text;
  const own = text.slice(-AROUND);
  return `… ${own.replace(/^[^\s\u3000-\u9fff]*\s/, '')}`;
}
function firstOf(text: string): string {
  if (text.length <= AROUND) return text;
  const own = text.slice(0, AROUND);
  return `${own.replace(/\s[^\s\u3000-\u9fff]*$/, '')} …`;
}
/** A paragraph with what goes and what comes, and some of the words around that. */
function markedOf(was: string, now: string): Marked[] {
  const edits = editsBetween(was, now);
  const parts: Marked[] = [];
  let at = 0;
  edits.forEach(({ from, to, text }, i) => {
    const between = was.slice(at, from);
    const shown = !i
      ? lastOf(between)
      : between.length > AROUND * 2 + 8
        ? `${firstOf(between)}${lastOf(between).slice(1)}`
        : between;
    if (shown) parts.push({ text: shown });
    if (to > from) parts.push({ text: was.slice(from, to), how: 'gone' });
    if (text) parts.push({ text, how: 'new' });
    at = to;
  });
  const rest = firstOf(was.slice(at));
  return rest ? [...parts, { text: rest }] : parts;
}

function madeOf(one: NewParagraph | { rows: string[][] }): Made {
  if ('rows' in one)
    return { rows: one.rows.slice(0, MOST_ROWS), more: Math.max(0, one.rows.length - MOST_ROWS) };
  const { style, item } = one;
  const key = 'key' in style ? style.key : undefined;
  const level = key === 'title' ? 0 : Number(/^heading (\d)$/.exec(key ?? '')?.[1] ?? NaN);
  return {
    ...(Number.isNaN(level) ? {} : { level }),
    ...(item && { item }),
    ...(key === 'quote' && { quote: true }),
    parts: one.parts.map(({ text, look = {} }) => ({
      text,
      ...(look.bold && { bold: true }),
      ...(look.italic && { italic: true }),
      ...(look.strike && { strike: true }),
    })),
  };
}

/** Nothing where the line that names a change says all of it. */
export function previewOf(change: DocChange): Preview | undefined {
  switch (change.kind) {
    case 'words': {
      const { texts } = change;
      return {
        marked: texts.slice(0, MOST_PARAGRAPHS).map(({ was, now }) => markedOf(was, now)),
        more: Math.max(0, texts.length - MOST_PARAGRAPHS),
      };
    }
    case 'add': {
      const { made } = change;
      return {
        made: made.slice(0, MOST_MADE).map(madeOf),
        more: Math.max(0, made.length - MOST_MADE),
      };
    }
    case 'remove': {
      const texts = change.texts.filter((text) => text.trim());
      if (!texts.length || (texts.length === 1 && isShort(texts[0]) && !change.section))
        return undefined;
      return {
        marked: texts.slice(0, MOST_PARAGRAPHS).map((text) => [
          {
            text: text.length > MOST_GONE ? `${text.slice(0, MOST_GONE)}…` : text,
            how: 'gone' as const,
          },
        ]),
        more: Math.max(0, texts.length - MOST_PARAGRAPHS),
      };
    }
    case 'rows':
      return change.added.length
        ? { made: [madeOf({ rows: change.added })], more: 0 }
        : {
            marked: change.removed.map((row) => [{ text: row.join(' | '), how: 'gone' }]),
            more: 0,
          };
    default:
      return undefined;
  }
}
/** As many characters as fit into the line that names a change. */
export const MOST_QUOTED = 48;
export const isShort = (text: string) => text.trim().length <= MOST_QUOTED;
