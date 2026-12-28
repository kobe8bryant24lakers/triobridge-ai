// Tidies cells. The model says what, and every cell is done here, however many there are.
import { dateIn, numberIn } from './numbers';
import { isError, type Cell } from './types';

export const TIDIES = [
  ...(['spaces', 'upper', 'lower', 'title', 'sentence', 'number', 'date'] as const),
];
export type Tidy = (typeof TIDIES)[number];
/** Which number of 3/5/2026 is the day. */
export type DateOrder = 'dayFirst' | 'monthFirst';

/** What the dates of a column that can only be read one way say about the others. */
export function dateOrder(texts: string[]): DateOrder | undefined {
  const orders = new Set<DateOrder>();
  for (const text of texts) {
    const found = /^\s*(\d{1,2})[-/.](\d{1,2})[-/.]\d{2,4}\s*$/.exec(text);
    if (!found) continue;
    const [first, second] = [Number(found[1]), Number(found[2])];
    if (first > 12 && second <= 12) orders.add('dayFirst');
    if (second > 12 && first <= 12) orders.add('monthFirst');
  }
  return orders.size === 1 ? [...orders][0] : undefined;
}

const capital = (word: string) => word.charAt(0).toUpperCase() + word.slice(1).toLowerCase();
/** Words that are written in capitals or in mixed case on purpose: UK, McDonald. */
const onPurpose = (word: string) =>
  /\p{Ll}.*\p{Lu}/u.test(word) || (/^\p{Lu}{2,3}$/u.test(word) && !/\s/.test(word));

export interface Tidied {
  value: Cell;
  /** The format it asks for, such as that of a percentage. */
  format?: string;
  /** A date that can be read in two ways. */
  unclear?: boolean;
}
export function tidied(value: Cell, how: Tidy[], order?: DateOrder): Tidied {
  if (typeof value !== 'string' || isError(value)) return { value };
  let text: string = value;
  if (how.includes('spaces') || how.includes('title') || how.includes('sentence'))
    text = text
      .replace(/[\u00a0\u3000\s]+/g, ' ')
      .replace(/[\u200b\ufeff]/g, '')
      .trim();
  if (how.includes('number')) {
    const found = numberIn(text);
    if (found) {
      const { value: number, percent, currency } = found;
      const digits = (/\.(\d+)/.exec(text)?.[1] ?? '').length;
      const format = percent
        ? `0${digits ? `.${'0'.repeat(digits)}` : ''}%`
        : currency && currency.length === 1 && currency !== '元'
          ? `${currency}#,##0${digits ? '.00' : ''}`
          : undefined;
      return { value: number, ...(format && { format }) };
    }
  }
  if (how.includes('date')) {
    const found = dateIn(text);
    if (found && 'value' in found) return { value: found.value };
    if (found) return order ? { value: found[order] } : { value: text, unclear: true };
  }
  if (how.includes('upper')) text = text.toUpperCase();
  if (how.includes('lower')) text = text.toLowerCase();
  if (how.includes('title'))
    text = text.replace(/[\p{L}\p{N}'’]+/gu, (word) => (onPurpose(word) ? word : capital(word)));
  if (how.includes('sentence'))
    text = text.toLowerCase().replace(/\p{L}/u, (letter) => letter.toUpperCase());
  return { value: text };
}
