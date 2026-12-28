// A local check that a draft kept its source's numbers and invented none.
// It never blocks writing and sends nothing anywhere. Chinese numerals are out of scope.

export interface Figure {
  /** The number for comparison: thousands marks, percent and full-width forms removed. */
  key: string;
  /** The figure as written. */
  shown: string;
}

export interface FigureCheck {
  /** Distinct figures in the source. */
  sourceCount: number;
  /** Source figures the result lost (only when checking that figures are kept). */
  missing: string[];
  /** Result figures found in neither the source nor the reference text. */
  added: string[];
}

// Full-width digits, point and percent map one-to-one onto ASCII, so indices line up.
const FULL_WIDTH = /[０-９．％]/g;
const toAscii = (text: string) =>
  text.replace(FULL_WIDTH, (c) =>
    c === '．' ? '.' : c === '％' ? '%' : String.fromCharCode(c.charCodeAt(0) - 0xff10 + 0x30),
  );
// A thousands-grouped or plain number, a decimal part and a percent or permille sign.
// Lookahead only: lookbehind is missing from Safari 15.
const NUMBER = /(?:\d{1,3}(?:,\d{3})+(?!\d)|\d+)(?:\.\d+)?[%‰]?/g;
const LETTER = /[A-Za-z]/;
// The number that opens a list item ("1. ", "2) " or "3、" at the start of a line) counts
// items; it is not a figure. Blanked with spaces so the indices still line up. "18、24 和 30"
// is an enumeration, not a list, so 、 marks an item only when no digit follows it.
const LIST_MARKER = /^([ \t]*)(\d{1,3})(?=[.)][ \t]|、(?!\d))/gm;

/**
 * Every figure in a text, in order and with repeats. With `units`, one whose unit is written
 * right after it counts too, as in 10M or 12kg.
 */
export function figuresIn(text: string, units = false): Figure[] {
  const ascii = toAscii(text).replace(
    LIST_MARKER,
    (_marker, indent: string, digits: string) => indent + ' '.repeat(digits.length),
  );
  const figures: Figure[] = [];
  for (const match of ascii.matchAll(NUMBER)) {
    const start = match.index;
    const end = start + match[0].length;
    // Cell addresses and names such as B6, A1 or 5G are not figures.
    if (LETTER.test(ascii[start - 1] ?? '')) continue;
    if (!units && LETTER.test(ascii[end] ?? '')) continue;
    const key = String(Number(match[0].replace(/[,%‰]/g, '')));
    figures.push({ key, shown: text.slice(start, end) });
  }
  return figures;
}

/** The distinct figures in a text, as first written. */
export function extractFigures(text: string): Figure[] {
  const seen = new Set<string>();
  return figuresIn(text).filter(({ key }) => !seen.has(key) && seen.add(key));
}

export function checkFigures(input: {
  result: string;
  source: string;
  reference: string;
  keep: boolean;
}): FigureCheck {
  const source = extractFigures(input.source);
  const result = extractFigures(input.result);
  const inResult = new Set(result.map((figure) => figure.key));
  const known = new Set([
    ...source.map((figure) => figure.key),
    ...extractFigures(input.reference).map((figure) => figure.key),
  ]);
  return {
    sourceCount: source.length,
    missing: input.keep
      ? source.filter((figure) => !inResult.has(figure.key)).map((figure) => figure.shown)
      : [],
    added: result.filter((figure) => !known.has(figure.key)).map((figure) => figure.shown),
  };
}

const ONES =
  'zero one two three four five six seven eight nine ten eleven twelve thirteen fourteen fifteen sixteen seventeen eighteen nineteen'.split(
    ' ',
  );
const TENS = 'twenty thirty forty fifty sixty seventy eighty ninety'.split(' ');
const IN_WORDS = new RegExp(
  `\\b(?:(${TENS.join('|')})(?:[- ](${ONES.slice(1, 10).join('|')}))?|(${ONES.join('|')}))\\b`,
  'gi',
);
const DIGITS = '零一二三四五六七八九';
const UNITS: Record<string, number> = { 十: 10, 百: 100, 千: 1000 };

/** Chinese numerals up to 9,999: 十四, 二十, 三百零五. */
function chineseNumber(words: string): number {
  let sum = 0;
  let digit: number | undefined;
  for (const one of words.replace(/[两兩]/g, '二')) {
    if (one in UNITS) {
      sum += (digit ?? 1) * UNITS[one];
      digit = undefined;
    } else digit = DIGITS.indexOf(one);
  }
  return sum + (digit ?? 0);
}
/**
 * The keys of figures that a text writes as words: fourteen, 十四, and 15 for 十五万. It says that
 * a figure may be there, not that these words are one.
 */
export function figuresInWords(text: string): string[] {
  const english = [...text.matchAll(IN_WORDS)].map(([, tens, one, ones]) =>
    tens
      ? (TENS.indexOf(tens.toLowerCase()) + 2) * 10 +
        Math.max(0, ONES.indexOf((one ?? '').toLowerCase()))
      : ONES.indexOf(ones.toLowerCase()),
  );
  const chinese = [...text.matchAll(/[零一二两兩三四五六七八九十百千]+/g)].map(([words]) =>
    chineseNumber(words),
  );
  return [...new Set([...english, ...chinese])].map(String);
}
