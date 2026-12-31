// One term in the place of another, everywhere in a text, as a careful person would do it: with
// the capitals and the plural of what was there, and not within other words.

export interface Term {
  find: string;
  /** Longer words that hold it and stay: 客户端, where 客户 is to go. */
  except?: string[];
  /** Only as it is written, capitals included. */
  exactly?: boolean;
}
const LETTER = 'A-Za-z\\u00c0-\\u024f0-9_';
const escaped = (text: string) =>
  text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&').replace(/\s+/g, '[\\s\\u00a0]+');
const isLatin = (one = '') => new RegExp(`[${LETTER}]`).test(one);

/** What a singular ends in, and its plural. */
function pluralOf(word: string): string {
  if (/[^aeiou]y$/i.test(word)) return `${word.slice(0, -1)}ies`;
  return /(?:s|x|z|ch|sh)$/i.test(word) ? `${word}es` : `${word}s`;
}
/** Finds a term: what is before it, itself, and its ending. */
function finder({ find, except = [], exactly }: Term): RegExp {
  const own = find.trim();
  // Whole words only: client isn’t in clientele, nor in client-side.
  const before = isLatin(own[0]) ? `(^|[^${LETTER}-])` : '()';
  const isWord = /[A-Za-z]{2}$/.test(own) && !exactly;
  const plural = isWord && !/s$/i.test(own) ? `|${escaped(pluralOf(own))}` : '';
  const after = isLatin(own[own.length - 1]) ? `(?![${LETTER}]|-[${LETTER}])` : '';
  const others = except.filter((one) => one.trim()).map(escaped);
  // Those that stay are found first, and left alone.
  const kept = others.length ? `(${others.join('|')})|` : '()';
  return new RegExp(`${kept}${before}(${escaped(own)}${plural})${after}`, exactly ? 'g' : 'gi');
}

/** Words that begin with another sound than their first letter tells. */
const SOUNDS_LIKE_VOWEL = /^(?:hour|honest|honou?r|heir)/i;
const SOUNDS_LIKE_CONSONANT = /^(?:uni(?!n|m)|us(?:e|u|a)|eu|one\b|once\b|ut(?:il|e))/i;
const takesAn = (word: string) =>
  SOUNDS_LIKE_VOWEL.test(word) || (/^[aeiou]/i.test(word) && !SOUNDS_LIKE_CONSONANT.test(word));

function inCapitals(was: string, now: string, find: string, startsSentence: boolean): string {
  const [first, rest] = [now[0]?.toUpperCase() ?? '', now.slice(1)];
  // Only the capitals are to be others.
  if (find.toLowerCase() === now.toLowerCase()) return startsSentence ? first + rest : now;
  if (
    was.length > 1 &&
    was === was.toUpperCase() &&
    was !== was.toLowerCase() &&
    find !== find.toUpperCase()
  )
    return now.toUpperCase();
  const isCapital = /^\p{Lu}/u.test(was) && !/^\p{Lu}/u.test(find);
  return isCapital ? first + rest : now;
}

/** A text with another term in the place of one, and how often it was there. */
export function replaceTerm(
  text: string,
  term: Term & { now: string },
): { text: string; count: number } {
  const { find, now, exactly } = term;
  const own = find.trim();
  let count = 0;
  const changed = text.replace(
    finder(term),
    (all: string, kept: string, before: string, was: string, at: number) => {
      if (kept) return all;
      count++;
      if (exactly) return before + now;
      const start = text.slice(0, at + before.length);
      const isPlural = was.length !== own.length && /s$/i.test(was) && !/s$/i.test(own);
      const word = isPlural && /[A-Za-z]$/.test(now) && !/s$/i.test(now) ? pluralOf(now) : now;
      return before + inCapitals(was, word, own, /(?:^|[.!?。！？]["”’)]*\s*)$/.test(start));
    },
  );
  return { text: count && !exactly ? withArticles(changed, now) : changed, count };
}
/** A or an, before the new words. */
const withArticles = (text: string, now: string) =>
  /^[A-Za-z]/.test(now)
    ? text.replace(
        new RegExp(`\\b(a|an)(\\s+)(?=(${escaped(now)}))`, 'gi'),
        (_all, article: string, space: string, word: string) =>
          (takesAn(word) ? `${article[0]}n` : article[0]) + space,
      )
    : text;

/** How often a term is in a text. */
export const termIn = (text: string, term: Term): number =>
  [...text.matchAll(finder(term))].filter(([, kept]) => !kept).length;
