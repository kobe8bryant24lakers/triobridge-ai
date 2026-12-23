// Text width in em, the estimate slide layouts fit text with: a CJK or other non-ASCII character
// is one em, a Latin letter about 0.56 em (0.85 for the widest). Parsing uses the same measure,
// so a limit that fits one language's text fits the other's.

/** Estimated width of `value` in em. */
export const textUnits = (value: string) =>
  [...value].reduce((n, c) => n + (/[^\x00-\x7F]/.test(c) ? 1 : /[MW@%]/.test(c) ? 0.85 : 0.56), 0);

/** The longest start of `value` that is at most `units` em wide. */
export function clipToWidth(value: string, units: number) {
  let width = 0,
    end = 0;
  const characters = [...value];
  for (const c of characters) {
    width += textUnits(c);
    if (width > units) break;
    end++;
  }
  return characters.slice(0, end).join('');
}

const MARK = /^\s*[-–—•·*▪◦‣]\s+/;
const CJK = /[\u2E80-\u9FFF\uAC00-\uD7AF\uF900-\uFAFF\uFF00-\uFFEF]/;

/**
 * A point of a list as one line. A model may break one, for a detail under it or a list inside
 * it, or start it with a mark. On a slide every line of a list is a bullet of its own, so the
 * detail would look like another point, and the mark would stand beside the slide's.
 */
export function onePoint(value: string): string {
  if (!value.includes('\n') && !MARK.test(value)) return value;
  let point = '';
  for (const line of value.split(/\r?\n/)) {
    const words = line.replace(MARK, '').trim();
    if (!words) continue;
    if (point && !/[，。；：、！？]$/.test(point)) {
      if (/[,.;:!?–—-]$/.test(point)) point += ' ';
      // A sentence going on.
      else if (!MARK.test(line) && /^[a-z(]/.test(words)) point += ' ';
      else if (CJK.test(point + words)) point += MARK.test(line) ? '；' : '，';
      else point += '; ';
    }
    point += words;
  }
  return point;
}
