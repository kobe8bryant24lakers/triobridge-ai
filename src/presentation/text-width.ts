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
