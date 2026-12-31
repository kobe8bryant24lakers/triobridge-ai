// Tracked-changes markup between a read selection and a rewrite: a token diff
// (Latin words, numbers, single CJK characters) grouped into changes people can
// accept or reject one by one. Pure and local; nothing here is sent anywhere.

export interface MarkupChange {
  id: number;
  removed: string;
  added: string;
}
export type MarkupPart = { kind: 'same'; text: string } | { kind: 'change'; change: MarkupChange };
export interface Markup {
  parts: MarkupPart[];
  changes: MarkupChange[];
}

/** Word separates paragraphs with \r; models answer with \n. Compare them as one. */
export function normalizeLines(text: string): string {
  return text.replace(/\r\n?/g, '\n');
}

const CJK = '\\u3040-\\u30ff\\u3400-\\u4dbf\\u4e00-\\u9fff\\uf900-\\ufaff\\uac00-\\ud7af';
const TOKEN = new RegExp(
  [
    "[A-Za-z]+(?:['’][A-Za-z]+)*", // a Latin word
    '\\d+(?:[.,]\\d+)*[%‰]?', // a number with its marks
    `[${CJK}]`, // one CJK, kana or Hangul character
    '[ \\t]+', // a run of spaces
    '\\n', // a line break
    '[\\s\\S]', // anything else, one code point at a time
  ].join('|'),
  'gu',
);

export function tokenize(text: string): string[] {
  return normalizeLines(text).match(TOKEN) ?? [];
}

export type Op = { type: 'same' | 'removed' | 'added'; token: string };

/**
 * Myers' O(ND) diff, giving up past `max` edits so unrelated texts can't freeze the pane.
 * Each step keeps only the diagonals it reached, so memory stays near max².
 */
export function myers(a: string[], b: string[], max: number): Op[] | undefined {
  const n = a.length;
  const m = b.length;
  if (!n) return b.map((token) => ({ type: 'added', token }));
  if (!m) return a.map((token) => ({ type: 'removed', token }));
  const limit = Math.min(max, n + m);
  const offset = limit + 1;
  const v = new Int32Array(2 * limit + 3);
  const trace: Int32Array[] = [];
  let end = -1;
  search: for (let d = 0; d <= limit; d++) {
    for (let k = -d; k <= d; k += 2) {
      let x =
        k === -d || (k !== d && v[offset + k - 1] < v[offset + k + 1])
          ? v[offset + k + 1]
          : v[offset + k - 1] + 1;
      let y = x - k;
      while (x < n && y < m && a[x] === b[y]) {
        x++;
        y++;
      }
      v[offset + k] = x;
      if (x >= n && y >= m) {
        trace.push(v.slice(offset - d, offset + d + 1));
        end = d;
        break search;
      }
    }
    trace.push(v.slice(offset - d, offset + d + 1));
  }
  if (end < 0) return undefined;

  // Walk back from the end through each step's furthest points.
  const ops: Op[] = [];
  let x = n;
  let y = m;
  for (let d = end; d > 0; d--) {
    const previous = trace[d - 1];
    const at = (k: number) => previous[k + d - 1];
    const k = x - y;
    const down = k === -d || (k !== d && at(k - 1) < at(k + 1));
    const prevK = down ? k + 1 : k - 1;
    const prevX = at(prevK);
    const prevY = prevX - prevK;
    const midX = down ? prevX : prevX + 1;
    while (x > midX) {
      ops.push({ type: 'same', token: a[--x] });
      y--;
    }
    if (down) ops.push({ type: 'added', token: b[--y] });
    else ops.push({ type: 'removed', token: a[--x] });
    x = prevX;
    y = prevY;
  }
  while (x > 0) ops.push({ type: 'same', token: a[--x] });
  return ops.reverse();
}

function group(ops: Op[]): MarkupPart[] {
  const parts: MarkupPart[] = [];
  for (const op of ops) {
    let last = parts[parts.length - 1];
    if (op.type === 'same') {
      if (last?.kind === 'same') last.text += op.token;
      else parts.push({ kind: 'same', text: op.token });
      continue;
    }
    if (last?.kind !== 'change') {
      last = { kind: 'change', change: { id: 0, removed: '', added: '' } };
      parts.push(last);
    }
    last.change[op.type] += op.token;
  }
  return parts;
}

/**
 * A short equality between two changes reads better inside one change, as in
 * diff-match-patch's semantic cleanup: merge it when it is no longer than the
 * larger side of the change on each side.
 */
function cleanup(parts: MarkupPart[]): MarkupPart[] {
  const longest = (change: MarkupChange) => Math.max(change.removed.length, change.added.length);
  let merged = true;
  while (merged) {
    merged = false;
    for (let i = 1; i < parts.length - 1; i++) {
      const before = parts[i - 1];
      const same = parts[i];
      const after = parts[i + 1];
      if (before.kind !== 'change' || same.kind !== 'same' || after.kind !== 'change') continue;
      const length = same.text.length;
      if (length > longest(before.change) || length > longest(after.change)) continue;
      parts.splice(i - 1, 3, {
        kind: 'change',
        change: {
          id: 0,
          removed: before.change.removed + same.text + after.change.removed,
          added: before.change.added + same.text + after.change.added,
        },
      });
      merged = true;
      break;
    }
  }
  return parts;
}

/**
 * The changes from `before` to `after`, or undefined when there are too many to mark up. With
 * `fine` every difference is a change of its own, however little is between two of them.
 */
export function markupOf(
  before: string,
  after: string,
  maxEdits = 2000,
  fine = false,
): Markup | undefined {
  const a = tokenize(before);
  const b = tokenize(after);
  let start = 0;
  while (start < a.length && start < b.length && a[start] === b[start]) start++;
  let endA = a.length;
  let endB = b.length;
  while (endA > start && endB > start && a[endA - 1] === b[endB - 1]) {
    endA--;
    endB--;
  }
  const middle = myers(a.slice(start, endA), b.slice(start, endB), maxEdits);
  if (!middle) return undefined;
  const ops: Op[] = [
    ...a.slice(0, start).map((token) => ({ type: 'same' as const, token })),
    ...middle,
    ...a.slice(endA).map((token) => ({ type: 'same' as const, token })),
  ];
  const parts = fine ? group(ops) : cleanup(group(ops));
  const changes: MarkupChange[] = [];
  for (const part of parts)
    if (part.kind === 'change') {
      part.change.id = changes.length;
      changes.push(part.change);
    }
  return { parts, changes };
}

/** The text with accepted changes applied and rejected ones kept as they were. */
export function mergeMarkup(markup: Markup, rejected: ReadonlySet<number>): string {
  return markup.parts
    .map((part) =>
      part.kind === 'same'
        ? part.text
        : rejected.has(part.change.id)
          ? part.change.removed
          : part.change.added,
    )
    .join('');
}
