import { readdirSync, readFileSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { markupOf, mergeMarkup, normalizeLines, tokenize } from '../src/core/markup';

/** A deterministic string of CJK characters (Park–Miller generator). */
function cjk(length: number, seed: number): string {
  let s = seed;
  let out = '';
  for (let i = 0; i < length; i++) {
    s = (s * 16807) % 2147483647;
    out += String.fromCharCode(0x4e00 + (s % 2000));
  }
  return out;
}

function sources(dir: string): string[] {
  return readdirSync(dir).flatMap((name) => {
    const path = join(dir, name);
    return statSync(path).isDirectory() ? sources(path) : [path];
  });
}

describe('markup tokens', () => {
  it('tokenizes Latin words, spaces and punctuation', () => {
    expect(tokenize("Hello, world's end.")).toEqual([
      'Hello',
      ',',
      ' ',
      "world's",
      ' ',
      'end',
      '.',
    ]);
  });

  it('tokenizes CJK one character at a time and keeps numbers whole', () => {
    expect(tokenize('共18,000人，增长41.7%')).toEqual([
      '共',
      '18,000',
      '人',
      '，',
      '增',
      '长',
      '41.7%',
    ]);
  });

  it('round-trips every text', () => {
    for (const text of [
      'Plain English text, with commas.',
      '中文文本，没有空格。',
      'Mixed 中英文 text 与 numbers 1,234.5',
      '50% of 1.2 million ‰ 3',
      'Line one\r\n\r\nLine two\rLine three\n',
    ])
      expect(tokenize(text).join('')).toBe(normalizeLines(text));
  });
});

describe('markup diff', () => {
  it('ignores line-ending differences', () => {
    expect(markupOf('一\r二\r\n三', '一\n二\n三')!.changes).toHaveLength(0);
  });

  it('finds a word change', () => {
    expect(markupOf('The cat sat.', 'The dog sat.')!.changes).toEqual([
      { id: 0, removed: 'cat', added: 'dog' },
    ]);
  });

  it('groups a rewritten phrase into few changes', () => {
    const markup = markupOf(
      'We will allow more time for group practice',
      "We'll give group practice more time",
    )!;
    expect(markup.changes.length).toBeGreaterThan(0);
    expect(markup.changes.length).toBeLessThanOrEqual(3);
  });

  it('merging keeps the result or the source', () => {
    for (const [before, after] of [
      [
        '写作工作坊举办了三场，共有18、24和30人参加。',
        '我们的三场写作工作坊共吸引了18、24和30人。',
      ],
      [
        'The writing workshop ran three sessions with 18, 24 and 30 attendees.',
        'Our three writing workshops drew 18, 24 and 30 attendees.',
      ],
    ]) {
      const markup = markupOf(before, after)!;
      expect(mergeMarkup(markup, new Set())).toBe(normalizeLines(after));
      expect(mergeMarkup(markup, new Set(markup.changes.map((change) => change.id)))).toBe(
        normalizeLines(before),
      );
    }
  });

  it('merges a partial choice', () => {
    const markup = markupOf('A b C', 'X b Y')!;
    expect(markup.changes).toEqual([
      { id: 0, removed: 'A', added: 'X' },
      { id: 1, removed: 'C', added: 'Y' },
    ]);
    expect(mergeMarkup(markup, new Set([1]))).toBe('X b C');
  });

  it('gives up quickly on unrelated long texts', () => {
    const start = performance.now();
    expect(markupOf(cjk(30_000, 7), cjk(30_000, 11))).toBeUndefined();
    expect(performance.now() - start).toBeLessThan(1500);
  });

  it('handles a 30,000-character rewrite with a few edits fast', () => {
    const before = cjk(30_000, 3);
    let after = before;
    for (let i = 0; i < 10; i++) {
      const at = 1000 + i * 2900;
      after = after.slice(0, at) + '改' + after.slice(at + 1);
    }
    const start = performance.now();
    const markup = markupOf(before, after)!;
    expect(performance.now() - start).toBeLessThan(500);
    expect(markup.changes).toHaveLength(10);
  });

  it('uses no regex lookbehind in src', () => {
    const offenders = sources(join(__dirname, '..', 'src')).filter(
      (file) => /\.(ts|tsx)$/.test(file) && /\(\?<[=!]/.test(readFileSync(file, 'utf8')),
    );
    expect(offenders).toEqual([]);
  });
});
