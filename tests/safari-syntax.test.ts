import { readdirSync, readFileSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';

// The add-in runs in Safari 15 on older Macs (build target safari15). A regex lookbehind
// doesn't parse there before Safari 16.4, so one use breaks the whole pane; `.at()` and
// Object.hasOwn arrived in 15.4.
const UNSUPPORTED: [string, RegExp][] = [
  ['regex lookbehind', /\(\?<[=!]/],
  ['Array.prototype.at', /\.at\(-?\d/],
  ['Object.hasOwn', /Object\.hasOwn\(/],
];

const root = join(__dirname, '..', 'src');

function sources(directory: string): string[] {
  return readdirSync(directory).flatMap((name) => {
    const path = join(directory, name);
    if (statSync(path).isDirectory()) return sources(path);
    return /\.tsx?$/.test(name) ? [path] : [];
  });
}

describe('Safari 15', () => {
  it('src code avoids syntax Safari 15 lacks', () => {
    const found = sources(root).flatMap((path) => {
      const text = readFileSync(path, 'utf8');
      return UNSUPPORTED.filter(([, pattern]) => pattern.test(text)).map(
        ([name]) => `${path.slice(root.length + 1)}: ${name}`,
      );
    });
    expect(found).toEqual([]);
  });
});
