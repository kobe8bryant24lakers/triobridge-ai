import { existsSync, readdirSync, readFileSync, statSync } from 'node:fs';
import { join, relative } from 'node:path';
import { describe, expect, it } from 'vitest';

const root = join(__dirname, '..');
const read = (path: string) => readFileSync(join(root, path), 'utf8');
const TOKEN_FILE = 'src/ui/tokens.css';

// The theme tokens: the spec's twelve, then the twelve the builder added.
const THEME_TOKENS = [
  'bg',
  'surface',
  'surface-strong',
  'line',
  'ink',
  'muted',
  'brand',
  'brand-hover',
  'brand-tint',
  'danger',
  'warning',
  'warning-bg',
  'on-brand',
  'danger-tint',
  'control-stroke',
  'overlay',
  'shadow-menu',
  'shadow-dialog',
  'mark-1',
  'mark-2',
  'mark-3',
  'host-word',
  'host-excel',
  'host-powerpoint',
];

/** The custom properties declared in the first top-level block matching `selector`. */
function block(selector: string): Map<string, string> {
  const css = existsSync(join(root, TOKEN_FILE)) ? read(TOKEN_FILE) : '';
  const escaped = selector.replace(/[[\]'"]/g, (c) => `\\${c}`);
  const match = new RegExp(`(?:^|\\n)${escaped}\\s*\\{([^}]*)\\}`).exec(css);
  const tokens = new Map<string, string>();
  for (const [, name, value] of (match?.[1] ?? '').matchAll(/--([a-z0-9-]+)\s*:\s*([^;]+);/g))
    tokens.set(name, value.trim());
  return tokens;
}
const light = () => block(':root');
const dark = () => block(":root[data-theme='dark']");

function luminance(hex: string): number {
  const value = hex.replace('#', '');
  const channels = [0, 2, 4].map((i) => parseInt(value.slice(i, i + 2), 16) / 255);
  const [r, g, b] = channels.map((c) => (c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4));
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}
function contrast(a: string, b: string): number {
  const [hi, lo] = [luminance(a), luminance(b)].sort((x, y) => y - x);
  return (hi + 0.05) / (lo + 0.05);
}

/** Every file under `dir` (relative to the repo), skipping build output and dependencies. */
function walk(dir: string): string[] {
  const absolute = join(root, dir);
  if (!existsSync(absolute)) return [];
  return readdirSync(absolute).flatMap((name) => {
    if (['node_modules', 'dist', 'build', '.DS_Store'].includes(name)) return [];
    const path = join(absolute, name);
    return statSync(path).isDirectory()
      ? walk(relative(root, path))
      : [relative(root, path)];
  });
}
const uiStylesheets = () =>
  walk('src').filter((file) => file.endsWith('.css') && file !== TOKEN_FILE);

/** Lines of a stylesheet with comments removed, keeping a flag for `token-exempt` lines. */
function lines(file: string) {
  return read(file)
    .split('\n')
    .map((text, index) => ({
      file,
      line: index + 1,
      exempt: text.includes('token-exempt'),
      text: text.replace(/\/\*.*?\*\//g, ''),
    }));
}
const DECLARATION = /^\s*(-?-?[a-z][a-z0-9-]*)\s*:(.*)$/i;
const COLOUR = /#[0-9a-f]{3,8}\b|\b(rgb|rgba|hsl|hsla)\(/i;
const NAMED_COLOUR = /\b(white|black)\b/i;

describe('design tokens', () => {
  it('defines every colour token in light and dark', () => {
    expect([...dark().keys()].sort()).toEqual([...THEME_TOKENS].sort());
    for (const name of THEME_TOKENS) expect(light().has(name), `--${name} in light`).toBe(true);
  });

  it('meets WCAG AA contrast in both themes', () => {
    const text: [string, string][] = [
      ['ink', 'bg'],
      ['ink', 'surface'],
      ['ink', 'surface-strong'],
      ['muted', 'bg'],
      ['muted', 'surface'],
      ['brand', 'bg'],
      ['brand', 'surface'],
      ['brand', 'brand-tint'],
      ['on-brand', 'brand'],
      ['on-brand', 'brand-hover'],
      ['danger', 'bg'],
      ['danger', 'danger-tint'],
      ['warning', 'warning-bg'],
    ];
    const strokes: [string, string][] = [
      ['control-stroke', 'bg'],
      ['control-stroke', 'surface'],
    ];
    for (const [theme, tokens] of [
      ['light', light()],
      ['dark', dark()],
    ] as const) {
      const value = (name: string) => tokens.get(name) ?? light().get(name) ?? '#000000';
      for (const [fg, bg] of text)
        expect(contrast(value(fg), value(bg)), `${theme} ${fg} on ${bg}`).toBeGreaterThanOrEqual(
          4.5,
        );
      for (const [fg, bg] of strokes)
        expect(contrast(value(fg), value(bg)), `${theme} ${fg} on ${bg}`).toBeGreaterThanOrEqual(
          3,
        );
    }
  });

  it('keeps colour literals in the token file', () => {
    const offenders = uiStylesheets()
      .flatMap(lines)
      .filter(({ exempt, text }) => {
        if (exempt || text.includes('{') || text.includes('}')) return false;
        const declaration = DECLARATION.exec(text);
        // Continuation lines of multi-line values are checked whole.
        const value = declaration ? declaration[2] : text;
        return COLOUR.test(value) || (declaration !== null && NAMED_COLOUR.test(value));
      })
      .map(({ file, line, text }) => `${file}:${line} ${text.trim()}`);
    expect(offenders).toEqual([]);
  });

  it('uses one corner radius and two weights', () => {
    const offenders = uiStylesheets()
      .flatMap(lines)
      .filter(({ exempt, text }) => {
        if (exempt) return false;
        const declaration = DECLARATION.exec(text);
        if (!declaration) return false;
        const [, property, raw] = declaration;
        const value = raw.replace(/;\s*$/, '').trim();
        if (/^border(-[a-z]+)*-radius$/.test(property))
          return value
            .split(/\s+(?![^(]*\))/)
            .some((part) => !['var(--radius)', '0', '50%', 'inherit'].includes(part));
        if (property === 'font-weight') return !['400', '600', 'normal', 'inherit'].includes(value);
        return false;
      })
      .map(({ file, line, text }) => `${file}:${line} ${text.trim()}`);
    expect(offenders).toEqual([]);
  });

  it('leaves no teal in the app', () => {
    // docs/ is refreshed by the docs PR after the release (spec, Non-goals).
    const files = [
      ...walk('src'),
      ...walk('public'),
      ...walk('offline'),
      'index.html',
      'offline.html',
      'manifest.xml',
      'DESIGN.md',
    ].filter((file) => !/\.(png|jpe?g|gif|ico|icns|woff2?|ttf|pdf|pptx|docx|xlsx|zip)$/i.test(file));
    const teal = /126b61|0c544b|e8f2ee|18,\s*107,\s*97/i;
    expect(files.filter((file) => teal.test(read(file)))).toEqual([]);
  });
});
