import { existsSync, readdirSync, readFileSync, statSync } from 'node:fs';
import { join, relative } from 'node:path';
import { describe, expect, it } from 'vitest';

const root = join(__dirname, '..');
const read = (path: string) => readFileSync(join(root, path), 'utf8');
const TOKEN_FILE = 'src/ui/tokens.css';

// The colour tokens of each theme: the ground, what sits on it, text, actions and states.
const THEME_TOKENS = [
  'ground',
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
  'shadow-lift',
  'shadow-menu',
  'shadow-dialog',
  'mark-1',
  'mark-2',
  'mark-3',
  'host-word',
  'host-excel',
  'host-powerpoint',
  // The select's chevron, drawn in the muted colour of each theme.
  'select-chevron',
];

/** The body of the first top-level block whose selector list includes `selector`. */
function blockBody(selector: string): string {
  const css = (existsSync(join(root, TOKEN_FILE)) ? read(TOKEN_FILE) : '').replace(
    /\/\*[\s\S]*?\*\//g,
    '',
  );
  for (const [, selectors, body] of css.matchAll(/(?:^|\n)([^{}@\s][^{}]*?)\s*\{([^{}]*)\}/g))
    if (selectors.split(',').some((item) => item.trim() === selector)) return body;
  return '';
}
/** The custom properties declared in that block. */
function block(selector: string): Map<string, string> {
  const tokens = new Map<string, string>();
  for (const [, name, value] of blockBody(selector).matchAll(
    /--([a-z0-9-]+)\s*:\s*((?:"[^"]*"|'[^']*'|[^;'"])+);/g,
  ))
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
    return statSync(path).isDirectory() ? walk(relative(root, path)) : [relative(root, path)];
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

  it('applies the light tokens to light islands inside a dark page', () => {
    // A preview marked data-theme="light" keeps its output colours in dark mode.
    expect(block("[data-theme='light']")).toEqual(light());
    expect(light().size).toBeGreaterThan(THEME_TOKENS.length);
    expect(blockBody("[data-theme='light']")).toMatch(/color-scheme:\s*light/);
  });

  it('draws the select chevron in the muted colour of each theme', () => {
    expect(light().get('select-chevron')).toMatch(/^url\("data:image\/svg\+xml,.*%23586178/);
    expect(dark().get('select-chevron')).toMatch(/^url\("data:image\/svg\+xml,.*%23a3adc4/i);
  });

  it('meets WCAG AA contrast in both themes', () => {
    const text: [string, string][] = [
      ['ink', 'ground'],
      ['ink', 'bg'],
      ['ink', 'surface'],
      ['ink', 'surface-strong'],
      ['ink', 'brand-tint'],
      ['muted', 'ground'],
      ['muted', 'bg'],
      ['muted', 'surface'],
      ['muted', 'surface-strong'],
      ['muted', 'brand-tint'],
      ['brand', 'ground'],
      ['brand', 'bg'],
      ['brand', 'surface'],
      ['brand', 'brand-tint'],
      ['on-brand', 'brand'],
      ['on-brand', 'brand-hover'],
      ['danger', 'ground'],
      ['danger', 'bg'],
      ['danger', 'danger-tint'],
      ['warning', 'warning-bg'],
    ];
    const strokes: [string, string][] = [
      ['control-stroke', 'ground'],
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
        expect(contrast(value(fg), value(bg)), `${theme} ${fg} on ${bg}`).toBeGreaterThanOrEqual(3);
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

  it('sets three corners: controls, cards and what sits inside a control', () => {
    expect(light().get('radius')).toBe('6px');
    expect(light().get('radius-card')).toBe('10px');
    expect(light().get('radius-small')).toBe('4px');
  });

  it('uses the three corners and two weights', () => {
    const corners = [
      'var(--radius)',
      'var(--radius-card)',
      'var(--radius-small)',
      '0',
      '50%',
      'inherit',
    ];
    const offenders = uiStylesheets()
      .flatMap(lines)
      .filter(({ exempt, text }) => {
        if (exempt) return false;
        const declaration = DECLARATION.exec(text);
        if (!declaration) return false;
        const [, property, raw] = declaration;
        const value = raw.replace(/;\s*$/, '').trim();
        if (/^border(-[a-z]+)*-radius$/.test(property))
          return value.split(/\s+(?![^(]*\))/).some((part) => !corners.includes(part));
        if (property === 'font-weight') return !['400', '600', 'normal', 'inherit'].includes(value);
        return false;
      })
      .map(({ file, line, text }) => `${file}:${line} ${text.trim()}`);
    expect(offenders).toEqual([]);
  });

  it('keeps text at 12px or more', () => {
    // A drawing of a slide (a theme sample, a thumbnail) is token-exempt: its text is a picture.
    const offenders = uiStylesheets()
      .flatMap(lines)
      .filter(({ exempt, text }) => {
        const declaration = exempt ? null : DECLARATION.exec(text);
        if (!declaration || !['font', 'font-size'].includes(declaration[1])) return false;
        const size = /(\d+(?:\.\d+)?)px/.exec(declaration[2]);
        return size !== null && Number(size[1]) < 12;
      })
      .map(({ file, line, text }) => `${file}:${line} ${text.trim()}`);
    expect(offenders).toEqual([]);
  });

  it("draws the icon and the browser's colour in the brand", () => {
    const brand = light().get('brand')!.toLowerCase();
    expect(read('public/icon.svg').toLowerCase()).toContain(`fill="${brand}"`);
    expect(read('index.html').toLowerCase()).toContain(`name="theme-color" content="${brand}"`);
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
    ].filter(
      (file) => !/\.(png|jpe?g|gif|ico|icns|woff2?|ttf|pdf|pptx|docx|xlsx|zip)$/i.test(file),
    );
    const teal = /126b61|0c544b|e8f2ee|18,\s*107,\s*97/i;
    expect(files.filter((file) => teal.test(read(file)))).toEqual([]);
  });
});
