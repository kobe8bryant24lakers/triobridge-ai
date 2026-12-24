import { readdirSync, readFileSync, statSync } from 'node:fs';
import { join, relative } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { setUiLanguage } from '../src/i18n';
import {
  builtInThemes,
  chartPalette,
  contrast,
  DECK_STYLES,
  DEFAULT_THEME,
} from '../src/presentation/design-themes';
import { editMessages, styleProposal } from '../src/presentation/editing';
import { bytes64 } from '../src/presentation/package-xml';
import { renderDeck, STANDARD, WIDE } from '../src/presentation/render';
import { chartLines, layoutSlide, tint } from '../src/presentation/slide-scene';
import type {
  PresentationSnapshot,
  PresentationTheme,
  SlideState,
} from '../src/presentation/types';
import { renderContext, renderDeckFixture } from './render-fixture';
import { stressNewTypes } from './render-stress-fixture';

// What a deck looks like before anyone picks a look, and what every look owes to its own ink.

beforeEach(() => setUiLanguage('zh-CN'));
afterEach(() => setUiLanguage('zh-CN'));

const root = join(__dirname, '..');
const looks: [string, PresentationTheme][] = [
  ['default', DEFAULT_THEME],
  ...builtInThemes().map((theme): [string, PresentationTheme] => [theme.name, theme]),
];
const slides = [...renderDeckFixture.slides, ...stressNewTypes.zh.slides];
const draw = (theme: PresentationTheme, size = WIDE) =>
  slides.map((page, i) => ({
    page,
    elements: layoutSlide(page, i, slides.length, renderContext, theme, size, 1).elements,
  }));

/** The colours the default look had until v0.18.0. */
const OLD =
  /28604A|25362D|FAFCF9|6F94A8|C59B53|937A9B|9AAB75|C88176|E2E8E1|CFD9D1|DDE5DE|647569|738579|526359|85968B/i;

describe('the look a new deck starts in', () => {
  it("is the app's own indigo and ink", () => {
    const tokens = readFileSync(join(root, 'src/ui/tokens.css'), 'utf8');
    const token = (name: string) => new RegExp(`--${name}: (#\\w{6});`).exec(tokens)![1];
    expect(DEFAULT_THEME.accent.toLowerCase()).toBe(token('brand'));
    expect(DEFAULT_THEME.ink.toLowerCase()).toBe(token('ink'));
    // The page is a breath off white, towards the indigo.
    const [r, g, b] = [1, 3, 5].map((i) => parseInt(DEFAULT_THEME.background.slice(i, i + 2), 16));
    expect(Math.min(r, g, b)).toBeGreaterThanOrEqual(0xf8);
    expect(b).toBeGreaterThan(g);
  });

  it('leaves nothing of the old green in a file', async () => {
    for (const style of DECK_STYLES) {
      const files = unzipSync(
        bytes64(await renderDeck(renderDeckFixture, renderContext, { ...DEFAULT_THEME, style })),
      );
      const text = Object.entries(files)
        .filter(([name]) => name.endsWith('.xml'))
        .map(([, data]) => strFromU8(data))
        .join('\n');
      expect(text).toContain(DEFAULT_THEME.accent.slice(1));
      expect(OLD.exec(text)?.[0], style).toBeUndefined();
    }
  });

  it('leaves none in the source, but for decks made before and for the word green', () => {
    const files = (folder: string): string[] =>
      readdirSync(join(root, folder)).flatMap((name) => {
        const path = join(folder, name);
        return statSync(join(root, path)).isDirectory() ? files(path) : [path];
      });
    const found = files('src')
      .filter((path) => /\.(?:ts|tsx|css)$/.test(path))
      .filter((path) => OLD.test(readFileSync(join(root, path), 'utf8')))
      .map((path) => relative('src', path).split('\\').join('/'));
    expect(found.sort()).toEqual([
      // The other themes' chart colours 3 to 6.
      'presentation/design-themes.ts',
      'presentation/slide-look.ts',
      'presentation/slide-tools.ts',
    ]);
  });

  it('keeps every word readable on what it stands on', () => {
    for (const style of DECK_STYLES)
      for (const size of [WIDE, STANDARD])
        for (const { page, elements } of draw({ ...DEFAULT_THEME, style }, size)) {
          if (page.background) continue;
          elements.forEach((e, i) => {
            if (e.kind !== 'text') return;
            const [x, y] = [e.box.x + e.box.w / 2, e.box.y + e.box.h / 2];
            const under = elements
              .slice(0, i)
              .filter((r) => r.kind === 'rect' || r.kind === 'ellipse')
              .filter(
                ({ box }) => box.x <= x && x <= box.x + box.w && box.y <= y && y <= box.y + box.h,
              )
              .pop();
            const ground = under && 'fill' in under ? `#${under.fill}` : DEFAULT_THEME.background;
            expect(
              contrast(ground, `#${e.color}`),
              `${style} ${page.layout} “${e.text}” #${e.color} on ${ground}`,
            ).toBeGreaterThanOrEqual(4.5);
          });
        }
  });

  it('is what the editing tools start from', () => {
    const slide: SlideState = {
      id: 's1',
      index: 0,
      title: '复盘',
      shapes: [
        { id: '1', name: 'a', type: 'TextBox', left: 0, top: 0, width: 9, height: 9, text: '复盘', role: 'title' }, // prettier-ignore
        { id: '2', name: 'b', type: 'TextBox', left: 0, top: 9, width: 9, height: 9, text: '正文', role: 'body' }, // prettier-ignore
      ],
    };
    const snapshot: PresentationSnapshot = {
      scope: 'selected',
      slides: [slide],
      slideIds: ['s1'],
      selectedShapeIds: [],
      size: WIDE,
      skipped: 0,
    };
    expect(styleProposal(snapshot, '', '#8C4636').changes.map((c) => c.fontColor)).toEqual([
      '#8C4636',
      DEFAULT_THEME.ink,
    ]);
    for (const language of ['zh-CN', 'en'] as const) {
      setUiLanguage(language);
      const asked = JSON.stringify(
        editMessages({ materials: [], includeImages: false }, snapshot, '改短'),
      );
      expect(asked).toContain(`fontColor\\":\\"${DEFAULT_THEME.accent}`);
    }
  });
});

describe('the default chart colours', () => {
  type Triple = [number, number, number];
  // Red-green colour blindness: Machado, Oliveira and Fernandes (2009), in linear light.
  const SEEN = {
    everyone: [[1, 0, 0], [0, 1, 0], [0, 0, 1]], // prettier-ignore
    protanopia: [[0.152286, 1.052583, -0.204868], [0.114503, 0.786281, 0.099216], [-0.003882, -0.048116, 1.051998]], // prettier-ignore
    deuteranopia: [[0.367322, 0.860646, -0.227968], [0.280085, 0.672501, 0.047413], [-0.01182, 0.04294, 0.968881]], // prettier-ignore
  };
  const times = (m: number[][], v: number[]) =>
    m.map((row) => row.reduce((sum, k, i) => sum + k * v[i], 0)) as Triple;
  /** A colour in OKLab, as that reader sees it. */
  function oklab(hex: string, seen: number[][]): Triple {
    const linear = [1, 3, 5]
      .map((i) => parseInt(hex.slice(i, i + 2), 16) / 255)
      .map((c) => (c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4));
    const rgb = times(seen, linear).map((c) => Math.min(1, Math.max(0, c)));
    const lms = times(
      [[0.4122214708, 0.5363325363, 0.0514459929], [0.2119034982, 0.6806995451, 0.1073969566], [0.0883024619, 0.2817188376, 0.6299787005]], // prettier-ignore
      rgb,
    ).map(Math.cbrt);
    return times(
      [[0.2104542553, 0.793617785, -0.0040720468], [1.9779984951, -2.428592205, 0.4505937099], [0.0259040371, 0.7827717662, -0.808675766]], // prettier-ignore
      lms,
    );
  }
  const apart = (a: string, b: string, seen: number[][]) => {
    const [p, q] = [oklab(a, seen), oklab(b, seen)];
    return 100 * Math.hypot(p[0] - q[0], p[1] - q[1], p[2] - q[2]);
  };

  it('are told apart next to each other, and where a pie closes', () => {
    const colours = chartPalette(DEFAULT_THEME);
    expect(new Set(colours).size).toBe(6);
    for (let i = 1; i < colours.length; i++)
      for (const [a, b] of [
        [colours[i - 1], colours[i]],
        // The last slice of a pie of i + 1 meets the first.
        [colours[i], colours[0]],
      ]) {
        expect(apart(a, b, SEEN.everyone), `${a} ${b}`).toBeGreaterThan(15);
        expect(apart(a, b, SEEN.protanopia), `${a} ${b}`).toBeGreaterThan(8);
        expect(apart(a, b, SEEN.deuteranopia), `${a} ${b}`).toBeGreaterThan(8);
      }
  });

  it('stand out from the page', () => {
    for (const colour of chartPalette(DEFAULT_THEME))
      expect(contrast(DEFAULT_THEME.background, colour), colour).toBeGreaterThanOrEqual(3);
  });

  it('are the same without a theme, and leave the other themes as they were', () => {
    expect(chartPalette()).toEqual(chartPalette(DEFAULT_THEME));
    expect(chartPalette(builtInThemes()[0])).toEqual([
      '#245887',
      '#728DA2',
      '#C59B53',
      '#937A9B',
      '#9AAB75',
      '#C88176',
    ]);
  });
});

describe("a deck's quiet colours", () => {
  it.each(looks)('come from its own ink: %s', (_, theme) => {
    const { ink, background } = theme;
    const dark = contrast(background, '#FFFFFF') > contrast(background, '#111111');
    const { grid, axis } = chartLines(theme);
    expect(grid).toBe(tint(ink, background, dark ? 0.16 : 0.11));
    expect(axis).toBe(tint(ink, background, dark ? 0.32 : 0.2));
    // Seen, but behind the data.
    expect(contrast(background, `#${grid}`)).toBeGreaterThan(1.15);
    expect(contrast(background, `#${grid}`)).toBeLessThan(2);

    const muted = tint(ink, background, 0.72);
    for (const { page, elements } of draw(theme)) {
      if (page.background) continue;
      for (const e of elements) if (e.kind === 'table') expect(e.line).toBe(grid);
      // The last line of a slide, but for one filled with the accent.
      const filled =
        theme.style === 'bold' && ['cover', 'closing', 'section'].includes(page.layout);
      const last = elements.find((e) => e.kind === 'text' && /^(?:来源|请核对)/.test(e.text));
      if (!filled && last?.kind === 'text') expect(last.color, page.layout).toBe(muted);
    }
  });

  it("draw a table's lines alike in the file and the preview", async () => {
    const dark = builtInThemes()[1];
    const table = renderDeckFixture.slides.find(({ layout }) => layout === 'table')!;
    const files = unzipSync(
      bytes64(await renderDeck({ title: '表', slides: [table] }, renderContext, dark)),
    );
    const xml = strFromU8(files['ppt/slides/slide1.xml']);
    const lines = new Set(
      Array.from(xml.matchAll(/<a:ln[LRTB][^>]*>[\s\S]*?srgbClr val="(\w+)"/g), (m) => m[1]),
    );
    expect([...lines]).toEqual([chartLines(dark).grid]);
  });
});
