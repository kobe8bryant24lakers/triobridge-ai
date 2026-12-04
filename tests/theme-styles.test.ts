import { beforeAll, beforeEach, describe, expect, it } from 'vitest';
import { DEFAULT_THEME, renderDeck, STANDARD, WIDE } from '../src/presentation/render';
import {
  builtInThemes,
  contrast,
  parseThemes,
  readableOn,
  STYLE_LABELS,
  validatedTheme,
} from '../src/presentation/design-themes';
import {
  color,
  layoutSlide,
  sectionNumber,
  tint,
  type SceneElement,
} from '../src/presentation/slide-scene';
import type { DeckSlide, DeckStyle, PageSize, PresentationTheme } from '../src/presentation/types';
import { readTemplateArt, type TemplateArt } from '../src/presentation/template-art';
import { setUiLanguage } from '../src/i18n';
import { renderContext, renderDeckFixture } from './render-fixture';
import { stressDecks, stressNewTypes } from './render-stress-fixture';
import { templateBytes } from './template-fixture';

// Classic, bold and minimal deck styles (piece 3c-2).
type TextElement = Extract<SceneElement, { kind: 'text' }>;
type RectElement = Extract<SceneElement, { kind: 'rect' | 'ellipse' }>;
const isText = (e: SceneElement): e is TextElement => e.kind === 'text';
const isRect = (e: SceneElement): e is RectElement => e.kind === 'rect';
type Box = SceneElement['box'];
const overlaps = (a: Box, b: Box) =>
  Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x) > 1e-6 &&
  Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y) > 1e-6;
const onPage = (b: Box, size: PageSize) =>
  b.x >= -1e-6 &&
  b.y >= -1e-6 &&
  b.x + b.w <= size.width / 72 + 1e-6 &&
  b.y + b.h <= size.height / 72 + 1e-6;
const W = WIDE.width / 72,
  H = WIDE.height / 72;
const styled = (style?: DeckStyle, base: PresentationTheme = DEFAULT_THEME) => ({
  ...base,
  ...(style && { style }),
});
const lay = (
  page: DeckSlide,
  style?: DeckStyle,
  size: PageSize = WIDE,
  base: PresentationTheme = DEFAULT_THEME,
  section?: number,
) => layoutSlide(page, 0, 8, renderContext, styled(style, base), size, section).elements;
const find = (layout: DeckSlide['layout']) =>
  renderDeckFixture.slides.find((slide) => slide.layout === layout)!;
const fullPage = (e: SceneElement) =>
  isRect(e) &&
  Math.abs(e.box.x) < 1e-6 &&
  Math.abs(e.box.y) < 1e-6 &&
  Math.abs(e.box.w - W) < 1e-6 &&
  Math.abs(e.box.h - H) < 1e-6;
const onAccent = (theme: PresentationTheme) => color(readableOn(theme.accent, '#FFFFFF'));

beforeEach(() => setUiLanguage('zh-CN'));

describe('theme styles: drawing', () => {
  it('fills bold covers and closing slides with the accent, in a colour readable on it', () => {
    for (const layout of ['cover', 'closing'] as const) {
      const elements = lay(find(layout), 'bold');
      expect(fullPage(elements[0]), layout).toBe(true);
      expect((elements[0] as RectElement).fill).toBe(color(DEFAULT_THEME.accent));
      for (const text of elements.filter(isText))
        expect(text.color, `${layout} ${text.text}`).toBe(onAccent(DEFAULT_THEME));
    }
  });

  it('draws minimal covers without a band, with a large title', () => {
    const elements = lay(find('cover'), 'minimal');
    expect(elements.filter(isRect).some((e) => e.box.w > 0.1 * W)).toBe(false);
    const title = elements.filter(isText).find((e) => e.name === 'TrioBridge Title')!;
    expect(title.text).toBe(find('cover').title);
    expect(title.fontSize).toBeGreaterThanOrEqual(28);
    expect(title.fontSize).toBeLessThanOrEqual(44);
  });

  it('lines the footer up with the large-type block on bold, minimal, statement and section slides', () => {
    const section: DeckSlide = { title: '市场机会', layout: 'section', notes: '', sources: [] };
    const statement: DeckSlide = { title: '客户要快', layout: 'statement', notes: '', sources: [] };
    const cases: [DeckSlide, DeckStyle | undefined][] = [
      [find('cover'), 'bold'],
      [find('closing'), 'minimal'],
      [section, undefined],
      [statement, 'bold'],
    ];
    for (const [page, style] of cases) {
      const texts = lay(page, style, WIDE, DEFAULT_THEME, 1).filter(isText);
      const title = texts.find((e) => e.name === 'TrioBridge Title')!;
      const footer = texts.find((e) => e.name === 'TrioBridge Footer')!;
      expect(footer.box.x, `${page.layout} ${style}`).toBeCloseTo(title.box.x, 6);
    }
  });

  it('draws classic exactly as no style', () => {
    for (const page of renderDeckFixture.slides)
      expect(lay(page, 'classic'), page.layout).toEqual(lay(page));
  });

  it('fills bold section slides, and makes the minimal number smaller', () => {
    const page: DeckSlide = {
      title: '市场机会',
      layout: 'section',
      subtitle: '三个增长点',
      notes: '',
      sources: [],
    };
    const bold = lay(page, 'bold', WIDE, DEFAULT_THEME, 1);
    expect(fullPage(bold[0])).toBe(true);
    const texts = bold.filter(isText);
    for (const text of ['01', '市场机会', '三个增长点'])
      expect(texts.find((e) => e.text === text)?.color, text).toBe(onAccent(DEFAULT_THEME));
    const number = (style?: DeckStyle) =>
      lay(page, style, WIDE, DEFAULT_THEME, 1)
        .filter(isText)
        .find((e) => e.text === '01')!.fontSize;
    expect(number('minimal')).toBeLessThan(number());
  });

  it('marks content titles with a rule, a short bar or nothing', () => {
    const page = find('bullets');
    const marks = (style?: DeckStyle) => lay(page, style).filter((e) => e.box.y < 0.25 * H);
    expect(marks().filter((e) => e.kind === 'line')).toHaveLength(1);
    const bold = marks('bold');
    expect(bold.some((e) => e.kind === 'line')).toBe(false);
    const bars = bold.filter(isRect);
    expect(bars).toHaveLength(1);
    expect(bars[0].box.w).toBeLessThanOrEqual(0.1 * W);
    expect(marks('minimal').filter((e) => e.kind === 'line' || isRect(e))).toEqual([]);
  });

  it('tints metric cards more strongly in bold and more lightly in minimal', () => {
    // A card is the largest rectangle (bold also draws a small bar under the title).
    const fill = (style?: DeckStyle) =>
      lay(find('metrics'), style)
        .filter(isRect)
        .sort((a, b) => b.box.w * b.box.h - a.box.w * a.box.h)[0].fill;
    const { accent, background } = DEFAULT_THEME;
    expect(fill()).toBe(tint(accent, background, 0.08));
    expect(fill('bold')).toBe(tint(accent, background, 0.16));
    expect(fill('minimal')).toBe(tint(accent, background, 0.04));
  });

  it("keeps a slide's own background visible on a bold cover", () => {
    const page: DeckSlide = {
      ...find('cover'),
      background: { kind: 'solid', color: '#204060' },
    };
    expect(lay(page, 'bold').some(fullPage)).toBe(false);
  });

  it('keeps bold text readable on a dark theme accent', () => {
    const dark = builtInThemes()[1];
    const elements = lay(find('cover'), 'bold', WIDE, dark);
    const title = elements.filter(isText).find((e) => e.name === 'TrioBridge Title')!;
    expect(contrast('#' + title.color, dark.accent)).toBeGreaterThanOrEqual(4.5);
  });

  describe('inside a template', () => {
    let template: TemplateArt;
    beforeAll(async () => {
      template = (await readTemplateArt(
        new Blob([await templateBytes({ art: true, section: true })]),
      ))!;
    });
    it("keeps the template's own cover and section layouts unfilled", () => {
      const framed = { ...DEFAULT_THEME, frame: template.frame, style: 'bold' as const };
      for (const page of [find('cover'), { ...find('cover'), layout: 'section' as const }]) {
        const elements = layoutSlide(page, 0, 8, renderContext, framed, WIDE, 1).elements;
        expect(elements.some(fullPage), page.layout).toBe(false);
      }
    });
  });

  for (const style of ['bold', 'minimal'] as const)
    it(`keeps every slide on the page, titled and without overlapping text (${style})`, () => {
      const decks = [
        { language: 'zh-CN' as const, deck: stressDecks.zh },
        { language: 'zh-CN' as const, deck: stressNewTypes.zh },
        { language: 'en' as const, deck: stressNewTypes.en },
      ];
      for (const { language, deck } of decks) {
        setUiLanguage(language);
        for (const size of [WIDE, STANDARD])
          deck.slides.forEach((page, i) => {
            const where = `${page.layout} ${i} at ${size.width}`;
            const elements = layoutSlide(
              page,
              i,
              deck.slides.length,
              renderContext,
              styled(style),
              size,
              sectionNumber(deck.slides, i),
            ).elements;
            for (const e of elements) expect(onPage(e.box, size), `${where} ${e.kind}`).toBe(true);
            const texts = elements.filter(isText);
            texts.forEach((a, j) =>
              texts
                .slice(j + 1)
                .forEach((b) =>
                  expect(overlaps(a.box, b.box), `${where}: ${a.text} / ${b.text}`).toBe(false),
                ),
            );
            expect(
              texts.some((e) => e.name === 'TrioBridge Title' && e.text === page.title),
              where,
            ).toBe(true);
          });
      }
    });

  it('refuses an unknown style', async () => {
    await expect(
      renderDeck(renderDeckFixture, renderContext, {
        ...DEFAULT_THEME,
        style: 'loud' as unknown as DeckStyle,
      }),
    ).rejects.toThrow('演示稿主题无效');
  });
});

describe('theme styles: presets', () => {
  const valid = {
    name: '测试',
    font: 'Arial',
    headingFont: 'Georgia',
    accent: '#245887',
    secondary: '#728DA2',
    ink: '#172F49',
    background: '#FFFFFF',
  };

  it('gives each quick theme its style', () => {
    expect(builtInThemes().map((theme) => theme.style)).toEqual(['classic', 'bold', 'minimal']);
    expect([STYLE_LABELS.classic, STYLE_LABELS.bold, STYLE_LABELS.minimal]).toEqual([
      '经典',
      '醒目',
      '简约',
    ]);
    setUiLanguage('en');
    expect(STYLE_LABELS.bold).toBe('Bold');
  });

  it('keeps a valid style, leaves none when absent and refuses others', () => {
    expect(validatedTheme({ ...valid, style: 'bold' }).style).toBe('bold');
    expect('style' in validatedTheme(valid)).toBe(false);
    expect(() => validatedTheme({ ...valid, style: 'loud' })).toThrow();
  });

  it('accepts suggested themes that differ only in style, and refuses a misspelt one', () => {
    const themes = (['classic', 'bold', 'minimal'] as const).map((style, i) => ({
      ...valid,
      name: `主题${i}`,
      style,
    }));
    expect(parseThemes(JSON.stringify({ themes })).map((theme) => theme.style)).toEqual([
      'classic',
      'bold',
      'minimal',
    ]);
    expect(() =>
      parseThemes(
        JSON.stringify({ themes: [...themes.slice(0, 2), { ...themes[2], style: 'loud' }] }),
      ),
    ).toThrow();
  });
});
