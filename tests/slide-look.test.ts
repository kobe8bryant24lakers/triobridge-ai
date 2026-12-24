import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { setUiLanguage } from '../src/i18n';
import { builtInThemes, chartPalette, contrast } from '../src/presentation/design-themes';
import { DEFAULT_THEME, renderDeck, WIDE } from '../src/presentation/render';
import { isSlideFooter, slideFooter, slideLook } from '../src/presentation/slide-look';
import { layoutSlide } from '../src/presentation/slide-scene';
import type {
  DeckSlide,
  PresentationTheme,
  ShapeState,
  SlideState,
  ThemeColors,
} from '../src/presentation/types';
import { renderContext } from './render-fixture';

beforeEach(() => setUiLanguage('zh-CN'));
afterEach(() => setUiLanguage('zh-CN'));

const shape = (text: string, change: Partial<ShapeState> = {}): ShapeState => ({
  id: text.slice(0, 8),
  name: 'TextBox 1',
  type: 'TextBox',
  left: 40,
  top: 150,
  width: 400,
  height: 60,
  role: 'body',
  text,
  font: { name: '微软雅黑', size: 18, color: '#404040', bold: false },
  ...change,
});
const title = (color = '#1F4E79', name = '等线 Light') =>
  shape('三季度经营看板', { role: 'title', top: 30, font: { name, size: 32, color, bold: true } });
const slide = (shapes: ShapeState[], change: Partial<SlideState> = {}): SlideState => ({
  id: 's4',
  index: 3,
  title: '三季度经营看板',
  shapes,
  background: { kind: 'solid', color: '#FFFFFF' },
  ...change,
});
const office: ThemeColors = {
  accents: ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47'],
  light: '#FFFFFF',
  dark: '#000000',
};
const body = [shape('营收连续两个季度增长，成本增幅低于营收'), shape('客流 142 人')];

describe('the look of a slide', () => {
  it('takes the fonts and colours most of its words use', () => {
    const look = slideLook(
      [
        slide([
          title(),
          ...body,
          shape('+25%', { font: { name: 'Impact', size: 40, color: '#00B050', bold: true } }),
        ]),
      ],
      DEFAULT_THEME,
      office,
    );
    expect(look).toMatchObject({
      font: '微软雅黑',
      headingFont: '等线 Light',
      ink: '#404040',
      titleInk: '#1F4E79',
      background: '#FFFFFF',
      // The title's own colour; a green for growth is not the deck's accent.
      accent: '#1F4E79',
      secondary: '#ED7D31',
      palette: ['#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47'],
    });
  });

  it('takes its accent from the theme when the title is black, then from the words', () => {
    const black = [title('#262626'), ...body];
    expect(slideLook([slide(black)], DEFAULT_THEME, office).accent).toBe('#4472C4');
    const emphasis = shape('15 万元', {
      font: { name: '微软雅黑', size: 40, color: '#C00000', bold: true },
    });
    expect(slideLook([slide([...black, emphasis])], DEFAULT_THEME).accent).toBe('#C00000');
    expect(slideLook([slide(black)], DEFAULT_THEME).accent).toBe(DEFAULT_THEME.accent);
  });

  it('takes only colours it can use from the theme', () => {
    const odd = { accents: ['', 'orange', '#a5a5a5', 'x'], light: 'white', dark: '' };
    const black = [title('#262626'), ...body];
    const look = slideLook([slide(black, { background: { kind: 'master' } })], DEFAULT_THEME, odd);
    expect(look).toMatchObject({ accent: DEFAULT_THEME.accent, background: '#FFFFFF' });
    expect(look.secondary).toBeUndefined();
    expect(look.palette).toEqual(['#A5A5A5']);
  });

  it("goes by a TrioBridge slide's own colours: its file keeps Office's theme", () => {
    const own = [
      { ...title('#25362D', 'Aptos'), name: 'TrioBridge Title' },
      { ...body[0], name: 'TrioBridge Content' },
      shape('', {
        type: 'Line',
        name: 'Shape 2',
        top: 108,
        left: 52.8,
        width: 854.4,
        height: 0,
        text: undefined,
        role: undefined,
        font: undefined,
      }),
    ];
    const base = { ...DEFAULT_THEME, accent: '#8C4636', style: 'bold' as const };
    expect(slideLook([slide(own)], base, office)).toMatchObject({
      accent: '#8C4636',
      // The rule under its title says which of the deck's styles it has.
      style: 'classic',
    });
    const figure = shape('15 万元', {
      name: 'TrioBridge Content',
      font: { name: 'Aptos', size: 40, color: '#245887', bold: true },
    });
    expect(slideLook([slide([...own, figure])], base, office).accent).toBe('#245887');
    // A short bar is the bold style's; without either, the pane's own is the best guess.
    const bar = { ...own[2], type: 'GeometricShape', top: 104.8, width: 67.2, height: 6.5 };
    expect(slideLook([slide([own[0], own[1], bar])], base).style).toBe('bold');
    expect(slideLook([slide(own.slice(0, 2))], { ...base, style: 'minimal' }).style).toBe(
      'minimal',
    );
  });

  it('gives a slide of a new deck the chart colours the deck has', () => {
    const own = [
      { ...title(DEFAULT_THEME.ink, 'Aptos'), name: 'TrioBridge Title' },
      {
        ...body[0],
        name: 'TrioBridge Content',
        font: { ...body[0].font!, color: DEFAULT_THEME.ink },
      },
    ];
    expect(chartPalette(slideLook([slide(own)], DEFAULT_THEME, office))).toEqual(
      chartPalette(DEFAULT_THEME),
    );
    // Also when the pane has since been set to another look, for another deck.
    expect(chartPalette(slideLook([slide(own)], builtInThemes()[2], office))).toEqual(
      chartPalette(DEFAULT_THEME),
    );
    // A deck whose accent was picked shares the ink, and the pane still has that accent.
    const picked = { ...DEFAULT_THEME, accent: '#8C4636' };
    expect(slideLook([slide(own)], picked, office).accent).toBe('#8C4636');
  });

  it('keeps a deck green that was made when new decks were', async () => {
    // Up to v0.18.0. A slide of words has the deck's ink on it and none of its accent.
    const then: PresentationTheme = {
      font: 'Aptos',
      accent: '#28604A',
      ink: '#25362D',
      background: '#FAFCF9',
    };
    const plain = [
      { ...title(then.ink, 'Aptos'), name: 'TrioBridge Title' },
      {
        ...body[0],
        name: 'TrioBridge Content',
        font: { ...body[0].font!, name: 'Aptos', color: then.ink },
      },
    ];
    // Whatever the pane is set to, and whether or not PowerPoint tells the slide's background.
    for (const base of [DEFAULT_THEME, builtInThemes()[2]])
      for (const background of [
        { kind: 'solid' as const, color: then.background },
        { kind: 'master' as const },
      ]) {
        const look = slideLook([slide(plain, { background })], base, office);
        expect(look).toMatchObject({ accent: then.accent, ink: then.ink, font: 'Aptos' });
        expect(chartPalette(look)).toEqual([
          then.accent,
          '#6F94A8',
          '#C59B53',
          '#937A9B',
          '#9AAB75',
          '#C88176',
        ]);
      }
    // The same ink on a slide made elsewhere says nothing.
    const stranger = plain.map((s) => ({ ...s, name: 'TextBox 1' }));
    expect(slideLook([slide(stranger)], DEFAULT_THEME).accent).toBe(DEFAULT_THEME.accent);
  });

  it("puts no rule of its own under a stranger's title", () => {
    expect(slideLook([slide([title(), ...body])], { ...DEFAULT_THEME, style: 'bold' }).style).toBe(
      'minimal',
    );
  });

  it('leaves out what PowerPoint could not name', () => {
    const vague = [
      shape('标题', { role: 'title', font: { name: '+mj-lt', size: 30, color: null, bold: null } }),
      shape('混合字体的正文', { font: { name: null, size: null, color: null, bold: null } }),
      shape('短', { font: { name: '+mn-ea', size: 18, color: '#404040', bold: false } }),
    ];
    const look = slideLook([slide(vague)], DEFAULT_THEME);
    expect(look.font).toBe(DEFAULT_THEME.font);
    expect(look.headingFont).toBe(DEFAULT_THEME.font);
    expect(look.ink).toBe('#404040');
    expect(look.titleInk).toBeUndefined();
  });

  it('knows a dark page by its light words when the background is the master’s', () => {
    const master = { background: { kind: 'master' as const } };
    const light = body.map((s) => ({ ...s, font: { ...s.font!, color: '#F2F2F2' } }));
    const dark = slideLook([slide([title('#FFD966'), ...light], master)], DEFAULT_THEME, {
      ...office,
      dark: '#14202E',
    });
    expect(dark).toMatchObject({ background: '#14202E', ink: '#F2F2F2', accent: '#FFD966' });
    // Without the theme's colours it still isn't light on white.
    const guess = slideLook([slide([title('#FFFFFF'), ...light], master)], DEFAULT_THEME);
    expect(contrast(guess.background, guess.ink)).toBeGreaterThan(4.5);
    expect(contrast(guess.background, '#FFFFFF')).toBeGreaterThan(4.5);
    expect(slideLook([slide([title(), ...body], master)], DEFAULT_THEME).background).toBe(
      '#FFFFFF',
    );
  });

  it('keeps a gradient, and never leaves words the background hides', () => {
    const gradient = { kind: 'gradient' as const, from: '#EEF4FA', to: '#D8E6F3' };
    expect(
      slideLook([slide([title(), ...body], { background: gradient })], DEFAULT_THEME),
    ).toMatchObject({ background: '#EEF4FA', fill: gradient });
    const odd = slideLook(
      [slide([title(), ...body], { background: { kind: 'solid', color: '#383838' } })],
      DEFAULT_THEME,
    );
    expect(contrast(odd.background, odd.ink)).toBeGreaterThan(4.5);
  });

  it('is a theme the export takes', async () => {
    const page: DeckSlide = {
      title: '一',
      layout: 'bullets',
      bullets: ['二'],
      notes: '',
      sources: [],
    };
    const look = slideLook([slide([title(), ...body])], DEFAULT_THEME, office);
    await expect(
      renderDeck({ title: '重做', slides: [page] }, renderContext, { ...look, footer: '' }),
    ).resolves.toBeTruthy();
  });
});

describe('the last line of a slide', () => {
  const low = (text: string, change: Partial<ShapeState> = {}) =>
    shape(text, {
      top: 500,
      height: 20,
      font: { name: 'Arial', size: 10, color: '#888888', bold: false },
      ...change,
    });

  it.each([
    ['its place and size', low('来源：门店收银系统'), true],
    [
      'the name Windows and Mac give it',
      shape('2026', { name: 'Slide Number Placeholder 5' }),
      true,
    ],
    ['its Chinese name', shape('4', { name: '灯片编号占位符 3' }), true],
    ['its role', shape('内部资料', { role: 'footer' }), true],
    [
      'large words at the bottom',
      low('结论：继续投入', { font: { name: 'Arial', size: 24, color: '#000000', bold: true } }),
      false,
    ],
    [
      'small words in the middle',
      shape('口径：含外卖', { font: { name: 'Arial', size: 10, color: '#888888', bold: false } }),
      false,
    ],
  ])('is known by %s', (_, item, footer) => {
    expect(isSlideFooter(item, WIDE)).toBe(footer);
  });

  it('keeps words of its own, not a number, a date or a reminder', () => {
    const last = (...shapes: ShapeState[]) => slideFooter(slide([title(), ...shapes]), WIDE);
    expect(last(low('来源：门店收银系统'), low('4', { left: 900 }))).toBe('来源：门店收银系统');
    expect(last(low('内部资料'), low('来源：收银系统', { left: 400 }))).toBe(
      '内部资料 · 来源：收银系统',
    );
    for (const text of ['4', '4 / 12', '第 4 页', '2026-12-22', '2026年12月', '12/22/2026'])
      expect(last(low(text)), text).toBeUndefined();
    expect(last(low('请核对内容与数据'), low('1 / 5'))).toBeUndefined();
    expect(last(low('Verify the content and data'))).toBeUndefined();
    expect(last()).toBeUndefined();
  });
});

describe('a slide that joins a presentation', () => {
  const page: DeckSlide = {
    title: '一',
    layout: 'bullets',
    bullets: ['二'],
    notes: '讲稿',
    sources: [],
  };
  const draw = (change: Partial<DeckSlide>, footer?: string) => {
    const scene = layoutSlide(
      { ...page, ...change },
      0,
      2,
      renderContext,
      { ...DEFAULT_THEME, footer },
      WIDE,
    );
    return {
      notes: scene.notes,
      last: scene.elements.flatMap((e) =>
        e.kind === 'text' && e.name === 'TrioBridge Footer' ? [e.text] : [],
      ),
    };
  };

  it('keeps the footer it is given, with no number and no reminder', () => {
    expect(draw({}).last).toEqual(['请核对内容与数据', '1 / 2']);
    expect(draw({}, '').last).toEqual([]);
    expect(draw({}, '来源：收银系统').last).toEqual(['来源：收银系统']);
    expect(draw({ sources: ['m1'] }, '内部资料').last).toEqual(['内部资料 · 来源：经营数据.xlsx']);
    // Its notes don't say it has no source: that is the slide it was made from.
    expect(draw({}, '').notes).toBe('讲稿');
    expect(draw({ sources: ['m1'] }, '').notes).toContain('经营数据.xlsx');
    expect(draw({}).notes).toContain('未引用素材');
  });

  it('refuses a footer that is no line', async () => {
    await expect(
      renderDeck({ title: 'x', slides: [page] }, renderContext, {
        ...DEFAULT_THEME,
        footer: '长'.repeat(301),
      }),
    ).rejects.toThrow('主题无效');
  });
});
