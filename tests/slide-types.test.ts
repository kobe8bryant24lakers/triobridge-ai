import { afterEach, beforeAll, beforeEach, describe, expect, it } from 'vitest';
import { deckSystem, fieldLimits, LAYOUT_LABELS, parseDeck } from '../src/presentation/content';
import { setUiLanguage } from '../src/i18n';
import { DEFAULT_THEME, renderDeck, STANDARD, WIDE } from '../src/presentation/render';
import { PptxWorkingCopy } from '../src/presentation/pptx-editor';
import { bytes64 } from '../src/presentation/package-xml';
import { readableOn } from '../src/presentation/design-themes';
import {
  color,
  layoutSlide,
  textUnits,
  sectionNumber,
  type SceneElement,
} from '../src/presentation/slide-scene';
import type { DeckSlide, PageSize } from '../src/presentation/types';
import { renderContext } from './render-fixture';
import { stressNewTypes } from './render-stress-fixture';
import { readTemplateArt, type TemplateArt } from '../src/presentation/template-art';
import { templateBytes } from './template-fixture';

type TextElement = Extract<SceneElement, { kind: 'text' }>;
const isText = (element: SceneElement): element is TextElement => element.kind === 'text';
type Box = SceneElement['box'];
const overlaps = (a: Box, b: Box) =>
  Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x) > 1e-6 &&
  Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y) > 1e-6;
const inside = (inner: Box, outer: Box) =>
  inner.x >= outer.x - 1e-6 &&
  inner.y >= outer.y - 1e-6 &&
  inner.x + inner.w <= outer.x + outer.w + 1e-6 &&
  inner.y + inner.h <= outer.y + outer.h + 1e-6;
const pageBox = (size: PageSize): Box => ({ x: 0, y: 0, w: size.width / 72, h: size.height / 72 });
const lay = (page: DeckSlide, size: PageSize = WIDE, section?: number) =>
  layoutSlide(page, 1, 8, renderContext, DEFAULT_THEME, size, section).elements;
const slide = (layout: DeckSlide['layout'], title: string): DeckSlide => ({
  title,
  layout,
  notes: '',
  sources: [],
});

// Statement, agenda, section and comparison slides (piece 3c-1).
const parse = (slide: Record<string, unknown>) =>
  parseDeck(
    JSON.stringify({ title: '复盘', slides: [{ notes: '', sources: [], ...slide }] }),
    renderContext,
  ).slides[0];
const options = (count: number, points = 2, length = 10) =>
  Array.from({ length: count }, (_, i) => ({
    heading: `方案${i + 1}`,
    bullets: Array.from({ length: points }, (_, j) => `要点${i}${j}`.padEnd(length, '点')),
  }));

beforeEach(() => setUiLanguage('zh-CN'));
afterEach(() => setUiLanguage('zh-CN'));

describe('new slide types: parsing', () => {
  it('reads statement, agenda, section and comparison slides', () => {
    expect(
      parse({ title: '客户最在意响应速度', layout: 'statement', subtitle: '——客户访谈' }),
    ).toEqual({
      title: '客户最在意响应速度',
      layout: 'statement',
      subtitle: '——客户访谈',
      notes: '',
      sources: [],
    });
    expect(parse({ title: '一句话结论', layout: 'statement' }).subtitle).toBeUndefined();
    expect(
      parse({ title: '今天的内容', layout: 'agenda', bullets: ['背景', '方案'] }).bullets,
    ).toEqual(['背景', '方案']);
    expect(parse({ title: '市场机会', layout: 'section' }).layout).toBe('section');
    expect(parse({ title: '市场机会', layout: 'section', subtitle: '三个增长点' }).subtitle).toBe(
      '三个增长点',
    );
    const comparison = parse({
      title: '选方案二',
      layout: 'comparison',
      columns: options(3),
      recommended: 1,
    });
    expect(comparison.columns).toHaveLength(3);
    expect(comparison.recommended).toBe(1);
  });

  it('holds agenda and comparison slides to their limits', () => {
    const agenda = (bullets: string[]) => () => parse({ title: '内容', layout: 'agenda', bullets });
    expect(agenda(['只有一项'])).toThrow();
    expect(agenda(Array.from({ length: 7 }, (_, i) => `第${i}部分`))).toThrow();
    // Short enough for six rows at a readable size under a two-line title.
    expect(agenda(['背景', '甲'.repeat(31)])).toThrow();
    expect(agenda(Array.from({ length: 6 }, () => '甲'.repeat(30)))).not.toThrow();
    const compare =
      (columns: unknown, extra: Record<string, unknown> = {}) =>
      () =>
        parse({ title: '比较', layout: 'comparison', columns, ...extra });
    expect(compare(options(1))).toThrow();
    expect(compare(options(4))).toThrow();
    expect(compare(options(2, 4))).toThrow();
    // Short enough for three cards of three points each.
    expect(compare(options(2, 1, 31))).toThrow();
    expect(compare([{ heading: '甲'.repeat(21), bullets: ['一'] }, ...options(1)])).toThrow();
    expect(compare(options(3, 3, 30))).not.toThrow();
    for (const recommended of [2, -1, 0.5, '1'])
      expect(compare(options(2), { recommended }), String(recommended)).toThrow();
  });

  it('measures agenda items and comparison text by width, so English gets its share', () => {
    // About 30 Chinese or 50 English characters for items and points, 20 or 35 for headings.
    expect(
      parse({
        title: 'Today',
        layout: 'agenda',
        bullets: ['How the market and customers changed', 'Three priorities for next quarter'],
      }).bullets,
    ).toHaveLength(2);
    const point = 'Lowest cost, and live within three months of approval'; // 53 characters
    expect(point).toHaveLength(53);
    const english = parse({
      title: 'Pick one',
      layout: 'comparison',
      columns: [
        { heading: 'Regional service centres', bullets: [point] },
        { heading: 'One central help desk', bullets: ['Slower'] },
      ],
    });
    expect(english.columns![0].heading).toBe('Regional service centres');
    const agenda = (item: string) => () =>
      parse({ title: 'Today', layout: 'agenda', bullets: ['Context', item] });
    expect(agenda('x'.repeat(54))).toThrow(/agenda|目录/i);
    expect(agenda('甲'.repeat(31))).toThrow();
    expect(() =>
      parse({
        title: 'Pick one',
        layout: 'comparison',
        columns: [
          // 37 letters: about 20.7 em, past the 20 em budget though within 40 characters.
          { heading: 'x'.repeat(37), bullets: ['One'] },
          { heading: 'B', bullets: ['Two'] },
        ],
      }),
    ).toThrow();
  });

  it('allows a recommendation only on comparison slides, and only their own fields', () => {
    expect(() =>
      parse({ title: '要点', layout: 'bullets', bullets: ['一'], recommended: 0 }),
    ).toThrow();
    expect(() => parse({ title: '观点', layout: 'statement', bullets: ['一'] })).toThrow();
    expect(() => parse({ title: '章节', layout: 'section', columns: options(2) })).toThrow();
  });

  it('gives each new layout its limits for editing and refinement', () => {
    // Character caps, and width budgets (CJK characters) where rows and cards must fit.
    expect(fieldLimits('agenda')).toMatchObject({ bullet: 60, bullets: 6, width: { bullet: 30 } });
    expect(fieldLimits('comparison')).toMatchObject({
      heading: 40,
      columnBullet: 60,
      columnBullets: 3,
      columns: 3,
      width: { heading: 20, columnBullet: 30 },
    });
    expect(fieldLimits('bullets')).toEqual({
      bullet: 130,
      bullets: 5,
      heading: 32,
      columnBullet: 100,
      columnBullets: 4,
      columns: 2,
      width: {},
    });
  });

  it('names the new layouts in both languages and describes them to the model', () => {
    expect([LAYOUT_LABELS.statement, LAYOUT_LABELS.agenda, LAYOUT_LABELS.section]).toEqual([
      '观点',
      '目录',
      '章节页',
    ]);
    expect(LAYOUT_LABELS.comparison).toBe('方案对比');
    setUiLanguage('en');
    expect([LAYOUT_LABELS.statement, LAYOUT_LABELS.section, LAYOUT_LABELS.comparison]).toEqual([
      'Statement',
      'Section divider',
      'Comparison',
    ]);
    for (const language of ['en', 'zh-CN'] as const) {
      setUiLanguage(language);
      const prompt = deckSystem(8);
      for (const word of ['statement', 'agenda', 'section', 'comparison', 'recommended'])
        expect(prompt, `${language} ${word}`).toContain(word);
    }
  });
});

describe('new slide types: layout', () => {
  const accent = color(readableOn(DEFAULT_THEME.background, DEFAULT_THEME.accent));

  it('numbers section slides in deck order, and again after a move', () => {
    const deck = [
      slide('cover', '封面'),
      slide('section', '甲'),
      slide('bullets', '要点'),
      slide('section', '乙'),
    ];
    expect(deck.map((_, i) => sectionNumber(deck, i))).toEqual([undefined, 1, undefined, 2]);
    const moved = [deck[0], deck[3], deck[2], deck[1]];
    expect(Object.fromEntries(moved.map((s, i) => [s.title, sectionNumber(moved, i)]))).toEqual({
      封面: undefined,
      乙: 1,
      要点: undefined,
      甲: 2,
    });
  });

  for (const language of ['zh', 'en'] as const)
    it(`keeps every new type on the page, with one title and no overlapping text (${language})`, () => {
      setUiLanguage(language === 'zh' ? 'zh-CN' : 'en');
      const deck = stressNewTypes[language];
      // The stress deck sits exactly at the parse limits.
      expect(() => parseDeck(JSON.stringify(deck), renderContext)).not.toThrow();
      for (const size of [WIDE, STANDARD])
        deck.slides.forEach((page, i) => {
          const where = `${page.layout} ${i} at ${size.width}`;
          const elements = lay(page, size, page.layout === 'section' ? 1 : undefined);
          for (const e of elements)
            expect(inside(e.box, pageBox(size)), `${where} ${e.kind}`).toBe(true);
          const texts = elements.filter(isText);
          texts.forEach((a, j) =>
            texts
              .slice(j + 1)
              .forEach((b) =>
                expect(overlaps(a.box, b.box), `${where}: ${a.text} / ${b.text}`).toBe(false),
              ),
          );
          expect(
            texts.filter((e) => e.name === 'TrioBridge Title').map((e) => e.text),
            where,
          ).toEqual([page.title]);
          if (page.layout === 'statement' || page.layout === 'section')
            expect(
              elements.some((e) => e.kind === 'line'),
              where,
            ).toBe(false);
        });
    });

  it('shows the section number in the accent colour, never as the title', () => {
    const page = { ...slide('section', '市场机会'), subtitle: '三个增长点' };
    const number = lay(page, WIDE, 3)
      .filter(isText)
      .find((e) => e.text === '03');
    expect(number?.color).toBe(accent);
    expect(number?.name).not.toBe('TrioBridge Title');
    // Drawn alone, without a number, the slide still draws its name and subtitle.
    const alone = lay(page).filter(isText);
    expect(alone.some((e) => /^\d+$/.test(e.text))).toBe(false);
    expect(alone.map((e) => e.text)).toEqual(expect.arrayContaining(['市场机会', '三个增长点']));
  });

  it('numbers agenda rows in the accent colour, with every item at one size', () => {
    const items = ['背景', '现状与问题', '方案', '计划与分工'];
    const texts = lay({ ...slide('agenda', '今天的内容'), bullets: items }).filter(isText);
    const numbers = texts.filter((e) => /^\d\d$/.test(e.text));
    expect(numbers.map((e) => e.text)).toEqual(['01', '02', '03', '04']);
    for (const number of numbers) {
      expect(number.color).toBe(accent);
      expect(number.name).not.toBe('TrioBridge Title');
    }
    const rows = texts.filter((e) => items.includes(e.text));
    expect(rows).toHaveLength(4);
    expect(new Set(rows.map((e) => e.fontSize)).size).toBe(1);
  });

  it('draws comparison cards of one height and marks the recommended one', () => {
    const page: DeckSlide = {
      ...slide('comparison', '选方案二'),
      columns: ['自建', '采购', '外包'].map((heading) => ({
        heading,
        bullets: ['成本', '周期'],
      })),
      recommended: 1,
    };
    const cardsOf = (elements: SceneElement[]) =>
      elements
        .filter((e): e is Extract<SceneElement, { kind: 'rect' | 'ellipse' }> => e.kind === 'rect')
        .sort((a, b) => b.box.w * b.box.h - a.box.w * a.box.h)
        .slice(0, 3)
        .sort((a, b) => a.box.x - b.box.x);
    const elements = lay(page);
    const cards = cardsOf(elements);
    expect(new Set(cards.map((card) => card.box.h.toFixed(6))).size).toBe(1);
    expect(cards[0].fill).toBe(cards[2].fill);
    expect(cards[1].fill).not.toBe(cards[0].fill);
    const tag = elements.filter(isText).find((e) => e.text === '推荐')!;
    expect(tag.name).not.toBe('TrioBridge Title');
    expect(tag.box.x).toBeGreaterThanOrEqual(cards[1].box.x - 1e-6);
    expect(tag.box.x + tag.box.w).toBeLessThanOrEqual(cards[1].box.x + cards[1].box.w + 1e-6);
    const lists = elements.filter(isText).filter((e) => e.list);
    expect(lists).toHaveLength(3);
    expect(new Set(lists.map((e) => e.fontSize)).size).toBe(1);

    const plain = lay({ ...page, recommended: undefined });
    expect(plain.filter(isText).some((e) => e.text === '推荐')).toBe(false);
    expect(new Set(cardsOf(plain).map((card) => card.fill)).size).toBe(1);
    setUiLanguage('en');
    const english = lay(page)
      .filter(isText)
      .find((e) => e.text === 'Recommended')!;
    // Room for the bold label with some padding, not just its plain width.
    expect(english.box.w * 72).toBeGreaterThanOrEqual(
      textUnits('Recommended') * english.fontSize * 1.15 + 12,
    );
  });
});

describe('new slide types inside a template', () => {
  let template: TemplateArt;
  beforeAll(async () => {
    template = (await readTemplateArt(
      new Blob([await templateBytes({ art: true, section: true })]),
    ))!;
  });
  const W = 960 / 72,
    H = 540 / 72;
  const inches = (b: Box) => ({ x: b.x * W, y: b.y * H, w: b.w * W, h: b.h * H });
  const framed = () => ({ ...DEFAULT_THEME, frame: template.frame });

  it("puts a section slide in the Section Header's placeholders, in its colours", () => {
    const page = { ...slide('section', '市场机会'), subtitle: '三个增长点' };
    const texts = layoutSlide(page, 1, 5, renderContext, framed(), WIDE, 2).elements.filter(isText);
    const name = texts.find((e) => e.text === '市场机会')!,
      number = texts.find((e) => e.text === '02')!,
      subtitle = texts.find((e) => e.text === '三个增长点')!;
    const titleBox = inches(template.frame.section!.title);
    expect(inside(name.box, titleBox)).toBe(true);
    expect(inside(number.box, titleBox)).toBe(true);
    expect(inside(subtitle.box, inches(template.frame.section!.subtitle!))).toBe(true);
    expect([name.color, number.color, subtitle.color]).toEqual(['FFFFFF', 'FFFFFF', 'FFFFFF']);
    expect(name.name).toBe('TrioBridge Title');
    expect(number.name).not.toBe('TrioBridge Title');
    texts.forEach((a, j) =>
      texts.slice(j + 1).forEach((b) => expect(overlaps(a.box, b.box), a.text).toBe(false)),
    );
    for (const text of texts)
      for (const art of template.art.section.elements)
        expect(overlaps(text.box, art.box), text.text).toBe(false);
  });

  it('lays the other new types out inside the content frame', () => {
    const frame = inches(template.frame.content);
    for (const page of stressNewTypes.zh.slides.filter((s) => s.layout !== 'section'))
      for (const e of layoutSlide(page, 1, 5, renderContext, framed(), WIDE).elements)
        expect(inside(e.box, frame), `${page.layout} ${e.kind}`).toBe(true);
  });
});

describe('new slide types in the exported file', () => {
  it('reopen in the working copy with their titles', async () => {
    const deck = {
      title: '复盘',
      slides: [
        { ...slide('statement', '客户最在意响应速度'), subtitle: '——客户访谈' },
        { ...slide('agenda', '今天的内容'), bullets: ['市场机会', '执行计划'] },
        { ...slide('section', '市场机会'), subtitle: '三个增长点' },
        {
          ...slide('comparison', '选自建方案'),
          columns: [
            { heading: '自建', bullets: ['可控'] },
            { heading: '采购', bullets: ['更快'] },
          ],
          recommended: 0,
        },
      ],
    };
    const copy = new PptxWorkingCopy(bytes64(await renderDeck(deck, renderContext)));
    expect((await copy.read()).slides.map((s) => s.title)).toEqual(deck.slides.map((s) => s.title));
  });
});
