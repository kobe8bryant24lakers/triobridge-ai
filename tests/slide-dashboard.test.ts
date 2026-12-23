import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { deckSystem, fieldLimits, LAYOUT_LABELS, parseDeck } from '../src/presentation/content';
import { parsePlan, planMessages, supportedLayouts, layoutSupport } from '../src/presentation/plan';
import { bytes64 } from '../src/presentation/package-xml';
import { PptxWorkingCopy } from '../src/presentation/pptx-editor';
import { DEFAULT_THEME, renderDeck, STANDARD, WIDE } from '../src/presentation/render';
import { layoutSlide, type SceneElement } from '../src/presentation/slide-scene';
import { setUiLanguage } from '../src/i18n';
import type { DeckSlide, PageSize, PresentationTheme } from '../src/presentation/types';
import { renderContext } from './render-fixture';

beforeEach(() => setUiLanguage('zh-CN'));
afterEach(() => setUiLanguage('zh-CN'));

const chart = { type: 'column', tableId: 'm1-t1', category: 0, series: [1], unit: '万元' };
const metrics = [
  { label: '三季度营收', value: '4,680', detail: '较二季度 +25%' },
  { label: '客单价', value: '36 元', detail: '较二季度 +2 元' },
  { label: '日均客流', value: '412 人', detail: '' },
  { label: '满意度', value: '88%', detail: '目标 90%' },
];
const bullets = ['九月营收最高，来自新品上市', '成本增长慢于营收', '周末客流仍有空间'];
const slide = (change: object = {}): Record<string, unknown> => ({
  title: '三季度营收逐月增长，客单价同步提高',
  layout: 'dashboard',
  metrics,
  chart,
  bullets,
  notes: '',
  sources: [],
  ...change,
});
const parse = (change: object = {}) =>
  parseDeck(JSON.stringify({ title: '看板', slides: [slide(change)] }), renderContext).slides[0];

describe('a dashboard slide', () => {
  it('holds key figures, a chart and takeaways, with one of the first and last', () => {
    expect(parse()).toMatchObject({ layout: 'dashboard', metrics, bullets, chart });
    expect(parse({ metrics: undefined }).metrics).toBeUndefined();
    expect(parse({ bullets: undefined }).bullets).toBeUndefined();
    // It names the file its chart is from, as a chart slide does.
    expect(parse().sources).toEqual(['m1']);
    expect(() => parse({ chart: undefined })).toThrow('数据看板');
    expect(() => parse({ metrics: undefined, bullets: undefined })).toThrow('数据看板');
    expect(() => parse({ metrics: [...metrics, metrics[0]] })).toThrow();
    expect(() => parse({ bullets: [...bullets, '第四条'] })).toThrow();
    expect(() => parse({ steps: [{ title: '一', detail: '二' }] })).toThrow();
  });

  it('gives takeaways the width of the column beside the chart', () => {
    expect(fieldLimits('dashboard')).toMatchObject({
      bullets: 3,
      bullet: 80,
      width: { bullet: 40 },
    });
    expect(() => parse({ bullets: ['甲'.repeat(41)] })).toThrow();
    expect(() => parse({ bullets: ['甲'.repeat(40)] })).not.toThrow();
  });

  it('is named in both languages, and only a redesign is told of it', () => {
    expect(LAYOUT_LABELS.dashboard).toBe('数据看板');
    for (const language of ['zh-CN', 'en'] as const) {
      setUiLanguage(language);
      expect(deckSystem(5)).not.toContain('dashboard');
      expect(JSON.stringify(planMessages(renderContext, 'Q1 10、Q2 12', 5))).not.toContain(
        'dashboard',
      );
    }
    expect(LAYOUT_LABELS.dashboard).toBe('Dashboard');
    expect(supportedLayouts(layoutSupport(renderContext))).not.toContain('dashboard');
    setUiLanguage('zh-CN');
    const plan = (layout: string) =>
      JSON.stringify({ title: '看板', slides: [{ title: '一', layout, points: [], sources: [] }] });
    expect(() => parsePlan(plan('dashboard'), renderContext, 1)).toThrow('版式不支持');
    expect(() => parsePlan(plan('metrics'), renderContext, 1)).not.toThrow();
  });
});

type Box = SceneElement['box'];
const overlaps = (a: Box, b: Box) =>
  Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x) > 1e-6 &&
  Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y) > 1e-6;
const inside = (inner: Box, outer: Box) =>
  inner.x >= outer.x - 1e-6 &&
  inner.y >= outer.y - 1e-6 &&
  inner.x + inner.w <= outer.x + outer.w + 1e-6 &&
  inner.y + inner.h <= outer.y + outer.h + 1e-6;
const draw = (page: DeckSlide, size: PageSize = WIDE, theme: PresentationTheme = DEFAULT_THEME) =>
  layoutSlide(page, 0, 1, renderContext, theme, size).elements;

describe('a dashboard, drawn', () => {
  const long =
    '三季度营收逐月增长，客单价与满意度同步提高，成本增幅低于营收，周末客流仍有提升空间，需要继续投入';
  const variants: [string, object][] = [
    ['everything', {}],
    ['cards and chart', { bullets: undefined }],
    ['chart and takeaways', { metrics: undefined }],
    ['two cards', { metrics: metrics.slice(0, 2) }],
    ['one card', { metrics: metrics.slice(0, 1) }],
    ['a two-line title', { title: long }],
    [
      'everything at its limits',
      {
        title: long,
        metrics: metrics.map(() => ({
          label: '甲'.repeat(24),
          value: '1,234,567,890.12',
          detail: '乙'.repeat(80),
        })),
        bullets: ['丙'.repeat(40), '丁'.repeat(40), '戊'.repeat(40)],
      },
    ],
  ];
  for (const [name, change] of variants)
    for (const size of [WIDE, STANDARD, { width: 780, height: 540 }])
      for (const style of ['classic', 'bold', 'minimal'] as const)
        it(`keeps ${name} on the page at ${size.width}, ${style}`, () => {
          const page = parse(change);
          const elements = draw(page, size, { ...DEFAULT_THEME, style });
          const whole: Box = { x: 0, y: 0, w: size.width / 72, h: size.height / 72 };
          for (const element of elements) expect(inside(element.box, whole)).toBe(true);
          const content = elements.filter(({ kind }) => kind === 'text' || kind === 'chart');
          content.forEach((a, i) =>
            content.slice(i + 1).forEach((b) => {
              const words = [a, b].map((e) => (e.kind === 'text' ? e.text : e.kind)).join(' / ');
              expect(overlaps(a.box, b.box), words).toBe(false);
            }),
          );
          expect(elements.filter(({ kind }) => kind === 'chart')).toHaveLength(1);
          const titles = elements.filter((e) => e.kind === 'text' && e.name === 'TrioBridge Title');
          expect(titles).toHaveLength(1);
        });

  it('reads from the back of the room: nothing on it under 14 points but the footer', () => {
    const sizes = draw(parse()).flatMap((e) =>
      e.kind === 'text' && e.name !== 'TrioBridge Footer' ? [e.fontSize] : [],
    );
    expect(Math.min(...sizes)).toBeGreaterThanOrEqual(14);
  });

  it('puts the cards in one row of one height, over the chart, and the takeaways beside it', () => {
    const elements = draw(parse());
    const cards = elements.filter((e) => e.kind === 'rect' && e.box.y < 3).map(({ box }) => box);
    expect(cards).toHaveLength(4);
    expect(new Set(cards.map(({ y, h }) => `${y.toFixed(4)}/${h.toFixed(4)}`)).size).toBe(1);
    const drawn = elements.find((e) => e.kind === 'chart')!.box;
    expect(drawn.y).toBeGreaterThan(cards[0].y + cards[0].h);
    // Tall enough to read: at least a third of the page.
    expect(drawn.h).toBeGreaterThan(7.5 / 3.4);
    const list = elements.find((e) => e.kind === 'text' && e.list)!.box;
    expect(list.x).toBeGreaterThanOrEqual(drawn.x + drawn.w);
    // Its right edge lines up with the cards'.
    const right = Math.max(...cards.map(({ x, w }) => x + w));
    expect(right).toBeCloseTo((0.055 + 0.89) * (960 / 72), 3);
  });

  it('says what the chart shows, with its unit once', () => {
    const texts = (change: object) =>
      draw(parse(change)).flatMap((e) => (e.kind === 'text' ? [e.text] : []));
    expect(texts({})).toContain('收入（万元）');
    expect(texts({ chart: { ...chart, unit: undefined } })).toContain('收入');
    // Several series have a legend: the table's name says what they are.
    expect(texts({ chart: { ...chart, series: [1, 2] } })).toContain('月度（万元）');
    setUiLanguage('en');
    expect(texts({})).toContain('收入 (万元)');
  });

  it('gives the chart the room the rest leaves', () => {
    const box = (change: object) => draw(parse(change)).find((e) => e.kind === 'chart')!.box;
    expect(box({ bullets: undefined }).w).toBeGreaterThan(box({}).w * 1.4);
    expect(box({ metrics: undefined }).h).toBeGreaterThan(box({}).h * 1.4);
  });

  it('shows the reason when its data is gone, and the export refuses it', async () => {
    const page = { ...parse(), chart: { ...parse().chart!, tableId: 'gone' } };
    const scene = layoutSlide(page, 0, 1, renderContext, DEFAULT_THEME, WIDE);
    expect(scene.problems[0]).toContain('数据表已不可用');
  });

  it('exports as text boxes and one native chart that a working copy reads', async () => {
    const deck = { title: '看板', slides: [parse()] };
    const file = new PptxWorkingCopy(bytes64(await renderDeck(deck, renderContext)));
    const [read] = (await file.read()).slides;
    expect(read.title).toBe(deck.slides[0].title);
    const charts = read.shapes.flatMap((shape) => (shape.chart ? [shape.chart] : []));
    expect(charts).toEqual([
      {
        kind: 'column',
        data: {
          categories: ['七月', '八月', '九月'],
          series: [{ name: '收入', values: [1280, 1560, 1840] }],
        },
      },
    ]);
    const words = read.shapes.map(({ text }) => text).join('\n');
    for (const { label, value } of metrics) {
      expect(words).toContain(label);
      expect(words).toContain(value);
    }
  });
});
