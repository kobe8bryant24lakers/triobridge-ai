import { beforeAll, describe, expect, it } from 'vitest';
import { strFromU8, unzipSync } from 'fflate';
import { DEFAULT_THEME, WIDE, renderDeck } from '../src/presentation/render';
import { parseDeck } from '../src/presentation/content';
import { parsePlan } from '../src/presentation/plan';
import { layoutSlide } from '../src/presentation/slide-scene';
import { onePoint } from '../src/presentation/text-width';
import { PptxWorkingCopy } from '../src/presentation/pptx-editor';
import { A, P, bytes64 } from '../src/presentation/package-xml';
import { setUiLanguage } from '../src/i18n';
import { renderContext, renderDeckFixture } from './render-fixture';

const bullets = renderDeckFixture.slides[1].bullets!;
/** The shape on slide 2 that carries bullet characters. */
function listShape(pptx: Uint8Array) {
  const xml = strFromU8(unzipSync(pptx)['ppt/slides/slide2.xml']);
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  const shapes = [...doc.getElementsByTagNameNS(P, 'sp')].filter(
    (sp) => sp.getElementsByTagNameNS(A, 'buChar').length,
  );
  expect(shapes).toHaveLength(1);
  return shapes[0];
}
const paragraphs = (shape: Element) => [...shape.getElementsByTagNameNS(A, 'p')];
const words = (p: Element) =>
  [...p.getElementsByTagNameNS(A, 't')].map((t) => t.textContent).join('');

beforeAll(() => setUiLanguage('zh-CN'));

describe('exported lists', () => {
  it('writes one bullet paragraph per point, with accent bullets and spacing between', async () => {
    const shape = listShape(bytes64(await renderDeck(renderDeckFixture, renderContext)));
    expect(shape.getElementsByTagNameNS(P, 'cNvPr')[0].getAttribute('name')).toBe(
      'TrioBridge Content',
    );
    const items = paragraphs(shape);
    expect(items.map(words)).toEqual(bullets);
    for (const p of items) {
      expect(p.getElementsByTagNameNS(A, 'buChar')).toHaveLength(1);
      const tint = p.getElementsByTagNameNS(A, 'buClr')[0]?.getElementsByTagNameNS(A, 'srgbClr');
      expect(tint?.[0]?.getAttribute('val')).toBe(DEFAULT_THEME.accent.slice(1));
    }
    expect(items.map((p) => p.getElementsByTagNameNS(A, 'spcAft').length)).toEqual([1, 1, 0]);
  });

  it('keeps one bullet per line when a working copy edits the list', async () => {
    const copy = new PptxWorkingCopy(bytes64(await renderDeck(renderDeckFixture, renderContext)));
    const snapshot = await copy.read();
    const slide = snapshot.slides[1];
    const list = slide.shapes.find((shape) => shape.text === bullets.join('\n'))!;
    expect(list?.role).toBe('body');
    await copy.apply(snapshot, {
      summary: '改写要点',
      changes: [{ slideId: slide.id, shapeId: list.id, text: '甲\n乙\n丙\n丁' }],
    });
    const saved = new Uint8Array(await (await copy.backup()).arrayBuffer());
    const reread = await new PptxWorkingCopy(saved).read();
    expect(reread.slides[1].shapes.find((shape) => shape.id === list.id)?.text).toBe(
      '甲\n乙\n丙\n丁',
    );
    const items = paragraphs(listShape(saved));
    expect(items.map(words)).toEqual(['甲', '乙', '丙', '丁']);
    for (const p of items) expect(p.getElementsByTagNameNS(A, 'buChar')).toHaveLength(1);
  });

  it('keeps a point that spans two lines as one bullet, on screen and in the file', async () => {
    const deck = structuredClone(renderDeckFixture);
    deck.slides[1].bullets = ['线上订单增长 35%\n主要来自会员复购', '新版入门指南上线'];
    const drawn = layoutSlide(
      deck.slides[1],
      1,
      12,
      renderContext,
      DEFAULT_THEME,
      WIDE,
    ).elements.flatMap((e) => (e.kind === 'text' && e.list ? e.list.items : []));
    expect(drawn).toEqual(['线上订单增长 35%，主要来自会员复购', '新版入门指南上线']);
    const exported = paragraphs(listShape(bytes64(await renderDeck(deck, renderContext)))).map(
      words,
    );
    expect(exported).toEqual(drawn);
  });
});

describe('a point as one line', () => {
  it.each([
    // What a model puts under a point is more of that point.
    ['线上订单增长 35%\n主要来自会员复购', '线上订单增长 35%，主要来自会员复购'],
    ['两个原因：\n- 价格\n- 客流', '两个原因：价格；客流'],
    ['门店扩张放缓，\n单店营收提高。', '门店扩张放缓，单店营收提高。'],
    ['Revenue rose 20%\ndriven by online orders', 'Revenue rose 20% driven by online orders'],
    ['Revenue rose 20%.\nMost came from members', 'Revenue rose 20%. Most came from members'],
    [
      'Response time fell to 8 hours\nSatisfaction 88%',
      'Response time fell to 8 hours; Satisfaction 88%',
    ],
    ['Two causes:\r\n• price\r\n• volume', 'Two causes: price; volume'],
    // A mark of its own would stand beside the slide's.
    ['• 线上订单增长', '线上订单增长'],
    ['- Online orders grew', 'Online orders grew'],
    // Left alone: a sign, a number that counts, and what is one line already.
    ['-5% 的门店亏损', '-5% 的门店亏损'],
    ['1. 梳理问题', '1. 梳理问题'],
    ['响应时间缩短到 8 小时', '响应时间缩短到 8 小时'],
    ['', ''],
  ])('%j reads %j', (given, one) => {
    expect(onePoint(given)).toBe(one);
  });

  it('is what a deck, a column and a plan keep', () => {
    const none = { materials: [], includeImages: false };
    const point = '线上订单增长 35%\n主要来自会员复购';
    const one = '线上订单增长 35%，主要来自会员复购';
    const slides = [
      { title: 'a', layout: 'bullets', bullets: [point], notes: '', sources: [] },
      {
        title: 'b',
        layout: 'twoColumn',
        columns: [
          { heading: 'x', bullets: [point] },
          { heading: 'y', bullets: ['z'] },
        ],
        notes: '',
        sources: [],
      },
    ];
    const deck = parseDeck(JSON.stringify({ title: 't', slides }), none, 2);
    expect(deck.slides[0].bullets).toEqual([one]);
    expect(deck.slides[1].columns![0].bullets).toEqual([one]);
    const plan = parsePlan(
      JSON.stringify({
        title: 't',
        slides: slides.map(({ title }) => ({
          title,
          layout: 'bullets',
          points: [point],
          sources: [],
        })),
      }),
      none,
      2,
    );
    expect(plan.slides[0].points).toEqual([one]);
  });
});
