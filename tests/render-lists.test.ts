import { beforeAll, describe, expect, it } from 'vitest';
import { strFromU8, unzipSync } from 'fflate';
import { DEFAULT_THEME, WIDE, renderDeck } from '../src/presentation/render';
import { layoutSlide } from '../src/presentation/slide-scene';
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
      expect(tint?.[0]?.getAttribute('val')).toBe('28604A');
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

  it('draws and exports a point with a line break as the same bullets', async () => {
    const deck = structuredClone(renderDeckFixture);
    deck.slides[1].bullets = ['响应时间缩短到 8 小时\n满意度 88%', '新版入门指南上线'];
    const exported = paragraphs(listShape(bytes64(await renderDeck(deck, renderContext)))).map(
      words,
    );
    const drawn = layoutSlide(
      deck.slides[1],
      1,
      12,
      renderContext,
      DEFAULT_THEME,
      WIDE,
    ).elements.flatMap((e) => (e.kind === 'text' && e.list ? e.list.items : []));
    expect(drawn).toEqual(exported);
  });
});
