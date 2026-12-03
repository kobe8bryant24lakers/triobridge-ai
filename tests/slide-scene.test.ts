import { beforeAll, describe, expect, it } from 'vitest';
import { layoutSlide } from '../src/presentation/slide-scene';
import { DEFAULT_THEME, WIDE } from '../src/presentation/render';
import { setUiLanguage } from '../src/i18n';
import type { DeckSlide, MaterialContext } from '../src/presentation/types';
import { renderContext, renderDeckFixture } from './render-fixture';

const slides = renderDeckFixture.slides;
const scene = (page: DeckSlide, context: MaterialContext = renderContext) =>
  layoutSlide(page, 0, slides.length, context, DEFAULT_THEME, WIDE);
const kinds = (page: DeckSlide) => scene(page).elements.map((element) => element.kind);
const find = (layout: string) => slides.find((slide) => slide.layout === layout)!;

beforeAll(() => setUiLanguage('zh-CN'));

describe('slide scenes', () => {
  it("lays out each layout with today's elements", () => {
    expect(kinds(find('cover'))).toEqual(['rect', 'text', 'text', 'text', 'text', 'text']);
    const [band] = scene(find('cover')).elements;
    expect(band.box.x).toBe(0);
    expect(band.box.w).toBeCloseTo(0.36 * (960 / 72));
    expect(band.box.h).toBeCloseTo(7.5);
    expect(kinds(find('chart')).filter((kind) => kind === 'chart')).toHaveLength(1);
    expect(kinds(find('table')).filter((kind) => kind === 'table')).toHaveLength(1);
    expect(kinds(find('image')).filter((kind) => kind === 'image')).toHaveLength(1);
    expect(scene(find('chart')).problems).toEqual([]);
  });

  it('reports problems instead of throwing', () => {
    const missingImage = scene(find('image'), {
      ...renderContext,
      materials: [renderContext.materials[0]],
    });
    const missingTable = scene(find('table'), {
      ...renderContext,
      materials: [renderContext.materials[1]],
    });
    const badChart = scene({ ...find('chart'), chart: { ...find('chart').chart!, series: [9] } });
    const dense = structuredClone(renderContext);
    dense.materials[0].tables[1].headers = ['甲', '乙', '丙', '丁', '戊', '己'];
    dense.materials[0].tables[1].rows = Array.from({ length: 10 }, () =>
      Array(6).fill('文字'.repeat(39)),
    );
    const denseTable = scene(find('table'), dense);
    for (const result of [missingImage, missingTable, badChart, denseTable]) {
      expect(result.problems).toHaveLength(1);
    }
    for (const result of [missingImage, missingTable, badChart])
      expect(result.elements.some((element) => element.kind === 'placeholder')).toBe(true);
    expect(denseTable.problems[0]).toMatch(/表格文字过密/);
    expect(denseTable.elements.some((element) => element.kind === 'table')).toBe(true);
  });

  it('draws content the export would reject', () => {
    const crowded: DeckSlide = {
      title: '太多要点',
      layout: 'bullets',
      bullets: ['一', '二', '三', '四', '五', '很长'.repeat(70)],
      notes: '',
      sources: [],
    };
    const result = scene(crowded);
    expect(result.problems).toEqual([]);
    expect(result.elements.filter((element) => element.kind === 'ellipse')).toHaveLength(6);
  });
});
