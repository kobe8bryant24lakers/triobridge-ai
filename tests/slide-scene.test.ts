import { beforeAll, describe, expect, it } from 'vitest';
import { layoutSlide, type SceneElement } from '../src/presentation/slide-scene';
import { DEFAULT_THEME, STANDARD, WIDE } from '../src/presentation/render';
import { parseDeck } from '../src/presentation/content';
import { setUiLanguage, type UiLanguage } from '../src/i18n';
import type { DeckContent, DeckSlide, MaterialContext } from '../src/presentation/types';
import { renderContext, renderDeckFixture } from './render-fixture';
import { stressDecks } from './render-stress-fixture';

const slides = renderDeckFixture.slides;
const scene = (page: DeckSlide, context: MaterialContext = renderContext) =>
  layoutSlide(page, 0, slides.length, context, DEFAULT_THEME, WIDE);
const kinds = (page: DeckSlide) => scene(page).elements.map((element) => element.kind);
const find = (layout: string) => slides.find((slide) => slide.layout === layout)!;
type TextElement = Extract<SceneElement, { kind: 'text' }>;
const isText = (element: SceneElement): element is TextElement => element.kind === 'text';
/** The fixture plus the parse-limit stress decks, each with the UI language it is read in. */
const allDecks: { name: string; deck: DeckContent; language: UiLanguage }[] = [
  { name: 'fixture', deck: renderDeckFixture, language: 'zh-CN' },
  { name: 'stress zh', deck: stressDecks.zh, language: 'zh-CN' },
  { name: 'stress en', deck: stressDecks.en, language: 'en' },
];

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

  it('no text boxes overlap and all end above the footer', () => {
    const problems: string[] = [];
    const label = (e: TextElement) => `“${e.text.slice(0, 14)}”`;
    for (const { name, deck, language } of allDecks) {
      setUiLanguage(language);
      expect(() => parseDeck(JSON.stringify(deck), renderContext)).not.toThrow();
      for (const size of [WIDE, STANDARD])
        deck.slides.forEach((page, index) => {
          const where = `${name} ${size.width}×${size.height} slide ${index + 1}`;
          const texts = layoutSlide(
            page,
            index,
            deck.slides.length,
            renderContext,
            DEFAULT_THEME,
            size,
          ).elements.filter(isText);
          texts.forEach((a, i) => {
            if (
              a.name !== 'TrioBridge Footer' &&
              a.box.y + a.box.h > (0.9 * size.height) / 72 + 1e-6
            )
              problems.push(`${where}: ${label(a)} runs into the footer`);
            for (const b of texts.slice(i + 1)) {
              const across =
                Math.min(a.box.x + a.box.w, b.box.x + b.box.w) - Math.max(a.box.x, b.box.x);
              const down =
                Math.min(a.box.y + a.box.h, b.box.y + b.box.h) - Math.max(a.box.y, b.box.y);
              if (across > 0 && down > 0 && across * down * 72 * 72 > 0.5)
                problems.push(`${where}: ${label(a)} overlaps ${label(b)}`);
            }
          });
        });
    }
    setUiLanguage('zh-CN');
    expect(problems).toEqual([]);
  });
});
