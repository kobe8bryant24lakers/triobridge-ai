import { beforeAll, describe, expect, it } from 'vitest';
import {
  fitList,
  layoutSlide,
  lineCount,
  listHeight,
  tint,
  titleFit,
  type SceneElement,
} from '../src/presentation/slide-scene';
import { DEFAULT_THEME, STANDARD, WIDE } from '../src/presentation/render';
import { chartPalette, readableOn } from '../src/presentation/design-themes';
import { parseDeck } from '../src/presentation/content';
import { setUiLanguage, type UiLanguage } from '../src/i18n';
import type { DeckContent, DeckSlide, MaterialContext } from '../src/presentation/types';
import { renderContext, renderDeckFixture } from './render-fixture';
import { stressDecks } from './render-stress-fixture';
import { readTemplateArt, type TemplateArt } from '../src/presentation/template-art';
import { templateBytes } from './template-fixture';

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
    for (const layout of ['cover', 'closing']) {
      // The accent band, title, subtitle, sources and page number; no “01” or “END”.
      expect(kinds(find(layout))).toEqual(['rect', 'text', 'text', 'text', 'text']);
      const texts = scene(find(layout))
        .elements.filter(isText)
        .map((e) => e.text);
      expect(texts).not.toContain('01');
      expect(texts).not.toContain('END');
    }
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
    expect(result.elements.filter(isText).find((e) => e.list)?.list?.items).toHaveLength(6);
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

describe('lists', () => {
  const lists = (page: DeckSlide, size = WIDE) =>
    layoutSlide(page, 1, 12, renderContext, DEFAULT_THEME, size)
      .elements.filter(isText)
      .filter((e) => e.list);

  it('lays out bullets as one list in the middle of its area, with accent bullets', () => {
    const page = find('bullets');
    const [list, ...others] = lists(page);
    expect(others).toEqual([]);
    expect(list.list).toMatchObject({
      items: page.bullets,
      color: DEFAULT_THEME.accent.slice(1),
    });
    expect(list.text).toBe(page.bullets!.join('\n'));
    expect([list.valign, list.name]).toEqual(['middle', 'TrioBridge Content']);
    expect(list.list!.space).toBe(Math.round(0.5 * list.fontSize));
    expect(list.list!.indent).toBe(Math.round(0.9 * list.fontSize));
    expect(kinds(page)).not.toContain('ellipse');
  });

  it('pairs column lists at the top with one font size', () => {
    for (const page of [stressDecks.zh.slides[2], stressDecks.zh.slides[3]]) {
      const found = lists(page);
      expect(found.map((e) => e.valign)).toEqual(['top', 'top']);
      expect(found[0].fontSize).toBe(found[1].fontSize);
    }
    const two = layoutSlide(find('twoColumn'), 1, 12, renderContext, DEFAULT_THEME, WIDE);
    const headings = two.elements
      .filter(isText)
      .filter((e) => e.text === '现状' || e.text === '下一步');
    const columns = two.elements.filter(isText).filter((e) => e.list);
    headings.forEach((heading, i) =>
      expect(columns[i].box.y).toBeGreaterThanOrEqual(heading.box.y + heading.box.h),
    );
  });

  it('centers paired lists as one block with their rows aligned at the top', () => {
    const page = slides.find((s) => s.arrangement === 'bulletsInColumns')!;
    for (const size of [WIDE, STANDARD]) {
      const h = size.height / 72;
      const { elements } = layoutSlide(page, 2, 12, renderContext, DEFAULT_THEME, size);
      const rule = elements.find((e) => e.kind === 'line')!;
      const [left, right] = elements.filter(isText).filter((e) => e.list);
      expect(left.box.y).toBe(right.box.y);
      const top = rule.box.y + 0.07 * h,
        bottom = 0.83 * h;
      const tallest =
        Math.max(...[left, right].map((e) => listHeight(e.list!.items, e.box.w * 72, e.fontSize))) /
        72;
      expect(Math.abs(left.box.y - top - (bottom - top - tallest) / 2) * 72).toBeLessThanOrEqual(
        0.5,
      );
      expect(left.box.y + left.box.h).toBeCloseTo(bottom, 9);
    }
  });

  it('centers two columns, headings and lists together', () => {
    const page = find('twoColumn');
    for (const size of [WIDE, STANDARD]) {
      const h = size.height / 72;
      const { elements } = layoutSlide(page, 3, 12, renderContext, DEFAULT_THEME, size);
      const rule = elements.find((e) => e.kind === 'line')!;
      const texts = elements.filter(isText);
      const headings = texts.filter((e) => e.text === '现状' || e.text === '下一步');
      const columns = texts.filter((e) => e.list);
      expect(headings[0].box.y).toBe(headings[1].box.y);
      columns.forEach((list) => expect(list.box.y).toBeCloseTo(headings[0].box.y + 0.13 * h, 9));
      const top = rule.box.y + 0.07 * h,
        bottom = 0.83 * h;
      const block =
        0.13 * h +
        Math.max(...columns.map((e) => listHeight(e.list!.items, e.box.w * 72, e.fontSize))) / 72;
      expect(
        Math.abs(headings[0].box.y - top - (bottom - top - block) / 2) * 72,
      ).toBeLessThanOrEqual(0.5);
    }
  });

  it('centers the bullets beside an image', () => {
    const page = slides.find((s) => s.layout === 'image' && s.bullets?.length)!;
    expect(lists(page).map((e) => e.valign)).toEqual(['middle']);
  });

  it('sizes a list to its content within its range', () => {
    const area = [0.86 * 960, 0.56 * 540] as const;
    expect(fitList(['响应时间缩短到 8 小时'], ...area, 20, 28)).toBe(28);
    const long = stressDecks.zh.slides[1].bullets!;
    const short = ['响应时间缩短到 8 小时', '新版入门指南上线'];
    expect(fitList(long, ...area, 20, 28)).toBeLessThan(fitList(short, ...area, 20, 28));
    expect(fitList(long, ...area, 20, 28)).toBeGreaterThanOrEqual(20);
    expect(fitList(long, 0.86 * 720, 0.56 * 540, 20, 28, 0.75)).toBeGreaterThanOrEqual(20);
  });
});

describe('line estimate', () => {
  it('breaks Chinese anywhere and fills each line', () => {
    expect(lineCount('文'.repeat(64), 24, 0.9 * 854.4)).toBe(2);
    expect(lineCount('文'.repeat(71), 24, 854.4)).toBe(3);
    expect(lineCount('第一行\n第二行', 20, 400)).toBe(2);
  });

  it('moves English words to the next line whole', () => {
    expect(lineCount('Customer response time f', 23, 400)).toBe(1);
    expect(lineCount('Customer response time f', 23, 160.8)).toBe(3);
    expect(lineCount('x'.repeat(30), 10, 100)).toBe(2);
  });

  it('counts a space as half a letter', () => {
    // Eight words of 2.24 em with 0.28 em spaces need 19.88 em: one line of 20 em.
    expect(lineCount('word '.repeat(8).trim(), 10, 200)).toBe(1);
  });
});

describe('metric cards', () => {
  const metricSlides = [
    find('metrics'),
    stressDecks.zh.slides[4],
    stressDecks.zh.slides[5],
    stressDecks.en.slides[4],
  ];
  const within = (inner: SceneElement['box'], outer: SceneElement['box']) =>
    inner.x >= outer.x - 1e-9 &&
    inner.x + inner.w <= outer.x + outer.w + 1e-9 &&
    inner.y >= outer.y - 1e-9 &&
    inner.y + inner.h <= outer.y + outer.h + 1e-9;

  it('mixes a share of one colour into another', () => {
    expect(tint('#000000', '#FFFFFF', 0.5)).toBe('808080');
    expect(tint('28604A', 'FAFCF9', 0)).toBe('FAFCF9');
  });

  it('puts each metric on a tinted card of one shared height, centered as a row', () => {
    for (const page of metricSlides)
      for (const size of [WIDE, STANDARD]) {
        const h = size.height / 72;
        const { elements } = layoutSlide(page, 4, 12, renderContext, DEFAULT_THEME, size);
        const rule = elements.find((e) => e.kind === 'line')!;
        const cards = elements.filter((e) => e.kind === 'rect');
        expect(cards).toHaveLength(page.metrics!.length);
        for (const card of cards) {
          expect(card.kind === 'rect' && card.fill).toBe(
            tint(DEFAULT_THEME.accent, DEFAULT_THEME.background, 0.08),
          );
          expect(card.box.h).toBeCloseTo(cards[0].box.h, 9);
          expect(card.box.y).toBeCloseTo(cards[0].box.y, 9);
        }
        const top = rule.box.y / h + 0.05;
        expect(cards[0].box.y).toBeGreaterThanOrEqual(top * h - 1e-9);
        expect(cards[0].box.y + cards[0].box.h).toBeLessThanOrEqual(0.85 * h + 1e-9);
        const middle = cards[0].box.y + cards[0].box.h / 2;
        expect(Math.abs(middle - ((top + 0.85) / 2) * h) * 72).toBeLessThanOrEqual(0.5);
      }
  });

  it('stacks value, label and detail inside their card', () => {
    for (const page of metricSlides) {
      const { elements } = layoutSlide(page, 4, 12, renderContext, DEFAULT_THEME, WIDE);
      const cards = elements.filter((e) => e.kind === 'rect');
      const texts = elements.filter(isText).slice(1, -2); // without the title and the footer
      page.metrics!.forEach((metric, i) => {
        const inside = texts.filter((e) => within(e.box, cards[i].box));
        expect(inside.map((e) => e.text)).toEqual(
          [metric.value, metric.label, metric.detail].filter(Boolean),
        );
        inside
          .slice(1)
          .forEach((e, j) =>
            expect(e.box.y).toBeGreaterThanOrEqual(inside[j].box.y + inside[j].box.h - 1e-9),
          );
      });
      expect(texts.every((e) => cards.some((card) => within(e.box, card.box)))).toBe(true);
    }
  });
});

describe('process steps', () => {
  const sizes = [WIDE, STANDARD];
  const center = (box: SceneElement['box']) => ({ x: box.x + box.w / 2, y: box.y + box.h / 2 });
  const stepTexts = (page: DeckSlide, elements: SceneElement[]) =>
    elements
      .filter(isText)
      .filter((e) => page.steps!.some((step) => step.title === e.text || step.detail === e.text));

  it('connects the numbered circles and centers the steps as a group', () => {
    for (const page of [find('process'), stressDecks.zh.slides[6], stressDecks.en.slides[6]])
      for (const size of sizes) {
        const h = size.height / 72;
        const { elements } = layoutSlide(page, 5, 12, renderContext, DEFAULT_THEME, size);
        const [rule, connector] = elements.filter((e) => e.kind === 'line');
        const circles = elements.filter((e) => e.kind === 'ellipse');
        expect(circles).toHaveLength(page.steps!.length);
        expect(elements.indexOf(connector)).toBeLessThan(elements.indexOf(circles[0]));
        expect(connector.box.x).toBeCloseTo(center(circles[0].box).x, 9);
        expect(connector.box.x + connector.box.w).toBeCloseTo(
          center(circles[circles.length - 1].box).x,
          9,
        );
        expect(connector.box.y).toBeCloseTo(center(circles[0].box).y, 9);
        const texts = stepTexts(page, elements);
        page.steps!.forEach((step, i) => {
          const title = texts.find((e) => e.text === step.title)!;
          const below = title.box.y - (circles[i].box.y + circles[i].box.h);
          expect(below).toBeGreaterThanOrEqual(-1e-9);
          expect(below).toBeLessThanOrEqual(0.03 * h);
        });
        const top = circles[0].box.y,
          bottom = Math.max(...texts.map((e) => e.box.y + e.box.h));
        const areaTop = rule.box.y / h + 0.05;
        expect(bottom).toBeLessThanOrEqual(0.85 * h + 1e-9);
        expect(Math.abs((top + bottom) / 2 - ((areaTop + 0.85) / 2) * h) * 72).toBeLessThanOrEqual(
          0.5,
        );
      }
  });

  it('keeps dense steps readable before letting them shrink', () => {
    // Under a one-line title, five 80-character steps fit at 16 pt by estimate once the row
    // gaps and the 20% margin give way; with both kept, they would drop to 15 pt and shrink.
    const dense = { ...stressDecks.zh.slides[7], title: '五步落实' };
    const { elements } = layoutSlide(dense, 7, 13, renderContext, DEFAULT_THEME, WIDE);
    const details = elements
      .filter(isText)
      .filter((e) => dense.steps!.some((step) => step.detail === e.text));
    expect(Math.min(...details.map((e) => e.fontSize))).toBeGreaterThanOrEqual(16);
  });

  it('sizes stacked steps to their content and centers them as a block', () => {
    const stacked = slides.find((s) => s.arrangement === 'stackSteps')!;
    for (const page of [stacked, stressDecks.zh.slides[7], stressDecks.en.slides[7]])
      for (const size of sizes) {
        const h = size.height / 72,
          n = page.steps!.length;
        const { elements } = layoutSlide(page, 6, 12, renderContext, DEFAULT_THEME, size);
        const rule = elements.find((e) => e.kind === 'line')!;
        const texts = elements.filter(isText);
        const rows = page.steps!.map((step, i) => {
          const parts = [
            texts.find((e) => e.text === String(i + 1))!,
            texts.find((e) => e.text === step.title)!,
            texts.find((e) => e.text === step.detail)!,
          ];
          return {
            top: Math.min(...parts.map((e) => e.box.y)),
            bottom: Math.max(...parts.map((e) => e.box.y + e.box.h)),
          };
        });
        rows.slice(1).forEach((row, i) => expect(row.top).toBeGreaterThanOrEqual(rows[i].bottom));
        const areaTop = rule.box.y / h + 0.05;
        const middle = (rows[0].top + rows[rows.length - 1].bottom) / 2;
        expect(Math.abs(middle - ((areaTop + 0.85) / 2) * h) * 72).toBeLessThanOrEqual(0.5);
        if (page === stacked)
          for (const row of rows) expect(row.bottom - row.top).toBeLessThan((0.6 / n) * h * 0.88);
      }
  });
});

describe('two-line titles', () => {
  const H = 540 / 72;
  const zh = (length: number) => '客户响应提速是本季度最大的进展'.repeat(8).slice(0, length);
  const withTitle = (layout: string, title: string) => ({ ...find(layout), title });

  it('fits a takeaway in two lines from 30 down to 24 pt', () => {
    expect(titleFit('三项指标向好', 0.89 * 960)).toMatchObject({
      fontSize: 30,
      lines: 1,
      overflow: false,
    });
    expect(titleFit(zh(40), 0.89 * 960)).toMatchObject({ fontSize: 30, lines: 2 });
    expect(titleFit(zh(64), 0.89 * 960)).toMatchObject({
      fontSize: 24,
      lines: 2,
      overflow: false,
    });
    expect(titleFit(zh(64), 0.89 * 720, 0.75)).toMatchObject({
      fontSize: 24,
      lines: 2,
      overflow: false,
    });
    expect(titleFit(zh(76), 0.89 * 960)).toMatchObject({ fontSize: 24, overflow: true });
  });

  it('balances a two-line takeaway across both lines', () => {
    const title = zh(30);
    const fit = titleFit(title, 0.89 * 960);
    expect(fit).toMatchObject({ fontSize: 30, lines: 2 });
    expect(fit.width).toBeLessThan(0.89 * 960 * 0.7);
    expect(lineCount(title, 30, 0.9 * fit.width)).toBe(2);
    expect(lineCount(title, 30, 0.9 * fit.width * 0.97)).toBeGreaterThan(2);
    expect(titleFit('三项指标向好', 0.89 * 960).width).toBe(0.89 * 960);
    // Latin glyph widths vary widely between fonts, so English titles keep the full width.
    const english = 'Response time fell from two days to eight hours after the team rebuilt intake';
    expect(titleFit(english, 0.89 * 960)).toMatchObject({ lines: 2, width: 0.89 * 960 });
    expect(titleFit(zh(76), 0.89 * 960).width).toBe(0.89 * 960);
    const [box] = scene(withTitle('chart', title)).elements;
    expect(box.box.w * 72).toBeCloseTo(fit.width, 6);
  });

  it("keeps a one-line title's geometry", () => {
    const [title, rule, chart] = scene(find('chart')).elements;
    expect(title.box.y).toBeCloseTo(0.06 * H, 9);
    expect(title.box.h).toBeCloseTo(0.115 * H, 9);
    expect(rule.box.y).toBeCloseTo(0.2 * H, 9);
    expect(chart.box.y).toBeCloseTo(0.25 * H, 9);
  });

  it('gives a two-line takeaway a taller title box and moves the content below it', () => {
    const [title, rule, chart] = scene(withTitle('chart', zh(40))).elements;
    expect(title.kind === 'text' && title.name).toBe('TrioBridge Title');
    expect(title.kind === 'text' && title.fontSize).toBe(30);
    expect(title.box.h).toBeGreaterThan(0.115 * H);
    expect(rule.box.y).toBeCloseTo(title.box.y + title.box.h + 0.025 * H, 9);
    const shift = rule.box.y / H - 0.2;
    expect(shift).toBeGreaterThan(0);
    expect(chart.box.y).toBeCloseTo((0.25 + shift) * H, 9);
    expect(chart.box.y + chart.box.h).toBeCloseTo(0.84 * H, 9);
    expect(title.box.w * 72).toBeCloseTo(titleFit(zh(40), 0.89 * 960).width, 6);
  });

  it('keeps the longest takeaway a title at 24 pt with content under the rule', () => {
    for (const page of slides.filter((s) => s.layout !== 'cover' && s.layout !== 'closing')) {
      const { elements } = scene({ ...page, title: zh(64) });
      const [title, rule] = elements;
      expect(title.kind === 'text' && [title.name, title.fontSize]).toEqual([
        'TrioBridge Title',
        24,
      ]);
      expect(rule.kind).toBe('line');
      for (const element of elements.slice(2))
        if (element.kind !== 'text' || element.name !== 'TrioBridge Footer')
          expect(element.box.y, `${page.title} ${element.kind}`).toBeGreaterThanOrEqual(
            rule.box.y - 1e-9,
          );
    }
  });
});

describe('template themes', () => {
  const template = {
    ...DEFAULT_THEME,
    font: 'Source Sans 3',
    fontEa: '微软雅黑',
    headingFont: 'Montserrat',
    headingFontEa: '思源黑体',
    titleInk: '#1F2937',
  };
  const texts = (page: DeckSlide, theme = template) =>
    layoutSlide(page, 1, 12, renderContext, theme, WIDE).elements.filter(isText);

  it('uses the East Asian font for text with CJK and the Latin font otherwise', () => {
    const chinese = find('bullets');
    expect(texts(chinese)[0].fontFace).toBe('思源黑体');
    expect(texts(chinese).find((e) => e.list)!.fontFace).toBe('微软雅黑');
    setUiLanguage('en');
    const english = texts({
      ...chinese,
      title: 'Response time is the biggest gain',
      bullets: ['Response time fell to 8 hours', 'A new guide went live'],
      sources: [],
    });
    setUiLanguage('zh-CN');
    expect(english[0].fontFace).toBe('Montserrat');
    expect(english.find((e) => e.list)!.fontFace).toBe('Source Sans 3');
    expect(english.filter((e) => e.name === 'TrioBridge Footer').map((e) => e.fontFace)).toEqual([
      'Source Sans 3',
      'Source Sans 3',
    ]);
    const table = layoutSlide(find('table'), 9, 12, renderContext, template, WIDE).elements.find(
      (e) => e.kind === 'table',
    );
    expect(table?.kind === 'table' && table.font).toBe('微软雅黑');
  });

  it("colours titles with the template's title colour, kept readable", () => {
    expect(texts(find('bullets'))[0].color).toBe('1F2937');
    const light = texts(find('bullets'), { ...template, titleInk: '#FFE066' });
    expect(light[0].color).toBe(readableOn(DEFAULT_THEME.background, '#FFE066').slice(1));
  });

  it('puts the template palette after the accent and second colour in charts', () => {
    const palette = ['#A1A1A1', '#B2B2B2', '#C3C3C3', '#D4D4D4'];
    expect(chartPalette({ ...DEFAULT_THEME, secondary: '#111111', palette })).toEqual([
      DEFAULT_THEME.accent,
      '#111111',
      ...palette,
    ]);
    // A template with few colours of its own is filled up to six.
    const { secondary: _second, palette: _rest, ...few } = DEFAULT_THEME;
    expect(chartPalette({ ...few, palette: palette.slice(0, 1) })).toEqual([
      DEFAULT_THEME.accent,
      '#6F94A8',
      '#A1A1A1',
      '#C59B53',
      '#937A9B',
      '#9AAB75',
    ]);
  });
});

describe('template frames', () => {
  let template: TemplateArt;
  beforeAll(async () => {
    template = (await readTemplateArt(new Blob([await templateBytes({ art: true })])))!;
  });
  const W = 960 / 72,
    H = 540 / 72;
  const inches = (b: { x: number; y: number; w: number; h: number }) => ({
    x: b.x * W,
    y: b.y * H,
    w: b.w * W,
    h: b.h * H,
  });
  const within = (inner: SceneElement['box'], outer: SceneElement['box']) =>
    inner.x >= outer.x - 1e-6 &&
    inner.y >= outer.y - 1e-6 &&
    inner.x + inner.w <= outer.x + outer.w + 1e-6 &&
    inner.y + inner.h <= outer.y + outer.h + 1e-6;
  const overlaps = (a: SceneElement['box'], b: SceneElement['box']) =>
    Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x) > 1e-6 &&
    Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y) > 1e-6;
  const framed = () => ({ ...DEFAULT_THEME, frame: template.frame });

  it("lays content slides out inside the template's title and body area, clear of its art", () => {
    const frame = inches(template.frame.content);
    const art = template.art.content.elements.map((e) => e.box);
    for (const page of slides.filter((s) => s.layout !== 'cover' && s.layout !== 'closing')) {
      const { elements } = layoutSlide(page, 1, 12, renderContext, framed(), WIDE);
      for (const e of elements) expect(within(e.box, frame), `${page.title} ${e.kind}`).toBe(true);
      for (const text of elements.filter(isText))
        for (const box of art)
          expect(overlaps(text.box, box), `${page.title} ${text.text}`).toBe(false);
    }
  });

  it("puts the cover in the title slide's placeholders, without the accent band", () => {
    for (const layout of ['cover', 'closing']) {
      const { elements } = layoutSlide(find(layout), 0, 12, renderContext, framed(), WIDE);
      expect(elements.some((e) => e.kind === 'rect')).toBe(false);
      const [title, subtitle] = elements.filter(isText);
      const titleBox = inches(template.frame.cover!.title);
      (['x', 'y', 'w', 'h'] as const).forEach((k) =>
        expect(title.box[k]).toBeCloseTo(titleBox[k], 6),
      );
      expect(title.name).toBe('TrioBridge Title');
      expect(title.fontSize).toBeGreaterThanOrEqual(28);
      expect(title.fontSize).toBeLessThanOrEqual(40);
      expect(within(subtitle.box, inches(template.frame.cover!.subtitle!))).toBe(true);
      // The title slide's own text colours, so text stays readable on its picture.
      expect([title.color, subtitle.color]).toEqual(['FFFFFF', 'FFFFFF']);
      for (const footer of elements.filter(isText).filter((e) => e.name === 'TrioBridge Footer'))
        expect(footer.color).toBe('FFFFFF');
      for (const text of elements.filter(isText))
        for (const art of template.art.cover.elements)
          expect(overlaps(text.box, art.box), text.text).toBe(false);
    }
  });
});
