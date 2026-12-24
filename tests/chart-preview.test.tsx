import { render } from '@testing-library/react';
import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { ChartPreview } from '../src/components/PresentationPreview';
import { contrast } from '../src/presentation/design-themes';
import { bytes64 } from '../src/presentation/package-xml';
import { DEFAULT_THEME, renderDeck } from '../src/presentation/render';
import { chartLines } from '../src/presentation/slide-scene';
import { textUnits } from '../src/presentation/text-width';
import type { ChartData, ChartKind, PresentationTheme } from '../src/presentation/types';
import { renderContext } from './render-fixture';

const data = (names: string[], values = names.map((_, i) => 1000 + i * 250)): ChartData => ({
  categories: names,
  series: [{ name: '营收', values }],
});
/** The drawing's words with where each one starts and ends, in its 560 units. */
function labels(chart: ChartData, kind: ChartKind, large: boolean, unit = '') {
  const { container } = render(<ChartPreview data={chart} kind={kind} unit={unit} large={large} />);
  return Array.from(container.querySelectorAll('svg text'), (node) => {
    const size = Number(node.getAttribute('font-size'));
    const width = textUnits(node.textContent!) * size;
    const x = Number(node.getAttribute('x'));
    const start = node.getAttribute('text-anchor') === 'end' ? x - width : x - width / 2;
    return { text: node.textContent!, size, start, end: start + width, y: node.getAttribute('y') };
  });
}
const months = Array.from({ length: 12 }, (_, i) => `${i + 1} 月`);
const long = ['华东大区直营门店', '华南大区加盟门店', '西南', '华北大区直营门店'];

describe("the chart card's preview", () => {
  it('keeps the size its labels have on a slide', () => {
    expect(new Set(labels(data(months), 'column', false).map(({ size }) => size))).toEqual(
      new Set([10, 11]),
    );
  });

  // A pane draws the 560 units about 305px wide: 22 of them are 12px.
  it.each([
    ['months in columns', data(months), 'column', ''],
    ['long names in columns', data(long), 'column', ''],
    ['a line over months', data(months), 'line', ''],
    ['long names beside bars', data(long), 'bar', ''],
    ['percentages', data(['a', 'b'], [0.88, 1]), 'column', '%'],
    ['one category', data(['全部']), 'column', ''],
  ] as [string, ChartData, ChartKind, string][])(
    'reads in a pane with %s: 12px, whole, and none over another',
    (_, chart, kind, unit) => {
      const shown = labels(chart, kind, true, unit);
      expect(shown.length).toBeGreaterThan(3);
      for (const label of shown) {
        expect(label.size).toBe(22);
        expect(label.start, label.text).toBeGreaterThanOrEqual(0);
        expect(label.end, label.text).toBeLessThanOrEqual(560);
      }
      // Words on one line keep clear of each other.
      for (const a of shown)
        for (const b of shown)
          if (a !== b && a.y === b.y)
            expect(a.end <= b.start || b.end <= a.start, `${a.text} | ${b.text}`).toBe(true);
    },
  );
});

const DARK: PresentationTheme = {
  font: 'Arial',
  accent: '#7FB2FF',
  ink: '#F2F5F9',
  background: '#14202E',
};
const two: ChartData = {
  categories: ['Q1', 'Q2', 'Q3'],
  series: [
    { name: '营收', values: [10, 12, 15] },
    { name: '成本', values: [6, 7, 8] },
  ],
};

describe('a chart on its card', () => {
  const draw = (theme?: PresentationTheme) =>
    render(<ChartPreview data={data(['a', 'b'])} kind="doughnut" theme={theme} large />).container;

  it.each([
    ['a page nearly as white as the card is no box in it', undefined, undefined],
    ['any other page is drawn', DARK, DARK.background],
  ])('has the words and the page of its slide: %s', (_, theme, page) => {
    const { ink, accent } = theme ?? DEFAULT_THEME;
    const figure = draw(theme).querySelector('figure')!;
    expect(figure.style.background).toBe(page ? 'rgb(20, 32, 46)' : '');
    expect(figure.querySelector('circle')).toHaveAttribute('fill', page ?? '#FFFFFF');
    expect(figure.querySelector('path')).toHaveAttribute('fill', accent);
    expect(figure.querySelector('figcaption')).toHaveStyle({ color: ink });
  });
});

describe('a chart drawn on a slide', () => {
  const draw = (chart: ChartData, kind: ChartKind, width: number, height: number, theme = DARK) =>
    render(<ChartPreview data={chart} kind={kind} theme={theme} box={{ width, height }} />)
      .container;
  const size = (container: HTMLElement) =>
    container.querySelector('svg')!.getAttribute('viewBox')!.split(' ').map(Number);

  it('takes the shape of its box, less the legend it needs', () => {
    expect(size(draw(data(months), 'column', 520, 170))).toEqual([0, 0, 520, 170]);
    const [, , width, height] = size(draw(two, 'column', 520, 170));
    expect(width).toBe(520);
    expect(height).toBeLessThan(160);
  });

  it('names its series only where the export has a legend', () => {
    expect(draw(data(months), 'column', 520, 170).querySelector('figcaption')).toBeNull();
    expect(draw(two, 'line', 520, 170).querySelector('figcaption')).toHaveTextContent('营收成本');
    expect(draw(data(['a', 'b']), 'pie', 520, 170).querySelector('figcaption')).not.toBeNull();
  });

  it.each([
    ['column', 520, 165],
    ['line', 520, 165],
    ['bar', 520, 165],
    ['column', 300, 240],
    ['bar', 300, 240],
    ['bar', 850, 150],
  ] as [ChartKind, number, number][])(
    'keeps every word inside a %s of %i by %i, clear of the others',
    (kind, width, height) => {
      for (const chart of [data(months), data(long), two]) {
        const words = Array.from(draw(chart, kind, width, height).querySelectorAll('svg text'));
        const boxes = words.map((node) => {
          const points = Number(node.getAttribute('font-size'));
          const wide = textUnits(node.textContent!) * points;
          const x = Number(node.getAttribute('x'));
          const anchor = node.getAttribute('text-anchor');
          const start = anchor === 'end' ? x - wide : anchor === 'start' ? x : x - wide / 2;
          const y = Number(node.getAttribute('y'));
          return { text: node.textContent!, start, end: start + wide, top: y - points, y };
        });
        const drawn = size(draw(chart, kind, width, height));
        for (const box of boxes) {
          expect(box.start, box.text).toBeGreaterThanOrEqual(0);
          expect(box.end, box.text).toBeLessThanOrEqual(width);
          expect(box.y, box.text).toBeLessThanOrEqual(drawn[3]);
          expect(box.top, box.text).toBeGreaterThanOrEqual(-1);
        }
        // The names of the categories, which share a line or a column.
        const names = boxes.filter(({ text }) => /月|门店|西南|Q\d|…/.test(text));
        for (const a of names)
          for (const b of names)
            if (a !== b && a.y === b.y)
              expect(a.end <= b.start || b.end <= a.start, `${a.text} | ${b.text}`).toBe(true);
      }
    },
  );

  it('shows the values the export labels, up to eight categories', () => {
    const words = (container: HTMLElement) =>
      Array.from(container.querySelectorAll('.chart-value'), (node) => node.textContent);
    expect(words(draw(two, 'column', 520, 170))).toEqual(['10', '12', '15', '6', '7', '8']);
    expect(words(draw(data(months), 'column', 520, 170))).toEqual([]);
    expect(words(draw(data(['a', 'b'], [1.5, 1200]), 'column', 520, 170))).toEqual([
      '1.50',
      '1,200.00',
    ]);
  });

  it('reads on a dark slide', () => {
    const container = draw(two, 'column', 520, 170);
    for (const node of container.querySelectorAll('svg text'))
      expect(contrast(DARK.background, node.getAttribute('fill')!)).toBeGreaterThan(4.5);
    // Its grid stays behind the data.
    const [grid] = container.querySelectorAll('svg line');
    expect(contrast(DARK.background, grid.getAttribute('stroke')!)).toBeLessThan(2);
    const ring = draw(data(['a', 'b']), 'doughnut', 520, 170).querySelector('circle')!;
    expect(ring.getAttribute('fill')).toBe(DARK.background);
  });
});

describe('the exported chart', () => {
  const xml = async (chart: object, theme = DEFAULT_THEME) => {
    const files = unzipSync(
      bytes64(
        await renderDeck(
          {
            title: '图表',
            slides: [
              {
                title: '营收',
                layout: 'chart',
                chart: { tableId: 'm1-t1', category: 0, series: [1], type: 'column', ...chart },
                notes: '',
                sources: [],
              },
            ],
          },
          renderContext,
          theme,
        ),
      ),
    );
    return strFromU8(
      files[Object.keys(files).find((name) => /charts\/chart\d+\.xml$/.test(name))!],
    );
  };
  const colours = (source: string) =>
    new Set(
      Array.from(source.matchAll(/<c:(?:ser|dPt)>[\s\S]*?srgbClr val="(\w+)"/g), (m) => m[1]),
    );

  it('gives one measure one colour, as the preview does', async () => {
    for (const type of ['column', 'bar', 'line'])
      expect(await xml({ type })).not.toContain('<c:dPt>');
    expect(colours(await xml({ series: [1, 2] })).size).toBe(2);
    // The slices of a pie are told apart by colour.
    expect((await xml({ type: 'pie' })).match(/<c:dPt>/g)).toHaveLength(3);
  });

  it('keeps its grid behind the data on a dark slide too', async () => {
    const grid = (source: string) =>
      /<c:majorGridlines>[\s\S]*?srgbClr val="(\w+)"/.exec(source)![1];
    expect(grid(await xml({}))).toBe(chartLines(DEFAULT_THEME).grid);
    expect(contrast(DARK.background, `#${grid(await xml({}, DARK))}`)).toBeLessThan(2);
  });
});
