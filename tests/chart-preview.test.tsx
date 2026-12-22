import { render } from '@testing-library/react';
import { describe, expect, it } from 'vitest';
import { ChartPreview } from '../src/components/PresentationPreview';
import { textUnits } from '../src/presentation/text-width';
import type { ChartData, ChartKind } from '../src/presentation/types';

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
