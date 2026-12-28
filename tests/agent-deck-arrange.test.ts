import { describe, expect, it } from 'vitest';
import { arrange, type Arrangement } from '../src/agent/deck/arrange';
import type { ShapeState } from '../src/presentation/types';
import { deckOf, shape, title } from './helpers/deck';

const WIDE = { width: 960, height: 540 };
/** Where objects end up: left, top, width and height by ID. */
function placed(shapes: ShapeState[], ids: string[], how: Arrangement = {}) {
  const [slide] = deckOf([shapes]).slides;
  return Object.fromEntries(
    arrange(slide, ids, how, WIDE).map(({ id, left, top, width, height }) => [
      id,
      [left, top, width, height],
    ]),
  );
}
const box = (id: string, left: number, top: number, width = 400, height = 60) =>
  shape(id, { text: `Text ${id}`, left, top, width, height });
/** Three rows without a gap, as they are when a text was split, and a source below them. */
const rows = [
  title('Quarters'),
  box('3', 40, 100),
  box('4', 52, 160),
  box('5', 40, 220),
  shape('6', { text: 'Source: reports', role: 'footer', top: 480, height: 24 }),
];

describe('objects below each other', () => {
  it('get one left edge and the gap that is asked for, whatever their order in the list', () => {
    expect(placed(rows, ['5', '3', '4'], { gap: 20 })).toEqual({
      3: [40, 100, 400, 60],
      4: [40, 180, 400, 60],
      5: [40, 260, 400, 60],
    });
  });

  it('get equal gaps in the room they take, when none is asked for', () => {
    const uneven = [box('3', 40, 100), box('4', 40, 170), box('5', 40, 300)];
    expect(placed(uneven, ['3', '4', '5'])).toEqual({
      3: [40, 100, 400, 60],
      4: [40, 200, 400, 60],
      5: [40, 300, 400, 60],
    });
  });

  it('are taken apart when they lie over each other', () => {
    const over = [box('3', 40, 100), box('4', 40, 130), box('5', 40, 150)];
    const { 3: a, 4: b, 5: c } = placed(over, ['3', '4', '5']);
    expect(b[1]).toBeGreaterThanOrEqual(a[1] + 60);
    expect(c[1]).toBeGreaterThanOrEqual(b[1] + 60);
  });

  it('get a smaller gap where there isn’t room for the one asked for', () => {
    const { 5: last } = placed(rows, ['3', '4', '5'], { gap: 200 });
    // The source stays free.
    expect(last[1] + last[3]).toBeLessThanOrEqual(480);
    expect(last[1]).toBeGreaterThan(380);
  });

  it('can be centred or end at one line, too', () => {
    const own = [box('3', 40, 100, 400), box('4', 40, 200, 200)];
    expect(placed(own, ['3', '4'], { align: 'center', gap: 40 })[4]).toEqual([140, 200, 200, 60]);
    expect(placed(own, ['3', '4'], { align: 'right', gap: 40 })[4]).toEqual([240, 200, 200, 60]);
  });

  it('move up when there is no room left below', () => {
    const low = [title('Low'), box('3', 40, 300, 400, 90), box('4', 40, 390, 400, 90)];
    const { 3: a, 4: b } = placed(low, ['3', '4'], { gap: 60 });
    expect(b[1] - (a[1] + a[3])).toBe(60);
    expect(b[1] + b[3]).toBeLessThanOrEqual(540);
    // But not over the title.
    expect(a[1]).toBeGreaterThanOrEqual(80);
  });
});

describe('objects beside each other', () => {
  it('share the width of the slide when they don’t fit as they are', () => {
    const { 3: a, 4: b, 5: c } = placed(rows, ['3', '4', '5'], { as: 'row', gap: 20 });
    expect([a[1], b[1], c[1]]).toEqual([100, 100, 100]);
    expect(a[2]).toBe(b[2]);
    expect(b[0]).toBeCloseTo(a[0] + a[2] + 20);
    expect(c[0] + c[2]).toBeCloseTo(960 - 40);
  });

  it('keep their widths where they do, and stay in the order they have', () => {
    const own = [box('3', 400, 100, 200), box('4', 40, 130, 200)];
    expect(placed(own, ['3', '4'], { as: 'row', gap: 30 })).toEqual({
      4: [40, 100, 200, 60],
      3: [270, 100, 200, 60],
    });
  });
});

describe('objects that can’t be arranged', () => {
  it('say why', () => {
    expect(() => placed(rows, ['3'])).toThrow(/at least two/);
    expect(() => placed(rows, ['3', '9'])).toThrow(/no object 9/);
    const tall = [box('3', 40, 100, 400, 300), box('4', 40, 200, 400, 300)];
    expect(() => placed(tall, ['3', '4'])).toThrow(/no room/);
  });
});
