import { describe, expect, it } from 'vitest';
import { afterChanges, lostFigures, reviewDeck, tellIssue } from '../src/agent/deck/review';
import type { ShapeState } from '../src/presentation/types';
import { deckOf, shape, title } from './helpers/deck';

const box = (id: string, more: Partial<ShapeState> = {}) =>
  shape(id, { text: 'Revenue rose', left: 40, top: 100, width: 300, height: 60, ...more });
const review = (before: ShapeState[], after: ShapeState[]) =>
  reviewDeck(deckOf([before]), deckOf([after]), ['s1']).map(({ kind, shapeId }) => [kind, shapeId]);

describe('looking at changed slides', () => {
  it('finds text that no longer fits its box', () => {
    const long = 'Revenue rose by twelve percent in the third quarter, '.repeat(6);
    expect(review([box('3')], [box('3', { text: long })])).toEqual([['overflow', '3']]);
    expect(review([box('3')], [box('3', { text: long, height: 260 })])).toEqual([]);
    // One that was too full before is only a problem when it gets worse.
    expect(review([box('3', { text: long })], [box('3', { text: long, left: 60 })])).toEqual([]);
    // CJK characters are twice as wide.
    const chinese = '第三季度收入增长了百分之十二，成本下降，客户满意度也有提升。'.repeat(3);
    expect(review([box('3')], [box('3', { text: chinese })])).toEqual([['overflow', '3']]);
  });

  it('finds objects that now lie over each other, but not a text on its card', () => {
    const card = shape('9', { left: 30, top: 90, width: 400, height: 200, fill: '#F3F6FC' });
    expect(review([box('3'), box('4', { top: 300 })], [box('3'), box('4', { top: 130 })])).toEqual([
      ['overlap', '4'],
    ]);
    expect(review([box('3', { top: 400 }), card], [box('3'), card])).toEqual([]);
    const picture = shape('5', { type: 'Image', left: 200, top: 120, width: 300, height: 200 });
    expect(review([box('3', { top: 400 }), picture], [box('3'), picture])).toEqual([
      ['overlap', '3'],
    ]);
  });

  it('finds what leaves the slide, words too small, and words that can’t be read', () => {
    expect(review([box('3')], [box('3', { left: 800 })])).toEqual([['outside', '3']]);
    const font = { name: 'Arial', size: 7, color: '#333333', bold: false };
    expect(review([box('3')], [box('3', { font })])).toEqual([['small', '3']]);
    expect(review([box('3')], [box('3', { fill: '#2A2A2A' })])).toEqual([['contrast', '3']]);
    expect(
      review(
        [box('3')],
        [box('3', { fill: '#2A2A2A', font: { ...font, size: 18, color: '#FFFFFF' } })],
      ),
    ).toEqual([]);
  });

  it('looks only at the slides that changed, and names the object to the model and the person', () => {
    const [before, after] = [
      deckOf([[title('A'), box('3')], [box('3')]]),
      deckOf([[title('A'), box('3', { left: 900 })], [box('3', { left: 900 })]]),
    ];
    const [issue, ...rest] = reviewDeck(before, after, ['s1']);
    expect(rest).toEqual([]);
    expect(tellIssue(issue, after).model).toBe('slide 1 #3 reaches beyond the slide');
    expect(tellIssue(issue, after).person()).toBe('第 1 页“Revenue rose”超出了页面');
  });

  it('knows how the slides will look before anything is applied', () => {
    const before = deckOf([[title('A'), box('3')]]);
    const next = afterChanges(before, [
      {
        id: 'c1',
        kind: 'edit',
        patch: {
          slideId: 's1',
          shapeId: '3',
          text: 'New',
          fontSize: 30,
          fillColor: '#101820',
          left: 10,
        },
      },
      { id: 'c2', kind: 'background', slideId: 's1', fill: { kind: 'solid', color: '#FFFFFF' } },
    ]);
    expect(next.slides[0].shapes[1]).toMatchObject({
      text: 'New',
      font: { size: 30, name: 'Arial' },
      fill: '#101820',
      left: 10,
    });
    expect(next.slides[0].background).toEqual({ kind: 'solid', color: '#FFFFFF' });
    expect(before.slides[0].shapes[1].text).toBe('Revenue rose');
  });

  it('names figures that are gone from the deck', () => {
    const before = deckOf([
      [box('3', { text: 'Up 12% to 340 in 2026' })],
      [box('3', { text: '340 cups' })],
    ]);
    const after = deckOf([[box('3', { text: 'Up a lot' })], [box('3', { text: '340 cups' })]]);
    expect(lostFigures(before, after)).toEqual(['12%', '2026']);
    expect(lostFigures(before, before)).toEqual([]);
  });
});
