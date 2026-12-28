import { describe, expect, it } from 'vitest';
import { fitText } from '../src/agent/deck/fit';
import type { ShapePatch, ShapeState } from '../src/presentation/types';
import { deckOf, shape, title } from './helpers/deck';

const box = (more: Partial<ShapeState> = {}) =>
  shape('3', { text: 'Revenue rose to 15 million in the third quarter', ...more });
/** What is written for a patch of object 3 on a slide with these other objects. */
const fit = (patch: Partial<ShapePatch>, one = box(), others: ShapeState[] = []) => {
  const { slides, size } = deckOf([[title('T'), one, ...others]]);
  return fitText({ slideId: 's1', shapeId: '3', ...patch }, slides[0], size);
};
const below = (top: number) => shape('4', { text: 'Below', top });

describe('text in its box', () => {
  it('stays as asked when it fits, or is no worse than before', () => {
    expect(fit({ fontSize: 20 })).toEqual({
      patch: { slideId: 's1', shapeId: '3', fontSize: 20 },
      held: false,
    });
    const full = box({ height: 20 });
    expect(fit({ fontColor: '#2447A8' }, full).patch).not.toHaveProperty('fontSize');
  });

  it('gets more room below where there is some, unless the box can be seen', () => {
    const { patch, held } = fit({ fontSize: 32 });
    expect(patch.fontSize).toBe(32);
    expect(patch.height).toBeGreaterThan(80);
    expect(patch.height).toBeLessThan(150);
    expect(held).toBe(false);
    expect(fit({ fontSize: 32 }, box({ fill: '#EEF1FA' })).patch).not.toHaveProperty('height');
    expect(fit({ fontSize: 32 }, box(), [below(164)]).patch).not.toHaveProperty('height');
    // What the model says about the place stands.
    expect(fit({ fontSize: 32, height: 62 }).patch.height).toBe(62);
  });

  it('gets the largest size that fits, never a smaller one than it has', () => {
    const { patch, held } = fit({ fontSize: 40 }, box(), [below(164)]);
    expect(patch.fontSize).toBeGreaterThan(18);
    expect(patch.fontSize).toBeLessThan(28);
    expect(held).toBe(true);
    // No room for more at all: nothing is left to do.
    const tight = fit(
      { fontSize: 30 },
      box({ height: 30, font: { name: 'Arial', size: 20, color: '#333333', bold: false } }),
      [below(134)],
    );
    expect(tight).toEqual({ patch: { slideId: 's1', shapeId: '3' }, held: true });
  });

  it('makes a longer text a little smaller rather than let it run over', () => {
    const text = 'Revenue rose to 15 million in the third quarter, after 12 in the second and 10';
    const { patch, held } = fit({ text }, box(), [below(164)]);
    expect(patch.text).toBe(text);
    expect(patch.fontSize).toBeLessThan(18);
    expect(patch.fontSize).toBeGreaterThanOrEqual(13);
    expect(held).toBe(false);
    // Far too long is for the model to shorten.
    expect(fit({ text: text.repeat(4) }, box(), [below(164)]).patch).not.toHaveProperty('fontSize');
  });

  it('leaves a text whose size isn’t known', () => {
    const mixed = box({ font: { name: 'Arial', size: null, color: null, bold: null } });
    expect(fit({ text: 'Long '.repeat(80) }, mixed).patch).not.toHaveProperty('fontSize');
  });
});
