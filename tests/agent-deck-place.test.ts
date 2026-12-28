import { describe, expect, it } from 'vitest';
import { placeText, type Spot } from '../src/agent/deck/place';
import type { ShapeState } from '../src/presentation/types';
import { deckOf, shape, title } from './helpers/deck';

const size = { width: 960, height: 540 };
const at = (shapes: ShapeState[], text: string, spot: Spot = {}, index = 0) =>
  placeText({ ...deckOf([shapes]).slides[0], index }, text, spot, { size, slides: 9 });
const plan = [title('Plan'), shape('3', { text: 'Open a store', top: 100, height: 60 })];

describe('a text below an object', () => {
  it('starts where that starts, looks like it and leaves a little room', () => {
    const box = at(plan, 'Sign the lease by May', { under: '3' });
    expect(box).toMatchObject({ left: 40, width: 400, top: 168, fontSize: 18 });
    expect(box).toMatchObject({ fontColor: '#333333', alignment: 'Left', fontName: 'Arial' });
    expect(box.height).toBeGreaterThanOrEqual(28);
  });

  it('is below the last text when nothing is said', () => {
    expect(at(plan, 'Sign the lease by May').top).toBe(168);
    // On a slide with a title only it is below that, but not as large.
    const alone = at([title('Thanks')], 'Call 555');
    expect(alone.top).toBe(88);
    expect(alone.fontSize).toBe(18);
  });

  it('is smaller where there is little room, and says so when there is none', () => {
    const next = shape('4', { type: 'Image', name: 'Photo', top: 196, height: 200 });
    const tight = at([...plan, next], 'Sign the lease', { under: '3' });
    expect(tight.top + tight.height).toBeLessThanOrEqual(196);
    expect(tight.fontSize).toBeLessThan(18);
    const close = shape('4', { type: 'Image', name: 'Photo', top: 172, height: 200 });
    expect(() => at([...plan, close], 'Sign the lease', { under: '3' })).toThrow(
      /no room below #3/,
    );
  });
});

describe('a text whose place isn’t quite said', () => {
  it('goes below the last text when there is no room below the one that is named, or no such one', () => {
    // “A line at the bottom of slide 2” named its title, and the text is right below that.
    expect(at(plan, 'As of September', { under: '2' }).top).toBe(168);
    expect(at(plan, 'As of September', { under: '9' }).top).toBe(168);
  });

  it('goes to the edge when both are named', () => {
    const both = at(plan, '3', { under: '9', place: 'bottom right', font: 'Georgia' });
    expect(both.left + both.width).toBe(920);
    expect(both.fontName).toBe('Georgia');
  });
});

describe('a text at an edge', () => {
  it('is small, in the corner that is named, within the margin of the slide', () => {
    const box = at(plan, '3 / 9', { place: 'bottom right' });
    expect(box.left + box.width).toBe(920);
    expect(box.top + box.height).toBeGreaterThan(515);
    expect(box.top + box.height).toBeLessThanOrEqual(530);
    expect(box).toMatchObject({ fontSize: 12, alignment: 'Right' });
    expect(at(plan, 'Draft', { place: 'top left' })).toMatchObject({ left: 40, alignment: 'Left' });
    const middle = at(plan, 'Internal', { place: 'bottom' });
    expect(middle.left + middle.width / 2).toBeCloseTo(480);
    expect(middle.alignment).toBe('Center');
  });

  it('is above the title when it is at the top, and gets as small as that takes', () => {
    const box = at(plan, 'Draft', { place: 'top left', size: 28 });
    expect(box.top).toBeGreaterThanOrEqual(0);
    // The title begins at 20.
    expect(box.top + box.height).toBeLessThanOrEqual(21);
    expect(box.fontSize).toBeGreaterThanOrEqual(10);
    // Where the title doesn't reach, it keeps its size.
    expect(at(plan, 'Draft', { place: 'top right', size: 16 }).fontSize).toBe(16);
  });

  it('says what is there already, and which edges are free', () => {
    const logo = shape('8', {
      type: 'Image',
      name: 'Logo',
      left: 820,
      top: 0,
      width: 140,
      height: 80,
    });
    expect(() => at([...plan, logo], 'Draft', { place: 'top right' })).toThrow(
      /the top right of slide 1 is taken by #8; free are .*bottom right/,
    );
    // On many slides it has one place, whatever is there on some of them.
    const [slide] = deckOf([[...plan, logo]]).slides;
    const box = placeText(slide, '1', { place: 'top right' }, { size, slides: 9, all: true });
    expect(box.left + box.width).toBe(920);
  });

  it('is above a footer that is there already', () => {
    const footer = shape('6', {
      text: 'Source: reports',
      role: 'footer',
      alignment: 'Right',
      left: 700,
      top: 505,
      width: 220,
      height: 24,
    });
    const box = at([...plan, footer], '3', { place: 'bottom right' });
    expect(box.top + box.height).toBeLessThanOrEqual(505);
  });

  it('takes the size, the color and the width that are asked for', () => {
    const box = at(plan, 'Draft', {
      place: 'top right',
      size: 16,
      color: '#C00000',
      bold: true,
      width: 200,
    });
    expect(box).toMatchObject({ fontSize: 16, fontColor: '#C00000', bold: true, width: 200 });
  });
});

it('puts the number of the slide in, and how many there are', () => {
  expect(at(plan, '{page} / {pages}', { place: 'bottom right' }, 3).text).toBe('4 / 9');
});
