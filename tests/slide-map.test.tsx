import { render, screen } from '@testing-library/react';
import { beforeEach, describe, expect, it } from 'vitest';
import { GeometryComparison } from '../src/components/SlideTools';
import { setUiLanguage } from '../src/i18n';
import { proposedSnapshot } from '../src/presentation/slide-tools';
import type { PresentationSnapshot, ShapePatch, ShapeState } from '../src/presentation/types';

beforeEach(() => setUiLanguage('zh-CN'));

const shape = (id: string, more: Partial<ShapeState>): ShapeState => ({
  id,
  name: id,
  type: 'GeometricShape',
  left: 40,
  top: 40,
  width: 200,
  height: 80,
  ...more,
});
const slide = (...shapes: ShapeState[]): PresentationSnapshot => ({
  scope: 'selected',
  slideIds: ['s'],
  selectedShapeIds: [],
  size: { width: 960, height: 540 },
  skipped: 0,
  slides: [{ id: 's', index: 3, title: '页', shapes }],
});
function compare(snapshot: PresentationSnapshot, change: Omit<ShapePatch, 'slideId'>) {
  const proposal = { summary: '', changes: [{ slideId: 's', ...change }] };
  render(
    <GeometryComparison
      original={snapshot}
      preview={proposedSnapshot(snapshot, proposal)}
      proposal={proposal}
      image={() => undefined}
    />,
  );
  return screen.queryAllByRole('figure').map((figure) => figure.querySelector('svg')!);
}

describe('the slide drawn before and after', () => {
  it('shows a box in its fill and outline, with its text over them', () => {
    const box = shape('box', {
      text: '要点',
      font: { name: 'Arial', size: 20, color: '#333333', bold: false },
      fill: '#F3F6FC',
      line: '#C9D5EE',
    });
    const [before, after] = compare(slide(box), {
      shapeId: 'box',
      fillColor: '#2447A8',
      lineColor: 'none',
      fontColor: '#FFFFFF',
    });
    const drawn = (svg: Element) => {
      const rect = svg.querySelector('rect')!;
      return [
        rect.getAttribute('fill'),
        rect.getAttribute('stroke'),
        svg.querySelector('text')!.getAttribute('fill'),
      ];
    };
    expect(drawn(before)).toEqual(['#F3F6FC', '#C9D5EE', '#333333']);
    expect(drawn(after)).toEqual(['#2447A8', null, '#FFFFFF']);
    // The text comes after its box, so it is over it.
    expect(after.querySelector('rect + text')).not.toBeNull();
    expect(screen.getByRole('heading')).toHaveTextContent('第 4 页前后对比');
  });

  it('draws nothing for an empty text box, and a mark for what it can’t draw', () => {
    const [before] = compare(
      slide(
        shape('empty', { fill: 'none', line: 'none' }),
        shape('picture', { type: 'Image', line: 'none' }),
        shape('gradient', { fill: null, line: 'none' }),
      ),
      { shapeId: 'empty', left: 60 },
    );
    expect(before.querySelectorAll('.ppt-slide-map-object')).toHaveLength(2);
    expect(before.querySelectorAll('rect')).toHaveLength(2);
  });

  it('draws a straight line in its color', () => {
    const [before, after] = compare(
      slide(shape('line', { type: 'Line', height: 0, line: '#111111' })),
      { shapeId: 'line', lineColor: '#2447A8' },
    );
    const line = before.querySelector('line')!;
    expect(['x1', 'y1', 'x2', 'y2'].map((key) => Number(line.getAttribute(key)))).toEqual([
      40, 40, 240, 40,
    ]);
    expect(line.getAttribute('stroke')).toBe('#111111');
    expect(after.querySelector('line')!.getAttribute('stroke')).toBe('#2447A8');
  });

  it('isn’t shown for words alone', () => {
    const box = shape('box', { text: '要点', fill: 'none', line: 'none' });
    expect(compare(slide(box), { shapeId: 'box', text: '新要点' })).toHaveLength(0);
  });
});
