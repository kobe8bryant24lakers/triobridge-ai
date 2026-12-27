import type { DeckRead } from '../../src/agent/deck/map';
import type { PresentationSnapshot, ShapeState } from '../../src/presentation/types';

/** A text box, unless told otherwise. */
export const shape = (id: string, more: Partial<ShapeState> = {}): ShapeState => ({
  id,
  name: `Shape ${id}`,
  type: 'GeometricShape',
  left: 40,
  top: 100,
  width: 400,
  height: 60,
  fill: 'none',
  line: 'none',
  ...(more.text !== undefined && {
    font: { name: 'Arial', size: 18, color: '#333333', bold: false },
    alignment: 'Left',
    role: 'body',
  }),
  ...more,
});
export const title = (text: string) =>
  shape('2', {
    text,
    role: 'title',
    top: 20,
    width: 880,
    font: { name: 'Arial', size: 28, color: '#18202F', bold: true },
  });

/** A deck whose slides s1, s2… hold these objects. */
export const deckOf = (
  slides: ShapeState[][],
  more: Partial<PresentationSnapshot> = {},
): PresentationSnapshot => ({
  scope: 'all',
  slideIds: slides.map((_, i) => `s${i + 1}`),
  selectedShapeIds: [],
  size: { width: 960, height: 540 },
  skipped: 0,
  slides: slides.map((shapes, index) => ({
    id: `s${index + 1}`,
    index,
    title: shapes.find((one) => one.role === 'title')?.text ?? `Slide ${index + 1}`,
    background: { kind: 'master' },
    shapes,
  })),
  ...more,
});
export const readOf = (slides: ShapeState[][], more: Partial<DeckRead> = {}): DeckRead => ({
  snapshot: deckOf(slides),
  selectedSlides: [],
  selectedObjects: [],
  ...more,
});
