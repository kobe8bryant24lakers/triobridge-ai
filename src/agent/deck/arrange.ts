import type { PresentationSnapshot, ShapeState, SlideState } from '../../presentation/types';
import { textHeight } from './review';

// Objects lined up with equal gaps. The model says which and how. Where each one goes is worked
// out here: models are poor at sums with heights, and put one thing over the next.

/** Which edges line up: of a column the left ones, of a row the upper ones, unless it says so. */
const EDGES = { left: 0, top: 0, center: 0.5, middle: 0.5, right: 1, bottom: 1 };
export interface Arrangement {
  /** Below each other or beside each other; as they are more or less already, without it. */
  as?: 'column' | 'row';
  align?: keyof typeof EDGES;
  /** Points between two of them. Without it they share the room they take. */
  gap?: number;
}
export type Place = Pick<ShapeState, 'id' | 'left' | 'top' | 'width' | 'height'>;

/** What stays free around them, and between two that lay over each other. */
const CLEAR = 8;
const MARGIN = 20;
const USUAL_GAP = 12;
/** A row's objects get no narrower. */
const NARROWEST = 60;

const spread = (shapes: ShapeState[], key: 'left' | 'top') =>
  Math.max(...shapes.map((one) => one[key])) - Math.min(...shapes.map((one) => one[key]));

/** Where each of the objects goes, in their order on the slide. */
export function arrange(
  slide: SlideState,
  ids: string[],
  { as, align, gap }: Arrangement,
  size: NonNullable<PresentationSnapshot['size']>,
): Place[] {
  const own = [...new Set(ids)].map((id) => {
    const shape = slide.shapes.find((one) => one.id === id);
    if (!shape) throw new Error(`slide ${slide.index + 1} has no object ${id}`);
    return { ...shape };
  });
  if (own.length < 2) throw new Error('name at least two objects');
  const across = spread(own, 'left') > spread(own, 'top');
  const row = as ? as === 'row' : across;
  const [at, long, side, wide] = row
    ? (['left', 'width', 'top', 'height'] as const)
    : (['top', 'height', 'left', 'width'] as const);
  own.sort((a, b) =>
    across ? a.left - b.left || a.top - b.top : a.top - b.top || a.left - b.left,
  );

  // Their edges first: they say what is in the way.
  const near = Math.min(...own.map((one) => one[side]));
  const far = Math.max(...own.map((one) => one[side] + one[wide]));
  const edge = EDGES[align ?? 'left'] ?? 0;
  for (const one of own) one[side] = near + (far - near - one[wide]) * edge;
  const from = Math.min(...own.map((one) => one[side]));
  const to = Math.max(...own.map((one) => one[side] + one[wide]));

  const first = Math.min(...own.map((one) => one[at]));
  const last = Math.max(...own.map((one) => one[at]));
  const end = Math.max(...own.map((one) => one[at] + one[long]));
  const others = slide.shapes.filter(
    (one) => !ids.includes(one.id) && one[side] < to && one[side] + one[wide] > from,
  );
  const margin = row ? Math.min(Math.max(first, MARGIN), 60) : MARGIN;
  const limit = Math.min(
    size[long] - margin,
    ...others.filter((one) => one[at] > last).map((one) => one[at] - CLEAR),
  );
  const floor = Math.max(
    Math.min(first, margin),
    ...others
      .filter((one) => one[at] + one[long] / 2 < first)
      .map((one) => Math.min(first, one[at] + one[long] + CLEAR)),
  );

  const gaps = own.length - 1;
  const sum = () => own.reduce((all, one) => all + one[long], 0);
  const now = (end - first - sum()) / gaps;
  let space = gap ?? (now >= 0 ? now : USUAL_GAP);
  if (row && first + sum() + space * gaps > limit) {
    // Beside each other they are narrower, all the same, and higher where their text needs it.
    const width = (limit - first - space * gaps) / own.length;
    if (width < NARROWEST) throw new Error('there is no room for them beside each other');
    for (const one of own) {
      one.width = width;
      one.height = Math.max(one.height, Math.ceil(textHeight(one)));
    }
  }
  const start = Math.max(floor, Math.min(first, limit - sum() - space * gaps));
  space = Math.min(space, (limit - start - sum()) / gaps);
  if (space < -0.01) throw new Error('there is no room for them below each other');
  let next = start;
  return own.map((one) => {
    one[at] = next;
    next += one[long] + space;
    const { id, left, top, width, height } = one;
    const [x, y, w, h] = [left, top, width, height].map((value) => Math.round(value * 100) / 100);
    return { id, left: x, top: y, width: w, height: h };
  });
}
