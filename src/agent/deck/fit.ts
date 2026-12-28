import type {
  PresentationSnapshot,
  ShapePatch,
  ShapeState,
  SlideState,
} from '../../presentation/types';
import { isPlaced } from './repeated';
import { beforeText, overflow, overlap, solid, textHeight, textWidth } from './review';

// "Make the text bigger" and a rewritten sentence both run out of their boxes. That needs no
// other answer from the model, which would rather shorten the words than leave a size alone:
// a box gets the room there is below it, and the text the largest size that fits.

/** How small a longer text may get beside its size now, and at all. */
const SMALLEST = 0.75;
const SMALLEST_POINTS = 12;

/** The room down to the next object, or to the end of the slide. */
function roomBelow(shape: ShapeState, slide: SlideState, size: PresentationSnapshot['size']) {
  const bottom = shape.top + shape.height;
  const tops = slide.shapes
    .filter(
      (one) =>
        one.id !== shape.id &&
        one.top >= bottom - 2 &&
        one.left < shape.left + shape.width &&
        one.left + one.width > shape.left,
    )
    .map(({ top }) => top - 4);
  return Math.min(...tops, (size?.height ?? 540) * 0.95) - shape.top;
}

/**
 * A larger box for a text that was put on the slide here, whose box is as large as its words were.
 * It grows away from the edge it is at, unless that would be over something or off the slide.
 */
function roomier(text: ShapeState, slide: SlideState, size: PresentationSnapshot['size']) {
  const { left, top, width, height } = text;
  const wide = Math.max(width, Math.ceil(textWidth(text) * 1.05));
  const high = Math.max(height, Math.ceil(textHeight({ ...text, width: wide })));
  const [across, down] = [size?.width ?? 960, size?.height ?? 540];
  const low = top + height / 2 > down / 2;
  const box = {
    left: left - (wide - width) * beforeText(text),
    top: low ? top - (high - height) : top,
    width: wide,
    height: high,
  };
  const inside =
    box.left >= 0 && box.top >= 0 && box.left + wide <= across && box.top + high <= down;
  const free = slide.shapes.every(
    (one) => one.id === text.id || !solid(one) || overlap({ ...text, ...box }, one) <= 0.05,
  );
  return inside && free ? box : undefined;
}

/**
 * A change to a text, made to fit. `held` says that the size it gets is smaller than the one that
 * was asked for.
 */
export function fitText(
  patch: ShapePatch,
  slide: SlideState,
  size: PresentationSnapshot['size'],
): { patch: ShapePatch; held: boolean } {
  const as = { patch, held: false };
  const shape = slide.shapes.find(({ id }) => id === patch.shapeId);
  const now = shape?.font?.size;
  if (!shape?.font || !now) return as;
  if (patch.fontSize === undefined && patch.text === undefined && patch.height === undefined)
    return as;
  const asked = patch.fontSize ?? now;
  const at = (fontSize: number, height = patch.height ?? shape.height): ShapeState => ({
    ...shape,
    text: patch.text ?? shape.text,
    width: patch.width ?? shape.width,
    height,
    font: { ...shape.font!, size: fontSize },
  });
  // Where a text runs over already, new words may do so about as much, but it gets no larger.
  const larger = patch.text === undefined;
  const most = overflow(shape) * (larger ? 1 : 1.1);
  const fits = (one: ShapeState) => overflow(one) <= most;
  if (fits(at(asked))) return as;

  const places = ['left', 'top', 'width', 'height'] as const;
  if (isPlaced(shape) && places.every((place) => patch[place] === undefined)) {
    const box = roomier(at(asked), slide, size);
    const changed = places.filter((place) => box && box[place] !== shape[place]);
    if (box)
      return {
        patch: { ...patch, ...Object.fromEntries(changed.map((place) => [place, box[place]])) },
        held: false,
      };
  }
  const open = [shape.fill, shape.line].every((one) => one === undefined || one === 'none');
  if (open && patch.height === undefined && patch.top === undefined) {
    const height = Math.ceil(textHeight(at(asked)));
    if (height <= roomBelow(shape, slide, size))
      return { patch: { ...patch, height }, held: false };
  }
  const { fontSize: _asked, ...rest } = patch;
  // A size that was asked for never ends below the one there is; a longer text may.
  const least = larger ? now : Math.max(Math.min(SMALLEST_POINTS, now), Math.ceil(now * SMALLEST));
  for (let fontSize = Math.ceil(asked) - 1; fontSize >= least; fontSize--)
    if (fits(at(fontSize)))
      return {
        patch: { ...rest, ...(fontSize !== now && { fontSize }) },
        held: patch.fontSize !== undefined,
      };
  return larger ? { patch: rest, held: true } : as;
}
