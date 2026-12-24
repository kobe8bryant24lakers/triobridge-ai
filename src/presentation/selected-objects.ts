import { asksForWholeSlide } from '../core/intent';
import type { PresentationSnapshot } from './types';

/**
 * The objects a slide change is about: the ones selected on the slide that was read. It is about
 * the slide itself when nothing on it is selected, when only the cursor is in a text, and when
 * the words mean the whole slide.
 */
export function objectsToChange(
  { scope, slides, selectedShapeIds, typing }: PresentationSnapshot,
  words = '',
): string[] | undefined {
  // An object's ID is its own on its slide only.
  if (scope !== 'selected' || slides.length !== 1 || typing || asksForWholeSlide(words))
    return undefined;
  const read = new Set(slides[0].shapes.map(({ id }) => id));
  const ids = selectedShapeIds.filter((id) => read.has(id));
  return ids.length ? ids : undefined;
}
