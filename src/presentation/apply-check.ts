import { t } from '../i18n';
import { originalValue, slidesChanged, UnsupportedEditError } from './editing';
import type {
  DifferentValue,
  EditProposal,
  LeftChange,
  PresentationSnapshot,
  ShapePatch,
  ShapeState,
} from './types';

// What becomes of a proposal in PowerPoint: which changes can still be written once the slides
// have been read again, and afterwards what PowerPoint made of them.

/** A model writes \n. PowerPoint has \r between paragraphs and \v within one. */
const lines = (text: unknown) => String(text ?? '').replace(/\r\n?|[\v\u2028\u2029]/g, '\n');

/** Whether a value is the one asked for, as nearly as PowerPoint says it. */
export function sameValue(key: string, asked: unknown, found: unknown): boolean {
  if (key === 'text') return lines(asked) === lines(found);
  if (typeof asked === 'number' && typeof found === 'number')
    return Math.abs(asked - found) <= 0.15;
  if (typeof asked === 'string' && typeof found === 'string')
    return asked.toUpperCase() === found.toUpperCase();
  return asked === found;
}

export function shapeOf(
  { slides }: PresentationSnapshot,
  { slideId, shapeId }: { slideId: string; shapeId?: string },
): ShapeState | undefined {
  return slides.find(({ id }) => id === slideId)?.shapes.find(({ id }) => id === shapeId);
}

/** The values a change asks for, without the object they are for. */
export function askedOf({ slideId: _slide, shapeId: _shape, ...asked }: ShapePatch) {
  return Object.entries(asked);
}

/** `text` in the line breaks `like` uses, so that writing it leaves the other paragraphs alone. */
export function inBreaksOf(like: string, text: string, otherwise = '\n'): string {
  const own = ['\r', '\v'].find((mark) => like.includes(mark)) ?? otherwise;
  return text.replace(/\r\n?|\n/g, own);
}

/**
 * The changes of a proposal that can still be written, and the ones to leave out. The slides may
 * have changed since they were read: the person went on working, or PowerPoint fitted a text to
 * its box. Only words edited since are left alone, because writing would lose them. Everything
 * else becomes what was reviewed and chosen.
 */
export function stillApplies(
  reviewed: PresentationSnapshot,
  now: PresentationSnapshot,
  proposal: EditProposal,
): { changes: ShapePatch[]; left: LeftChange[] } {
  const same = (a: unknown, b: unknown) => JSON.stringify(a) === JSON.stringify(b);
  if (
    !same(reviewed.size, now.size) ||
    (proposal.slideOrder && !same(reviewed.slideIds, now.slideIds))
  )
    throw slidesChanged();
  const left: LeftChange[] = [];
  const changes = proposal.changes.filter((patch) => {
    const found = shapeOf(now, patch);
    const edited =
      patch.text !== undefined &&
      !sameValue('text', shapeOf(reviewed, patch)?.text, found?.text) &&
      !sameValue('text', patch.text, found?.text);
    if (found && !edited) return true;
    const { slideId, shapeId } = patch;
    left.push({ slideId, shapeId, why: found ? 'changed' : 'deleted' });
    return false;
  });
  if (left.length && !changes.length && !proposal.actions?.length && !proposal.slideOrder)
    throw slidesChanged();
  return { changes, left };
}

/** Says that PowerPoint took no change at all. The proposal can still be applied. */
export function nothingTaken() {
  return new UnsupportedEditError(
    t(
      'PowerPoint 没有接受这些改动，页面没有变化。请检查演示稿是否为只读，或对象是否已锁定。',
      'PowerPoint didn’t accept these changes, and the slides are as they were. Check whether the presentation is read-only or the objects are locked.',
    ),
  );
}

/** What a change asks for that isn't there yet. */
export function missing(patch: ShapePatch, found: ShapeState): [string, unknown][] {
  return askedOf(patch).filter(([key, value]) => !sameValue(key, value, originalValue(found, key)));
}

/** Values PowerPoint may set itself: text shrinks to fit its box, a box grows with its text, a
    picture keeps its proportions. */
const FITTED = ['fontSize', 'width', 'height'];

/**
 * What PowerPoint made of the changes written. The values that came out differently are listed as
 * they are now. A change of which it took nothing is one left out.
 */
export function outcome(
  written: ShapePatch[],
  before: PresentationSnapshot,
  after: PresentationSnapshot,
): { left: LeftChange[]; differs: DifferentValue[] } {
  const left: LeftChange[] = [],
    differs: DifferentValue[] = [];
  for (const patch of written) {
    const { slideId, shapeId } = patch;
    const was = shapeOf(before, patch),
      found = shapeOf(after, patch);
    if (!found) {
      left.push({ slideId, shapeId, why: 'deleted' });
      continue;
    }
    const values = missing(patch, found);
    const refused =
      values.length === askedOf(patch).length &&
      values.some(([key]) => !FITTED.includes(key)) &&
      values.every(
        ([key]) => was && sameValue(key, originalValue(was, key), originalValue(found, key)),
      );
    if (refused) left.push({ slideId, shapeId, why: 'refused' });
    else
      for (const [key] of values)
        differs.push({ slideId, shapeId, key, now: originalValue(found, key) ?? null });
  }
  return { left, differs };
}
