import { t } from '../i18n';
import { editRequest, validateEdit, type EditPart } from './editing';
import { MATERIAL_LIMITS, requestLength } from './materials';
import { actionKey } from './page-edits';
import type { EditProposal, MaterialContext, PresentationSnapshot, SlideState } from './types';
import { json } from './validation';

// What a model answers to a slide change, and how a deck too large for one request is asked for.

/** A change a reply asks for that can't be made, and why. */
export interface Omitted {
  slideId?: string;
  shapeId?: string;
  why: string;
}
export interface EditReading {
  proposal: EditProposal;
  omitted: Omitted[];
  /** How many changes weren't for the selected objects, when only those may be changed. */
  outside?: number;
  /** The model stopped before it had said everything. */
  unfinished?: boolean;
}

const MOST_SUMMARY = 600;
const isObject = (value: unknown): value is Record<string, unknown> =>
  Boolean(value) && typeof value === 'object' && !Array.isArray(value);

/** Two entries for one object are one: what the later one says goes. A null says nothing. */
function merged(values: unknown[]): unknown[] {
  const found = new Map<unknown, unknown>();
  for (const entry of values) {
    const value = isObject(entry)
      ? Object.fromEntries(Object.entries(entry).filter(([, field]) => field !== null))
      : entry;
    const key = isObject(value) ? JSON.stringify([value.slideId, value.shapeId]) : value;
    const earlier = found.get(key);
    found.set(key, isObject(earlier) && isObject(value) ? { ...earlier, ...value } : value);
  }
  return [...found.values()];
}

/**
 * Reads a model's reply change by change, under the rules of `validateEdit`: one that can't be
 * made is left out with its reason instead of refusing the others. With `only`, what isn't for
 * those objects is dropped before anything is checked. It throws when nothing in the reply can be
 * used.
 */
export function readEdit(
  raw: string | Record<string, unknown>,
  snapshot: PresentationSnapshot,
  only?: string[],
): EditReading {
  const data = typeof raw === 'string' ? json(raw) : raw;
  const { changes, actions, slideOrder } = data;
  // Not a proposal at all: said as it always was.
  if (!Array.isArray(changes)) return { proposal: validateEdit(data, snapshot), omitted: [] };
  if (only) return forObjects(data, changes, snapshot, only);
  const summary =
    typeof data.summary === 'string' && data.summary.trim()
      ? data.summary
          .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
          .trim()
          .slice(0, MOST_SUMMARY)
      : t('按要求修改。', 'Changes as you asked.');
  const proposal: EditProposal = { summary, changes: [] };
  const omitted: Omitted[] = [];
  const take = (part: object, at: unknown, keep: (checked: EditProposal) => void) => {
    try {
      keep(validateEdit({ summary, changes: [], ...part }, snapshot));
    } catch (error) {
      const place = isObject(at) ? at : {};
      omitted.push({
        ...(typeof place.slideId === 'string' && { slideId: place.slideId }),
        ...(typeof place.shapeId === 'string' && { shapeId: place.shapeId }),
        why: error instanceof Error ? error.message : String(error),
      });
    }
  };
  for (const change of merged(changes))
    take({ changes: [change] }, change, (checked) => proposal.changes.push(...checked.changes));
  const pages: NonNullable<EditProposal['actions']> = [];
  for (const action of Array.isArray(actions) ? actions : [])
    take({ actions: [action] }, action, ({ actions: [page] = [] }) => {
      // Two slides to insert after the same one, or two charts for one: only one can be meant.
      if (page && pages.some((other) => actionKey(other) === actionKey(page)))
        throw new Error(t('页面改动重复。', 'Duplicate slide edit.'));
      if (page) pages.push(page);
    });
  if (pages.length) proposal.actions = pages;
  if (slideOrder !== undefined)
    take({ slideOrder }, undefined, (checked) => {
      if (checked.slideOrder) proposal.slideOrder = checked.slideOrder;
    });
  const nothing = !proposal.changes.length && !pages.length && !proposal.slideOrder;
  if (nothing && omitted.length) throw new Error(omitted[0].why);
  return { proposal, omitted };
}

/** Reads a reply that may only change these objects of the one slide it is about. */
function forObjects(
  { summary, actions, slideOrder }: Record<string, unknown>,
  changes: unknown[],
  snapshot: PresentationSnapshot,
  only: string[],
): EditReading {
  const theirs = changes.filter(
    (change) =>
      isObject(change) &&
      change.slideId === snapshot.slides[0].id &&
      only.includes(String(change.shapeId)),
  );
  const reading = readEdit({ summary, changes: theirs }, snapshot);
  const pages = (Array.isArray(actions) ? actions.length : 0) + (slideOrder === undefined ? 0 : 1);
  return { ...reading, outside: changes.length - theirs.length + pages };
}

/** What one of several requests holds: enough to see a few slides together, and a reply that fits
    in what models write at once. */
const PART = { characters: 24_000, objects: 90 };

/**
 * The slides a request is about, as they go to the model: all together when they fit in one
 * request, and otherwise cut between slides into parts, in order. A slide is never cut.
 */
export function editParts(
  context: MaterialContext,
  snapshot: PresentationSnapshot,
  brief: string,
): PresentationSnapshot[] {
  const lengthOf = (slides: SlideState[]) =>
    requestLength(context, editRequest({ ...snapshot, slides }, brief));
  if (lengthOf(snapshot.slides) <= MATERIAL_LIMITS.text) return [snapshot];
  const fixed = lengthOf([]);
  // The part's own lines, and what it is told about the first one, need room too.
  const room = Math.min(PART.characters, MATERIAL_LIMITS.text - fixed - EARLIER - 500);
  const groups: SlideState[][] = [];
  let characters = 0,
    objects = 0;
  for (const slide of snapshot.slides) {
    const length = lengthOf([slide]) - fixed;
    if (
      !groups.length ||
      characters + length > room ||
      objects + slide.shapes.length > PART.objects
    ) {
      groups.push([]);
      characters = objects = 0;
    }
    groups[groups.length - 1].push(slide);
    characters += length;
    objects += slide.shapes.length;
  }
  return groups.map((slides) => ({ ...snapshot, slides }));
}

/** How long the changes of the first part may be when the others are shown them. */
const EARLIER = 3_000;

/** What a later part is told: which slides it has of how many, and how the first ones were done. */
export function partOf(snapshot: PresentationSnapshot, first?: EditProposal): EditPart {
  const part: EditPart = { of: snapshot.slideIds.length };
  if (!first) return part;
  const changes = first.changes.slice(0, 12);
  while (JSON.stringify({ summary: first.summary, changes }).length > EARLIER && changes.length)
    changes.pop();
  return { ...part, earlier: { summary: first.summary, changes } };
}

/** The parts' proposals as one, with each thing they say said once. */
export function joinReadings(readings: EditReading[]): EditReading {
  if (readings.length === 1) return readings[0];
  const summaries = [...new Set(readings.map(({ proposal }) => proposal.summary))];
  const actions = readings.flatMap(({ proposal }) => proposal.actions ?? []);
  return {
    proposal: {
      summary: summaries.join(' ').slice(0, MOST_SUMMARY),
      changes: readings.flatMap(({ proposal }) => proposal.changes),
      ...(actions.length ? { actions } : {}),
    },
    omitted: readings.flatMap(({ omitted }) => omitted),
    ...(readings.some(({ outside }) => outside !== undefined) && {
      outside: readings.reduce((total, { outside = 0 }) => total + outside, 0),
    }),
    ...(readings.some(({ unfinished }) => unfinished) && { unfinished: true }),
  };
}

/** The changes of a proposal that are for these slides. */
export function onSlides(proposal: EditProposal, slides: SlideState[]): EditProposal {
  const ids = new Set(slides.map(({ id }) => id));
  const actions = proposal.actions?.filter(({ slideId }) => ids.has(slideId));
  return {
    summary: proposal.summary,
    changes: proposal.changes.filter(({ slideId }) => ids.has(slideId)),
    ...(actions?.length ? { actions } : {}),
  };
}
