import { stillApplies, outcome } from '../../src/presentation/apply-check';
import { reorderedIds, validateEdit } from '../../src/presentation/editing';
import type {
  PresentationAccess,
  PresentationSnapshot,
  ShapePatch,
  SlideState,
} from '../../src/presentation/types';
import { shape } from './deck';

/** What was done, for tests to look at: 'insert 2 after s1', 'remove s3', 'restore', 'order …'. */
export interface FakeDeck extends PresentationAccess {
  now: PresentationSnapshot;
  log: string[];
  /** The speaker notes of slides, by ID. */
  spoken: Record<string, string>;
  /** The ID of a slide that comes back. PowerPoint gives it the old one when that is free. */
  backAs?: (id: string) => string;
  /** Patches PowerPoint takes differently, such as text it shrinks to fit. */
  adjust?: (patch: ShapePatch) => ShapePatch;
}

/** A slide as a quick read has it: its texts and their places, not how they look. */
function brief(slide: SlideState): SlideState {
  return {
    ...slide,
    brief: true,
    shapes: slide.shapes.map(({ font, alignment, fill, line, ...shape }) => shape),
  };
}

/**
 * A PowerPoint in memory that keeps slides, inserts empty ones, and can take slides out. A slow
 * one reads quickly first, as the window does on a Mac, and logs each read.
 */
export function fakeDeck(
  snapshot: PresentationSnapshot,
  selected: string[] = [],
  { slow = false } = {},
): FakeDeck {
  const log: string[] = [];
  let last = 0;
  const renumber = () => {
    deck.now.slides.forEach((slide, i) => (slide.index = i));
    deck.now.slideIds = deck.now.slides.map(({ id }) => id);
  };
  const target = () => ({ slideIds: [...deck.now.slideIds], size: deck.now.size });
  const deck: FakeDeck = {
    now: structuredClone(snapshot),
    log,
    spoken: {},
    async notes(_read, ids) {
      return Object.fromEntries(
        ids.flatMap((id) => (deck.spoken[id] ? [[id, deck.spoken[id]]] : [])),
      );
    },
    capabilities: {
      read: true,
      selected: true,
      reorder: true,
      insert: true,
      create: false,
      thumbnail: false,
      backup: false,
      backgrounds: true,
    },
    async read(scope) {
      const copy = structuredClone(deck.now);
      return scope === 'all'
        ? copy
        : { ...copy, scope, slides: copy.slides.filter(({ id }) => selected.includes(id)) };
    },
    async apply(before, input) {
      const plan = validateEdit(input, before);
      const { changes, left } = stillApplies(before, deck.now, plan);
      const was = structuredClone(deck.now);
      for (const asked of changes) {
        const patch = deck.adjust?.(asked) ?? asked;
        const one = deck.now.slides
          .find(({ id }) => id === patch.slideId)!
          .shapes.find(({ id }) => id === patch.shapeId)!;
        for (const key of ['text', 'left', 'top', 'width', 'height', 'alignment'] as const)
          if (patch[key] !== undefined) Object.assign(one, { [key]: patch[key] });
        if (patch.fontName !== undefined) one.font!.name = patch.fontName;
        if (patch.fontSize !== undefined) one.font!.size = patch.fontSize;
        if (patch.fontColor !== undefined) one.font!.color = patch.fontColor;
        if (patch.bold !== undefined) one.font!.bold = patch.bold;
        if (patch.fillColor !== undefined) one.fill = patch.fillColor;
        if (patch.lineColor !== undefined) one.line = patch.lineColor;
      }
      for (const action of plan.actions ?? [])
        if (action.kind === 'background')
          deck.now.slides.find(({ id }) => id === action.slideId)!.background =
            action.fill as SlideState['background'];
      if (changes.length) log.push(`edit ${changes.length}`);
      if (plan.slideOrder) {
        const order = reorderedIds(before, plan.slideOrder);
        deck.now.slides.sort((a, b) => order.indexOf(a.id) - order.indexOf(b.id));
        renumber();
        log.push(`order ${order.join(' ')}`);
      }
      const made = outcome(changes, was, deck.now);
      const changed = plan.changes.map(({ slideId }) => slideId);
      return {
        snapshot: slow ? merged(before, changed.length ? changed : []) : await deck.read('all'),
        left: [...left, ...made.left],
        differs: made.differs,
      };
    },
    async prepareInsert() {
      return target();
    },
    async insert(_base64, count, _target, afterSlideId) {
      const at =
        afterSlideId === null
          ? 0
          : afterSlideId === undefined
            ? deck.now.slides.length
            : deck.now.slideIds.indexOf(afterSlideId) + 1;
      const made = Array.from({ length: count }, (): SlideState => {
        const id = `new-${++last}`;
        return { id, index: 0, title: id, shapes: [shape('2', { text: id, role: 'title' })] };
      });
      deck.now.slides.splice(at, 0, ...made);
      renumber();
      log.push(
        `insert ${count} ${afterSlideId ? `after ${afterSlideId}` : afterSlideId === null ? 'first' : 'last'}`,
      );
    },
    async copy(slideId, afterSlideId) {
      const from = deck.now.slides.find(({ id }) => id === slideId)!;
      const at = afterSlideId === null ? 0 : deck.now.slideIds.indexOf(afterSlideId) + 1;
      if (!from || (afterSlideId !== null && !at)) throw new Error('No such slide.');
      deck.now.slides.splice(at, 0, { ...structuredClone(from), id: `copy-${++last}` });
      renumber();
      log.push(`copy ${slideId} ${afterSlideId ? `after ${afterSlideId}` : 'first'}`);
    },
    async write(boxes) {
      for (const { slideId, box } of boxes) {
        const {
          fontName,
          fontSize,
          fontColor,
          bold = false,
          alignment,
          name,
          text,
          ...place
        } = box;
        const slide = deck.now.slides.find(({ id }) => id === slideId)!;
        // PowerPoint counts the objects of each slide by themselves.
        const next = Math.max(...slide.shapes.map(({ id }) => Number(id) || 1), 1) + 1;
        slide.shapes.push(
          shape(String(next), {
            ...place,
            name,
            text,
            type: 'TextBox',
            font: { name: fontName ?? 'Arial', size: fontSize, color: fontColor, bold },
            alignment,
          }),
        );
      }
      log.push(`write ${boxes.map(({ slideId }) => slideId).join(' ')}`);
    },
    async erase(objects) {
      for (const { slideId, shapeId, name } of objects) {
        const slide = deck.now.slides.find(({ id }) => id === slideId)!;
        const at = slide.shapes.findIndex((one) => one.id === shapeId && one.name === name);
        if (at < 0) throw new Error('No such object.');
        slide.shapes.splice(at, 1);
      }
      log.push(`erase ${objects.map(({ slideId, shapeId }) => `${slideId}/${shapeId}`).join(' ')}`);
    },
    async remove(ids) {
      const before = [...deck.now.slideIds];
      const gone = deck.now.slides.filter(({ id }) => ids.includes(id));
      deck.now.slides = deck.now.slides.filter(({ id }) => !ids.includes(id));
      renumber();
      log.push(`remove ${ids.join(' ')}`);
      return async () => {
        const renamed: Record<string, string> = {};
        for (const slide of gone) {
          const ahead = before.slice(0, before.indexOf(slide.id)).reverse();
          const anchor = ahead
            .map((id) => renamed[id] ?? id)
            .find((id) => deck.now.slideIds.includes(id));
          const id = deck.backAs?.(slide.id) ?? `back-${++last}`;
          renamed[slide.id] = id;
          deck.now.slides.splice(anchor ? deck.now.slideIds.indexOf(anchor) + 1 : 0, 0, {
            ...slide,
            id,
          });
          renumber();
        }
        log.push(`restore ${gone.length}`);
        return renamed;
      };
    },
    async discard(ids) {
      if (!ids.every((id) => deck.now.slideIds.includes(id))) throw new Error('No such slide.');
      deck.now.slides = deck.now.slides.filter(({ id }) => !ids.includes(id));
      renumber();
      log.push(`discard ${ids.join(' ')}`);
    },
    create: async () => {},
    thumbnail: async () => '',
    backup: async () => new Blob([]),
    ...(slow && {
      async overview() {
        log.push('overview');
        const copy = structuredClone(deck.now);
        return {
          snapshot: {
            ...copy,
            slides: copy.slides.map((one) => (selected.includes(one.id) ? one : brief(one))),
          },
          selected: [...selected],
        };
      },
      async complete(before: PresentationSnapshot, ids: string[]) {
        log.push(`complete ${ids.join(' ')}`);
        return merged(before, ids);
      },
    }),
  };
  /** A read with these slides as they are now, in full. */
  const merged = (before: PresentationSnapshot, ids: string[]) => ({
    ...structuredClone(before),
    slides: before.slides.map((one) =>
      structuredClone(
        ids.includes(one.id) ? deck.now.slides.find(({ id }) => id === one.id)! : one,
      ),
    ),
  });
  return deck;
}
