import { t } from '../../i18n';
import { FixedSlideError, originalValue, UnsupportedEditError } from '../../presentation/editing';
import { askedOf, sameValue, shapeOf } from '../../presentation/apply-check';
import { renderDeck, WIDE } from '../../presentation/render';
import type {
  DeckSlide,
  DifferentValue,
  LeftChange,
  MaterialContext,
  NewText,
  PageEdit,
  PresentationAccess,
  PresentationInsertTarget,
  PresentationSnapshot,
  ShapePatch,
  SlideState,
} from '../../presentation/types';
import type { DeckChange, NewSlides } from './changes';
import { readDeck, type DeckRead, type KnownSlide } from './map';
import { afterChanges } from './review';
import {
  filledIn,
  isPlaced,
  likeTemplate,
  newName,
  onMost,
  repeatedTexts,
  type Repeated,
} from './repeated';

/** Goes back over one step. Returns how many values it had to leave. */
type Undo = () => Promise<number>;

export interface Applied {
  /** The deck as it is afterwards. */
  read: DeckRead;
  /** Changes that weren't made, and values that PowerPoint set differently. */
  left: LeftChange[];
  differs: DifferentValue[];
  /** The slides each change made, by its id. */
  made: Record<string, string[]>;
  /** Changes, by id, that it didn't come to: it was stopped, or something failed before. */
  skipped: string[];
  /** Slides that were to be replaced, and stay because someone changed them since. */
  kept: string[];
  /** Slides that had to stay as they are, since Undo couldn't bring them back here, and why. */
  fixed: { slideId: string; why: string }[];
  /** What was done, last first. */
  undo: Undo[];
  /** It was stopped before all of it was done. */
  stopped?: boolean;
  /** What kept the rest from being done. What was done before it can still be undone. */
  failed?: unknown;
}
export interface ApplyOptions {
  signal?: AbortSignal;
  /** Says what is being done: changing slides, or a change that is one step of its own. */
  progress?: (kind: DeckChange['kind'], change?: DeckChange) => void;
}

/** What a new slide shows that PowerPoint won't say of it later. */
function whatIsOn(slide: DeckSlide, { materials }: MaterialContext): KnownSlide {
  const { layout, chart, notes } = slide;
  const table = materials.flatMap(({ tables }) => tables).find(({ id }) => id === chart?.tableId);
  const own = { layout, slide, ...(notes && { notes }) };
  if (!chart || !table) return own;
  const columns = [chart.category, ...chart.series];
  const rows = [table.headers, ...table.rows].map((row) => columns.map((at) => row[at] ?? null));
  return { ...own, chart: { type: chart.type, ...(chart.unit && { unit: chart.unit }), rows } };
}

/**
 * New slides with what was said to the ones they replace, which comes first and stays as it is.
 * Slide by slide where the number is the same, otherwise all to the first.
 */
function withNotes(made: NewSlides, old: string[]): NewSlides {
  const each = old.length === made.slides.length;
  const all = old.filter(Boolean).join('\n\n');
  if (!all) return made;
  const slides = made.slides.map((slide, i) => {
    const before = each ? old[i] : i ? '' : all;
    if (!before) return slide;
    const added = slide.notes.split('\n').filter((line) => !before.includes(line.trim() || '\n'));
    return { ...slide, notes: [before, added.join('\n').trim()].filter(Boolean).join('\n\n') };
  });
  return { ...made, slides };
}

/**
 * Makes changes and takes them back. One editor serves a whole conversation: slides that come
 * back have new IDs, and it knows them under their old ones.
 */
export function createDeckEditor(access: PresentationAccess) {
  const renamed = new Map<string, string>();
  const known = new Map<string, KnownSlide>();
  const now = (id: string): string => (renamed.has(id) ? now(renamed.get(id)!) : id);
  /** The ID that a slide has now. PowerPoint may give it the one it had, or had before that. */
  function rename(old: string, id: string) {
    renamed.set(old, id);
    renamed.delete(id);
  }

  /** A window can have several presentations open: what is done stays in the one that was read. */
  function sameAs(
    read: PresentationSnapshot,
    other: PresentationSnapshot | PresentationInsertTarget,
  ) {
    if (access.sameDocument?.(read, other) === false)
      throw new Error(
        t(
          '当前演示稿已切换或另存，没有改动。请回到原来的演示稿再试。',
          'Another presentation is in front, or this one was saved under a new name, so nothing was changed. Go back to the original and try again.',
        ),
      );
  }
  /** The deck as it is now, with these slides in full. */
  async function current(read: PresentationSnapshot, slideIds: string[] = []) {
    const found = access.overview ? (await access.overview()).snapshot : await access.read('all');
    sameAs(read, found);
    const brief = found.slides
      .filter(({ id, brief }) => brief && slideIds.includes(id))
      .map(({ id }) => id);
    return brief.length && access.complete ? access.complete(found, brief) : found;
  }

  async function insert(
    made: NewSlides,
    /** The slide they go after, of those there are now. */
    after: (slideIds: string[]) => string | null | undefined,
    read: PresentationSnapshot,
    /** What was said to the slides they replace. It is the person's, and not for the model. */
    spoken: string[] = [],
  ) {
    const { slides, context, theme } = withNotes(made, spoken);
    const target = await access.prepareInsert();
    sameAs(read, target);
    const deck = { title: slides[0].title, slides };
    const base64 = await renderDeck(deck, context, theme, target.size ?? WIDE);
    await access.insert(base64, slides.length, target, after(target.slideIds));
    const { slideIds } = await access.prepareInsert();
    const ids = slideIds.filter((id) => !target.slideIds.includes(id));
    ids.forEach((id, i) => slides[i] && known.set(id, whatIsOn(made.slides[i], context)));
    return ids;
  }
  /**
   * Changes objects of a copy. They stand in the same order as on the slide it is from, but may
   * have other IDs. What isn't taken is told with the names of that slide.
   */
  async function changeCopy(patches: ShapePatch[], id: string, before: PresentationSnapshot) {
    const from = before.slides.find((slide) => slide.id === patches[0].slideId)!;
    const deck = await current(before, [id]);
    const copy = deck.slides.find((slide) => slide.id === id);
    const alike = copy?.shapes.length === from.shapes.length;
    const names = new Map<string, string>();
    const own = patches.flatMap((patch): ShapePatch[] => {
      const at = from.shapes.findIndex((shape) => shape.id === patch.shapeId);
      const shape = alike
        ? copy?.shapes[at]
        : copy?.shapes.find((shape) => shape.id === patch.shapeId);
      if (!shape) return [];
      names.set(shape.id, patch.shapeId);
      return [{ ...patch, slideId: id, shapeId: shape.id }];
    });
    const named = <T extends { shapeId?: string }>(one: T) => ({
      ...one,
      slideId: from.id,
      shapeId: names.get(one.shapeId ?? '') ?? '',
    });
    const missing = patches
      .filter(({ shapeId }) => ![...names.values()].includes(shapeId))
      .map(({ shapeId }): LeftChange => ({ slideId: from.id, shapeId, why: 'deleted' }));
    if (!own.length) return { left: missing, differs: [] };
    const result = await access.apply(deck, { summary: '-', changes: own });
    return {
      left: [...missing, ...result.left.map(named)],
      differs: result.differs.map(named),
    };
  }
  /** A copy of a slide as it is now, after the one that `after` finds. Returns its ID. */
  async function copyOf(
    id: string,
    after: (slideIds: string[]) => string | null,
    read: PresentationSnapshot,
  ) {
    const { slideIds: there } = await access.prepareInsert();
    try {
      await access.copy!(now(id), after(there), read);
    } catch (error) {
      if (error instanceof FixedSlideError) error.slideIds = [id];
      throw error;
    }
    const { slideIds } = await access.prepareInsert();
    return slideIds.filter((one) => !there.includes(one));
  }
  /** Takes slides out: all that can go, when one of them has to stay. The error says which do. */
  async function takeOut(
    ids: string[],
    read: PresentationSnapshot,
    done: (step: Undo) => void,
  ): Promise<void> {
    try {
      const restore = await access.remove!(ids.map(now), read);
      done(async () => {
        for (const [old, id] of Object.entries(await restore())) rename(old, id);
        return 0;
      });
    } catch (error) {
      if (!(error instanceof FixedSlideError)) throw error;
      error.slideIds = ids.length === 1 ? ids : [];
      if (ids.length > 1)
        for (const id of ids)
          await takeOut([id], read, done).catch((other) => {
            if (!(other instanceof FixedSlideError)) throw other;
            error.slideIds.push(id);
          });
      throw error;
    }
  }
  /**
   * New slides out again, but for those that the person has deleted by now. Where slides can't be
   * taken out, PowerPoint's own undo is left.
   */
  const withoutNew = (ids: string[], read: PresentationSnapshot): Undo[] =>
    access.discard
      ? [
          async () => {
            const { slideIds } = await access.prepareInsert();
            const own = ids.map(now).filter((id) => slideIds.includes(id));
            if (own.length) await access.discard!(own, read);
            return 0;
          },
        ]
      : [];

  /** Which of these slides have other words by now than when they were read. */
  async function changedSince(read: PresentationSnapshot, slideIds: string[]) {
    const words = (deck: PresentationSnapshot, id: string) =>
      JSON.stringify(
        deck.slides.find((slide) => slide.id === id)?.shapes.map(({ text = '' }) => text),
      );
    const deck = access.complete
      ? await access.complete(read, slideIds.map(now))
      : await access.read('all');
    return slideIds.filter((id) => words(read, id) !== words(deck, now(id)));
  }

  /** The values before `patches`, for objects that still have what was set. */
  function oldValues(patches: ShapePatch[], before: PresentationSnapshot): Undo {
    return async () => {
      const deck = await current(
        before,
        patches.map(({ slideId }) => now(slideId)),
      );
      let left = 0;
      const back = patches.flatMap((patch): ShapePatch[] => {
        const slideId = now(patch.slideId);
        const found = shapeOf(deck, { slideId, shapeId: patch.shapeId });
        const old = shapeOf(before, patch);
        if (!found || !old) return (left++, []);
        const values: Record<string, unknown> = {};
        let kept = false;
        for (const [key, set] of askedOf(patch)) {
          const was = originalValue(old, key);
          // Changed since by the person, or several values at once, which can't be told.
          if (!sameValue(key, set, originalValue(found, key)) || was === null || was === undefined)
            kept = true;
          else values[key] = was;
        }
        if (kept) left++;
        return Object.keys(values).length ? [{ slideId, shapeId: patch.shapeId, ...values }] : [];
      });
      if (back.length) await access.apply(deck, { summary: '-', changes: back });
      return left;
    };
  }
  /** The texts that were put on slides, off again, but for those with other words by now. */
  function withoutTexts(
    boxes: { slideId: string; box: NewText }[],
    before: PresentationSnapshot,
  ): Undo {
    return async () => {
      const deck = await current(
        before,
        boxes.map(({ slideId }) => now(slideId)),
      );
      const found = boxes.flatMap(({ slideId, box: { name, text } }) => {
        const shapes = deck.slides.find(({ id }) => id === now(slideId))?.shapes ?? [];
        const shape = shapes.find((one) => one.name === name && sameValue('text', text, one.text));
        return shape ? [{ slideId: now(slideId), shapeId: shape.id, name }] : [];
      });
      if (found.length) await access.erase!(found, before);
      return boxes.length - found.length;
    };
  }
  /** How a text that is on many slides looks, from the first of them that is still there. */
  async function lookOf(
    on: { slideId: string; shapeId: string }[],
    before: PresentationSnapshot,
  ): Promise<Omit<NewText, 'name' | 'text'> | undefined> {
    const read = before.slides.find(
      ({ id, brief }) => !brief && on.some((one) => one.slideId === id),
    );
    const { slideId, shapeId } = on.find((one) => one.slideId === read?.id) ?? on[0];
    const slides = read ? [read] : (await current(before, [now(slideId)])).slides;
    const shape = slides
      .find(({ id }) => id === slideId || id === now(slideId))
      ?.shapes.find(({ id }) => id === shapeId);
    if (!shape) return undefined;
    const { left, top, width, height, font, alignment } = shape;
    return {
      ...{ left, top, width, height },
      ...(font?.name && { fontName: font.name }),
      fontSize: font?.size ?? 12,
      fontColor: font?.color ?? '#333333',
      ...(font?.bold && { bold: true }),
      alignment: (alignment as NewText['alignment']) ?? 'Left',
    };
  }
  /**
   * The texts that most slides have, as they have to be with the slides there are now: the numbers
   * put right, and on new slides what the others have. What the person changed stays. `was` is the
   * deck that was read, with what this request sets on it and takes off, and `instead` tells which
   * of its slides a new one stands in for: without the text there, it is on neither.
   */
  async function putRight(
    repeated: (Repeated & { look?: NewText })[],
    was: PresentationSnapshot,
    instead: Map<string, string[]>,
    before: PresentationSnapshot,
    done: (step: Undo) => void,
  ) {
    const deck = await current(before);
    const { slides } = deck;
    const isNew = (id: string) => !before.slideIds.some((old) => now(old) === id);
    const patches: ShapePatch[] = [];
    const boxes: { slideId: string; box: NewText }[] = [];
    for (const { template, on, most, look: given } of repeated) {
      // With any number: a copy still has the one of its slide.
      const like = likeTemplate(template);
      const text = (index: number) => filledIn(template, index + 1, slides.length);
      const its = (slide?: SlideState) =>
        slide?.shapes.find((shape) => isPlaced(shape) && like.test(shape.text ?? ''));
      const had = (id: string) =>
        on.some(({ slideId }) => slideId === id) || its(was.slides.find((one) => one.id === id));
      const without: SlideState[] = [];
      for (const slide of slides) {
        const own = its(slide);
        if (!own && isNew(slide.id) && (instead.get(slide.id)?.some(had) ?? most))
          without.push(slide);
        if (own && own.text !== text(slide.index))
          patches.push({ slideId: slide.id, shapeId: own.id, text: text(slide.index) });
      }
      const look = without.length ? (given ?? (await lookOf(on, was))) : undefined;
      for (const { id, index } of look ? without : [])
        boxes.push({ slideId: id, box: { ...look!, name: newName(), text: text(index) } });
    }
    if (patches.length) {
      await access.apply(deck, { summary: '-', changes: patches });
      done(oldValues(patches, deck));
    }
    if (boxes.length) {
      await access.write!(boxes, before);
      done(withoutTexts(boxes, before));
    }
  }
  /** Objects off a copy of their slide, which takes its place. Returns the copy's ID. */
  async function eraseOn(slideId: string, shapeIds: string[], read: PresentationSnapshot) {
    const from = now(slideId);
    const [id] = await copyOf(slideId, () => from, read);
    try {
      const { slides } = await current(read, [from, id]);
      const [own, copy] = [from, id].map((one) => slides.find((slide) => slide.id === one)!);
      // They stand in the same order there, but may have other IDs.
      const at = shapeIds.map((one) => own.shapes.findIndex((shape) => shape.id === one));
      if (at.includes(-1) || own.shapes.length !== copy.shapes.length)
        throw new Error(
          t(
            '对象已经变化，没有删除。请再试一次。',
            'The objects have changed, so nothing was deleted. Try again.',
          ),
        );
      const gone = at.map((index) => copy.shapes[index]);
      await access.erase!(
        gone.map((shape) => ({ slideId: id, shapeId: shape.id, name: shape.name })),
        read,
      );
    } catch (error) {
      await access.discard!([id], read);
      throw error;
    }
    const was = known.get(from);
    if (was) known.set(id, was);
    return id;
  }
  function oldBackgrounds(slideIds: string[], before: PresentationSnapshot): Undo {
    return async () => {
      const deck = await current(before);
      let left = 0;
      const actions = slideIds.flatMap((id): PageEdit[] => {
        const fill = before.slides.find((slide) => slide.id === id)?.background;
        const slideId = now(id);
        if (!deck.slides.some((slide) => slide.id === slideId)) return (left++, []);
        if (fill?.kind === 'master' || fill?.kind === 'solid' || fill?.kind === 'gradient')
          return [{ kind: 'background', slideId, fill }];
        return (left++, []);
      });
      if (actions.length) await access.apply(deck, { summary: '-', changes: [], actions });
      return left;
    };
  }
  function oldOrder(before: PresentationSnapshot): Undo {
    return async () => {
      const deck = await current(before);
      const wanted = before.slideIds.map(now).filter((id) => deck.slideIds.includes(id));
      const others = deck.slideIds.filter((id) => !wanted.includes(id));
      await access.apply(deck, {
        summary: '-',
        changes: [],
        slideOrder: [...wanted, ...others],
      });
      return 0;
    };
  }

  return {
    /** The slides that were made here, by ID, and what is on them. */
    known: known as ReadonlyMap<string, KnownSlide>,
    /**
     * Makes `changes`, in this order: copies of slides as they are, changes to what is there, new
     * texts, objects that go, new and rebuilt slides, deletions, moves.
     */
    async apply(
      read: DeckRead,
      changes: DeckChange[],
      { signal, progress = () => {} }: ApplyOptions = {},
    ): Promise<Applied> {
      const undo: Undo[] = [];
      const done = (step: Undo) => void undo.unshift(step);
      const left: LeftChange[] = [];
      const differs: DifferentValue[] = [];
      const made: Record<string, string[]> = {};
      const kept: string[] = [];
      const fixed: Applied['fixed'] = [];
      const patches = changes.flatMap((one) => (one.kind === 'edit' ? [one.patch] : []));
      const fills = changes.flatMap((one): PageEdit[] =>
        one.kind === 'background'
          ? [{ kind: 'background', slideId: one.slideId, fill: one.fill }]
          : [],
      );
      const { snapshot } = read;
      // Speaker notes go on with a slide that is made again. They are read before anything changes.
      const replaced = changes.flatMap((one) =>
        one.kind === 'rebuild' && !one.keep ? one.slideIds : [],
      );
      const spoken = replaced.length
        ? await access.notes?.(snapshot, replaced.map(now)).catch(() => undefined)
        : undefined;
      // What was put after a slide so far, or at the front under '': what goes to the same place
      // follows it. And the slides that took the place of one that was made again.
      const behind = new Map<string, string>();
      const again = new Map<string, string[]>();
      // The slides that were read, by each new one that stands in for them or is a copy.
      const instead = new Map<string, string[]>();
      const put = (after: string | undefined, ids: string[]) =>
        behind.set(after ?? '', ids[ids.length - 1]);
      /**
       * Which of the slides there are now something meant for after slide `id` goes after. When
       * that one is gone it is the nearest before it, and null is the front.
       */
      function place(id: string | undefined, there: string[]): string | null {
        const earlier = snapshot.slideIds.slice(0, snapshot.slideIds.indexOf(id ?? '') + 1);
        const known = [
          ...earlier.reverse().flatMap((one) => [behind.get(one), now(one)]),
          behind.get(''),
        ];
        return known.find((one) => one !== undefined && there.includes(one)) ?? null;
      }
      // The deck after the changes, when PowerPoint has said it with them and nothing else moved.
      let after: PresentationSnapshot | undefined;
      const steps: { ids: string[]; run: () => Promise<void> }[] = [];
      const step = (ids: string[], run: () => Promise<void>) => steps.push({ ids, run });
      for (const one of changes)
        if (one.kind === 'copy')
          step([one.id], async () => {
            progress('copy', one);
            const ids = await copyOf(one.slideId, (there) => place(one.afterId, there), snapshot);
            made[one.id] = ids;
            for (const id of ids) instead.set(id, [one.slideId]);
            undo.unshift(...withoutNew(ids, snapshot));
            put(one.afterId, ids);
            if (!one.patches || !ids.length) return;
            const result = await changeCopy(one.patches, ids[0], snapshot);
            left.push(...result.left);
            differs.push(...result.differs);
          });
      const copied = steps.length > 0;
      const inPlace = changes.filter(({ kind }) => kind === 'edit' || kind === 'background');
      if (inPlace.length)
        step(
          inPlace.map(({ id }) => id),
          async () => {
            progress('edit');
            const ids = fills.map(({ slideId }) => slideId);
            // With a copy in it, the deck isn't the one that was read any more.
            const deck = copied
              ? await current(snapshot, [...patches.map(({ slideId }) => slideId), ...ids])
              : snapshot;
            let missed: LeftChange[];
            try {
              const result = await access.apply(deck, {
                summary: '-',
                changes: patches,
                ...(fills.length && { actions: fills }),
              });
              after = result.snapshot;
              missed = result.left;
              differs.push(...result.differs);
            } catch (error) {
              // It took none of them. The rest can still be done.
              if (!(error instanceof UnsupportedEditError)) throw error;
              missed = [
                ...patches.map(({ slideId, shapeId }) => ({
                  slideId,
                  shapeId,
                  why: 'refused' as const,
                })),
                ...ids.map((slideId) => ({ slideId, why: 'refused' as const })),
              ];
            }
            left.push(...missed);
            const out = new Set(
              missed.map(({ slideId, shapeId }) => `${slideId}/${shapeId ?? ''}`),
            );
            const written = patches.filter((one) => !out.has(`${one.slideId}/${one.shapeId}`));
            const filled = ids.filter((id) => !out.has(`${id}/`));
            if (written.length) undo.unshift(oldValues(written, snapshot));
            if (filled.length) undo.unshift(oldBackgrounds(filled, snapshot));
          },
        );
      for (const one of changes)
        if (one.kind === 'erase')
          step([one.id], async () => {
            progress('erase', one);
            const id = await eraseOn(one.slideId, one.shapeIds, snapshot);
            made[one.id] = [id];
            instead.set(id, [one.slideId]);
            undo.unshift(...withoutNew([id], snapshot));
            if (!behind.has(one.slideId)) put(one.slideId, [id]);
            again.set(one.slideId, [id]);
            await takeOut([one.slideId], snapshot, done);
          });
      for (const one of changes)
        if (one.kind === 'add' || one.kind === 'rebuild')
          step([one.id], async () => {
            progress(one.kind, one);
            const old = one.kind === 'rebuild' ? one.slideIds : [];
            const ids = await insert(
              one.made,
              (there) => {
                if (!there.length) return undefined;
                // What is made again comes right after the old one, before anything added there.
                return one.kind === 'add'
                  ? place(one.afterId, there)
                  : now(one.slideIds.slice(-1)[0]);
              },
              snapshot,
              old.map((id) => spoken?.[now(id)] ?? ''),
            );
            made[one.id] = ids;
            undo.unshift(...withoutNew(ids, snapshot));
            if (one.kind === 'add') return void put(one.afterId, ids);
            for (const id of ids) instead.set(id, one.slideIds);
            for (const id of one.slideIds) if (!behind.has(id)) put(id, ids);
            if (one.keep) return;
            const changed = await changedSince(snapshot, one.slideIds);
            kept.push(...changed);
            const gone = one.slideIds.filter((id) => !changed.includes(id));
            for (const id of gone) again.set(id, ids);
            if (gone.length) await takeOut(gone, snapshot, done);
          });
      for (const one of changes)
        if (one.kind === 'text')
          step([one.id], async () => {
            progress('text', one);
            // On the slide that has taken the place of the one that was read, where one has.
            const boxes = one.boxes.map(({ slideId, box }) => ({
              slideId: again.get(slideId)?.[0] ?? now(slideId),
              box,
            }));
            const gone = withoutTexts(boxes, snapshot);
            try {
              await access.write!(boxes, snapshot);
            } catch (error) {
              // Not on some slides only.
              await gone().catch(() => {});
              throw error;
            }
            undo.unshift(gone);
          });
      for (const one of changes)
        if (one.kind === 'delete')
          step([one.id], async () => {
            progress('delete', one);
            await takeOut(one.slideIds, snapshot, done);
          });
      for (const one of changes)
        if (one.kind === 'move')
          step([one.id], async () => {
            progress('move', one);
            const deck = await current(snapshot);
            const meant = new Set(one.slideIds.flatMap((id) => again.get(id) ?? [now(id)]));
            const moved = [...meant].filter((id) => deck.slideIds.includes(id));
            if (!moved.length) return;
            const rest = deck.slideIds.filter((id) => !meant.has(id));
            const to = place(one.afterId, rest);
            const at = to === null ? 0 : rest.indexOf(to) + 1;
            const slideOrder = [...rest.slice(0, at), ...moved, ...rest.slice(at)];
            await access.apply(deck, { summary: '-', changes: [], slideOrder });
            undo.unshift(oldOrder(deck));
            for (const [after, id] of behind) if (meant.has(id)) behind.delete(after);
            put(one.afterId, moved);
          });
      // Numbers of slides, and what else is on all of them, once slides have come, gone or moved.
      // What is taken off the slides here doesn't come back on new ones.
      const own = changes.filter(({ kind }) => kind === 'edit' || kind === 'erase');
      const was = own.length ? afterChanges(snapshot, own) : snapshot;
      const repeated: (Repeated & { look?: NewText })[] = access.write ? repeatedTexts(was) : [];
      for (const one of changes) {
        if (one.kind !== 'text' || one.boxes.length < 2) continue;
        let same = repeated.find(({ template }) => template === one.text);
        if (!same) repeated.push((same = { template: one.text, on: [], most: false }));
        same.on.push(...one.boxes.map(({ slideId, box }) => ({ slideId, shapeId: box.name })));
        same.most = onMost(same.on.length, snapshot.slides.length);
        same.look = one.boxes[0].box;
      }
      const moves = ['copy', 'add', 'rebuild', 'erase', 'delete', 'move'];
      if (repeated.length && changes.some(({ kind }) => moves.includes(kind)))
        step([], () => putRight(repeated, was, instead, snapshot, done));
      let stopped = false;
      let failed: unknown;
      let refused: FixedSlideError | undefined;
      const skipped = new Set(steps.flatMap(({ ids }) => ids));
      for (const { ids, run } of steps) {
        if (signal?.aborted) {
          stopped = true;
          break;
        }
        const { length } = undo;
        try {
          await run();
          ids.forEach((id) => skipped.delete(id));
        } catch (error) {
          // It did a part of this one: a new slide is there, and the old one too.
          if (undo.length > length) ids.forEach((id) => skipped.delete(id));
          // The other slides aren't kept from anything by that.
          if (error instanceof FixedSlideError) {
            const { message: why } = error;
            fixed.push(...error.slideIds.map((slideId) => ({ slideId, why })));
            refused = error;
            continue;
          }
          // With nothing done there is nothing to show or to take back.
          if (!undo.length) throw error;
          failed = error;
          break;
        }
      }
      if (refused && !undo.length) throw refused;
      return {
        read:
          after?.scope === 'all' && steps.length === 1
            ? { ...read, snapshot: after }
            : await readDeck(access),
        left,
        differs,
        made,
        kept,
        fixed,
        skipped: [...skipped],
        undo,
        ...(stopped && { stopped }),
        ...(failed !== undefined && { failed }),
      };
    },
    /**
     * Takes back what a turn did. `left` counts what it had to leave as it is. A step leaves the
     * list once it is done: after one that fails, the rest can be taken back later.
     */
    async undo(steps: Undo[]): Promise<{ left: number }> {
      let left = 0;
      for (; steps.length; steps.shift()) left += await steps[0]();
      return { left };
    },
  };
}
export type DeckEditor = ReturnType<typeof createDeckEditor>;
