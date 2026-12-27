import { t } from '../../i18n';
import { originalValue, UnsupportedEditError } from '../../presentation/editing';
import { askedOf, sameValue, shapeOf } from '../../presentation/apply-check';
import { renderDeck, WIDE } from '../../presentation/render';
import type {
  DifferentValue,
  LeftChange,
  PageEdit,
  PresentationAccess,
  PresentationInsertTarget,
  PresentationSnapshot,
  ShapePatch,
} from '../../presentation/types';
import type { DeckChange, NewSlides } from './changes';
import { readDeck, type DeckRead } from './map';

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

/**
 * Makes changes and takes them back. One editor serves a whole conversation: slides that come
 * back have new IDs, and it knows them under their old ones.
 */
export function createDeckEditor(access: PresentationAccess) {
  const renamed = new Map<string, string>();
  const now = (id: string): string => (renamed.has(id) ? now(renamed.get(id)!) : id);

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
    { slides, context, theme }: NewSlides,
    after: string | null | undefined,
    read: PresentationSnapshot,
  ) {
    const target = await access.prepareInsert();
    sameAs(read, target);
    const deck = { title: slides[0].title, slides };
    const base64 = await renderDeck(deck, context, theme, target.size ?? WIDE);
    await access.insert(base64, slides.length, target, after === null ? null : after && now(after));
    const { slideIds } = await access.prepareInsert();
    return slideIds.filter((id) => !target.slideIds.includes(id));
  }
  async function takeOut(ids: string[], read: PresentationSnapshot): Promise<Undo> {
    const restore = await access.remove!(ids.map(now), read);
    return async () => {
      for (const [old, id] of Object.entries(await restore())) renamed.set(old, id);
      return 0;
    };
  }
  /** New slides out again. Where slides can't be taken out, PowerPoint's own undo is left. */
  const withoutNew = (ids: string[], read: PresentationSnapshot): Undo[] =>
    access.remove ? [async () => (await access.remove!(ids.map(now), read), 0)] : [];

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
    /** Makes `changes`, in this order: what is there, new and rebuilt slides, deletions, moves. */
    async apply(
      read: DeckRead,
      changes: DeckChange[],
      { signal, progress = () => {} }: ApplyOptions = {},
    ): Promise<Applied> {
      const undo: Undo[] = [];
      const left: LeftChange[] = [];
      const differs: DifferentValue[] = [];
      const made: Record<string, string[]> = {};
      const kept: string[] = [];
      const patches = changes.flatMap((one) => (one.kind === 'edit' ? [one.patch] : []));
      const fills = changes.flatMap((one): PageEdit[] =>
        one.kind === 'background'
          ? [{ kind: 'background', slideId: one.slideId, fill: one.fill }]
          : [],
      );
      const { snapshot } = read;
      // The deck after the changes, when PowerPoint has said it with them and nothing else moved.
      let after: PresentationSnapshot | undefined;
      const steps: { ids: string[]; run: () => Promise<void> }[] = [];
      const step = (ids: string[], run: () => Promise<void>) => steps.push({ ids, run });
      const inPlace = changes.filter(({ kind }) => kind === 'edit' || kind === 'background');
      if (inPlace.length)
        step(
          inPlace.map(({ id }) => id),
          async () => {
            progress('edit');
            const ids = fills.map(({ slideId }) => slideId);
            try {
              const result = await access.apply(snapshot, {
                summary: '-',
                changes: patches,
                ...(fills.length && { actions: fills }),
              });
              after = result.snapshot;
              left.push(...result.left);
              differs.push(...result.differs);
            } catch (error) {
              // It took none of them. The rest can still be done.
              if (!(error instanceof UnsupportedEditError)) throw error;
              left.push(
                ...patches.map(({ slideId, shapeId }) => ({
                  slideId,
                  shapeId,
                  why: 'refused' as const,
                })),
                ...ids.map((slideId) => ({ slideId, why: 'refused' as const })),
              );
            }
            const out = new Set(left.map(({ slideId, shapeId }) => `${slideId}/${shapeId ?? ''}`));
            const written = patches.filter((one) => !out.has(`${one.slideId}/${one.shapeId}`));
            const filled = ids.filter((id) => !out.has(`${id}/`));
            if (written.length) undo.unshift(oldValues(written, snapshot));
            if (filled.length) undo.unshift(oldBackgrounds(filled, snapshot));
          },
        );
      for (const one of changes)
        if (one.kind === 'add' || one.kind === 'rebuild')
          step([one.id], async () => {
            progress(one.kind, one);
            const place = one.kind === 'add' ? (one.afterId ?? null) : one.slideIds.slice(-1)[0];
            const ids = await insert(
              one.made,
              snapshot.slides.length ? place : undefined,
              snapshot,
            );
            made[one.id] = ids;
            undo.unshift(...withoutNew(ids, snapshot));
            if (one.kind !== 'rebuild' || one.keep) return;
            const changed = await changedSince(snapshot, one.slideIds);
            kept.push(...changed);
            const old = one.slideIds.filter((id) => !changed.includes(id));
            if (old.length) undo.unshift(await takeOut(old, snapshot));
          });
      for (const one of changes)
        if (one.kind === 'delete')
          step([one.id], async () => {
            progress('delete', one);
            undo.unshift(await takeOut(one.slideIds, snapshot));
          });
      for (const one of changes)
        if (one.kind === 'move')
          step([one.id], async () => {
            progress('move', one);
            const deck = await current(snapshot);
            const moved = one.slideIds.map(now).filter((id) => deck.slideIds.includes(id));
            const rest = deck.slideIds.filter((id) => !moved.includes(id));
            const at = one.afterId ? rest.indexOf(now(one.afterId)) + 1 : 0;
            const slideOrder = [...rest.slice(0, at), ...moved, ...rest.slice(at)];
            await access.apply(deck, { summary: '-', changes: [], slideOrder });
            undo.unshift(oldOrder(deck));
          });
      let stopped = false;
      let failed: unknown;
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
          // With nothing done there is nothing to show or to take back.
          if (!undo.length) throw error;
          failed = error;
          break;
        }
      }
      return {
        read:
          after?.scope === 'all' && steps.length === 1
            ? { ...read, snapshot: after }
            : await readDeck(access),
        left,
        differs,
        made,
        kept,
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
