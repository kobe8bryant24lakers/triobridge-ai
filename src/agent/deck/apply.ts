import { originalValue, UnsupportedEditError } from '../../presentation/editing';
import { askedOf, sameValue, shapeOf } from '../../presentation/apply-check';
import { renderDeck, WIDE } from '../../presentation/render';
import type {
  DifferentValue,
  LeftChange,
  PageEdit,
  PresentationAccess,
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

  async function insert({ slides, context, theme }: NewSlides, after: string | null | undefined) {
    const target = await access.prepareInsert();
    const deck = { title: slides[0].title, slides };
    const base64 = await renderDeck(deck, context, theme, target.size ?? WIDE);
    await access.insert(base64, slides.length, target, after === null ? null : after && now(after));
    const { slideIds } = await access.prepareInsert();
    return slideIds.filter((id) => !target.slideIds.includes(id));
  }
  async function takeOut(ids: string[]): Promise<Undo> {
    const restore = await access.remove!(ids.map(now));
    return async () => {
      for (const [old, id] of Object.entries(await restore())) renamed.set(old, id);
      return 0;
    };
  }
  /** New slides out again. Where slides can't be taken out, PowerPoint's own undo is left. */
  const withoutNew = (ids: string[]): Undo[] =>
    access.remove ? [async () => (await access.remove!(ids.map(now)), 0)] : [];

  /** The values before `patches`, for objects that still have what was set. */
  function oldValues(patches: ShapePatch[], before: PresentationSnapshot): Undo {
    return async () => {
      const current = await access.read('all');
      let left = 0;
      const back = patches.flatMap((patch): ShapePatch[] => {
        const slideId = now(patch.slideId);
        const found = shapeOf(current, { slideId, shapeId: patch.shapeId });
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
      if (back.length) await access.apply(current, { summary: '-', changes: back });
      return left;
    };
  }
  function oldBackgrounds(slideIds: string[], before: PresentationSnapshot): Undo {
    return async () => {
      const current = await access.read('all');
      let left = 0;
      const actions = slideIds.flatMap((id): PageEdit[] => {
        const fill = before.slides.find((slide) => slide.id === id)?.background;
        const slideId = now(id);
        if (!current.slides.some((slide) => slide.id === slideId)) return (left++, []);
        if (fill?.kind === 'master' || fill?.kind === 'solid' || fill?.kind === 'gradient')
          return [{ kind: 'background', slideId, fill }];
        return (left++, []);
      });
      if (actions.length) await access.apply(current, { summary: '-', changes: [], actions });
      return left;
    };
  }
  function oldOrder(ids: string[]): Undo {
    return async () => {
      const current = await access.read('all');
      const wanted = ids.map(now).filter((id) => current.slideIds.includes(id));
      const others = current.slideIds.filter((id) => !wanted.includes(id));
      await access.apply(current, {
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
      const patches = changes.flatMap((one) => (one.kind === 'edit' ? [one.patch] : []));
      const fills = changes.flatMap((one): PageEdit[] =>
        one.kind === 'background'
          ? [{ kind: 'background', slideId: one.slideId, fill: one.fill }]
          : [],
      );
      const steps: (() => Promise<void>)[] = [];
      if (patches.length || fills.length)
        steps.push(async () => {
          progress('edit');
          const ids = fills.map(({ slideId }) => slideId);
          try {
            const result = await access.apply(read.snapshot, {
              summary: '-',
              changes: patches,
              ...(fills.length && { actions: fills }),
            });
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
          if (written.length) undo.unshift(oldValues(written, read.snapshot));
          if (filled.length) undo.unshift(oldBackgrounds(filled, read.snapshot));
        });
      for (const one of changes)
        if (one.kind === 'add' || one.kind === 'rebuild')
          steps.push(async () => {
            progress(one.kind, one);
            const after = one.kind === 'add' ? (one.afterId ?? null) : one.slideIds.slice(-1)[0];
            const ids = await insert(one.made, read.snapshot.slides.length ? after : undefined);
            made[one.id] = ids;
            undo.unshift(...withoutNew(ids));
            if (one.kind === 'rebuild' && !one.keep) undo.unshift(await takeOut(one.slideIds));
          });
      for (const one of changes)
        if (one.kind === 'delete')
          steps.push(async () => {
            progress('delete', one);
            undo.unshift(await takeOut(one.slideIds));
          });
      for (const one of changes)
        if (one.kind === 'move')
          steps.push(async () => {
            progress('move', one);
            const current = await access.read('all');
            const moved = one.slideIds.map(now).filter((id) => current.slideIds.includes(id));
            const rest = current.slideIds.filter((id) => !moved.includes(id));
            const at = one.afterId ? rest.indexOf(now(one.afterId)) + 1 : 0;
            const slideOrder = [...rest.slice(0, at), ...moved, ...rest.slice(at)];
            await access.apply(current, { summary: '-', changes: [], slideOrder });
            undo.unshift(oldOrder(current.slideIds));
          });
      let stopped = false;
      let failed: unknown;
      for (const [i, step] of steps.entries()) {
        if (signal?.aborted) {
          stopped = true;
          break;
        }
        try {
          await step();
        } catch (error) {
          if (!i) throw error;
          failed = error;
          break;
        }
      }
      return {
        read: await readDeck(access),
        left,
        differs,
        made,
        undo,
        ...(stopped && { stopped }),
        ...(failed !== undefined && { failed }),
      };
    },
    /** Takes back what a turn did. `left` counts what it had to leave as it is. */
    async undo(steps: Undo[]): Promise<{ left: number }> {
      let left = 0;
      for (const step of steps) left += await step();
      return { left };
    },
  };
}
export type DeckEditor = ReturnType<typeof createDeckEditor>;
