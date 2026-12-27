import type { ChatMessage, CompletionPurpose } from '../../core/types';
import { parseDeck } from '../../presentation/content';
import {
  applyPlan,
  parsePlan,
  planContext,
  planDeckMessages,
  planMessages,
} from '../../presentation/plan';
import type { MaterialContext } from '../../presentation/types';
import { lookAt, type DeckChange } from './changes';
import type { DeckRead } from './map';

type Ask = (
  messages: ChatMessage[],
  signal: AbortSignal,
  purpose?: CompletionPurpose,
) => Promise<string>;

/** Asks until `read` can use the answer; what was wrong with one goes back with the next try. */
async function usable<T>(
  ask: Ask,
  messages: ChatMessage[],
  signal: AbortSignal,
  read: (raw: string) => T,
): Promise<T> {
  let more: ChatMessage[] = [];
  for (let tries = 0; ; tries++) {
    const raw = await ask([...messages, ...more], signal, 'presentation-deck');
    if (signal.aborted) throw new DOMException('Stopped', 'AbortError');
    try {
      return read(raw);
    } catch (error) {
      if (tries >= 2) throw error;
      more = [
        ...more,
        { role: 'assistant', content: raw },
        { role: 'user', content: `${(error as Error).message}\nAnswer again with the whole JSON.` },
      ];
    }
  }
}

/** A presentation with one slide that nobody has written on, as PowerPoint starts with. */
export function isBlank({ snapshot: { slides } }: DeckRead): boolean {
  return (
    slides.length === 1 &&
    slides[0].shapes.every(({ text, type }) => !text?.trim() && /placeholder|^14$|text/i.test(type))
  );
}

/**
 * Plans a deck from a brief and writes it, without asking anybody. It goes after the slides
 * there are, in their look, and takes the place of the empty slide of a new presentation.
 */
export async function buildDeck(
  { pages, brief }: { pages: number; brief: string },
  read: DeckRead,
  {
    context,
    ask,
    signal,
    progress,
    canRemove,
  }: {
    context: MaterialContext;
    ask: Ask;
    signal: AbortSignal;
    progress: (step: 'planning' | 'building') => void;
    canRemove: boolean;
  },
): Promise<DeckChange[]> {
  const { slides } = read.snapshot;
  progress('planning');
  const plan = await usable(ask, planMessages(context, brief, pages), signal, (raw) =>
    parsePlan(raw, context, pages),
  );
  progress('building');
  const sources = planContext(plan, context);
  const deck = await usable(ask, planDeckMessages(context, brief, plan), signal, (raw) =>
    applyPlan(parseDeck(raw, sources, plan.slides.length, true), plan),
  );
  const last = slides[slides.length - 1];
  const blank = isBlank(read);
  return [
    {
      id: 'deck',
      kind: 'add',
      ...(last && { afterId: last.id }),
      made: { slides: deck.slides, context: sources, theme: lookAt(read, slides.length - 1) },
    },
    ...(blank && canRemove ? [{ id: 'blank', kind: 'delete' as const, slideIds: [last.id] }] : []),
  ];
}
