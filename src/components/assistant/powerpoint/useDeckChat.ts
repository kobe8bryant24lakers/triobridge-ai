import { useMemo, useRef, useState } from 'react';
import { createDeckEditor } from '../../../agent/deck/apply';
import { DeckTurn, type TurnOptions, type TurnState } from '../../../agent/deck/turn';
import type { PastTurn } from '../../../agent/shared/conversation';
import { t } from '../../../i18n';
import type { PresentationAccess } from '../../../presentation/types';
import { englishCount } from '../../presentation-runtime';

/** The conversation about the open deck: its turns, by the run each one is in the thread. */
export function useDeckChat(access: PresentationAccess | undefined) {
  const editor = useMemo(() => access && createDeckEditor(access), [access]);
  const turns = useRef(new Map<number, DeckTurn>());
  /** Requests of a conversation that is gone on with, as later ones are told of them. */
  const past = useRef<PastTurn[]>([]);
  const [states, setStates] = useState<Record<number, TurnState>>({});
  /** The latest turn whose changes are still there: only that one can be taken back. */
  const last = [...turns.current.keys()].reverse().find((id) => {
    const { rounds = [], undone } = states[id] ?? {};
    // One that only took back what others did has nothing of its own.
    return !undone && rounds.some(({ changes }) => changes.some(({ kind }) => kind !== 'undo'));
  });
  return {
    states,
    turn: (id: number) => turns.current.get(id),
    /** A turn that knows the ones before it. It starts when it is run. */
    open(id: number, options: Pick<TurnOptions, 'words' | 'automatic' | 'context' | 'request'>) {
      if (!access || !editor) return undefined;
      const turn = new DeckTurn({
        ...options,
        access,
        editor,
        turns: [...past.current, ...[...turns.current.values()].map((one) => one.past())],
        earlier: [...turns.current.values()],
        onChange: (state) => setStates((all) => ({ ...all, [id]: state })),
      });
      turns.current.set(id, turn);
      setStates((all) => ({ ...all, [id]: turn.state }));
      return turn;
    },
    /** Once a turn has changes, those that an earlier one only proposed are out of date. */
    replaced(id: number) {
      const { rounds, proposal } = turns.current.get(id)!.state;
      if (!rounds.length && !proposal) return;
      for (const [other, turn] of turns.current)
        if (other < id && turn.state.proposal) turn.discard();
    },
    /** Whether the changes of a turn can be taken back now. */
    undoable: (id: number) =>
      id === last && states[id].rounds.some(({ applied }) => applied.undo.length > 0),
    /** What a turn read, for its message: 12 页 · 选中第 3 页. */
    label(id: number): string {
      const { deck, phase } = turns.current.get(id)?.state ?? {};
      // Thanks are answered without a look at the slides.
      if (!deck) return phase === 'done' ? '' : t('整份演示稿', 'The whole deck');
      const { slides, selected, objects } = deck;
      const all = t(`${slides} 页`, englishCount(slides, 'slide'));
      if (!selected.length || selected.length === slides) return all;
      const some =
        selected.length > 3
          ? t(`选中 ${selected.length} 页`, `${selected.length} selected`)
          : t(
              `选中第 ${selected.join('、')} 页`,
              `slide${selected.length > 1 ? 's' : ''} ${selected.join(', ')} selected`,
            );
      const on =
        objects && selected.length === 1
          ? t(`的 ${objects} 个对象`, `, ${englishCount(objects, 'object')}`)
          : '';
      return `${all} · ${some}${on}`;
    },
    /** 新对话: the deck stays as it is, and nothing earlier is known any more. */
    reset() {
      turns.current.clear();
      past.current = [];
      setStates({});
    },
    /** Goes on with a conversation from before. What that changed can't be taken back here. */
    resume(before: PastTurn[]) {
      past.current = before;
    },
  };
}
export type DeckChat = ReturnType<typeof useDeckChat>;
