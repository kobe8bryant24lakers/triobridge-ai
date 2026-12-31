import { useRef, useState } from 'react';
import { BookTurn, type TurnOptions, type TurnState } from '../../../agent/book/turn';
import type { PastTurn } from '../../../agent/shared/conversation';
import { t } from '../../../i18n';
import type { WorkbookAccess } from '../../../workbook/types';
import { englishCount } from '../../presentation-runtime';

/** The conversation about the open workbook: its turns, by the run each one is in the thread. */
export function useBookChat(access: WorkbookAccess | undefined) {
  const turns = useRef(new Map<number, BookTurn>());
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
    open(
      id: number,
      options: Pick<TurnOptions, 'words' | 'automatic' | 'context' | 'request' | 'onlySelected'>,
    ) {
      if (!access) return undefined;
      const before = [...turns.current.values()];
      const turn = new BookTurn({
        ...options,
        access,
        turns: [...past.current, ...before.map((one) => one.past())],
        earlier: before,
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
    undoable: (id: number) => id === last && states[id].rounds.some(({ undo }) => undo.length > 0),
    /** What a turn read, for its message: 3 个工作表 · 选中 B2:F20. */
    label(id: number): string {
      const { book, phase } = turns.current.get(id)?.state ?? {};
      // Thanks are answered without a look at the cells.
      if (!book) return phase === 'done' ? '' : t('整个工作簿', 'The whole workbook');
      const { sheets, selected, only } = book;
      if (only) return t(`只看选中的 ${selected}`, `Only the selected ${selected}`);
      const all = t(`${sheets} 个工作表`, englishCount(sheets, 'sheet'));
      return selected ? `${all} · ${t(`选中 ${selected}`, `${selected} selected`)}` : all;
    },
    /** 新对话: the workbook stays as it is, and nothing earlier is known any more. */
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
export type BookChat = ReturnType<typeof useBookChat>;
