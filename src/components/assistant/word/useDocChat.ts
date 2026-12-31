import { useRef, useState } from 'react';
import { DocTurn, type TurnOptions, type TurnState } from '../../../agent/doc/turn';
import type { PastTurn } from '../../../agent/shared/conversation';
import type { DocumentAccess } from '../../../document/types';
import { t } from '../../../i18n';
import { englishCount } from '../../presentation-runtime';

/** The conversation about the open document: its turns, by the run each one is in the thread. */
export function useDocChat(access: DocumentAccess | undefined) {
  const turns = useRef(new Map<number, DocTurn>());
  /** Requests of a conversation that is gone on with, as later ones are told of them. */
  const past = useRef<PastTurn[]>([]);
  const [states, setStates] = useState<Record<number, TurnState>>({});
  /** The latest turn whose changes are still there: only that one can be taken back. */
  const last = [...turns.current].reverse().find(([, turn]) => turn.canUndo)?.[0];
  return {
    states,
    turn: (id: number) => turns.current.get(id),
    /** A turn that knows the ones before it. It starts when it is run. */
    open(
      id: number,
      options: Pick<
        TurnOptions,
        'words' | 'automatic' | 'track' | 'context' | 'request' | 'onlySelected'
      >,
    ) {
      if (!access) return undefined;
      const before = [...turns.current.values()];
      const turn = new DocTurn({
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
    undoable: (id: number) => id === last,
    /** What a turn read, for its message: 整篇文档 · 1,234 字. */
    label(id: number): string {
      const { document, phase } = turns.current.get(id)?.state ?? {};
      // Thanks are answered without a look at the text.
      if (!document) return phase === 'done' ? '' : t('整篇文档', 'The whole document');
      const { words, selected, only } = document;
      const count = words.toLocaleString('en-US');
      const english = `${count} word${words === 1 ? '' : 's'}`;
      if (only) return t(`只看选中的 ${count} 字`, `Only the selected ${english}`);
      const all = t(`整篇文档 · ${count} 字`, `The whole document · ${english}`);
      if (!selected) return all;
      const paragraphs = selected.to - selected.from + 1;
      return `${all} · ${t(`选中 ${paragraphs} 段`, `${englishCount(paragraphs, 'paragraph')} selected`)}`;
    },
    /** 新对话: the document stays as it is, and nothing earlier is known any more. */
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
export type DocChat = ReturnType<typeof useDocChat>;
