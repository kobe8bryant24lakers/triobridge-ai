import { useEffect, useRef } from 'react';
import type { KeptTurn } from '../../core/kept';

/** A request in the thread. What is kept of it is only looked at when its `state` is another one. */
export interface ToKeep {
  id: number;
  state: unknown;
  turn: () => Omit<KeptTurn, 'id' | 'at'> | undefined;
}

/** Keeps each request once it stands still, and again when something becomes of its answer. */
export function useKeeping(
  write: ((turn: KeptTurn) => Promise<void>) | undefined,
  requests: ToKeep[],
  busy: boolean,
) {
  const known = useRef(
    new Map<number, { id: string; at: number; state?: unknown; last?: string }>(),
  );
  useEffect(() => {
    for (const { id, state, turn } of requests) {
      const own = known.current.get(id) ?? { id: crypto.randomUUID(), at: Date.now() };
      known.current.set(id, own);
      if (!write || busy || own.state === state) continue;
      own.state = state;
      try {
        const now = turn();
        const last = JSON.stringify(now);
        if (!now || last === own.last) continue;
        own.last = last;
        void write({ id: own.id, at: own.at, ...now });
      } catch {
        // The conversation itself matters more than what is kept of it.
      }
    }
  });
}
