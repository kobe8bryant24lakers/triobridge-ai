import { expect } from 'vitest';
import { DocTurn, type TurnOptions } from '../../src/agent/doc/turn';
import type { ChatMessage } from '../../src/core/types';
import type { Given, MemoryDocument } from '../../src/document/memory';
import { documentWith } from './document';

export type Answer = object | string | Error | ((message: string) => object | string | Error);
export const textOf = (message: ChatMessage) =>
  typeof message.content === 'string' ? message.content : JSON.stringify(message.content);

/** A conversation about a document in which a script answers for the model. */
export function talk(given: Given[] | MemoryDocument, options: Partial<TurnOptions> = {}) {
  const doc = Array.isArray(given) ? documentWith(given) : given;
  const turns: DocTurn[] = [];
  /** The last message of every request to the model, and all of them. */
  const asked: string[] = [];
  const sent: ChatMessage[][] = [];
  const left: Answer[] = [];
  return {
    doc,
    asked,
    sent,
    turns,
    /** Answers for what a turn asks after its first run. */
    answers: (...answers: Answer[]) => void left.push(...answers),
    async say(words: string, answers: Answer[] = [], more: Partial<TurnOptions> = {}) {
      left.splice(0, left.length, ...answers);
      const turn = new DocTurn({
        ...{ words, automatic: true, track: true, access: doc, today: '2026-12-30' },
        turns: turns.map((one) => one.past()),
        earlier: [...turns],
        context: { materials: [], includeImages: false },
        request: (messages) => {
          const last = textOf(messages[messages.length - 1]);
          asked.push(last);
          sent.push(messages);
          const next = left.shift();
          if (next === undefined)
            return Promise.reject(new Error(`Nobody answers: ${last.slice(0, 400)}`));
          const answer = typeof next === 'function' ? next(last) : next;
          if (answer instanceof Error) return Promise.reject(answer);
          return Promise.resolve(typeof answer === 'string' ? answer : JSON.stringify(answer));
        },
        onChange: () => undefined,
        ...options,
        ...more,
      });
      turns.push(turn);
      await turn.run(new AbortController().signal);
      expect(left, 'answers nobody asked for').toEqual([]);
      return turn;
    },
  };
}
export const notesOf = (turn: DocTurn) => turn.state.omitted.map((note) => note());
export const kindsOf = (turn: DocTurn) => turn.state.steps.map(({ kind }) => kind);
export const signal = () => new AbortController().signal;
/** An answer with changes. */
export const does = (say: string, ...changes: object[]) => ({ think: 'x', say, changes });
