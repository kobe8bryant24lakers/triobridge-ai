import type { PastTurn } from '../agent/shared/conversation';
import type { Shown, Thought } from '../agent/shared/shown';
import { nativeWorkbench } from '../offline/transport';
import { getLocalCapability } from './local-capability';
import type { HostKind, OpenFile } from './types';

// What is kept of conversations on this computer (scripts/conversation-store.mjs): requests and
// what their answers showed, never what is in a document besides.

/** One line of what was done, and what was to be seen of it, as the app of that answer has it. */
export interface KeptLine {
  text: string;
  more?: unknown;
}
/** What an answer showed. It can be looked at, and changes nothing any more. */
export interface KeptAnswer {
  thoughts: Thought[];
  say: string;
  earlier: string[];
  done: KeptLine[];
  notes: string[];
  /** Changes that were proposed and not applied. */
  proposed?: KeptLine[];
  discarded?: boolean;
  accepted?: string;
  undone?: string;
}
/** What became of a tool's card, such as a deck or a report, and its text. */
export interface KeptCard {
  title: string;
  outcome: 'written' | 'copied' | 'unused';
  text: string;
}
/** A request with its answer. */
export interface KeptTurn {
  id: string;
  /** When it was sent. */
  at: number;
  words: string;
  /** What was read, as its message says, and how many files went along. */
  read?: string;
  files?: number;
  answer?: KeptAnswer;
  card?: KeptCard;
  /** What later requests are told of it. */
  past?: PastTurn;
}
export interface KeptConversation {
  id: string;
  /** The file it was about last. */
  name: string;
  turns: KeptTurn[];
}
/** A conversation in the list. */
export interface KeptEntry {
  id: string;
  name: string;
  /** It is about the file that is open. */
  here: boolean;
  /** It was held in a separate window, at least in part. */
  window?: boolean;
  began: number;
  used: number;
  count: number;
  /** Its first words. */
  title: string;
}
/** A request that was saved to be used again. */
export interface SavedRequest {
  id: string;
  host: HostKind;
  name: string;
  words: string;
}
const BLANK = /…|\.{3}/;
/** A saved request with a … in it waits in the box, to be filled in. */
export const hasBlank = (words: string) => BLANK.test(words);
/** Where the blank is, to be typed over; without one, the end. */
export function blankIn(words: string): [number, number] {
  const { index = words.length, 0: blank = '' } = BLANK.exec(words) ?? { 0: '' };
  return [index, index + blank.length];
}
/** What a request is called until it is given a name. */
export function nameFor(words: string): string {
  const line = words.replace(/\s+/g, ' ').trim();
  return line.length > 60 ? `${line.slice(0, 59).trim()}…` : line;
}
export interface KeptList {
  /** Conversations are kept. */
  on: boolean;
  /** The person has been told so. */
  told: boolean;
  conversations: KeptEntry[];
  requests: SavedRequest[];
}

export interface KeptClient {
  list(host: HostKind, file?: OpenFile): Promise<KeptList>;
  read(id: string): Promise<KeptConversation | undefined>;
  /** Says whether it was kept: not when that is turned off. */
  write(
    conversation: { id: string; host: HostKind; file?: OpenFile; window?: boolean },
    turn: KeptTurn,
  ): Promise<boolean>;
  remove(which: { id: string } | { all: true }): Promise<void>;
  settings(change: { on?: boolean; told?: boolean }): Promise<void>;
  save(request: SavedRequest): Promise<void>;
  forget(id: string): Promise<void>;
}

/** So much is kept of what is to be seen of one change, of a thought, and of an answer in all. */
const MOST = { more: 20_000, thought: 4000, answer: 150_000 };
const sizeOf = (value: unknown) => JSON.stringify(value)?.length ?? 0;

/** What is to be seen of new slides goes without their pictures: their titles say which they are. */
function moreOf(more: unknown): unknown {
  const {
    made,
    size: _size,
    ...rest
  } = more as {
    made?: { slides: { title: string }[] };
    size?: unknown;
  };
  if (!made) return more;
  return { ...rest, slides: made.slides.map(({ title }) => title) };
}

/** What an answer shows, to be kept. */
export function keepAnswer(shown: Shown): KeptAnswer {
  const lineOf = ({ text, more }: Shown['done'][0][0]): KeptLine => {
    const own = more === undefined ? undefined : moreOf(more);
    return { text, ...(own !== undefined && sizeOf(own) <= MOST.more && { more: own }) };
  };
  const { say, earlier, notes, proposal, discarded, accepted, undone } = shown;
  const answer: KeptAnswer = {
    ...{ say, earlier, notes },
    thoughts: shown.thoughts.map((one) => ({
      ...one,
      ...(one.thought && { thought: one.thought.slice(0, MOST.thought) }),
    })),
    done: shown.done.flat().map(lineOf),
    ...(proposal && { proposed: proposal.lines.map(lineOf) }),
    ...(discarded && { discarded }),
    ...(accepted && { accepted }),
    ...(undone && { undone }),
  };
  if (sizeOf(answer) <= MOST.answer) return answer;
  // The words say it all, if need be the first of them.
  const bare = (lines: KeptLine[]) => lines.slice(0, 100).map(({ text }) => ({ text }));
  return {
    ...answer,
    thoughts: answer.thoughts.map(({ text, seconds }) => ({ text, seconds })),
    earlier: [],
    say: say.slice(0, 40_000),
    done: bare(answer.done),
    ...(answer.proposed && { proposed: bare(answer.proposed) }),
  };
}

const isObject = (value: unknown): value is Record<string, unknown> =>
  value !== null && typeof value === 'object' && !Array.isArray(value);
const textOf = (value: unknown) => (typeof value === 'string' ? value : '');
const textsOf = (value: unknown) =>
  Array.isArray(value) ? value.filter((one): one is string => typeof one === 'string') : [];
const listOf = (value: unknown) => (Array.isArray(value) ? value.filter(isObject) : []);

/** What another version may have kept in another way is read as far as it can be. */
function answerOf(value: unknown): KeptAnswer | undefined {
  if (!isObject(value)) return undefined;
  const lines = (all: unknown): KeptLine[] =>
    listOf(all).map(({ text, more }) => ({ text: textOf(text), ...(isObject(more) && { more }) }));
  return {
    say: textOf(value.say),
    earlier: textsOf(value.earlier),
    notes: textsOf(value.notes),
    thoughts: listOf(value.thoughts).map(({ text, thought, seconds }) => ({
      text: textOf(text),
      ...(textOf(thought) && { thought: textOf(thought) }),
      ...(typeof seconds === 'number' && { seconds }),
    })),
    done: lines(value.done),
    ...(value.proposed !== undefined && { proposed: lines(value.proposed) }),
    ...(value.discarded === true && { discarded: true }),
    ...(textOf(value.accepted) && { accepted: textOf(value.accepted) }),
    ...(textOf(value.undone) && { undone: textOf(value.undone) }),
  };
}
function pastOf(value: unknown): PastTurn | undefined {
  if (!isObject(value) || !textOf(value.words)) return undefined;
  const { words, say, done, proposed, slides, places, left, stopped, undone } = value;
  return {
    ...{ words: textOf(words), say: textOf(say), done: textsOf(done) },
    ...(textOf(proposed) && { proposed: textOf(proposed) }),
    ...(slides !== undefined && { slides: textsOf(slides) }),
    ...(places !== undefined && { places: textsOf(places) }),
    ...(textOf(left) && { left: textOf(left) }),
    ...(stopped === true && { stopped: true }),
    ...(undone === true && { undone: true }),
  };
}
function cardOf(value: unknown): KeptCard | undefined {
  if (!isObject(value)) return undefined;
  const { title, outcome, text } = value;
  return {
    ...{ title: textOf(title), text: textOf(text) },
    outcome: outcome === 'written' || outcome === 'copied' ? outcome : 'unused',
  };
}
export function readConversation(value: unknown): KeptConversation | undefined {
  if (!isObject(value) || !textOf(value.id)) return undefined;
  const turns = listOf(value.turns).flatMap((turn): KeptTurn[] => {
    const { id, at, words, read, files } = turn;
    if (!textOf(id) || typeof at !== 'number') return [];
    const [answer, card, past] = [answerOf(turn.answer), cardOf(turn.card), pastOf(turn.past)];
    return [
      {
        ...{ id: textOf(id), at, words: textOf(words) },
        ...(textOf(read) && { read: textOf(read) }),
        ...(typeof files === 'number' && files > 0 && { files }),
        ...(answer && { answer }),
        ...(card && { card }),
        ...(past && { past }),
      },
    ];
  });
  return { id: textOf(value.id), name: textOf(value.name), turns };
}

type Ask = (action: string, data: unknown) => Promise<unknown>;
/** What the page does with it, by whatever way the questions go. */
export const keptBy = (ask: Ask): KeptClient => ({
  list: async (host, file) => (await ask('list', { host, ...(file && { file }) })) as KeptList,
  read: async (id) => readConversation(await ask('read', { id })),
  write: async ({ file, window, ...conversation }, turn) => {
    const answer = await ask('write', {
      ...conversation,
      ...(file && { file }),
      ...(window && { window }),
      turn,
    });
    return isObject(answer) && answer.kept === true;
  },
  remove: async (which) => void (await ask('delete', which)),
  settings: async (change) => void (await ask('settings', change)),
  save: async (request) => void (await ask('save', { request })),
  forget: async (id) => void (await ask('forget', { id })),
});

/** Asks the installed app; the demo in the browser and a hosted page keep nothing. */
export function keptClient(): KeptClient | undefined {
  const native = nativeWorkbench();
  if (native) return keptBy((action, data) => native.kept(action, data));
  const token = getLocalCapability();
  if (!token) return undefined;
  return keptBy(async (action, data) => {
    const response = await fetch(`/local-kept/${action}`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', 'X-TrioBridge-Local-Token': token },
      body: JSON.stringify(data),
      credentials: 'omit',
      redirect: 'error',
      cache: 'no-store',
      signal: AbortSignal.timeout(20_000),
    });
    if (!response.ok) throw new Error(`HTTP ${response.status}`);
    return response.json();
  });
}
