import { buildContinuation } from '../core/editing-conversation';
import { ModelError } from '../core/model-client';
import type { ChatMessage } from '../core/types';
import { t } from '../i18n';
import { joinReadings, partOf, readEdit, type EditReading } from './edit-reading';
import type { EditPart } from './editing';
import type { PresentationSnapshot } from './types';
import { json } from './validation';

// Asking a model about slides until it has said all of it: part by part when they are too many for
// one request, and again for the rest when a reply is longer than the model writes at once.

type Reply = Record<string, unknown>;

/** The answer so far. It is the caller's, so that 重试 goes on from where a run failed. */
export interface EditAnswer {
  readings: EditReading[];
  /** Of the part being asked about: what a reply that was cut short had finished. */
  received?: Reply;
}

export interface EditQuestion {
  /** What the run is called, such as 生成已有页面的编辑方案. */
  label: string;
  /** The question about some of the slides, with a note when they are one of several parts. */
  messages: (part: PresentationSnapshot, note?: EditPart) => ChatMessage[];
  request: (messages: ChatMessage[], part: PresentationSnapshot) => Promise<string>;
  /** The objects that may change, when not all may. */
  only?: string[];
  signal: AbortSignal;
  progress?: (label: string) => void;
}

/** More requests than this for one part, and a model isn't getting anywhere. */
const MOST_REQUESTS = 40;

/** Returns nothing when it was stopped. */
export async function askAboutSlides(
  parts: PresentationSnapshot[],
  answer: EditAnswer,
  question: EditQuestion,
): Promise<EditReading | undefined> {
  const { readings } = answer;
  for (let at = readings.length; at < parts.length; at++) {
    const part = parts[at];
    let { label } = question;
    if (parts.length > 1) {
      const { slides, slideIds } = part;
      const [from, to] = [slides[0].index + 1, slides[slides.length - 1].index + 1];
      label = t(
        `处理第 ${from === to ? from : `${from}–${to}`} 页（共 ${slideIds.length} 页）`,
        `Working on ${from === to ? `slide ${from}` : `slides ${from}–${to}`} of ${slideIds.length}`,
      );
      question.progress?.(label);
    }
    const note = parts.length > 1 ? partOf(part, readings[0]?.proposal) : undefined;
    const reading = await wholeAnswer(part, answer, {
      ...question,
      label,
      messages: () => question.messages(part, note),
    });
    if (!reading) return undefined;
    readings.push(reading);
    answer.received = undefined;
  }
  return joinReadings(readings);
}

/** Asks about one part, and for the rest of the reply as long as it is cut and something is new. */
async function wholeAnswer(
  part: PresentationSnapshot,
  answer: EditAnswer,
  { label, messages, request, only, signal, progress }: EditQuestion,
): Promise<EditReading | undefined> {
  const question = messages(part);
  for (let asked = 0; asked < MOST_REQUESTS; asked++) {
    const { received } = answer;
    const next = received ? buildContinuation(question, JSON.stringify(received)) : question;
    if (!next) break;
    let text: string;
    let cut: ModelError | undefined;
    try {
      text = await request(next, part);
    } catch (error) {
      if (!(error instanceof ModelError) || error.code !== 'response') throw error;
      if (error.cut === undefined) {
        // A service that refuses the longer question won't take it the next time either.
        if (received) break;
        throw error;
      }
      cut = error;
      text = error.cut;
    }
    if (signal.aborted) return undefined;
    if (!cut) {
      if (!received) return readEdit(text, part, only);
      const rest = parsed(text);
      if (!rest) break;
      return readEdit(joined(received, rest), part, only);
    }
    const all = joined(received, finishedPart(text) ?? {});
    if (sizeOf(all, part) <= sizeOf(received, part)) {
      if (received) break;
      throw cut;
    }
    answer.received = all;
    const count = answer.readings.reduce(
      (total, { proposal }) => total + proposal.changes.length,
      listOf(all.changes).length,
    );
    progress?.(
      t(
        `${label}，已收到 ${count} 项改动`,
        `${label}, ${count} ${count === 1 ? 'change' : 'changes'} so far`,
      ),
    );
  }
  return { ...readEdit(answer.received!, part, only), unfinished: true };
}

const listOf = (value: unknown): unknown[] => (Array.isArray(value) ? value : []);

/** A reply to a request for the rest, unless the model went on in the middle of its JSON. */
function parsed(text: string): Reply | undefined {
  try {
    return json(text);
  } catch {
    return undefined;
  }
}

/** Two pieces of one reply. What both say is taken once, and the summary is the first one's. */
function joined(before: Reply | undefined, next: Reply): Reply {
  const both = (key: string) => {
    const all = [...listOf(before?.[key]), ...listOf(next[key])];
    return [...new Map(all.map((value) => [JSON.stringify(value), value])).values()];
  };
  const actions = both('actions');
  return {
    ...next,
    ...before,
    changes: both('changes'),
    ...(actions.length ? { actions } : {}),
  };
}

/** How much a reply has for these slides: objects it changes, and page edits. */
function sizeOf(reply: Reply | undefined, { slides }: PresentationSnapshot): number {
  const objects = new Set(
    slides.flatMap(({ id, shapes }) => shapes.map((shape) => JSON.stringify([id, shape.id]))),
  );
  const changed = new Set(
    listOf(reply?.changes).map((change) => {
      const { slideId, shapeId } = (change ?? {}) as Reply;
      return JSON.stringify([slideId, shapeId]);
    }),
  );
  return [...changed].filter((key) => objects.has(key)).length + listOf(reply?.actions).length;
}

/**
 * What a reply that stops in the middle of its JSON had finished: everything up to the last
 * complete entry of its lists, closed there. Nothing when it hadn't got that far.
 */
function finishedPart(text: string): Reply | undefined {
  const start = text.indexOf('{');
  const open: string[] = [];
  let quoted = false,
    end = 0,
    close = '';
  for (let i = Math.max(start, 0); i < text.length; i++) {
    const character = text[i];
    if (quoted) {
      if (character === '\\') i++;
      else if (character === '"') quoted = false;
    } else if (character === '"') quoted = true;
    else if (character === '{') open.push('}');
    else if (character === '[') open.push(']');
    else if (character === '}' || character === ']') {
      open.pop();
      if (open.length <= 2) {
        end = i + 1;
        close = [...open].reverse().join('');
      }
    }
  }
  return end ? parsed(text.slice(start, end) + close) : undefined;
}
