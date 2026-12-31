import { undoAsked } from '../../core/intent';
import type { ChatMessage } from '../../core/types';
import { t } from '../../i18n';

/** An earlier request of the conversation and what became of it. */
export interface PastTurn {
  words: string;
  say: string;
  /** What was done, a line each. */
  done: string[];
  /** What was proposed and hasn't been applied. */
  proposed?: string;
  /** The slides it changed or made, by ID, or the cells by address. */
  slides?: string[];
  places?: string[];
  /** What the model said is left when it was stopped. */
  left?: string;
  /** The person stopped it, or it failed. */
  stopped?: boolean;
  undone?: boolean;
  /** It is from an earlier session. What it changed can't be taken back any more. */
  before?: boolean;
}

/**
 * What to say when nothing is asked for but to undo what was changed in an earlier session, and
 * nothing since can be taken back. A model would make something up.
 */
export function tooLateToUndo(
  words: string,
  turns: PastTurn[],
  file: 'deck' | 'workbook' | 'document',
): string | undefined {
  const isThere = turns.some(({ before, done, undone }) => before && done.length > 0 && !undone);
  if (!isThere || !undoAsked(words)) return undefined;
  const say = t(
    '那些改动是之前的对话里做的，已经不能在这里撤销。说明要改回成什么样，我来改。',
    'Those changes are from an earlier session, so they can’t be undone here any more. Say how it should be, and I’ll change it.',
  );
  return file === 'document'
    ? say +
        t(
          '如果当时写成了修订，也可以在 Word 的“审阅”里拒绝。',
          ' If they were tracked, you can still reject them in Word, under Review.',
        )
    : say;
}

/** How much of the conversation goes along: the latest turns within this many characters. */
const PAST_ROOM = 16_000;
const PAST_TURNS = 10;

/** The earlier turns, latest within the room there is, oldest first. */
export function past(turns: PastTurn[], file: 'deck' | 'workbook' | 'document'): ChatMessage[] {
  const messages: ChatMessage[] = [];
  let room = PAST_ROOM;
  for (const turn of turns.slice(-PAST_TURNS).reverse()) {
    const { words, say, done, proposed, left, stopped, undone, before } = turn;
    const late =
      before && !undone
        ? '. That was in an earlier session, so undo can’t take it back any more.'
        : '';
    const answer = [
      say,
      done.length
        ? `[${undone ? 'Changes made, then taken back' : 'Changes made'}: ${done.join('; ')}${late}]`
        : !proposed && `[No changes were made to the ${file}.]`,
      proposed && `[Proposed, not applied: ${proposed}]`,
      left && `[Not done yet: ${left}]`,
      stopped && '[It was stopped, or failed, before it was done.]',
    ]
      .filter(Boolean)
      .join('\n');
    room -= words.length + answer.length;
    if (room < 0) break;
    messages.unshift({ role: 'user', content: words }, { role: 'assistant', content: answer });
  }
  return messages;
}

/** What has happened since the request was sent, for the rounds after the first. */
export interface Progress {
  done: string[];
  /** What the model said is left. */
  next?: string;
  /** What is seen to be wrong now. */
  problems: string[];
}

/** The language of a request, where its script tells. Models drift into that of their rules. */
export function languageOf(words: string): string {
  if (/[\u3040-\u30ff]/.test(words)) return 'Japanese';
  if (/[\uac00-\ud7af]/.test(words)) return 'Korean';
  if (/[\u3400-\u9fff]/.test(words)) return 'Chinese';
  // “Translate it into German” is English.
  if (/\b(?:the|this|these|it|and|with|make|slides?|to|what|how|is|are|can|my|all)\b/i.test(words))
    return 'English';
  return 'the language of the request';
}
/** Sends an answer back that can't be carried out as it is. */
export const correction = (raw: string, problems: string[]): ChatMessage[] => [
  { role: 'assistant', content: raw },
  {
    role: 'user',
    content: `Nothing of this has been applied yet, because:\n${problems.join('\n')}\nAnswer again with the whole corrected JSON, all changes included. If one of these is what the person wants, keep it. Change nothing else. The person sees neither this nor your last answer: write think and say as if for the first time.`,
  },
];
/** Sends back an answer that isn't the JSON asked for. */
export const misread = (raw: string): ChatMessage[] => [
  { role: 'assistant', content: raw.slice(0, 4000) },
  {
    role: 'user',
    content:
      'That is not the JSON object asked for. Answer again with only {"think":"…","say":"…","changes":[…]}, and no text around it.',
  },
];
/** After an answer that the model stopped at its own length limit. */
export const TOO_LONG =
  'Your answer was cut off at the length limit. Answer again with fewer changes at once, and say in "more" what is left.';
