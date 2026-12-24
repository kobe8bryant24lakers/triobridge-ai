import type { ChatMessage, CompletionPurpose } from '../core/types';
import type { MaterialContext, PresentationAccess } from '../presentation/types';
export type Work = (signal: AbortSignal, progress?: (label: string) => void) => Promise<void>;

export interface PresentationRuntime {
  context: MaterialContext;
  access?: PresentationAccess;
  busy: boolean;
  demo: boolean;
  modelStamp: string;
  /** Runs a step. `progress` renames it on the way, such as 处理第 9–16 页（共 40 页）. */
  run: (label: string, work: Work, cancellable?: boolean) => Promise<void>;
  request: (
    messages: ChatMessage[],
    signal: AbortSignal,
    demoResult: string,
    purpose?: CompletionPurpose,
  ) => Promise<string>;
  notify: (message: string) => void;
}

/** Where a deck, slide-change or chart component runs: its own page, or a card in the thread. */
export type Variant = 'page' | 'card';

/** What the thread asks of a card: a reply refines what it shows. */
export interface CardHandle {
  reply(words: string): Promise<void>;
}

/** What a card tells the thread about itself. */
export interface CardStatus {
  /** A plan, deck, proposal or chart is shown and can take a reply. */
  ready: boolean;
  /** Something was written to the presentation. */
  written: boolean;
  /** It has two columns to show, so on desktop the thread takes more of the window. */
  wide?: boolean;
  /** The card's title, such as 演示稿, in the interface language. */
  title: string;
  /** What it holds, such as 10 页. */
  count?: string;
  /** Plain text for the finished run's Show and Copy. */
  text: string;
}

export function englishCount(count: number, noun: string, plural = noun + 's'): string {
  return `${count} ${count === 1 ? noun : plural}`;
}
