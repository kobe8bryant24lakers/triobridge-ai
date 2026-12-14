import { t, getUiLanguage } from '../../i18n';
import { uiMessage } from '../../i18n-errors';
import { TRANSLATION_LANGUAGES } from '../../core/intent';
import type {
  FormulaTarget,
  HostKind,
  OutputKind,
  SelectionSnapshot,
  TaskSpec,
} from '../../core/types';
import { EMPTY_RANGE, NO_SELECTION } from '../../office/bridge';
import type { MaterialContext } from '../../presentation/types';
import type { CardKind } from './powerpoint/actions';

/** What a sent request read: its chip's label, and exactly the text the model received. */
export interface SentContext {
  /** Read when shown, so the chip follows the interface language. */
  label: () => string;
  text: string;
  /** A note about the read, such as tables and fields left out of a Word selection. */
  warning?: string;
}

/** One message in the thread: a request, or a refinement of its result. */
export interface RunMessage {
  id: number;
  kind: 'request' | 'refine';
  /** The words typed, if any. */
  text: string;
  /** The task that ran, such as 改写润色 or 翻译 → 英语, in the interface language. */
  tag: () => string;
  context?: SentContext;
  /** Reference files sent with the request. */
  files?: number;
  /** A setting the request was sent with, such as a deck's 10 页. */
  detail?: () => string;
  /** Why the request could not read or run, shown under it. */
  error?: string;
}

/** One request and its refinements: what the live result was made from. */
export interface Run {
  id: number;
  task: TaskSpec;
  /** For a translation: the target, one of TRANSLATION_LANGUAGES' ids. */
  language: string;
  instruction: string;
  /** The text the model receives as the document content. */
  source: string;
  snapshot?: SelectionSnapshot;
  formulaTarget?: FormulaTarget;
  files: MaterialContext;
  messages: RunMessage[];
  /** A PowerPoint deck, slide change or chart: its card, and what the card starts from. */
  card?: { kind: CardKind; entry: unknown };
  /** A PowerPoint text request that found slides, not text, selected: it offers a slide change. */
  offerSlides?: boolean;
}

/** A finished run: its messages and a one-line summary of what became of its result. */
export interface FrozenRun {
  id: number;
  messages: RunMessage[];
  /** The result's title, such as 草稿, in the interface language. */
  title: () => string;
  outcome: 'written' | 'copied' | 'unused';
  /** The result as shown, for the expanded view and Copy. */
  text: string;
  output: OutputKind;
  result: string;
}

const count = (length: number) =>
  t(
    `${length.toLocaleString()} 字`,
    `${length.toLocaleString()} ${length === 1 ? 'character' : 'characters'}`,
  );

/** The chip for a read selection: its address in Excel, its size in Word and PowerPoint. */
export function contextLabel(snapshot: SelectionSnapshot, host: HostKind): string {
  return host === 'excel'
    ? uiMessage(snapshot.label)
    : `${t('选区', 'Selection')} · ${count(snapshot.text.length)}`;
}

/** The chip for a formula's target cell and the table around it. */
export function targetLabel(target: FormulaTarget): string {
  return `${t('目标', 'Target')} ${target.label}`;
}

/** The chip for text pasted above the box. */
export function pastedLabel(text: string): string {
  return `${t('粘贴的文字', 'Pasted text')} · ${count(text.length)}`;
}

/** A read that found nothing selected: the bridges' two empty-selection errors. */
export function isEmptySelection(error: unknown): boolean {
  return (
    error instanceof Error && (error.message === NO_SELECTION || error.message === EMPTY_RANGE)
  );
}

/** The tag on a sent message: the task, and a translation's target language. */
export function taskTag(task: TaskSpec, language: string): string {
  if (task.id !== 'translate') return task.label;
  const name =
    TRANSLATION_LANGUAGES.find(([id]) => id === language)?.[getUiLanguage() === 'en' ? 1 : 0] ??
    language;
  return `${t('翻译', 'Translate')} → ${name}`;
}
