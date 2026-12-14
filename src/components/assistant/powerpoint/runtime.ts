import { useState, type MutableRefObject } from 'react';
import { t } from '../../../i18n';
import { complete } from '../../../core/model-client';
import type { RuntimeModelProfile } from '../../../core/types';
import { officeError } from '../../../office/bridge';
import type { MaterialContext, PresentationAccess } from '../../../presentation/types';
import type { PresentationRuntime } from '../../presentation-runtime';

/** What a card's runs look like from the thread: what runs, what failed and the last notice. */
export interface CardRunState {
  /** What is running, such as 规划页面. */
  label?: string;
  cancellable: boolean;
  /** A failed or stopped run. 重试 runs model work again, never a write. */
  error?: { text: string; stopped: boolean; retry?: () => void };
  /** What the last run did, such as 已规划 10 页。 */
  notice?: string;
}

type Work = (signal: AbortSignal) => Promise<void>;

export interface RuntimeOptions {
  context: MaterialContext;
  access?: PresentationAccess;
  busy: boolean;
  demo: boolean;
  modelStamp: string;
  model?: RuntimeModelProfile;
  /** GPT-6 Pro reasoning: every request asks for it while it is on. */
  pro: boolean;
  /** The pane's single-flight flag: one request or write at a time. */
  operation: MutableRefObject<boolean>;
  /** The pane's request: the box's Stop aborts it. */
  controller: MutableRefObject<AbortController | null>;
  disposed: MutableRefObject<boolean>;
  onBusy: (busy: '' | 'generating' | 'writing') => void;
  /** Throws when there is no model to ask. */
  checkModel: () => void;
}

const stopped = () =>
  t(
    '已停止，之前的资料与预览仍保留。',
    'Stopped. Your earlier sources and preview have been kept.',
  );

/**
 * The runtime a PowerPoint card runs on, inside the box: its runs hold the pane's one
 * operation, show as the box's busy state, and stop with its Stop.
 */
export function usePresentationRuntime(options: RuntimeOptions): {
  runtime: PresentationRuntime;
  state: CardRunState;
  /** Forgets the last run, for a new card. */
  reset(): void;
  dismissNotice(): void;
  stop(): void;
} {
  const { operation, controller, disposed, onBusy } = options;
  const [state, setState] = useState<CardRunState>({ cancellable: false });
  async function run(label: string, work: Work, cancellable = false) {
    if (operation.current) return;
    operation.current = true;
    const current = new AbortController();
    if (cancellable) controller.current = current;
    // 重试 runs the same work again: the same request, with what it was made from.
    const retry = cancellable ? () => void run(label, work, true) : undefined;
    onBusy(cancellable ? 'generating' : 'writing');
    setState({ label, cancellable });
    let error: CardRunState['error'];
    try {
      await work(current.signal);
      if (current.signal.aborted) error = { text: stopped(), stopped: true, retry };
    } catch (failure) {
      error = current.signal.aborted
        ? { text: stopped(), stopped: true, retry }
        : { text: officeError(failure), stopped: false, retry };
    } finally {
      if (controller.current === current) controller.current = null;
      operation.current = false;
      if (!disposed.current) {
        onBusy('');
        setState((previous) => ({ cancellable: false, notice: previous.notice, error }));
      }
    }
  }
  const runtime: PresentationRuntime = {
    context: options.context,
    access: options.access,
    busy: options.busy,
    demo: options.demo,
    modelStamp: options.modelStamp,
    run,
    request: async (messages, signal, demoResult, purpose) => {
      options.checkModel();
      if (options.demo) return demoResult;
      return complete(
        options.model!,
        messages,
        signal,
        undefined,
        options.pro ? 'presentation-pro' : purpose,
      );
    },
    notify: (text) => {
      if (!disposed.current) setState((previous) => ({ ...previous, notice: text }));
    },
  };
  return {
    runtime,
    state,
    reset() {
      setState({ cancellable: false });
    },
    dismissNotice() {
      setState((previous) => ({ ...previous, notice: undefined }));
    },
    stop() {
      controller.current?.abort();
    },
  };
}
