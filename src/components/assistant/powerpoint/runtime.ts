import { useRef, useState, type MutableRefObject } from 'react';
import { complete } from '../../../core/model-client';
import type { RuntimeModelProfile } from '../../../core/types';
import type { MaterialContext, PresentationAccess } from '../../../presentation/types';
import type { PresentationRuntime, Work } from '../../presentation-runtime';
import type { RunFailure } from '../../workbench/failure';

/** What a card's runs look like from the thread: what runs, what failed and the last notice. */
export interface CardRunState {
  /** What is running, such as 规划页面. */
  label?: string;
  cancellable: boolean;
  /** A failed or stopped run. 重试 runs model work again, never a write. */
  error?: { failure: RunFailure; retry?: () => void };
  /** What the last run did, such as 已规划 10 页。 */
  notice?: string;
}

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
  // 重试 runs work kept from an earlier render, which must still ask the model in use now.
  const latest = useRef(options);
  latest.current = options;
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
    const { demo, model } = latest.current;
    const failed = (thrown?: unknown): CardRunState['error'] => ({
      failure: {
        error: thrown,
        stopped: current.signal.aborted,
        model: demo ? undefined : model,
      },
      retry,
    });
    try {
      await work(current.signal, (step) => {
        if (!disposed.current) setState((previous) => ({ ...previous, label: step }));
      });
      if (current.signal.aborted) error = failed();
    } catch (thrown) {
      error = failed(thrown);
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
      const { checkModel, demo, model, pro } = latest.current;
      checkModel();
      if (demo) return demoResult;
      return complete(model!, messages, signal, undefined, pro ? 'presentation-pro' : purpose);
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
