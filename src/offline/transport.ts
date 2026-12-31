import type { HostKind } from '../core/types';

interface ModelReply {
  status: number;
  body: unknown;
  requestId?: string;
}
export interface NativeWorkbench {
  host: HostKind;
  model(id: string, action: string, payload: string): Promise<ModelReply>;
  cancel(id: string): void;
  office(
    action: string,
    data?: unknown,
  ): Promise<{ ok: boolean; value?: unknown; message?: string }>;
  /** What the installed app knows about newer versions (src/core/updates.ts). */
  app(action: string, data?: unknown): Promise<unknown>;
  /** The conversations that are kept on this computer (src/core/kept.ts). */
  kept(action: string, data?: unknown): Promise<unknown>;
}
declare global {
  interface Window {
    trioWorkbench?: NativeWorkbench;
  }
}
/** Where the packaged page is: in the pane and the window on Windows, and in the Mac window. */
const PAGES = ['https://triobridge.local/offline.html', 'triobridge://app/offline.html'];
export function nativeWorkbench() {
  if (typeof window === 'undefined' || window.top !== window) return undefined;
  if (PAGES.includes(window.location.href.split('#')[0])) return window.trioWorkbench;
}
export const modelTransport: typeof fetch = async (url, options) => {
  const native = nativeWorkbench();
  if (!native) return fetch(url, options);
  const action =
    typeof url === 'string' &&
    /^\/local-models\/(state|language|upsert|import|delete|activate|complete)$/.exec(url)?.[1];
  if (!action || options?.method !== 'POST' || typeof options.body !== 'string')
    throw new Error('本地工作台无法识别这项模型操作。');
  const id = crypto.randomUUID();
  const signal = options.signal;
  signal?.throwIfAborted();
  let rejectCompletion: ((reason: unknown) => void) | undefined;
  const cancelled =
    action === 'complete' && signal
      ? new Promise<never>((_, reject) => {
          rejectCompletion = reject;
        })
      : undefined;
  const cancel = () => {
    rejectCompletion?.(signal?.reason ?? new DOMException('Cancelled', 'AbortError'));
    native.cancel(id);
  };
  signal?.addEventListener('abort', cancel, { once: true });
  try {
    const pending = native.model(id, action, options.body);
    // A system credential prompt can outlive the renderer's cancel or timeout.
    const result = await (cancelled ? Promise.race([pending, cancelled]) : pending);
    signal?.throwIfAborted();
    return new Response(JSON.stringify(result.body), {
      status: result.status,
      headers: {
        'Content-Type': 'application/json',
        ...(result.requestId ? { 'x-request-id': result.requestId } : {}),
      },
    });
  } finally {
    signal?.removeEventListener('abort', cancel);
  }
};
