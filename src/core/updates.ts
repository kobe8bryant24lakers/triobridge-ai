import { nativeWorkbench } from '../offline/transport';
import { getLocalCapability } from './local-capability';

/** What the installed app says about itself and about newer versions (scripts/updates.mjs). */
export interface UpdateState {
  /** The version that is installed. A page that was open during an update is older. */
  version: string;
  latest?: string;
  available: boolean;
  summary?: { en: string; zh: string };
  checkedAt?: number;
  daily: boolean;
  installing?: { step: 'downloading' | 'installing'; done?: number; size?: number };
  /** On Windows the installer waits until Office and TrioBridge are closed. */
  waiting?: boolean;
  /** unreachable, untrusted, damaged or failed. */
  error?: string;
}
export type UpdateClient = (
  action: 'state' | 'check' | 'install' | 'daily',
  data?: { daily: boolean },
) => Promise<UpdateState>;

/** Milliseconds between two questions about an update that is under way. */
export const POLL = 500;

/** Asks the installed app; nothing to ask in the browser demo or on a hosted page. */
export function updateClient(): UpdateClient | undefined {
  const native = nativeWorkbench();
  if (native) return (action, data) => native.app(action, data) as Promise<UpdateState>;
  const token = getLocalCapability();
  if (!token) return undefined;
  return async (action, data = undefined) => {
    const response = await fetch(`/local-app/${action}`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', 'X-TrioBridge-Local-Token': token },
      body: JSON.stringify(data ?? {}),
      credentials: 'omit',
      redirect: 'error',
      cache: 'no-store',
      signal: AbortSignal.timeout(40_000),
    });
    if (!response.ok) throw new Error(`HTTP ${response.status}`);
    return response.json() as Promise<UpdateState>;
  };
}

/** Where this page is, which decides how an update ends: a window or a pane on a Mac, or Windows. */
export function updateKind(): 'window' | 'pane' | 'windows' {
  if (!nativeWorkbench()) return 'pane';
  return window.location.protocol === 'triobridge:' ? 'window' : 'windows';
}
export const reloadPage = () => window.location.reload();
