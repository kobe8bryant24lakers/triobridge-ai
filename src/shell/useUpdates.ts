import { useEffect, useRef, useState } from 'react';
import { APP_VERSION } from '../core/version';
import { POLL, reloadPage, updateClient, updateKind, type UpdateState } from '../core/updates';

const HOUR = 60 * 60 * 1000;
/** "Later" holds for a week, or until there is another version. */
const LATER = 'triobridge.update-later.v1';
const LAST_VERSION = 'triobridge.last-version.v1';
const pause = (time: number) => new Promise((resolve) => setTimeout(resolve, time));

/** Notes that may be lost: Office can restrict a pane's storage. */
function recall(key: string): string | null {
  try {
    return localStorage.getItem(key);
  } catch {
    return null;
  }
}
function note(key: string, value: string) {
  try {
    localStorage.setItem(key, value);
  } catch {
    // Then the question comes back at the next start.
  }
}
function putOff(version?: string): boolean {
  const [later, until] = (recall(LATER) ?? '').split(' ');
  return Boolean(version) && later === version && Date.now() < Number(until);
}

/** What this window knows about newer versions, and what can be done about it. */
export interface Updates {
  state: UpdateState;
  kind: ReturnType<typeof updateKind>;
  /** Another window has updated the app: this page is the version before. */
  outdated: boolean;
  /** This version has just been installed. */
  updated: boolean;
  later: boolean;
  /** What went wrong with an update that was started here. */
  failed?: string;
  checking: boolean;
  checkFailed?: string;
  check: () => Promise<void>;
  setDaily: (daily: boolean) => Promise<void>;
  install: () => Promise<void>;
  postpone: () => void;
  dismiss: () => void;
}

/** Nothing where no copy is installed, and until it has answered. */
export function useUpdates(): Updates | undefined {
  const [client] = useState(updateClient);
  const [kind] = useState(updateKind);
  const [state, setState] = useState<UpdateState>();
  const [later, setLater] = useState(false);
  const [started, setStarted] = useState(false);
  const [checking, setChecking] = useState(false);
  const [checkFailed, setCheckFailed] = useState<string>();
  const [updated, setUpdated] = useState(false);
  const mine = useRef(false);

  useEffect(() => {
    if (!client) return;
    const last = recall(LAST_VERSION);
    if (last !== APP_VERSION) note(LAST_VERSION, APP_VERSION);
    setUpdated(Boolean(last) && last !== APP_VERSION);
  }, [client]);

  // The app itself decides when it looks for a newer version; this only asks what it knows.
  useEffect(() => {
    if (!client) return;
    let on = true;
    const ask = () =>
      client('state').then(
        (next) => {
          if (!on) return;
          setState((now) => (now?.installing ? now : next));
          setLater(putOff(next.latest));
        },
        () => {},
      );
    void ask();
    const timer = setInterval(() => void ask(), HOUR);
    return () => {
      on = false;
      clearInterval(timer);
    };
  }, [client]);

  // Follows an update to its end, whoever started it.
  const going = Boolean(state?.installing);
  useEffect(() => {
    if (!client || !going) return;
    let on = true;
    const failed = () =>
      setState((now) => now && { ...now, installing: undefined, error: 'failed' });
    void (async () => {
      let answered = Date.now();
      let ended = 0;
      while (on) {
        await pause(POLL);
        let next;
        try {
          next = await client('state');
          answered = Date.now();
        } catch {
          // On a Mac the pane's service is replaced by the new one, which takes a few seconds.
          if (on && Date.now() - answered > 2 * 60_000) return failed();
          continue;
        }
        if (!on) return;
        if (next.version !== APP_VERSION && mine.current) return reloadPage();
        if (next.installing) setState(next);
        else if (next.error || next.waiting || next.version !== APP_VERSION) return setState(next);
        // The window is about to open again by itself. In a pane, the version before is back.
        else if (kind !== 'window' || Date.now() - (ended ||= Date.now()) > 20_000) return failed();
      }
    })();
    return () => {
      on = false;
    };
  }, [client, going, kind]);

  if (!client || !state) return undefined;
  return {
    state,
    kind,
    outdated: state.version !== APP_VERSION,
    updated,
    later,
    failed: started && !going ? state.error : undefined,
    checking,
    checkFailed,
    async check() {
      setChecking(true);
      setCheckFailed(undefined);
      try {
        const { error, ...next } = await client('check');
        setState(next);
        setCheckFailed(error);
      } catch {
        setCheckFailed('failed');
      } finally {
        setChecking(false);
      }
    },
    async setDaily(daily) {
      setState({ ...state, daily });
      await client('daily', { daily }).then(setState, () => setState(state));
    },
    async install() {
      mine.current = true;
      setStarted(true);
      setState({ ...state, error: undefined, installing: { step: 'downloading' } });
      await client('install').catch(() => setState({ ...state, error: 'failed' }));
    },
    postpone() {
      note(LATER, `${state.latest} ${Date.now() + 7 * 24 * HOUR}`);
      setLater(true);
    },
    dismiss() {
      setStarted(false);
      setUpdated(false);
    },
  };
}
