import { useCallback, useEffect, useRef, useState } from 'react';
import { converses } from '../core/conversation';
import type { KeptConversation, KeptList, KeptTurn, SavedRequest } from '../core/kept';
import type { HostBridge, OpenFile } from '../core/types';
import { updateKind } from '../core/updates';

/** So long after it was last used, a conversation is there again by itself. */
const FRESH = 7 * 24 * 60 * 60 * 1000;

/** A conversation from before that the pane is to show, or none: then it begins anew. */
export interface Resumed {
  /** Each has a number of its own. */
  key: number;
  conversation?: KeptConversation;
  /** When it was last used, and whether it is about the open file. */
  used?: number;
  here?: boolean;
  /** The person chose it. Otherwise what has been said in the meantime stays. */
  asked: boolean;
}

/** The conversation comes back with its file, or it is in the list: its file was never saved. */
export type NextTime = 'back' | 'listed';

/** The conversations and saved requests on this computer, as the pane uses them. */
export interface Kept {
  list: KeptList;
  resumed?: Resumed;
  /** Where the one in the pane is the next time. Without an answer, it is gone. */
  nextTime?: NextTime;
  /** The person hasn't seen yet that conversations are kept. */
  news: boolean;
  dismissNews: () => void;
  /** The conversation in the pane goes on with that one, or is a new one. */
  goOn: (id: string) => void;
  begin: () => void;
  /** Whether it is the one in the pane. */
  isOpen: (id: string) => boolean;
  /** Keeps a request of the conversation in the pane, with its answer. */
  write: (turn: KeptTurn) => Promise<void>;
  /** Shows one again. It says no when that isn't there any more. */
  open: (id: string) => Promise<boolean>;
  remove: (which: { id: string } | { all: true }) => Promise<void>;
  /** Turns keeping on or off. What is there stays. */
  keep: (on: boolean) => Promise<void>;
  save: (request: Omit<SavedRequest, 'host'>) => Promise<void>;
  forget: (id: string) => Promise<void>;
  reload: () => Promise<void>;
}

const newId = () => crypto.randomUUID();
const hasPlace = (file?: OpenFile) => /[\\/:]/.test(file?.place ?? '');

/** Nothing, where nothing is kept: in the demo, in an app without a conversation, and not installed. */
export function useKept(bridge: HostBridge): Kept | undefined {
  const { host } = bridge;
  const client = converses(bridge) ? bridge.kept : undefined;
  const [list, setList] = useState<KeptList>();
  const [resumed, setResumed] = useState<Resumed>();
  const [news, setNews] = useState(false);
  /** The open file has a place of its own. One that was never saved has only a name. */
  const [isPlaced, setPlaced] = useState(false);
  const current = useRef('');
  current.current ||= newId();
  const known = useRef(list);
  known.current = list;

  /**
   * Which file is open. On a Mac the system asks the person before a window may ask Office, so it
   * doesn't before a window has worked with Office.
   */
  const fileNow = useCallback(
    async (now = known.current) => {
      const mayAsk =
        updateKind() !== 'window' || now?.conversations.some(({ window }) => window) === true;
      if (!mayAsk) return undefined;
      const file = await bridge.file?.().catch(() => undefined);
      setPlaced(hasPlace(file));
      return file;
    },
    [bridge],
  );
  const show = useCallback(
    (next: Omit<Resumed, 'key'>) => setResumed((last) => ({ key: (last?.key ?? 0) + 1, ...next })),
    [],
  );
  const reload = useCallback(async () => {
    if (client) setList(await client.list(host, await fileNow()));
  }, [client, host, fileNow]);

  // When the pane opens: the last conversation about its file.
  useEffect(() => {
    if (!client) return;
    let over = false;
    async function begin(kept: NonNullable<typeof client>) {
      const all = await kept.list(host);
      if (over) return;
      setList(all);
      const file = await fileNow(all);
      if (over || !file || !all.conversations.length) return;
      const now = await kept.list(host, file);
      if (over) return;
      setList(now);
      const last = now.conversations.find(({ here }) => here);
      if (!last || Date.now() - last.used > FRESH) return;
      const conversation = await kept.read(last.id);
      if (!over && conversation) show({ conversation, used: last.used, here: true, asked: false });
    }
    // Where it can't be had, the pane works without it.
    begin(client).catch(() => {});
    return () => {
      over = true;
    };
  }, [client, host, fileNow, show]);

  const write = useCallback(
    async (turn: KeptTurn) => {
      const id = current.current;
      try {
        // What was read last is known, so nobody is asked for it.
        const file = await bridge.file?.().catch(() => undefined);
        setPlaced(hasPlace(file));
        const window = updateKind() === 'window';
        if (!(await client!.write({ id, host, file, window }, turn))) return;
        if (known.current?.told !== false) return;
        known.current = { ...known.current, told: true };
        setList((now) => now && { ...now, told: true });
        setNews(true);
        await client!.settings({ told: true });
      } catch {
        // The conversation goes on without being kept.
      }
    },
    [bridge, client, host],
  );

  if (!client || !list) return undefined;
  const then = async (done: Promise<void>) => {
    await done;
    await reload();
  };
  return {
    ...{ list, resumed, news, write, reload },
    nextTime: !list.on ? undefined : isPlaced ? 'back' : 'listed',
    dismissNews: () => setNews(false),
    goOn: (id) => (current.current = id),
    begin: () => (current.current = newId()),
    isOpen: (id) => id === current.current,
    async open(id) {
      const conversation = await client.read(id);
      const entry = list.conversations.find((one) => one.id === id);
      if (conversation)
        show({ conversation, used: entry?.used, here: entry?.here ?? false, asked: true });
      else await reload();
      return Boolean(conversation);
    },
    async remove(which) {
      await client.remove(which);
      // What is deleted goes from the pane, too.
      if ('all' in which || which.id === current.current) {
        current.current = newId();
        show({ asked: true });
      }
      await reload();
    },
    keep: (on) => then(client.settings({ on })),
    save: (request) => then(client.save({ ...request, host })),
    forget: (id) => then(client.forget(id)),
  };
}
