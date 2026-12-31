import {
  keptBy,
  type KeptConversation,
  type KeptTurn,
  type SavedRequest,
} from '../../../src/core/kept';
import type { HostKind, OpenFile } from '../../../src/core/types';

const KEY = 'test.kept';
interface Conversation extends KeptConversation {
  host: HostKind;
  place?: string;
  used: number;
}
interface Store {
  on: boolean;
  told: boolean;
  conversations: Conversation[];
  requests: SavedRequest[];
}
type Asked = Partial<Conversation> & {
  file?: OpenFile;
  turn?: KeptTurn;
  request?: SavedRequest;
  all?: boolean;
  on?: boolean;
  told?: boolean;
};

/** What scripts/conversation-store.mjs does, for as long as a test's browser is there. */
export const keptInPage = () =>
  keptBy(async (action, data) => {
    const { id, host, file, turn, request, all, on, told } = data as Asked;
    const kept: Store = {
      ...{ on: true, told: false, conversations: [], requests: [] },
      ...JSON.parse(localStorage.getItem(KEY) ?? '{}'),
    };
    const others = kept.conversations.filter((one) => one.id !== id);
    const own = kept.conversations.find((one) => one.id === id);
    if (action === 'list')
      return {
        ...{ on: kept.on, told: kept.told },
        requests: kept.requests.filter((one) => one.host === host),
        conversations: kept.conversations
          .filter((one) => one.host === host)
          .sort((a, b) => b.used - a.used)
          .map(({ place, turns, ...one }) => ({
            ...{ ...one, began: turns[0].at, count: turns.length, title: turns[0].words },
            here: Boolean(place) && place === file?.place,
          })),
      };
    if (action === 'read') return own ?? null;
    if (action === 'write') {
      if (!kept.on) return { kept: false };
      const turns = [...(own?.turns ?? []).filter((one) => one.id !== turn!.id), turn!];
      const { name = '', place } = file ?? {};
      kept.conversations = [
        ...others,
        { id: id!, host: host!, name, place, turns, used: Date.now() },
      ];
    }
    if (action === 'delete') kept.conversations = all ? [] : others;
    if (action === 'settings') Object.assign(kept, on !== undefined && { on }, told && { told });
    const rest = kept.requests.filter((one) => one.id !== (request?.id ?? id));
    if (action === 'save') kept.requests = [...rest, request!];
    if (action === 'forget') kept.requests = rest;
    localStorage.setItem(KEY, JSON.stringify(kept));
    return { kept: true };
  });
