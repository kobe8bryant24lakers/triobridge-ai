import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createConversationStore } from '../../scripts/conversation-store.mjs';
import { keptBy, type KeptClient } from '../../src/core/kept';

/** The real store in a folder of its own, asked as a page asks for it. */
export function keptOnDisk() {
  const folder = mkdtempSync(join(tmpdir(), 'triobridge-page-'));
  const clock = { now: Date.now() };
  const asked: string[] = [];
  const store = createConversationStore({
    ...{ directory: join(folder, 'conversations'), now: () => (clock.now += 1) },
  });
  const client: KeptClient = keptBy(async (action, data) => {
    // What goes there and comes back is text.
    const answer = await store(action, JSON.parse(JSON.stringify(data)));
    asked.push(action);
    return JSON.parse(JSON.stringify(answer ?? null));
  });
  return { client, asked, clock, end: () => rmSync(folder, { recursive: true, force: true }) };
}
export type KeptOnDisk = ReturnType<typeof keptOnDisk>;
