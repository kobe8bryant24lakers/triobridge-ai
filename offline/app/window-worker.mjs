import { execFile } from 'node:child_process';
import { dirname } from 'node:path';
import { fileURLToPath } from 'node:url';
import { promisify } from 'node:util';
import { version } from './version.mjs';
import { createConversationStore } from './shared/conversation-store.mjs';
import { createSharedModelStore } from './shared/shared-model-store.mjs';
import { installedUpdates } from './shared/update-installer.mjs';
import { formerStorage, restoring } from './former-storage.mjs';
import { modelAction } from './models.mjs';
import { runOffice } from './office-session.mjs';
import { servePane } from './pane-session.mjs';

// Behind the separate window (offline/mac/window, offline/windows/Window.cs).
const store = createSharedModelStore();
await servePane({
  host: process.argv[2],
  root: dirname(fileURLToPath(import.meta.url)),
  input: process.stdin,
  output: process.stdout,
  model: (action, payload, signal) => modelAction(store, action, payload, signal),
  kept: createConversationStore(),
  native: runOffice,
  openDeck:
    process.platform === 'darwin'
      ? (file) => promisify(execFile)('/usr/bin/open', ['-b', 'com.microsoft.Powerpoint', file])
      : undefined,
  updates: (restart) => installedUpdates({ version, where: 'window', restart }),
  start: async () => ({
    english: (await store.state().catch(() => undefined))?.uiLanguage === 'en',
    script: restoring(await formerStorage()),
  }),
});
