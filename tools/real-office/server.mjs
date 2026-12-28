import { randomUUID } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import { createServer } from 'node:https';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import react from '@vitejs/plugin-react';
import { createServer as createVite } from 'vite';
import { CERTIFICATES, PORT, ROOT, token } from './config.mjs';

const WAIT = 25_000;
const PANE = 'tools/real-office/pane.html';
const body = async (req) => {
  const chunks = [];
  for await (const chunk of req) chunks.push(chunk);
  return JSON.parse(Buffer.concat(chunks).toString('utf8') || '{}');
};

/**
 * Hands jobs to the panes that ask for them and their answers to whoever sent them. A pane asks
 * with `next`, waits, and answers with `done`; `run` sends a job to the pane of one app.
 */
export function createBroker() {
  const queues = new Map(),
    waiting = new Map(),
    running = new Map(),
    seen = new Map();
  const give = (host) => {
    const queue = queues.get(host) ?? [];
    const answer = waiting.get(host);
    if (!answer || !queue.length) return;
    waiting.delete(host);
    answer(queue.shift());
  };
  return async function broker(path, query, req) {
    if (path === 'next') {
      const host = query.get('host');
      seen.set(host, { at: Date.now(), about: query.get('about') });
      waiting.get(host)?.(null);
      const job = new Promise((resolve) => {
        waiting.set(host, resolve);
        setTimeout(() => {
          if (waiting.get(host) === resolve) waiting.delete(host);
          resolve(null);
        }, WAIT).unref();
      });
      give(host);
      return (await job) ?? {};
    }
    if (path === 'done') {
      const { id, ...result } = await body(req);
      running.get(id)?.(result);
      running.delete(id);
      return {};
    }
    if (path === 'panes')
      return Object.fromEntries(
        [...seen].map(([host, { at, about }]) => [
          host,
          { secondsAgo: (Date.now() - at) / 1000, about },
        ]),
      );
    if (path === 'run') {
      const { host, timeout = 120_000, ...job } = await body(req);
      const id = randomUUID();
      const result = new Promise((resolve) => {
        running.set(id, resolve);
        setTimeout(() => {
          running.delete(id);
          const queue = queues.get(host) ?? [];
          const at = queue.findIndex((one) => one.id === id);
          if (at >= 0) queue.splice(at, 1);
          resolve({
            error: at >= 0 ? `No ${host} pane asked for work.` : 'The pane did not answer.',
          });
        }, timeout).unref();
      });
      queues.set(host, [...(queues.get(host) ?? []), { id, ...job }]);
      give(host);
      return result;
    }
    return undefined;
  };
}

export async function start({ port = PORT, certificates = CERTIFICATES } = {}) {
  const base = `/${await token()}/`;
  const broker = createBroker();
  const server = createServer({
    cert: await readFile(join(certificates, 'server.crt')),
    key: await readFile(join(certificates, 'server.key')),
  });
  const vite = await createVite({
    root: ROOT,
    base,
    configFile: false,
    appType: 'mpa',
    logLevel: 'error',
    cacheDir: join(ROOT, 'node_modules/.vite-real-office'),
    plugins: [react()],
    server: { middlewareMode: true, hmr: false, ws: false, watch: null },
  });
  server.on('request', async (req, res) => {
    // Nothing is served without the random part of the address, or under another name.
    if (req.headers.host !== `localhost:${port}` || !req.url.startsWith(base)) {
      res.writeHead(404).end();
      return;
    }
    const url = new URL(req.url, `https://localhost:${port}`);
    const [, qa] = /^__qa\/(\w+)$/.exec(url.pathname.slice(base.length)) ?? [];
    // As it is, without the part Vite adds for reloading. It starts with the code as it is now.
    if (url.pathname === `${base}${PANE}`) {
      vite.environments.client.moduleGraph.invalidateAll();
      res.writeHead(200, {
        'Content-Type': 'text/html; charset=utf-8',
        'Cache-Control': 'no-store',
      });
      res.end(await readFile(join(ROOT, PANE)));
      return;
    }
    if (!qa) return vite.middlewares(req, res, () => res.writeHead(404).end());
    try {
      const answer = await broker(qa, url.searchParams, req);
      res.writeHead(answer ? 200 : 404, { 'Content-Type': 'application/json' });
      res.end(JSON.stringify(answer ?? {}));
    } catch (error) {
      res.writeHead(500).end(JSON.stringify({ error: String(error.message) }));
    }
  });
  await new Promise((resolve, reject) => {
    server.once('error', reject);
    server.listen(port, 'localhost', resolve);
  });
  return {
    base: `https://localhost:${port}${base}`,
    close: async () => {
      server.closeAllConnections();
      await new Promise((resolve) => server.close(resolve));
      await vite.close();
    },
  };
}

if (import.meta.url === pathToFileURL(process.argv[1]).href) {
  await start();
  console.log(`TrioBridge Test is ready for Office on this Mac (port ${PORT}).`);
}
