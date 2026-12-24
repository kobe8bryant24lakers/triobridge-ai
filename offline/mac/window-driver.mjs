import { spawn } from 'node:child_process';
import { mkdir } from 'node:fs/promises';
import { createInterface } from 'node:readline';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { buildSwift } from './swift.mjs';

const here = dirname(fileURLToPath(import.meta.url));
export const WINDOW_SOURCES = ['Workbench.swift', 'PageWindow.swift', 'Worker.swift'].map((file) =>
  join(here, 'window', file),
);

/** Compiles the program that opens a packaged window and can be told what to do in it. */
export async function buildWindowCheck(folder) {
  const program = join(folder, 'window-check');
  await mkdir(folder, { recursive: true });
  buildSwift([join(here, 'window-check/main.swift'), ...WINDOW_SOURCES], program, process.arch);
  return program;
}

/** Opens `host`'s page from the packaged `app`. */
export async function openWindow(program, app, host, env = process.env) {
  const child = spawn(program, [resolve(app), host], { stdio: ['pipe', 'pipe', 'inherit'], env });
  const waiting = new Map();
  let ended;
  const over = new Promise((done) =>
    child.once('exit', (code) => done((ended = code ?? 'signal'))),
  );
  over.then(() => {
    for (const { reject } of waiting.values()) reject(Error('The window check ended: ' + ended));
  });
  createInterface({ input: child.stdout }).on('line', (line) => {
    const message = JSON.parse(line);
    const call = waiting.get(message.id);
    waiting.delete(message.id);
    if (message.error) call?.reject(Error(message.error));
    else call?.resolve(message);
  });
  const reply = (id) => new Promise((resolve, reject) => waiting.set(id, { resolve, reject }));
  let last = 0;
  const ask = (message) => {
    const id = ++last;
    child.stdin.write(JSON.stringify({ ...message, id }) + '\n');
    return reply(id);
  };
  const timer = setTimeout(() => child.kill(), 180000);
  const { title } = await reply('ready');
  return {
    title,
    evaluate: async (script) => JSON.parse((await ask({ script })).json),
    /** What the next file dialogs answer. */
    choose: (...files) => ask({ files }),
    asked: async () => (await ask({ asked: true })).value,
    type: (text) => ask({ type: text }),
    picture: (path) => ask({ picture: path }),
    close: async () => {
      child.stdin.end();
      clearTimeout(timer);
      return over;
    },
  };
}
