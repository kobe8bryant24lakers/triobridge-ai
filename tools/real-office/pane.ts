import { isScratch } from './scratch';

// Runs inside Word, Excel or PowerPoint: fetches jobs from this computer's test server, calls the
// function each one names, and sends back what it returned.
interface Job {
  id?: string;
  reload?: boolean;
  module?: string;
  name?: string;
  args?: unknown[];
}
const base = new URL(import.meta.env.BASE_URL, location.href).href;
const state = document.getElementById('state')!;
const log = (line: string) => {
  const item = document.createElement('li');
  item.textContent = line;
  document.getElementById('log')!.prepend(item);
};
const post = (path: string, value: unknown) =>
  fetch(`${base}__qa/${path}`, { method: 'POST', body: JSON.stringify(value) });

function describe(error: unknown) {
  const { name, message, code, debugInfo, stack } = error as Error & {
    code?: string;
    debugInfo?: { errorLocation?: string; statement?: string };
  };
  return {
    name,
    message,
    code,
    at: debugInfo?.errorLocation,
    statement: debugInfo?.statement,
    stack,
  };
}

async function work(app: string, { id, module, name, args = [] }: Job) {
  const from = Date.now();
  let result: object;
  try {
    if (!(await isScratch(app))) throw new Error('This is not a scratch file. Nothing was run.');
    // A new address each time, so that a changed module is the one that runs.
    const loaded = await import(/* @vite-ignore */ `${base}${module}?t=${from}`);
    result = { value: await loaded[name!](...args) };
  } catch (error) {
    result = { error: describe(error) };
  }
  log(`${name} · ${Date.now() - from} ms${'error' in result ? ' · failed' : ''}`);
  await post('done', { id, milliseconds: Date.now() - from, ...result });
}

void Office.onReady(async ({ host, platform }) => {
  if (!host) {
    state.textContent = 'Open this from Word, Excel or PowerPoint.';
    return;
  }
  const app = host.toString().toLowerCase();
  const about = `${platform} ${Office.context.diagnostics?.version ?? ''}`.trim();
  for (;;) {
    try {
      state.textContent = `Ready in ${host}.`;
      const query = new URLSearchParams({ host: app, about });
      const answer = await fetch(`${base}__qa/next?${query}`);
      const job = (await answer.json()) as Job;
      if (job.reload) {
        await post('done', { id: job.id, value: 'reloading' });
        location.reload();
        return;
      }
      if (job.id) {
        state.textContent = `Running ${job.name}…`;
        await work(app, job);
      }
    } catch {
      state.textContent = 'Waiting for the test server…';
      await new Promise((resolve) => setTimeout(resolve, 2000));
    }
  }
});
