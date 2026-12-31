import assert from 'node:assert/strict';
import { test } from 'node:test';
import { PassThrough } from 'node:stream';
import { createInterface } from 'node:readline';
import { readFile } from 'node:fs/promises';
import { servePane } from '../offline/app/pane-session.mjs';

function pane(host, model) {
  const input = new PassThrough();
  const output = new PassThrough();
  const messages = createInterface({ input: output })[Symbol.asyncIterator]();
  const closed = servePane({ host, root: '.', model, input, output });
  return {
    send: (message) => input.write(JSON.stringify(message) + '\n'),
    read: async () => JSON.parse((await messages.next()).value),
    close: () => {
      input.end();
      return closed;
    },
  };
}
test('each task pane owns its Office context and write tokens', async () => {
  const first = pane('word');
  const second = pane('word');
  try {
    first.send({ id: '1', method: 'office', action: 'selection' });
    const { call, op, request } = await first.read();
    assert.equal(op, 'native');
    assert.deepEqual(request, { host: 'word', op: 'selection', kind: 'replace' });
    const guard = { document: 'A', start: 2, end: 5 };
    first.send({ reply: call, ok: true, value: { guard, text: '原文', writable: true } });
    const { token } = (await first.read()).value.value;
    const write = { id: '2', method: 'office', action: 'write', data: { token, value: '## 标题' } };
    second.send(write);
    assert.equal((await second.read()).value.ok, false);
    first.send(write);
    const writing = await first.read();
    assert.deepEqual(writing.request.guard, guard);
    assert.match(await readFile(writing.request.file, 'utf8'), /<h2\b/);
    first.send({ reply: writing.call, ok: false, message: '目标窗口已切换' });
    assert.equal((await first.read()).value.message, '目标窗口已切换');
    await assert.rejects(readFile(writing.request.file), { code: 'ENOENT' });
  } finally {
    await Promise.all([first.close(), second.close()]);
  }
});
test('pane model completion and cancellation use the shared model transport', async () => {
  let started;
  const ready = new Promise((resolve) => {
    started = resolve;
  });
  const rpc = pane('excel', async (action, payload, signal) => {
    if (action === 'state') return { status: 200, body: { profiles: [] } };
    assert.equal(payload, 'model input');
    started();
    return new Promise((_resolve, reject) =>
      signal.addEventListener('abort', () => reject(Error('取消'))),
    );
  });
  try {
    rpc.send({ id: 5, method: 'model', requestId: 'a', action: 'state', payload: '{}' });
    assert.deepEqual(await rpc.read(), {
      id: 5,
      ok: true,
      value: { status: 200, body: { profiles: [] } },
    });
    rpc.send({
      id: 6,
      method: 'model',
      requestId: 'b',
      action: 'complete',
      payload: 'model input',
    });
    await ready;
    rpc.send({ method: 'cancel', requestId: 'b' });
    assert.deepEqual(await rpc.read(), { id: 6, ok: false, message: '取消' });
    rpc.send({ id: 7, method: 'office', action: 'selection' });
    assert.equal((await rpc.read()).op, 'native');
  } finally {
    await rpc.close();
  }
});
test("a window's worker reaches Office by itself, and says how the window should start", async () => {
  const input = new PassThrough();
  const output = new PassThrough();
  const messages = createInterface({ input: output })[Symbol.asyncIterator]();
  const asked = [];
  const closed = servePane({
    host: 'excel',
    root: '/app',
    input,
    output,
    native: async (root, request) => {
      asked.push([root, request]);
      return { text: '[]', guard: { cell: 'B6' }, writable: false };
    },
    start: async () => ({ english: true, stored: { theme: '1' } }),
  });
  const send = (message) => input.write(JSON.stringify(message) + '\n');
  const read = async () => JSON.parse((await messages.next()).value);
  try {
    send({ id: 1, method: 'start' });
    assert.deepEqual(await read(), {
      id: 1,
      ok: true,
      value: { english: true, stored: { theme: '1' } },
    });
    // No call goes out to a host: this one isn't inside Office.
    send({ id: 2, method: 'office', action: 'selection', data: {} });
    assert.equal((await read()).value.value.text, '[]');
    assert.deepEqual(asked, [['/app', { host: 'excel', op: 'selection', kind: 'replace' }]]);
  } finally {
    input.end();
    await closed;
  }
});
test('a pane has no start of its own', async () => {
  const rpc = pane('word');
  try {
    rpc.send({ id: 1, method: 'start' });
    assert.equal((await rpc.read()).ok, false);
  } finally {
    await rpc.close();
  }
});

test('a page keeps conversations, where there is a place for them', async () => {
  const input = new PassThrough();
  const output = new PassThrough();
  const messages = createInterface({ input: output })[Symbol.asyncIterator]();
  const closed = servePane({
    ...{ host: 'word', root: '.', input, output },
    kept: async (action, data) => ({ action, data }),
  });
  const send = (message) => input.write(JSON.stringify(message) + '\n');
  try {
    send({ id: 1, method: 'kept', action: 'read', data: { id: 'one' } });
    assert.deepEqual(JSON.parse((await messages.next()).value), {
      ...{ id: 1, ok: true },
      value: { action: 'read', data: { id: 'one' } },
    });
  } finally {
    input.end();
    await closed;
  }
  const none = pane('word');
  try {
    none.send({ id: 1, method: 'kept', action: 'list' });
    assert.equal((await none.read()).ok, false);
  } finally {
    await none.close();
  }
});

test('a page asks about updates, and the window is asked to start again', async () => {
  const input = new PassThrough();
  const output = new PassThrough();
  const messages = createInterface({ input: output })[Symbol.asyncIterator]();
  const closed = servePane({
    host: 'word',
    root: '.',
    input,
    output,
    updates: (restart) => async (action, data) => {
      if (action === 'install') await restart();
      return { action, data };
    },
  });
  const send = (message) => input.write(JSON.stringify(message) + '\n');
  const read = async () => JSON.parse((await messages.next()).value);
  try {
    send({ id: 1, method: 'app', action: 'daily', data: { daily: false } });
    assert.deepEqual(await read(), {
      id: 1,
      ok: true,
      value: { action: 'daily', data: { daily: false } },
    });
    send({ id: 2, method: 'app', action: 'install' });
    const { call, op } = await read();
    assert.equal(op, 'restart');
    send({ reply: call, ok: true });
    assert.deepEqual(await read(), { id: 2, ok: true, value: { action: 'install' } });
  } finally {
    input.end();
    await closed;
  }
  const none = pane('word');
  try {
    none.send({ id: 1, method: 'app', action: 'state' });
    assert.equal((await none.read()).ok, false);
  } finally {
    await none.close();
  }
});
