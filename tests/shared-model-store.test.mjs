import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, readdir, rm, stat, symlink, utimes, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import {
  createSharedModelStore,
  sharedCompletionUrl,
  validateSharedMessages,
} from '../scripts/shared-model-store.mjs';

test('multimodal messages only accept bounded inline images and preserve text budgets', () => {
  const image = {
    type: 'image_url',
    image_url: { url: 'data:image/jpeg;base64,eA==', detail: 'low' },
  };
  const messages = [{ role: 'user', content: [{ type: 'text', text: '本地选择的图片' }, image] }];
  assert.deepEqual(validateSharedMessages(messages), messages);
  for (const url of [
    'https://example.test/photo.jpg',
    'file:///tmp/a.png',
    'data:image/svg+xml;base64,eA==',
  ])
    assert.throws(() =>
      validateSharedMessages([
        { role: 'user', content: [{ ...image, image_url: { ...image.image_url, url } }] },
      ]),
    );
  assert.throws(() => validateSharedMessages([{ role: 'system', content: [image] }]));
  assert.throws(() => validateSharedMessages([{ role: 'user', content: Array(5).fill(image) }]));
  assert.throws(() =>
    validateSharedMessages([
      { role: 'user', content: [{ type: 'text', text: 'x'.repeat(150001) }] },
    ]),
  );
  assert.throws(() =>
    validateSharedMessages([
      { role: 'user', content: [{ ...image, image_url: { ...image.image_url, extra: true } }] },
    ]),
  );
});

const profile = (id = 'first', extra = {}) => ({
  id,
  name: `Model ${id}`,
  baseUrl: 'https://example.test/v1',
  model: 'synthetic',
  timeoutSeconds: 5,
  ...extra,
});
const body = (content = '合成结果') => ({
  id: 'completion-1',
  model: 'actual-model',
  choices: [{ message: { content }, finish_reason: 'stop' }],
  usage: { prompt_tokens: 12, completion_tokens: 23, total_tokens: 35 },
});
const replace = (value = 'private-test-secret') => ({ action: 'replace', value });

async function fixture(t, options = {}) {
  const directory = await mkdtemp(join(tmpdir(), 'triobridge-shared-models-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const keys = new Map();
  const operations = [];
  const vault = {
    kind: 'macos-keychain',
    async get(id) {
      operations.push(['get', id]);
      return keys.get(id) ?? null;
    },
    async set(id, value) {
      operations.push(['set', id]);
      keys.set(id, value);
    },
    async delete(id) {
      operations.push(['delete', id]);
      keys.delete(id);
    },
    ...options.vault,
  };
  const calls = [];
  const fetcher =
    options.fetcher ||
    (async (...args) => {
      calls.push(args);
      return new Response(JSON.stringify(body()), { headers: { 'x-request-id': 'request-1' } });
    });
  const { patience } = options;
  const store = createSharedModelStore({ directory, vault, fetcher, patience });
  return { store, directory, keys, vault, calls, operations, fetcher };
}
const add = (store, id = 'first', expectedRevision = 0, credential = replace()) =>
  store.upsert({ expectedRevision, profile: profile(id), credential });

test('the native store binds presentation Pro to the saved official profile and reports Responses usage', async (t) => {
  const calls = [];
  const { store, operations } = await fixture(t, {
    fetcher: async (...args) => {
      calls.push(args);
      return Response.json({
        status: 'completed',
        model: 'gpt-6.2-astra',
        output: [
          {
            type: 'message',
            role: 'assistant',
            content: [{ type: 'output_text', text: 'Revised.' }],
          },
        ],
        usage: {
          input_tokens: 3,
          output_tokens: 5,
          total_tokens: 8,
          output_tokens_details: { reasoning_tokens: 2 },
        },
      });
    },
  });
  await add(store);
  const payload = {
    profileId: 'first',
    profileRevision: 1,
    purpose: 'presentation-pro',
    messages: [{ role: 'user', content: 'Review the deck.' }],
  };
  const previous = operations.length;
  await assert.rejects(store.complete(payload), { code: 'config' });
  assert.equal(operations.length, previous);
  await store.upsert({
    expectedRevision: 1,
    profile: profile('official', { baseUrl: 'https://api.openai.com/v1', model: 'gpt-6.2-astra' }),
    credential: replace(),
  });
  const { body } = await store.complete({ ...payload, profileId: 'official', profileRevision: 2 });
  assert.equal(calls.length, 1);
  assert.equal(calls[0][0], 'https://api.openai.com/v1/responses');
  assert.equal(calls[0][1].headers.Authorization, 'Bearer private-test-secret');
  assert.equal(body.localModel.endpoint, calls[0][0]);
  assert.equal(body.choices[0].message.content, 'Revised.');
  assert.equal(body.usage.completion_tokens_details.reasoning_tokens, 2);
});

test('conversation history accepts assistant text without accepting tools or assistant images', () => {
  const messages = [
    { role: 'system', content: 'Read-only conversation.' },
    { role: 'user', content: 'Help me plan a presentation.' },
    { role: 'assistant', content: 'Who is the audience?' },
    { role: 'user', content: 'New teammates.' },
  ];
  assert.deepEqual(validateSharedMessages(messages), messages);
  for (const message of [
    { role: 'tool', content: 'write_document' },
    { role: 'assistant', content: 'Answer', tool_calls: [] },
    { role: 'assistant', content: [{ type: 'text', text: 'Answer' }] },
  ])
    assert.throws(() => validateSharedMessages([message]), { code: 'request' });
  assert.throws(() => validateSharedMessages(Array(17).fill(messages[1])), { code: 'request' });
  assert.throws(
    () => validateSharedMessages([{ role: 'assistant', content: 'x'.repeat(150001) }]),
    { code: 'request' },
  );
});

test('installed shared completions preserve multi-turn conversation for both model protocols', async (t) => {
  for (const apiFormat of ['openai', 'anthropic']) {
    let payload;
    const { store } = await fixture(t, {
      fetcher: async (_url, options) => {
        payload = JSON.parse(options.body);
        return Response.json(
          apiFormat === 'anthropic'
            ? { stop_reason: 'end_turn', content: [{ type: 'text', text: 'Here is an outline.' }] }
            : body('Here is an outline.'),
        );
      },
    });
    await store.upsert({
      expectedRevision: 0,
      profile: profile('chat', { apiFormat }),
      credential: replace(),
    });
    const messages = [
      { role: 'system', content: 'Read-only conversation.' },
      { role: 'user', content: 'Help me plan a presentation.' },
      { role: 'assistant', content: 'Who is the audience?' },
      { role: 'user', content: 'New teammates.' },
    ];
    const result = await store.complete({ profileId: 'chat', profileRevision: 1, messages });
    assert.equal(result.body.choices[0].message.content, 'Here is an outline.');
    assert.deepEqual(payload.messages, apiFormat === 'anthropic' ? messages.slice(1) : messages);
    if (apiFormat === 'anthropic') assert.equal(payload.system, messages[0].content);
  }
});

test('shared metadata persists without credentials and is readable by another store instance', async (t) => {
  const { store, directory, keys, vault, fetcher } = await fixture(t);
  assert.equal((await store.state()).revision, 0);
  const saved = await add(store);
  assert.equal(saved.profiles[0].hasKey, true);
  assert.equal(saved.profiles[0].revision, 1);
  assert.equal(saved.activeId, 'first');
  assert.equal(JSON.stringify(saved).includes('private-test-secret'), false);
  assert.equal(JSON.stringify(saved).includes('credentialRef'), false);
  const disk = await readFile(join(directory, 'profiles.json'), 'utf8');
  assert.equal(disk.includes('private-test-secret'), false);
  assert.equal(disk.includes('apiKey'), false);
  assert.equal(keys.size, 1);
  assert.equal((await stat(directory)).mode & 0o777, 0o700);
  assert.equal((await stat(join(directory, 'profiles.json'))).mode & 0o777, 0o600);
  const reopened = createSharedModelStore({ directory, vault, fetcher });
  assert.deepEqual(await reopened.state(), saved);
});

test('stale catalog writes fail with latest public state and cannot overwrite another Office', async (t) => {
  const { store, directory, vault, fetcher } = await fixture(t);
  await add(store);
  const second = createSharedModelStore({ directory, vault, fetcher });
  await second.upsert({
    expectedRevision: 1,
    profile: profile('first', { name: 'Changed elsewhere' }),
    credential: { action: 'keep' },
  });
  await assert.rejects(
    store.upsert({
      expectedRevision: 1,
      profile: profile('first', { name: 'stale' }),
      credential: replace('wrong-overwrite'),
    }),
    (error) => {
      assert.equal(error.code, 'conflict');
      assert.equal(error.status, 409);
      assert.equal(error.state.profiles[0].name, 'Changed elsewhere');
      assert.equal(JSON.stringify(error.state).includes('private-test-secret'), false);
      return true;
    },
  );
  assert.equal((await store.state()).profiles[0].name, 'Changed elsewhere');
});

test('catalogs without a format retain their bound OpenAI endpoint and require explicit credentials when switching', async (t) => {
  const { store, directory, vault, fetcher, calls } = await fixture(t);
  await add(store);
  const file = join(directory, 'profiles.json');
  const old = JSON.parse(await readFile(file, 'utf8'));
  delete old.profiles[0].apiFormat;
  const original = JSON.stringify(old);
  await writeFile(file, original);
  const reopened = createSharedModelStore({ directory, vault, fetcher });
  assert.equal((await reopened.state()).profiles[0].apiFormat, 'openai');
  await reopened.complete({
    profileId: 'first',
    profileRevision: 1,
    messages: [{ role: 'user', content: 'existing profile' }],
  });
  assert.equal(calls[0][0], 'https://example.test/v1/chat/completions');
  const update = {
    expectedRevision: 1,
    profile: profile('first', { apiFormat: 'anthropic' }),
    credential: { action: 'keep' },
    testConnection: true,
  };
  await assert.rejects(reopened.upsert(update), { code: 'credential' });
  assert.equal(calls.length, 1);
  await assert.rejects(reopened.upsert({ ...update, credential: { action: 'remove' } }), {
    code: 'response',
  });
  assert.equal(calls[1][0], 'https://example.test/v1/messages');
  assert.equal(calls[1][1].headers['x-api-key'], undefined);
  assert.equal(await readFile(file, 'utf8'), original);
  await assert.rejects(
    reopened.upsert({ ...update, profile: profile('first', { apiFormat: 'invalid' }) }),
    { code: 'config' },
  );
  assert.equal(calls.length, 2);
});

test('Claude bases, complete routes and fixed proxies resolve once, including prefixed gateways', () => {
  for (const [base, expected] of [
    ['http://127.0.0.1:8001', 'http://127.0.0.1:8001/v1/messages'],
    ['http://[::1]:8001/v1/', 'http://[::1]:8001/v1/messages'],
    ['https://example.test/gateway', 'https://example.test/gateway/v1/messages'],
    ['https://example.test/gateway/v1/messages/', 'https://example.test/gateway/v1/messages'],
    ['/model-proxy/v1', 'https://example.test/v1/messages'],
  ])
    assert.equal(sharedCompletionUrl(base, 'https://example.test', 'anthropic'), expected);
  assert.throws(
    () => sharedCompletionUrl('https://example.test/v1/chat/completions', undefined, 'anthropic'),
    /OpenAI/,
  );
  assert.throws(
    () => sharedCompletionUrl('http://remote.example/v1', undefined, 'anthropic'),
    /HTTPS/,
  );
});

test('switching the global default preserves each profile revision and deleting removes credentials', async (t) => {
  const { store, keys } = await fixture(t);
  await add(store);
  await add(store, 'second', 1, replace('second-secret'));
  const switched = await store.activate({ expectedRevision: 2, id: 'second' });
  assert.equal(switched.revision, 3);
  assert.equal(switched.activeId, 'second');
  assert.deepEqual(
    switched.profiles.map((p) => p.revision),
    [1, 2],
  );
  const removed = await store.delete({ expectedRevision: 3, id: 'second' });
  assert.equal(removed.activeId, 'first');
  assert.equal(removed.profiles.length, 1);
  assert.equal(keys.size, 1);
  await assert.rejects(
    store.complete({
      profileId: 'second',
      profileRevision: 2,
      messages: [{ role: 'user', content: 'hi' }],
    }),
    { code: 'missing' },
  );
});

test('changing a service cannot carry an existing key to the new endpoint', async (t) => {
  const { store, keys } = await fixture(t);
  await add(store);
  await assert.rejects(
    store.upsert({
      expectedRevision: 1,
      profile: profile('first', { baseUrl: 'https://different.test/v1' }),
      credential: { action: 'keep' },
    }),
    { code: 'credential' },
  );
  assert.equal((await store.state()).revision, 1);
  const saved = await store.upsert({
    expectedRevision: 1,
    profile: profile('first', { baseUrl: 'https://different.test/v1' }),
    credential: { action: 'remove' },
  });
  assert.equal(saved.profiles[0].hasKey, false);
  assert.equal(keys.size, 0);
});

test('completion uses only saved endpoint/model/key and filters provider evidence without secret echoes', async (t) => {
  let recorded;
  const { store } = await fixture(t, {
    fetcher: async (...args) => {
      recorded = args;
      return new Response(
        JSON.stringify({
          ...body('private-test-secret must be redacted'),
          Authorization: 'private-test-secret',
          usage: {
            total_tokens: 35,
            apiKey: 'private-test-secret',
            completion_tokens_details: { reasoning_tokens: 4, secret: 'private-test-secret' },
          },
        }),
        { headers: { 'x-request-id': 'request-id', 'x-secret': 'private-test-secret' } },
      );
    },
  });
  await add(store);
  const result = await store.complete({
    profileId: 'first',
    profileRevision: 1,
    messages: [{ role: 'user', content: 'synthetic input' }],
  });
  assert.equal(recorded[0], 'https://example.test/v1/chat/completions');
  assert.equal(recorded[1].headers.Authorization, 'Bearer private-test-secret');
  assert.equal(recorded[1].redirect, 'error');
  assert.deepEqual(JSON.parse(recorded[1].body), {
    model: 'synthetic',
    messages: [{ role: 'user', content: 'synthetic input' }],
    stream: false,
  });
  assert.equal(result.requestId, 'request-id');
  assert.equal(result.body.model, 'actual-model');
  assert.equal(result.body.choices[0].message.content, '[REDACTED] must be redacted');
  assert.deepEqual(result.body.usage, {
    total_tokens: 35,
    completion_tokens_details: { reasoning_tokens: 4 },
  });
  assert.equal(JSON.stringify(result).includes('private-test-secret'), false);
  assert.equal(JSON.stringify(result).includes('Authorization'), false);
  await assert.rejects(
    store.complete({
      profileId: 'first',
      profileRevision: 0,
      messages: [{ role: 'user', content: 'stale' }],
    }),
    { code: 'conflict', status: 409 },
  );
});

test('atomic batch import rolls back vault entries on partial vault failure', async (t) => {
  const { store, keys, vault, directory } = await fixture(t);
  let writes = 0;
  vault.set = async (id, value) => {
    if (++writes === 2) throw new Error('locked');
    keys.set(id, value);
  };
  await assert.rejects(
    store.import({
      expectedRevision: 0,
      profiles: [
        { profile: profile('first'), credential: replace('first-private') },
        { profile: profile('second'), credential: replace('second-private') },
      ],
    }),
    { code: 'credential' },
  );
  assert.equal((await store.state()).revision, 0);
  assert.deepEqual((await store.state()).profiles, []);
  assert.equal(keys.size, 0);
  const disk = await readFile(join(directory, 'profiles.json'), 'utf8');
  assert.equal(disk.includes('first-private'), false);
  assert.equal(disk.includes('second-private'), false);
});

test('atomic batch import validates all records, preserves existing models and activates the requested default', async (t) => {
  const { store, keys } = await fixture(t);
  await add(store);
  await assert.rejects(
    store.import({
      expectedRevision: 1,
      profiles: [
        { profile: profile('valid'), credential: replace('new-secret') },
        { profile: profile('invalid', { baseUrl: 'http://remote.test' }), credential: replace() },
      ],
    }),
    { code: 'config' },
  );
  assert.equal((await store.state()).profiles.length, 1);
  assert.equal(keys.size, 1);
  const result = await store.import({
    expectedRevision: 1,
    activeId: 'second',
    profiles: [
      { profile: profile('second'), credential: replace('new-secret') },
      { profile: profile('third'), credential: { action: 'remove' } },
    ],
  });
  assert.equal(result.revision, 2);
  assert.equal(result.activeId, 'second');
  assert.deepEqual(
    result.profiles.map((p) => p.hasKey),
    [true, true, false],
  );
  await assert.rejects(
    store.import({
      expectedRevision: 2,
      profiles: [{ profile: profile('first'), credential: replace('overwrite') }],
    }),
    { code: 'conflict' },
  );
});

test('connection test failure and cancellation do not commit configuration or credentials', async (t) => {
  const { store, keys } = await fixture(t, {
    fetcher: async () => new Response('provider might echo private-test-secret', { status: 401 }),
  });
  await assert.rejects(
    store.upsert({
      expectedRevision: 0,
      profile: profile(),
      credential: replace(),
      testConnection: true,
    }),
    { code: 'upstream', status: 401 },
  );
  assert.equal((await store.state()).revision, 0);
  assert.equal(keys.size, 0);
  const cancelled = new AbortController();
  cancelled.abort();
  await assert.rejects(
    store.upsert(
      { expectedRevision: 0, profile: profile(), credential: replace() },
      cancelled.signal,
    ),
    { code: 'cancelled' },
  );
  assert.equal(keys.size, 0);
});

test('length-limited connection probes save native/shared models with a transient warning', async (t) => {
  for (const [apiFormat, response] of [
    ['openai', { choices: [{ finish_reason: 'length', message: { content: 'O' } }] }],
    [
      'openai',
      {
        choices: [
          { finish_reason: 'length', message: { content: null, reasoning: 'private reasoning' } },
        ],
      },
    ],
    ['anthropic', { stop_reason: 'max_tokens', content: [{ type: 'thinking', thinking: 'wait' }] }],
  ]) {
    const { store, directory, keys } = await fixture(t, {
      fetcher: async () => Response.json(response),
    });
    const result = await store.upsert({
      expectedRevision: 0,
      profile: profile('first', { apiFormat }),
      credential: replace(),
      testConnection: true,
    });
    assert.equal(result.revision, 1);
    assert.equal(result.activeId, 'first');
    assert.match(result.warning, /服务端输出长度上限/);
    assert.equal(keys.size, 1);
    assert.equal(result.connectionTest.choices[0].finish_reason, 'length');
    assert.doesNotMatch(JSON.stringify(result), /private reasoning/);
    assert.equal((await store.state()).warning, undefined);
    assert.doesNotMatch(
      await readFile(join(directory, 'profiles.json'), 'utf8'),
      /warning|thinking/,
    );
  }
});

test('context-limited Claude probes save with a distinct transient context warning', async (t) => {
  const { store, directory } = await fixture(t, {
    fetcher: async () =>
      Response.json({
        stop_reason: 'model_context_window_exceeded',
        content: [{ type: 'thinking', thinking: 'private thinking' }],
      }),
  });
  const result = await store.upsert({
    expectedRevision: 0,
    profile: profile('first', { apiFormat: 'anthropic' }),
    credential: replace(),
    testConnection: true,
  });
  assert.equal(result.revision, 1);
  assert.match(result.warning, /上下文空间用尽/);
  assert.doesNotMatch(result.warning, /输出长度上限/);
  assert.equal(result.connectionTest.choices[0].finish_reason, 'context_length');
  assert.doesNotMatch(JSON.stringify(result), /private thinking/);
  assert.doesNotMatch(await readFile(join(directory, 'profiles.json'), 'utf8'), /warning|thinking/);
});

test('shared completions preserve stop diagnostics with null content instead of reporting a schema error', async (t) => {
  for (const reason of ['length', 'context_length', 'content_filter']) {
    const { store } = await fixture(t, {
      fetcher: async () =>
        Response.json({
          choices: [
            {
              finish_reason: reason,
              message: { content: null, reasoning_content: 'private thinking' },
            },
          ],
        }),
    });
    await add(store);
    const result = await store.complete({
      profileId: 'first',
      profileRevision: 1,
      messages: [{ role: 'user', content: 'synthetic input' }],
    });
    assert.equal(result.body.choices[0].finish_reason, reason);
    assert.equal(result.body.choices[0].message.content, null);
    assert.doesNotMatch(JSON.stringify(result), /private thinking/);
  }
});

test('shared completions still reject null content without a diagnostic stop reason', async (t) => {
  const { store } = await fixture(t, {
    fetcher: async () =>
      Response.json({ choices: [{ finish_reason: 'stop', message: { content: null } }] }),
  });
  await add(store);
  await assert.rejects(
    store.complete({
      profileId: 'first',
      profileRevision: 1,
      messages: [{ role: 'user', content: 'synthetic input' }],
    }),
    { code: 'response' },
  );
});

test('invalid and refused probe responses never save a native/shared model', async (t) => {
  for (const response of [
    { choices: [{ finish_reason: 'length', message: {} }] },
    { choices: [{ finish_reason: 'length', message: { content: [] } }] },
    { choices: [{ finish_reason: 'stop', message: { content: null } }] },
    { choices: [{ finish_reason: 'content_filter', message: { content: 'blocked' } }] },
    { choices: [{ finish_reason: 'length', message: { content: '', refusal: 'denied' } }] },
  ]) {
    const { store, keys } = await fixture(t, { fetcher: async () => Response.json(response) });
    await assert.rejects(
      store.upsert({
        expectedRevision: 0,
        profile: profile(),
        credential: replace(),
        testConnection: true,
      }),
      { code: 'response' },
    );
    assert.equal((await store.state()).revision, 0);
    assert.equal(keys.size, 0);
  }
});

test('connection test rechecks the revision after another Office changes the catalog', async (t) => {
  let finish;
  let started;
  const waiting = new Promise((resolve) => {
    started = resolve;
  });
  const { store, keys } = await fixture(t, {
    fetcher: async () => {
      started();
      return new Promise((resolve) => {
        finish = resolve;
      });
    },
  });
  const pending = store.upsert({
    expectedRevision: 0,
    profile: profile('tested'),
    credential: replace('tested-secret'),
    testConnection: true,
  });
  await waiting;
  await add(store, 'other', 0, replace('other-secret'));
  finish(new Response(JSON.stringify(body('OK'))));
  await assert.rejects(pending, { code: 'conflict' });
  assert.deepEqual(
    (await store.state()).profiles.map((p) => p.id),
    ['other'],
  );
  assert.equal(keys.size, 1);
});

const routerUrl = 'https://openrouter.ai/api/v1';
const connectTo = (store, signal, baseUrl = routerUrl) =>
  store.upsert(
    {
      expectedRevision: 0,
      profile: profile('router', { baseUrl }),
      credential: replace(),
      testConnection: true,
    },
    signal,
  );
const socketError = (bytesWritten) =>
  new TypeError('fetch failed', { cause: { code: 'UND_ERR_SOCKET', socket: { bytesWritten } } });

test('OpenRouter uses fresh connections and retries one unsent POST with the original deadline', async (t) => {
  const calls = [];
  const { store } = await fixture(t, {
    fetcher: async (_url, init) => {
      calls.push(init);
      if (calls.length === 1) throw socketError(0);
      return Response.json(body('OK'));
    },
  });
  await connectTo(store);
  assert.equal(calls.length, 2);
  assert.equal(calls[0].headers.connection, 'close');
  assert.equal(calls[1].signal, calls[0].signal);
  assert.equal(calls[1].body, calls[0].body);
  assert.equal((await store.state()).revision, 1);
});

test('an account out of credit is told to top up, and nothing is saved', async (t) => {
  const { store, keys } = await fixture(t, {
    fetcher: async () => new Response('Insufficient Balance private-test-secret', { status: 402 }),
  });
  await assert.rejects(connectTo(store), {
    code: 'upstream',
    status: 402,
    message: '模型服务的余额不足，请充值后重试。',
  });
  assert.equal(keys.size, 0);
});

test('OpenRouter never replays ambiguous writes, HTTP errors or partial responses', async (t) => {
  for (const [failure, expected, attempts] of [
    [socketError(0), 'network', 2],
    [socketError(100), 'network', 1],
    [socketError(undefined), 'network', 1],
    [new TypeError('fetch failed', { cause: { code: 'ECONNRESET' } }), 'network', 1],
    [new Response(null, { status: 429 }), 'upstream', 1],
    [new Response(null, { status: 503 }), 'upstream', 1],
    [new Response('{"choices":['), 'response', 1],
  ]) {
    let calls = 0;
    const { store, keys } = await fixture(t, {
      fetcher: async () => {
        calls++;
        if (failure instanceof Error) throw failure;
        return failure;
      },
    });
    await assert.rejects(connectTo(store), { code: expected });
    assert.equal(calls, attempts);
    assert.equal(keys.size, 0);
  }
});

test('OpenRouter retry respects cancellation and does not apply to other hosts', async (t) => {
  const controller = new AbortController();
  let calls = 0;
  const { store } = await fixture(t, {
    fetcher: async (url, init) => {
      calls++;
      if (url.startsWith(routerUrl)) setImmediate(() => controller.abort());
      else assert.equal(init.headers.connection, undefined);
      throw socketError(0);
    },
  });
  await assert.rejects(connectTo(store, controller.signal), { code: 'cancelled' });
  await assert.rejects(connectTo(store, undefined, 'https://openrouter.ai.example.test/v1'), {
    code: 'network',
  });
  assert.equal(calls, 2);
});

test('disconnect aborts an upstream request and does not persist document contents', async (t) => {
  let started;
  const waiting = new Promise((resolve) => {
    started = resolve;
  });
  const { store, directory } = await fixture(t, {
    fetcher: async (_url, init) => {
      started();
      return new Promise((_resolve, reject) =>
        init.signal.addEventListener('abort', () => reject(new Error('aborted'))),
      );
    },
  });
  await add(store);
  const controller = new AbortController();
  const pending = store.complete(
    {
      profileId: 'first',
      profileRevision: 1,
      messages: [{ role: 'user', content: 'synthetic-private-document' }],
    },
    controller.signal,
  );
  await waiting;
  controller.abort();
  await assert.rejects(pending, { code: 'cancelled' });
  assert.equal(
    (await readFile(join(directory, 'profiles.json'), 'utf8')).includes(
      'synthetic-private-document',
    ),
    false,
  );
});

test('deleted keys awaiting vault recovery are reported and cleanup retries without restoring profiles', async (t) => {
  const { store, vault, keys } = await fixture(t);
  await add(store);
  vault.delete = async () => {
    throw new Error('vault locked');
  };
  const deleted = await store.delete({ expectedRevision: 1, id: 'first' });
  assert.deepEqual(deleted.profiles, []);
  assert.match(deleted.warning, /旧密钥/);
  assert.equal(keys.size, 1);
  vault.delete = async (id) => keys.delete(id);
  const cleaned = await store.cleanup();
  assert.equal(cleaned.warning, undefined);
  assert.equal(keys.size, 0);
  assert.equal(cleaned.revision, 2);
});

test('corrupt and linked metadata are not overwritten, and an abandoned lock can recover', async (t) => {
  const { store, directory } = await fixture(t);
  const file = join(directory, 'profiles.json');
  await writeFile(file, '{corrupt');
  await assert.rejects(add(store), { code: 'storage' });
  assert.equal(await readFile(file, 'utf8'), '{corrupt');
  await rm(file);
  const target = join(directory, 'outside.json');
  await writeFile(target, 'do not touch');
  await symlink(target, file);
  await assert.rejects(store.state(), { code: 'storage' });
  assert.equal(await readFile(target, 'utf8'), 'do not touch');
  await rm(file);
  const lock = join(directory, 'profiles.lock');
  await writeFile(lock, 'incomplete old lock');
  await utimes(lock, new Date(0), new Date(0));
  await add(store);
  assert.equal((await store.state()).revision, 1);
  assert.equal(
    (await readdir(directory)).some((name) => name.endsWith('.tmp') || name.endsWith('.lock')),
    false,
  );
});

test('a save waits its turn while another one finishes', async (t) => {
  const { store, directory } = await fixture(t);
  // From this window itself: its language, and at once a model.
  const [, added] = await Promise.all([store.language({ uiLanguage: 'en' }), add(store)]);
  assert.equal(added.revision, 1);
  assert.deepEqual([(await store.state()).uiLanguage, (await store.state()).revision], ['en', 1]);
  // From another one, which is still running.
  const lock = join(directory, 'profiles.lock');
  await writeFile(lock, JSON.stringify({ pid: process.pid }));
  setTimeout(() => rm(lock), 300);
  assert.equal((await add(store, 'second', 1)).revision, 2);
});

test('a save gives up on a lock that stays, and leaves it alone', async (t) => {
  const { store, directory } = await fixture(t, { patience: 200 });
  const lock = join(directory, 'profiles.lock');
  await writeFile(lock, JSON.stringify({ pid: process.pid }));
  await assert.rejects(add(store), { code: 'busy', status: 409 });
  assert.deepEqual(JSON.parse(await readFile(lock, 'utf8')), { pid: process.pid });
  assert.equal((await store.state()).revision, 0);
});

test('catalog reads preserve BOM-encoded data and report JSON and schema failures separately', async (t) => {
  const { store, directory } = await fixture(t);
  const path = join(directory, 'profiles.json');
  await add(store);
  const original = await readFile(path, 'utf8');
  await writeFile(path, '\uFEFF' + original);
  assert.equal((await store.state()).profiles.length, 1);
  assert.equal(await readFile(path, 'utf8'), '\uFEFF' + original);
  for (const [input, detail] of [
    ['invalid private data', 'CATALOG_JSON'],
    ['{}', 'CATALOG_SCHEMA'],
  ]) {
    await writeFile(path, input);
    await assert.rejects(store.state(), { code: 'storage', storageDetail: detail });
    assert.equal(await readFile(path, 'utf8'), input);
  }
});

test('shared endpoints accept only loopback plaintext and a locally fixed proxy target', () => {
  for (const url of [
    'http://example.test',
    'https://user:secret@example.test',
    'https://example.test?key=x',
    'https://example.test#key',
    'file:///tmp/key',
  ])
    assert.throws(() => sharedCompletionUrl(url));
  assert.equal(
    sharedCompletionUrl('https://example.test/v1/chat/completions/'),
    'https://example.test/v1/chat/completions',
  );
  assert.equal(
    sharedCompletionUrl('http://localhost:11434/v1'),
    'http://localhost:11434/v1/chat/completions',
  );
  assert.equal(
    sharedCompletionUrl('http://127.0.0.1:11434/v1'),
    'http://127.0.0.1:11434/v1/chat/completions',
  );
  assert.equal(
    sharedCompletionUrl('http://[::1]:11434/v1'),
    'http://[::1]:11434/v1/chat/completions',
  );
  assert.equal(
    sharedCompletionUrl('/model-proxy/v1', 'https://provider.test'),
    'https://provider.test/v1/chat/completions',
  );
  assert.equal(
    sharedCompletionUrl('/model-proxy/v1', 'http://127.0.0.1:11434'),
    'http://127.0.0.1:11434/v1/chat/completions',
  );
  for (const target of [
    undefined,
    'http://remote.test',
    'https://provider.test/path',
    'https://user:key@provider.test',
  ])
    assert.throws(() => sharedCompletionUrl('/model-proxy/v1', target));
});

test('saved proxy destinations remain bound when the server target changes and credentials cannot silently follow', async (t) => {
  const { directory, vault, keys } = await fixture(t);
  const calls = [];
  const fetcher = async (url) => {
    calls.push(url);
    return new Response(JSON.stringify(body()));
  };
  const original = createSharedModelStore({
    directory,
    vault,
    fetcher,
    proxyTarget: 'https://first.test',
  });
  await original.upsert({
    expectedRevision: 0,
    profile: profile('proxy', { baseUrl: '/model-proxy/v1' }),
    credential: replace(),
  });
  const restarted = createSharedModelStore({
    directory,
    vault,
    fetcher,
    proxyTarget: 'https://different.test',
  });
  await restarted.complete({
    profileId: 'proxy',
    profileRevision: 1,
    messages: [{ role: 'user', content: 'synthetic' }],
  });
  assert.deepEqual(calls, ['https://first.test/v1/chat/completions']);
  await assert.rejects(
    restarted.upsert({
      expectedRevision: 1,
      profile: profile('proxy', { baseUrl: '/model-proxy/v1' }),
      credential: { action: 'keep' },
    }),
    { code: 'credential' },
  );
  assert.equal(keys.size, 1);
});

test('concurrent Office mutations cannot both commit the same starting revision', async (t) => {
  const { store, directory, vault, keys, fetcher } = await fixture(t);
  const second = createSharedModelStore({ directory, vault, fetcher });
  const results = await Promise.allSettled([add(store, 'one'), add(second, 'two')]);
  assert.equal(results.filter((result) => result.status === 'fulfilled').length, 1);
  const rejected = results.find((result) => result.status === 'rejected');
  assert.equal(rejected.reason.status, 409);
  assert.equal((await store.state()).revision, 1);
  assert.equal((await store.state()).profiles.length, 1);
  assert.equal(keys.size, 1);
});

test('cancellation after vault staging removes the staged credential and preserves the old catalog', async (t) => {
  const { store, vault, keys } = await fixture(t);
  const controller = new AbortController();
  vault.set = async (id, value) => {
    keys.set(id, value);
    controller.abort();
  };
  await assert.rejects(
    store.upsert(
      { expectedRevision: 0, profile: profile(), credential: replace() },
      controller.signal,
    ),
    { code: 'cancelled' },
  );
  assert.equal((await store.state()).revision, 0);
  assert.deepEqual((await store.state()).profiles, []);
  assert.equal(keys.size, 0);
});

test('upstream timeout aborts the request and distinguishes cancellation from timeout', async (t) => {
  let wasAborted = false;
  const { store } = await fixture(t, {
    fetcher: async (_url, init) =>
      new Promise((_resolve, reject) => {
        init.signal.addEventListener('abort', () => {
          wasAborted = true;
          reject(new Error('aborted'));
        });
      }),
  });
  await add(store, 'timeout', 0, { action: 'remove' });
  await assert.rejects(
    store.complete({
      profileId: 'timeout',
      profileRevision: 1,
      messages: [{ role: 'user', content: 'timeout fixture' }],
    }),
    { code: 'timeout', status: 504 },
  );
  assert.equal(wasAborted, true);
});

test('only a full presentation skips the configured deadline; the purpose stays local', async (t) => {
  let calls = 0;
  const { store } = await fixture(t, {
    async fetcher(_url, { body: payload, signal }) {
      calls++;
      assert.equal(Object.hasOwn(JSON.parse(payload), 'purpose'), false);
      t.mock.timers.tick(61_000);
      signal.throwIfAborted();
      return new Response(JSON.stringify(body()));
    },
  });
  const settings = {
    expectedRevision: 0,
    profile: profile('slow', { timeoutSeconds: 60 }),
    credential: { action: 'remove' },
  };
  await store.upsert(settings);
  const input = {
    profileId: 'slow',
    profileRevision: 1,
    messages: [{ role: 'user', content: 'Synthetic slide source' }],
  };
  t.mock.timers.enable({ apis: ['setTimeout'] });
  const completion = await store.complete({ ...input, purpose: 'presentation-deck' });
  assert.equal(completion.body.choices[0].message.content, '合成结果');
  await assert.rejects(store.complete(input), { code: 'timeout', status: 504 });
  await assert.rejects(store.upsert({ ...settings, expectedRevision: 1, testConnection: true }), {
    code: 'timeout',
    status: 504,
  });
  await assert.rejects(store.complete({ ...input, purpose: 'connection-test' }), {
    code: 'request',
    status: 400,
  });
  assert.equal(calls, 3);
});

test('Office hosts share language without changing model revisions or credentials', async (t) => {
  const { store, directory, vault, fetcher, operations } = await fixture(t);
  const original = await add(store);
  const reopened = createSharedModelStore({ directory, vault, fetcher });
  const before = operations.length;
  assert.equal(original.uiLanguage, undefined);
  const english = await store.language({ uiLanguage: 'en' });
  assert.deepEqual(english, { ...original, uiLanguage: 'en', languageRevision: 1 });
  assert.deepEqual(await reopened.state(), english);
  assert.deepEqual(await reopened.language({ uiLanguage: 'en' }), english);
  await assert.rejects(() => store.language({ uiLanguage: 'unsupported' }), { code: 'request' });
  await store.language({ uiLanguage: 'zh-CN' });
  await reopened.activate({ expectedRevision: original.revision, id: 'first' });
  const current = await reopened.state();
  assert.equal(current.uiLanguage, 'zh-CN');
  assert.equal(current.languageRevision, 2);
  assert.deepEqual(current.profiles, original.profiles);
  assert.equal(operations.length, before);
});
