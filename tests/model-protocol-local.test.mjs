import assert from 'node:assert/strict';
import test from 'node:test';
import {
  normalizeModelResponse,
  sendModelRequest,
  supportsPresentationPro,
} from '../scripts/model-protocol.mjs';

const endpoint = 'http://127.0.0.1:11439/v1/messages';
const messages = [{ role: 'user', content: 'Summarize the synthetic sample.' }];
const required = { error: { message: 'max_tokens is required and must be positive' } };

test('presentation Pro accepts only an official GPT-6 connection and never retries a rejected request', async () => {
  const model = 'gpt-6.2-astra',
    purpose = 'presentation-pro';
  const chat = 'https://api.openai.com/v1/chat/completions';
  const history = [
    { role: 'system', content: 'Read the draft.' },
    { role: 'assistant', content: 'First draft.' },
    {
      role: 'user',
      content: [
        { type: 'text', text: 'Revise.' },
        { type: 'image_url', image_url: { url: 'data:image/png;base64,AAAA', detail: 'low' } },
      ],
    },
  ];
  const calls = [];
  const fetcher = async (...args) => {
    calls.push(args);
    return new Response(null, { status: 400 });
  };
  const signal = new AbortController().signal;
  for (const [url, format, id] of [
    ['https://api.openai.com.example.test/v1', 'openai', model],
    [chat, 'anthropic', model],
    [chat, 'openai', 'gpt-4.1-mini'],
    ['/model-proxy/local', 'openai', model],
  ]) {
    assert.equal(supportsPresentationPro(url, format, id), false);
    await assert.rejects(
      sendModelRequest(fetcher, url, format, id, history, 'test', signal, purpose),
      /GPT-6/,
    );
  }
  const response = await sendModelRequest(
    fetcher,
    chat,
    'openai',
    model,
    history,
    'test',
    signal,
    purpose,
  );
  assert.equal(response.status, 400);
  assert.equal(calls.length, 1);
  const [[url, init]] = calls;
  assert.equal(url, 'https://api.openai.com/v1/responses');
  assert.equal(init.signal, signal);
  assert.equal(init.redirect, 'error');
  assert.deepEqual(JSON.parse(init.body), {
    model,
    input: [
      history[0],
      { ...history[1], phase: 'final_answer' },
      {
        role: 'user',
        content: [
          { type: 'input_text', text: 'Revise.' },
          { type: 'input_image', image_url: 'data:image/png;base64,AAAA', detail: 'low' },
        ],
      },
    ],
    reasoning: { mode: 'pro' },
    store: false,
    stream: false,
  });
});

test('Responses extracts final assistant output and rejects unfinished or refused presentation text', () => {
  const parse = (status, content, reason) =>
    normalizeModelResponse(
      'openai',
      {
        status,
        incomplete_details: { reason },
        output: [
          { type: 'reasoning', content: [{ type: 'output_text', text: 'private reasoning' }] },
          {
            type: 'message',
            role: 'assistant',
            phase: 'commentary',
            content: [{ type: 'output_text', text: 'Progress only.' }],
          },
          { type: 'message', role: 'assistant', content },
        ],
      },
      'presentation-pro',
    ).choices[0];
  const parts = [
    { type: 'output_text', text: 'First ' },
    { type: 'output_text', text: 'slide.' },
  ];
  assert.deepEqual(parse('completed', parts), {
    message: { content: 'First slide.' },
    finish_reason: 'stop',
  });
  assert.equal(
    parse('completed', [...parts, { type: 'refusal', refusal: 'Declined' }]).finish_reason,
    'content_filter',
  );
  assert.equal(parse('incomplete', parts, 'max_output_tokens').finish_reason, 'length');
  assert.throws(() => parse('failed', parts), /OpenAI/);
  assert.throws(() => parse('completed', []), /最终文本/);
});

test('explicit Ollama missing-and-positive requirement negotiates only the advertised output limit', async () => {
  const calls = [];
  const fetcher = async (url, options) => {
    calls.push({ url, options });
    if (calls.length === 1) return Response.json(required, { status: 400 });
    if (calls.length === 2) return Response.json({ id: 'local', max_tokens: 8192 });
    return Response.json({
      content: [{ type: 'text', text: 'complete' }],
      stop_reason: 'end_turn',
    });
  };
  const response = await sendModelRequest(fetcher, endpoint, 'anthropic', 'local', messages, '');
  assert.equal(response.status, 200);
  assert.equal(calls.length, 3);
  assert.equal(Object.hasOwn(JSON.parse(calls[0].options.body), 'max_tokens'), false);
  assert.equal(calls[1].url, 'http://127.0.0.1:11439/v1/models/local');
  assert.equal(calls[1].options.method, 'GET');
  assert.equal(JSON.parse(calls[2].options.body).max_tokens, 8192);
});

test('Ollama metadata without an output limit gives a manual OpenAI option without replaying generation', async () => {
  const calls = [];
  const fetcher = async (url, options) => {
    calls.push({ url, options });
    return calls.length === 1
      ? Response.json(required, { status: 400 })
      : Response.json({ id: 'qwen2.5:0.5b', object: 'model', created: 1, owned_by: 'library' });
  };
  await assert.rejects(
    sendModelRequest(fetcher, endpoint, 'anthropic', 'qwen2.5:0.5b', messages, ''),
    (error) => {
      assert.match(error.message, /模型信息未提供有效的 max_tokens/);
      assert.match(error.message, /同一服务提供 OpenAI 兼容接口/);
      assert.match(error.message, /手动选择/);
      return true;
    },
  );
  assert.equal(calls.length, 2);
  assert.equal(calls.filter(({ options }) => options.method === 'POST').length, 1);
  assert.equal(calls[1].url, 'http://127.0.0.1:11439/v1/models/qwen2.5%3A0.5b');
});

test('invalid-value errors do not become missing-field negotiation', async () => {
  for (const message of [
    'max_tokens is required to be positive',
    'max_tokens must be greater than 0',
    'max_tokens is required to be at most 4096',
    'max_tokens is required and must be positive; model is invalid',
  ]) {
    let calls = 0;
    const fetcher = async () => {
      calls++;
      return Response.json({ error: { message } }, { status: 400 });
    };
    const response = await sendModelRequest(fetcher, endpoint, 'anthropic', 'local', messages, '');
    assert.equal(response.status, 400, message);
    assert.equal(calls, 1, message);
  }
});

test('a local process calls Anthropic without the header a page has to send', async () => {
  const calls = [];
  const fetcher = async (url, init) => {
    calls.push([url, init.headers]);
    return url.includes('/models/')
      ? Response.json({ max_tokens: 1000 })
      : Response.json({ stop_reason: 'end_turn', content: [{ type: 'text', text: 'ok' }] });
  };
  await sendModelRequest(
    fetcher,
    'https://api.anthropic.com/v1/messages',
    'anthropic',
    'some-model',
    messages,
    'synthetic-key',
  );
  assert.deepEqual(
    calls.map(([url]) => url),
    ['https://api.anthropic.com/v1/models/some-model', 'https://api.anthropic.com/v1/messages'],
  );
  for (const [, headers] of calls)
    assert.deepEqual(headers, {
      'Content-Type': 'application/json',
      'anthropic-version': '2023-06-01',
      'x-api-key': 'synthetic-key',
    });
});
