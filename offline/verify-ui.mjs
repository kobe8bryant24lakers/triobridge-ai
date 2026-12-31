import assert from 'node:assert/strict';
import { once } from 'node:events';
import { mkdir, mkdtemp, rm } from 'node:fs/promises';
import { createServer } from 'node:http';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { randomUUID } from 'node:crypto';
import { inPage } from './page-steps.mjs';

// Opens the window from the package that verify-install.mjs unpacked, once for each Office app,
// against a model on this computer. The account's own models stay out of it: the worker gets an
// empty home. Only on Windows does it save a key, in the account's credential store, so there it
// runs on a hosted runner alone.
const mac = process.platform === 'darwin';
if (!mac)
  assert.equal(
    process.env.RUNNER_ENVIRONMENT,
    'github-hosted',
    'Use an ephemeral hosted runner: this saves a synthetic key for the account.',
  );
const work = resolve('build', `native-${process.platform}-${process.arch}`);
const unpacked = join(work, 'verified-archive', mac ? 'bundle' : '');
const { packagedWindows } = await import(
  mac ? './mac/windows-check.mjs' : './windows/windows-check.mjs'
);
const headings = { word: 'Word 工作台', excel: 'Excel 工作台', powerpoint: 'PowerPoint 工作台' };
const requests = [];
const key = randomUUID();
const model = createServer(async (request, response) => {
  const body = [];
  for await (const chunk of request) body.push(chunk);
  const input = JSON.parse(Buffer.concat(body));
  const claude = input.model === 'acceptance-second';
  const headers = request.headers;
  requests.push([input.model, Boolean(headers['x-api-key'] || headers.authorization)]);
  const valid =
    request.method === 'POST' &&
    request.url === (claude ? '/v1/messages' : '/v1/chat/completions') &&
    headers.authorization === undefined &&
    headers['x-api-key'] === (claude && !mac ? key : undefined) &&
    headers['anthropic-version'] === (claude ? '2023-06-01' : undefined) &&
    input.max_tokens === undefined;
  response.writeHead(valid ? 200 : 400, { 'Content-Type': 'application/json' });
  response.end(
    JSON.stringify(
      claude
        ? { stop_reason: 'end_turn', content: [{ type: 'text', text: 'OK' }] }
        : { choices: [{ message: { role: 'assistant', content: 'OK' } }] },
    ),
  );
});
const home = await mkdtemp(join(tmpdir(), 'triobridge-window-'));
const conversation = {
  ...{ id: randomUUID(), host: 'word', file: { name: 'A.docx', place: '/Shared/A.docx' } },
  turn: { id: randomUUID(), at: Date.now(), words: 'Proofread this' },
};
const windows = await packagedWindows({ unpacked, work, home });
try {
  model.listen(0, '127.0.0.1');
  await once(model, 'listening');
  const address = `http://127.0.0.1:${model.address().port}/v1`;
  for (const [host, heading] of Object.entries(headings)) {
    const window = await windows.open(host);
    const run = (task, argument) => window.evaluate(inPage(task, argument));
    try {
      // Word's window switched the interface to English for all three. It names the other language.
      if (host === 'excel')
        await run(async (page) => {
          await page.see('heading', 'Excel Workspace');
          const button = await page.see('button', /Switch interface language/);
          if (document.documentElement.lang !== 'en' || !button.innerText.includes('中文'))
            throw Error('The language chosen in one window did not reach the next.');
          button.click();
          // The model below is saved at once after it: the two saves have to take turns.
        });
      const opened = await run(
        async (page, { heading }) => {
          await page.see('heading', heading);
          const replies = await Promise.all([1, 2, 3].map(() => page.model('state')));
          const { status, body } = replies.find((reply) => reply.status !== 200) || replies[0];
          return {
            address: location.href,
            host: window.trioWorkbench.host,
            status,
            problem: body.error?.detail || body.error?.code,
            active: body.profiles?.find((profile) => profile.id === body.activeId)?.model,
            loaded: performance
              .getEntriesByType('resource')
              .map((entry) => new URL(entry.name).origin),
            outside: await fetch('https://example.com').then(
              () => 'reached',
              () => 'blocked',
            ),
          };
        },
        { heading },
      );
      assert.equal(opened.address, windows.address);
      assert.equal(opened.host, host);
      assert.equal(opened.status, 200, 'Shared catalog: ' + (opened.problem || 'unknown'));
      const models = {
        word: undefined,
        excel: 'acceptance-local',
        powerpoint: 'acceptance-second',
      };
      assert.equal(opened.active, models[host]);
      assert.equal(opened.outside, 'blocked');
      for (const origin of opened.loaded)
        assert.ok(['null', new URL(windows.address).origin].includes(origin), origin);
      // What one window keeps, the others find.
      const listed = await run(
        async (_page, { host, conversation }) => {
          const { kept } = window.trioWorkbench;
          if (host === 'word') await kept('write', conversation);
          const { on, conversations } = await kept('list', {
            host: 'word',
            file: conversation.file,
          });
          return { on, titles: conversations.map(({ title, here }) => [title, here]) };
        },
        { host, conversation },
      );
      assert.deepEqual(listed, { on: true, titles: [['Proofread this', true]] });

      await run(async (page) => {
        await page.click('button', '模型设置');
        await page.see('button', '返回工作台');
      });
      if (host !== 'powerpoint') {
        const claude = host === 'excel';
        const began = Date.now();
        await run(
          async (page, { claude, address, key }) => {
            // With no model yet the page opens on the list of services; later ones start from 新增.
            await page.until(
              () => page.find('button', '新增') || page.find('radio', '本机模型'),
              'the list of models',
            );
            if (page.find('button', '新增')) await page.click('button', '新增');
            await page.click('radio', '本机模型');
            await page.fill('模型 ID', claude ? 'acceptance-second' : 'acceptance-local');
            await page.fill('API Base URL', address);
            await page.click('button', '高级设置');
            if ((await page.see('field', '接口格式')).value !== 'openai')
              throw Error('A local model should start with the OpenAI format.');
            if (claude) await page.fill('接口格式', 'anthropic');
            await page.fill('服务名称', claude ? 'Claude 兼容验收' : 'OpenAI 兼容验收');
            // A new model has no key to keep: an empty field means it needs none.
            if ((await page.see('field', 'API Key')).value) throw Error('The key is not empty.');
            if (key) await page.fill('API Key', key);
            // The first model leads back to the workspace; a later one stays, saved.
            if (claude) {
              await page.click('button', '连接并保存');
              await page.until(
                () => document.body.innerText.includes('连接成功，配置已在三个应用间共享。'),
                'the second model to be saved',
              );
            } else {
              await page.click('button', '连接并开始');
              await page.see('field', '输入要求');
              await page.click('button', '模型设置');
              await page.see('button', '返回工作台');
            }
          },
          { claude, address, key: claude && !mac ? key : undefined },
        );
        console.log(
          `${host}: a model added and tested in ${((Date.now() - began) / 1000).toFixed(1)} s.`,
        );
        assert.deepEqual(requests.at(-1), [
          claude ? 'acceptance-second' : 'acceptance-local',
          claude && !mac,
        ]);
      }
      if (host === 'word')
        await run(async (page) => {
          await page.click('button', /Switch interface language/);
          await page.see('button', 'Back to workbench');
          await page.until(
            async () => (await page.model('state')).body.uiLanguage === 'en',
            'the language to be saved',
          );
        });
      if (host === 'powerpoint') {
        const checked = await run(async (page) => {
          const { body: state } = await page.model('state');
          const active = state.profiles.find((profile) => profile.id === state.activeId);
          const first = state.profiles.find((profile) => profile.model === 'acceptance-local');
          const completion = await page.model('complete', {
            profileId: active.id,
            profileRevision: active.revision,
            messages: [{ role: 'user', content: 'Reply with OK.' }],
          });
          const switched = await page.model('activate', {
            expectedRevision: state.revision,
            id: first.id,
          });
          return [state.profiles.length, completion.status, switched.body.activeId === first.id];
        });
        assert.deepEqual(checked, [2, 200, true]);
        assert.deepEqual(requests, [
          ['acceptance-local', false],
          ['acceptance-second', !mac],
          ['acceptance-second', !mac],
        ]);
        console.log('Two models: generation across windows, and switching between them.');
      }
      await windows.extra?.(host, window, run);
      console.log(`${host}: the packaged page, its worker, and the model settings work.`);
    } catch (error) {
      await mkdir(join(work, 'pictures'), { recursive: true });
      await window.picture?.(join(work, 'pictures', host + '.png')).catch(() => {});
      throw error;
    } finally {
      assert.equal(await window.close(), true, `${host}: the window left its worker behind.`);
    }
  }
  await windows.verifyProgram();
} finally {
  await windows.close?.();
  model.close();
  await rm(home, { recursive: true, force: true, maxRetries: 5, retryDelay: 500 });
}
