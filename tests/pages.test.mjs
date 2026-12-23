import assert from 'node:assert/strict';
import { test } from 'node:test';
import { mkdtemp, mkdir, readFile, readdir, rm, symlink, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import {
  APP_URL,
  HOSTED_MANIFEST_ID,
  SITE_FILES,
  copySiteFiles,
  hostedManifest,
} from '../scripts/build-pages.mjs';

test('hosted manifest uses separate identity, HTTPS icons and the Office entry query', async () => {
  const local = await readFile(new URL('../manifest.xml', import.meta.url), 'utf8');
  const hosted = hostedManifest(local);
  assert.match(local, /https:\/\/localhost:3000\/\?office=1/);
  assert.ok(!local.includes(HOSTED_MANIFEST_ID));
  assert.ok(hosted.includes(`<Id>${HOSTED_MANIFEST_ID}</Id>`));
  assert.ok(hosted.includes(`SourceLocation DefaultValue="${APP_URL}?office=1"`));
  assert.ok(hosted.includes(`IconUrl DefaultValue="${APP_URL}icon-32.png"`));
  assert.ok(hosted.includes(`HighResolutionIconUrl DefaultValue="${APP_URL}icon-80.png"`));
  assert.doesNotMatch(hosted, /localhost|127\.0\.0\.1/);
  assert.throws(() => hostedManifest(local.replace('<Id>', '<MissingId>')), /exactly one/);
});

test('site packaging copies only approved files for both languages and refuses symlinks', async () => {
  const root = await mkdtemp(join(tmpdir(), 'triobridge-pages-'));
  try {
    for (const [source] of SITE_FILES) {
      await mkdir(dirname(join(root, source)), { recursive: true });
      await writeFile(join(root, source), 'approved synthetic fixture');
    }
    await writeFile(join(root, 'docs/private-test-data.json'), 'must never be published');
    await writeFile(join(root, 'docs/TESTING.md'), 'not a site asset');
    const output = join(root, 'output');
    await copySiteFiles(root, output);
    assert.deepEqual((await readdir(output)).sort(), [
      'assets',
      'index.html',
      'site.css',
      'zh-CN.html',
    ]);
    assert.deepEqual((await readdir(join(output, 'assets'))).sort(), [
      'TrioBridge-AI-User-Guide-en.pptx',
      'TrioBridge-AI-User-Guide-zh-CN.pptx',
      'icon.svg',
      'office-excel.webp',
      'office-powerpoint.webp',
      'office-word.webp',
      'workbench-en.png',
      'workbench.png',
    ]);
    await rm(join(root, 'docs/assets/icon.svg'));
    await symlink(join(root, 'docs/private-test-data.json'), join(root, 'docs/assets/icon.svg'));
    await assert.rejects(copySiteFiles(root, output), /regular, explicitly approved/);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

// The Pages tests start their preview server on a fixed port. Linux gives outgoing connections
// ports from 32768 up (macOS and Windows from 49152), so a fixed port there can still be held by
// a connection left from the end-to-end run just before, and the server fails with EADDRINUSE.
test('the Pages preview port matches its Playwright config and stays below the ports for outgoing connections', async () => {
  const script = await readFile(new URL('../scripts/preview-pages.mjs', import.meta.url), 'utf8');
  const config = await readFile(new URL('../playwright.pages.config.ts', import.meta.url), 'utf8');
  const port = Number(/const port = (\d+);/.exec(script)?.[1]);
  const urls = [...config.matchAll(/127\.0\.0\.1:(\d+)/g)].map((match) => Number(match[1]));
  assert.deepEqual(urls, [port, port]);
  assert.ok(port >= 1024 && port < 32768, `port ${port} should be from 1024 to 32767`);
});

// Each homepage walks through the request box in four steps, drops the terms of the screens the
// box replaced and the names its actions had, and says how to connect a model, how to undo a
// write and which writes ask first. It shows the workbench in its own language.
const HOMEPAGES = {
  'docs/index.html': {
    steps: ['Connect a model', 'Select and send', 'Check the card', 'Write'],
    retired: [
      'Review the preview',
      'Confirm the destination',
      'Material folders',
      'Connect and save',
      'Chinese interface',
    ],
    connect: 'Connect and start',
    undo: 'Undo',
    asksFirst: 'ask first',
    picture: 'workbench-en.png',
  },
  'docs/zh-CN.html': {
    steps: ['连接模型', '选中并发送', '检查卡片', '写入'],
    retired: [
      '表格问答',
      '素材生成',
      '确认写入',
      '结构化报告',
      '生成公式',
      '分析建议',
      '创建数据表',
      '翻译文本',
      '连接并保存',
    ],
    connect: '连接并开始',
    undo: '撤销',
    asksFirst: '先请你确认',
    picture: 'workbench.png',
  },
};

for (const [page, want] of Object.entries(HOMEPAGES))
  test(`the homepages teach the request box: ${page}`, async () => {
    // A sentence can break over two lines of the file; the browser shows a space there.
    const html = (await readFile(new URL(`../${page}`, import.meta.url), 'utf8')).replace(
      /\s+/g,
      ' ',
    );
    const guide = /<section id="guide".*?<\/section>/.exec(html)?.[0] ?? '';
    const steps = [...guide.matchAll(/<h3>([^<]*)<\/h3>/g)].map(([, step]) => step);
    assert.deepEqual(steps, want.steps);
    for (const term of want.retired) assert.ok(!html.includes(term), `${page} names "${term}"`);
    assert.ok(guide.includes(want.connect), `${page} should name the button that connects`);
    assert.ok(guide.includes(want.undo), `${page} should say how to undo a write`);
    assert.ok(guide.includes(want.asksFirst), `${page} should name the writes that ask first`);
  });

for (const [page, { picture }] of Object.entries(HOMEPAGES))
  test(`the workbench picture is in the page's language, at the size it declares: ${page}`, async () => {
    const png = await readFile(new URL(`../docs/assets/${picture}`, import.meta.url));
    const [width, height] = [png.readUInt32BE(16), png.readUInt32BE(20)];
    assert.deepEqual([width, height], [1440, 877]);
    const html = await readFile(new URL(`../${page}`, import.meta.url), 'utf8');
    assert.ok(html.includes(`href="./assets/${picture}"`), 'the picture should open in full');
    assert.match(
      html,
      new RegExp(`src="\\./assets/${picture}"\\s+width="${width}"\\s+height="${height}"`),
    );
    assert.equal(html.match(/assets\/workbench[^"]*/g).length, 2);
  });

// The site wears the app's indigo. Only the marks and drawings of Word, Excel and PowerPoint
// keep their own colours.
test("the homepages wear the app's colours and its icon", async () => {
  const read = (path) => readFile(new URL(`../${path}`, import.meta.url), 'utf8');
  const tokens = await read('src/ui/tokens.css');
  const brand = /--brand: (#[0-9a-f]{6});/.exec(tokens)[1];
  assert.equal(await read('docs/assets/icon.svg'), await read('public/icon.svg'));
  for (const page of Object.keys(HOMEPAGES))
    assert.ok((await read(page)).includes(`name="theme-color" content="${brand}"`), page);
  const css = await read('docs/site.css');
  assert.ok(css.includes(`--brand: ${brand};`), 'site.css should take the brand colour');
  const own = /--excel: #[0-9a-f]{6};|#excel \{[^}]*\}/g;
  const greens = [...css.replace(own, '').matchAll(/#([0-9a-f]{6}|[0-9a-f]{3})\b/gi)]
    .map(([, hex]) => (hex.length === 3 ? hex.replace(/./g, '$&$&') : hex).toLowerCase())
    .filter((hex) => {
      const [r, g, b] = hex.match(/../g).map((part) => parseInt(part, 16));
      return g > r && g > b;
    });
  assert.deepEqual(greens, []);
  assert.doesNotMatch(css, /--green/);
});
