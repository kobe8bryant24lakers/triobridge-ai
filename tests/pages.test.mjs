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
import { webpSize, woff2Characters } from './web-files.mjs';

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
    const pictures = ['ask-pane', 'deck-1', 'deck-2', 'deck-3', 'deck-4', 'excel-card'];
    pictures.push('excel-pane', 'slide-after', 'slide-before', 'word-card', 'word-pane');
    pictures.push('workbench');
    assert.deepEqual(
      (await readdir(join(output, 'assets'))).sort(),
      [
        'TrioBridge-AI-User-Guide-en.pptx',
        'TrioBridge-AI-User-Guide-zh-CN.pptx',
        'fonts',
        'icon.svg',
        ...pictures.flatMap((name) => [`${name}-en.webp`, `${name}.webp`]),
      ].sort(),
    );
    assert.deepEqual((await readdir(join(output, 'assets/fonts'))).sort(), [
      'OFL-Noto-Serif-SC.txt',
      'OFL-Source-Serif-4.txt',
      'display-han.woff2',
      'display-latin.woff2',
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
// write and that changes can be listed first. Its pictures are in its own language.
const HOMEPAGES = {
  'docs/index.html': {
    steps: ['Connect a model', 'Say what you need', 'Check', 'Write'],
    retired: [
      'Review the preview',
      'Confirm the destination',
      'Material folders',
      'Connect and save',
      'Chinese interface',
    ],
    connect: 'Connect and start',
    undo: 'Undo',
    asksFirst: 'Ask first',
    language: '-en',
  },
  'docs/zh-CN.html': {
    steps: ['连接模型', '说出要求', '核对', '写入'],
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
    asksFirst: '先问我',
    language: '',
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
    assert.ok(
      guide.includes(want.asksFirst),
      `${page} should say that changes can be listed first`,
    );
  });

const site = (path) => readFile(new URL(`../docs/${path}`, import.meta.url));

for (const [page, { language }] of Object.entries(HOMEPAGES))
  test(`every picture is in the page's language, at the size it declares: ${page}`, async () => {
    const html = await readFile(new URL(`../${page}`, import.meta.url), 'utf8');
    const pictures = [...html.matchAll(/<img\b[^>]*>/g)].map(([tag]) =>
      Object.fromEntries([...tag.matchAll(/([\w-]+)="([^"]*)"/g)].map(([, k, v]) => [k, v])),
    );
    const webp = pictures.filter(({ src }) => src.endsWith('.webp'));
    assert.equal(webp.length, 14);
    for (const { src, width, height, alt } of webp) {
      assert.equal(/-en\.webp$/.test(src), language === '-en', `${src} on ${page}`);
      assert.deepEqual(webpSize(await site(src)), [Number(width), Number(height)], src);
      assert.notEqual(alt, undefined, `${src} needs an alt text, or an empty one`);
    }
    // The window opens in full, and the chapters' pictures say what is on them.
    assert.ok(html.includes(`href="./assets/workbench${language}.webp"`));
    assert.equal(webp.filter(({ alt }) => alt.length > 10).length, 10);
  });

test('the site publishes what its pages use, and nothing else', async () => {
  const used = new Set(['index.html', 'zh-CN.html', 'site.css']);
  for (const file of ['index.html', 'zh-CN.html', 'site.css'])
    for (const [, name] of String(await site(file)).matchAll(/(?:"|url\(')\.\/([\w./-]+\.\w+)/g))
      used.add(name);
  const published = SITE_FILES.map(([, name]) => name).filter((name) => !name.endsWith('.txt'));
  assert.deepEqual([...used].sort(), published.sort());
  for (const [source, name] of SITE_FILES) assert.equal(source, `docs/${name}`);
});

test('the display type can draw every heading', async () => {
  const latin = woff2Characters(await site('assets/fonts/display-latin.woff2'));
  const han = woff2Characters(await site('assets/fonts/display-han.woff2'));
  for (const page of ['index.html', 'zh-CN.html']) {
    const html = String(await site(page));
    const headings = [...html.matchAll(/<(h[1-3])\b[^>]*>(.*?)<\/\1>/gs)].map(([, , text]) => text);
    const others = [...html.matchAll(/<(\w+) class="display">(.*?)<\/\1>/gs)].map((m) => m[2]);
    assert.ok(headings.length > 12 && others.length === 6, page);
    for (const text of [...headings, ...others].map((part) => part.replace(/<[^>]+>|\s/g, '')))
      for (const letter of text) {
        const code = letter.codePointAt(0);
        assert.ok(
          (code < 0x2e80 ? latin : han).has(code),
          `${page}: "${letter}" in "${text}" isn't in the font; run scripts/cut-display-type.py`,
        );
      }
  }
});

test('both homepages are built the same', async () => {
  const [en, zh] = await Promise.all(
    ['index.html', 'zh-CN.html'].map(async (page) =>
      [
        ...String(await site(page))
          .split('<body>')[1]
          .matchAll(/<([a-z][\w-]*)([^>]*)>/g),
      ]
        .filter(([, tag]) => tag !== 'br')
        .map(([, tag, rest]) => {
          const named = (name) => new RegExp(`\\b${name}="([^"]*)"`).exec(rest)?.[1] ?? '';
          return [tag, named('class'), named('id')].join('|');
        }),
    ),
  );
  assert.deepEqual(zh, en);
});

// The site wears the app's indigo, and no other colour of its own.
test("the homepages wear the app's colours and its icon", async () => {
  const read = (path) => readFile(new URL(`../${path}`, import.meta.url), 'utf8');
  const tokens = await read('src/ui/tokens.css');
  const brand = /--brand: (#[0-9a-f]{6});/.exec(tokens)[1];
  assert.equal(await read('docs/assets/icon.svg'), await read('public/icon.svg'));
  for (const page of Object.keys(HOMEPAGES))
    assert.ok((await read(page)).includes(`name="theme-color" content="${brand}"`), page);
  const css = await read('docs/site.css');
  assert.ok(css.includes(`--brand: ${brand};`), 'site.css should take the brand colour');
  const greens = [...css.matchAll(/#([0-9a-f]{6}|[0-9a-f]{3})\b/gi)]
    .map(([, hex]) => (hex.length === 3 ? hex.replace(/./g, '$&$&') : hex).toLowerCase())
    .filter((hex) => {
      const [r, g, b] = hex.match(/../g).map((part) => parseInt(part, 16));
      return g > r && g > b;
    });
  assert.deepEqual(greens, []);
  assert.doesNotMatch(css, /--green/);
});
