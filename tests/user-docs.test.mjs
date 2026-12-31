import assert from 'node:assert/strict';
import { test } from 'node:test';
import { createHash } from 'node:crypto';
import { mkdtempSync, readFileSync, rmdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, posix } from 'node:path';
import { pathToFileURL } from 'node:url';
import { strFromU8, unzipSync } from 'fflate';
import { shownByApp } from './helpers/app-strings.mjs';

// The illustrated user guides: what each must keep true whenever its slides change.
const GUIDES = {
  en: 'docs/assets/TrioBridge-AI-User-Guide-en.pptx',
  'zh-CN': 'docs/assets/TrioBridge-AI-User-Guide-zh-CN.pptx',
};
const SECTIONS = {
  en: [
    'Getting started',
    'Model settings',
    'The request box',
    'Word',
    'Excel',
    'PowerPoint',
    'Ask and follow up',
    'Troubleshooting',
  ],
  'zh-CN': [
    '开始使用',
    '模型设置',
    '输入框',
    'Word',
    'Excel',
    'PowerPoint',
    '提问与追问',
    '排查与维护',
    '成稿优化',
  ],
};
// Screens and buttons the request box replaced, and names that actions, tools and settings had
// before; a guide that uses them teaches the old add-in.
const RETIRED = {
  en: [
    'Read selection',
    'Generate a preview',
    'Chat page',
    'Table Q&A',
    'Create from files',
    'Edit slides',
    'Structured Report',
    'Generate Formula',
    'Build deck from plan',
    'Build report from outline',
    'Review deck',
    'Quick themes',
    'Optimize layout',
    'Local API',
    'Custom / Local Model',
    'No Key',
  ],
  'zh-CN': [
    '对话模式',
    '表格问答',
    '编辑现有',
    '文案与大纲',
    '素材生成',
    '「读取选区」',
    '生成预览',
    '结构化报告',
    '生成公式',
    '分析建议',
    '创建数据表',
    '翻译文本',
    '写一份报告…',
    '放弃草稿',
    '按规划生成整套',
    '检查成稿',
    '快速换主题',
    '优化布局',
    '本机 API',
    '自定义 / 本地模型',
    '不使用密钥',
  ],
};
// Where each guide's slide count is quoted, as a pattern whose first group is the count.
const COUNTS = {
  en: [
    ['README.md', /\(PowerPoint, (\d+) slides\)/],
    ['docs/index.html', /PowerPoint · (\d+) slides · English/],
  ],
  'zh-CN': [
    ['README.zh-CN.md', /（PowerPoint，(\d+) 页）/],
    ['docs/zh-CN.html', /PowerPoint · (\d+) 页 · 简体中文/],
  ],
};

const ROOT = new URL('../', import.meta.url);
// A repository file's text, or a file URL's, with CRLF line endings read as LF.
const read = (doc) => readFileSync(new URL(doc, ROOT), 'utf8').replace(/\r\n/g, '\n');
const pad2 = (n) => String(n).padStart(2, '0');
const decode = (text) =>
  text
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');

/** Each paragraph's runs: their text, and whether it is bold. */
function runs(xml) {
  return [...xml.matchAll(/<a:p>([\s\S]*?)<\/a:p>/g)].map(([, body]) =>
    [...body.matchAll(/<a:r>([\s\S]*?)<\/a:r>|<a:fld\b[\s\S]*?<\/a:fld>/g)].map(([run]) => ({
      text: decode(/<a:t(?:\s[^>]*)?>([^<]*)<\/a:t>/.exec(run)?.[1] ?? ''),
      bold: /<a:rPr\b[^>]*\bb="1"/.test(run),
    })),
  );
}

/** Each paragraph's text, its runs joined. */
function paragraphs(xml) {
  return runs(xml)
    .map((line) => line.map(({ text }) => text).join(''))
    .filter((line) => line.trim());
}

/** The controls a text names: 「…」 in Chinese, bold within a sentence in English. */
function controls(xml, lang) {
  if (lang === 'zh-CN')
    return paragraphs(xml).flatMap((line) =>
      [...line.matchAll(/「([^」]+)」/g)].map(([, name]) => name),
    );
  return runs(xml)
    .filter((line) => line.some(({ bold }) => bold) && line.some(({ bold }) => !bold))
    .flatMap((line) => line.filter(({ bold }) => bold).map(({ text }) => text.trim()));
}

/**
 * Reads a deck in slide order: each slide's label (its first line of text), its text, its
 * speaker notes (the notes body only), the controls both name, its colours, and the 1-based
 * slides its internal links jump to.
 */
function readDeck(path, lang) {
  const zip = unzipSync(new Uint8Array(readFileSync(new URL(path, ROOT))));
  const file = (name) => (zip[name] ? strFromU8(zip[name]) : '');
  const rels = (part) => {
    const xml = file(`${posix.dirname(part)}/_rels/${posix.basename(part)}.rels`);
    const map = new Map();
    for (const [tag] of xml.matchAll(/<Relationship\b[^>]*>/g)) {
      const attr = (name) => new RegExp(`${name}="([^"]*)"`).exec(tag)?.[1] ?? '';
      map.set(attr('Id'), {
        type: attr('Type'),
        target: posix.normalize(posix.join(posix.dirname(part), attr('Target'))),
      });
    }
    return map;
  };
  const deckRels = rels('ppt/presentation.xml');
  const order = [...file('ppt/presentation.xml').matchAll(/<p:sldId\b[^>]*\br:id="([^"]+)"/g)].map(
    ([, id]) => deckRels.get(id).target,
  );
  const position = new Map(order.map((part, i) => [part, i + 1]));
  return {
    slides: order.map((part) => {
      const xml = file(part);
      const slideRels = rels(part);
      const lines = paragraphs(xml);
      const notesPart = [...slideRels.values()].find((r) => r.type.endsWith('/notesSlide'));
      const notesBody = notesPart
        ? [...file(notesPart.target).matchAll(/<p:sp>[\s\S]*?<\/p:sp>/g)]
            .map(([shape]) => shape)
            .filter((shape) => /<p:ph\b[^>]*type="body"/.test(shape))
        : [];
      const links = [...xml.matchAll(/<a:hlinkClick\b[^>]*>/g)]
        .filter(([tag]) => tag.includes('ppaction://hlinksldjump'))
        .map(([tag]) => position.get(slideRels.get(/r:id="([^"]+)"/.exec(tag)[1])?.target));
      return {
        label: lines[0] ?? '',
        text: lines.join('\n'),
        notes: notesBody.flatMap(paragraphs).join('\n'),
        controls: [xml, ...notesBody].flatMap((part) => controls(part, lang)),
        colours: [...xml.matchAll(/<a:srgbClr val="([0-9A-F]{6})"/gi)].map(([, hex]) => hex),
        links,
      };
    }),
  };
}

/**
 * The file properties Office keeps for a deck (docProps/app.xml): its slide and notes counts,
 * and its slide titles, which follow the fonts and themes in TitlesOfParts.
 */
function appProps(path) {
  const zip = unzipSync(new Uint8Array(readFileSync(new URL(path, ROOT))));
  const xml = strFromU8(zip['docProps/app.xml']);
  const count = (tag) => Number(new RegExp(`<${tag}>(\\d+)</${tag}>`).exec(xml)?.[1]);
  const pairs = [
    ...(/<HeadingPairs>([\s\S]*?)<\/HeadingPairs>/.exec(xml)?.[1] ?? '').matchAll(
      /<vt:lpstr>([^<]*)<\/vt:lpstr>[\s\S]*?<vt:i4>(\d+)<\/vt:i4>/g,
    ),
  ].map(([, name, n]) => [decode(name), Number(n)]);
  const at = pairs.findIndex(([name]) => name === 'Slide Titles');
  const skip = pairs.slice(0, at).reduce((sum, [, n]) => sum + n, 0);
  const parts = [
    ...(/<TitlesOfParts>([\s\S]*?)<\/TitlesOfParts>/.exec(xml)?.[1] ?? '').matchAll(
      /<vt:lpstr>([^<]*)<\/vt:lpstr>/g,
    ),
  ].map(([, title]) => decode(title));
  return {
    slides: count('Slides'),
    notes: count('Notes'),
    titleCount: pairs[at]?.[1],
    titles: parts.slice(skip),
  };
}

const shown = shownByApp();

for (const [lang, path] of Object.entries(GUIDES)) {
  const { slides } = readDeck(path, lang);
  const total = slides.length;

  test(`${lang} guide numbers its pages out of its real slide count`, () => {
    slides.slice(1).forEach((slide, i) => {
      const page = `${pad2(i + 2)}  /  ${total}`;
      assert.ok(slide.text.includes(page), `slide ${i + 2} should show "${page}"`);
    });
  });

  test(`${lang} guide's Contents rows jump to the first slide of their ranges`, () => {
    const ranges = [...slides[1].text.matchAll(/(\d{2})–(\d{2})/g)].map(([, a, b]) => [+a, +b]);
    assert.ok(ranges.length > 0, 'Contents should list page ranges');
    const sorted = [...ranges].sort((a, b) => a[0] - b[0]);
    assert.equal(sorted[0][0], 3, 'the first range should start at slide 3');
    sorted.slice(1).forEach(([start], i) => {
      assert.equal(start, sorted[i][1] + 1, `range ${start} should follow ${sorted[i][1]}`);
    });
    assert.equal(sorted.at(-1)[1], total, 'the last range should end at the last slide');
    assert.deepEqual(
      [...new Set(slides[1].links)].sort((a, b) => a - b),
      sorted.map(([start]) => start),
    );
  });

  test(`${lang} guide runs its sections in order`, () => {
    const labels = slides
      .slice(2)
      .map((slide) => slide.label)
      .filter((label, i, all) => label !== all[i - 1]);
    assert.deepEqual(labels, SECTIONS[lang]);
  });

  test(`${lang} guide has speaker notes on every slide after the cover`, () => {
    slides.slice(1).forEach((slide, i) => {
      assert.ok(slide.notes.trim(), `slide ${i + 2} should have speaker notes`);
    });
  });

  test(`${lang} guide teaches the box, not the retired screens`, () => {
    slides.forEach((slide, i) => {
      for (const term of RETIRED[lang]) {
        assert.ok(!slide.text.includes(term), `slide ${i + 1} text names "${term}"`);
        assert.ok(!slide.notes.includes(term), `slide ${i + 1} notes name "${term}"`);
      }
    });
  });

  test(`${lang} guide names controls as the app does`, () => {
    slides.forEach((slide, i) => {
      for (const name of slide.controls)
        assert.ok(shown[lang](name), `slide ${i + 1} names "${name}", which the app doesn't show`);
    });
    assert.ok(slides.flatMap((slide) => slide.controls).length > 100);
  });

  // Excel's heading and panel are green, as Excel is; nothing else is.
  test(`${lang} guide wears the app's indigo`, () => {
    const brand = /--brand: #([0-9a-f]{6});/.exec(read('src/ui/tokens.css'))[1].toUpperCase();
    assert.ok(slides[2].colours.includes(brand), 'Getting started should be in the brand colour');
    slides.forEach((slide, i) => {
      const greens = slide.colours.filter((hex) => {
        const [r, g, b] = hex.match(/../g).map((part) => parseInt(part, 16));
        return g > r && g > b && !['326446', 'E8F1E8'].includes(hex);
      });
      assert.deepEqual(greens, [], `slide ${i + 1}`);
    });
  });

  test(`${lang} guide's file properties describe its real slides`, () => {
    const props = appProps(path);
    assert.equal(props.slides, total, 'app.xml Slides');
    assert.equal(props.notes, total, 'app.xml Notes');
    assert.equal(props.titleCount, total, 'app.xml Slide Titles count');
    assert.equal(props.titles.length, total, 'app.xml slide titles');
    props.titles.forEach((title, i) => {
      assert.ok(slides[i].text.includes(title), `app.xml titles slide ${i + 1} "${title}"`);
    });
  });

  test(`${lang} READMEs and homepages quote the guide's real slide count`, () => {
    for (const [doc, pattern] of COUNTS[lang]) {
      const quoted = pattern.exec(read(doc));
      assert.ok(quoted, `${doc} should quote the ${lang} guide's slide count`);
      assert.equal(Number(quoted[1]), total, `${doc} quotes ${quoted[1]} slides`);
    }
  });
}

test('both guides name one version, on the cover and in its notes', () => {
  const versions = Object.entries(GUIDES).flatMap(([lang, path]) => {
    const [cover] = readDeck(path, lang).slides;
    return [cover.text, cover.notes].map((text) => /v\d+\.\d+\.\d+/.exec(text)?.[0]);
  });
  assert.ok(versions[0]);
  assert.deepEqual([...new Set(versions)], [versions[0]]);
});

test('English slides keep 文A out of their text', () => {
  readDeck(GUIDES.en, 'en').slides.forEach((slide, i) => {
    assert.ok(!slide.text.includes('文A'), `slide ${i + 1} shows 文A`);
  });
});

// A Markdown section's text: from its heading line to the next heading at its level or above.
function section(markdown, heading) {
  const start = markdown.indexOf(`\n${heading}\n`);
  assert.ok(start >= 0, `missing "${heading}"`);
  const level = heading.indexOf(' ');
  const rest = markdown.slice(start + heading.length + 2);
  const end = rest.search(new RegExp(`^#{1,${level}} `, 'm'));
  return end < 0 ? rest : rest.slice(0, end);
}

test('POWERPOINT.md quotes controls as the app shows them', () => {
  for (const [, name] of read('docs/POWERPOINT.md').matchAll(/「([^」]+)」/g))
    assert.ok(
      name === '+' || shown['zh-CN'](name),
      `it names 「${name}」, which the app doesn't show`,
    );
});

test('the READMEs teach the request box, not the retired screens', () => {
  const en = read('README.md');
  for (const term of ['Read selection', 'Chat page', 'Local API', 'Build deck from plan']) {
    assert.ok(!en.includes(term), `README.md names "${term}"`);
  }
  assert.doesNotMatch(section(en, '## Working with documents'), /preview/i);
  const zh = read('README.zh-CN.md');
  for (const term of ['生成预览', '编辑现有', '读取选区', '本机 API”', '不使用密钥', '整套 PPT']) {
    assert.ok(!zh.includes(term), `README.zh-CN.md names "${term}"`);
  }
});

// In PowerPoint nothing is chosen first: one conversation decides by itself. Both ways it can make
// changes, the way back and what goes to the model have to be said wherever PowerPoint is.
test('everything about PowerPoint tells of the conversation, its two modes and Undo', () => {
  const en = ['Ask first', 'Auto-edit', 'Undo'];
  const zh = ['先问我', '自动编辑', '撤销'];
  for (const [file, names] of [
    ['README.md', [...en, 'the whole deck', 'Redesign selected slides', 'Chart']],
    ['README.zh-CN.md', [...zh, '整份演示稿', '重做选中的页', '数据图表']],
    ['docs/index.html', [...en, 'the whole deck']],
    ['docs/zh-CN.html', [...zh, '整份演示稿']],
    ['src/components/GuidePage.tsx', [...en, ...zh, 'the whole deck', '整份演示稿']],
    ['src/core/conversation.ts', [...en, ...zh, 'the whole deck', '整份演示稿']],
    ['docs/POWERPOINT.md', [...zh, '整份演示稿']],
    ['DESIGN.md', [...zh, 'Ask first', 'Auto-edit']],
  ])
    for (const name of names) assert.ok(read(file).includes(name), `${file} should name "${name}"`);
});

test("POWERPOINT.md teaches PowerPoint's actions in the box", () => {
  const doc = read('docs/POWERPOINT.md');
  for (const term of ['做一份 PPT…', '修改选中的页', '重做选中的页', '数据图表', '更多工具']) {
    assert.ok(doc.includes(term), `POWERPOINT.md should name "${term}"`);
  }
  // The conversation does what these were for.
  for (const file of ['docs/POWERPOINT.md', 'src/core/conversation.ts', 'DESIGN.md'])
    for (const term of ['演示大纲', '改写文案', '整理要点', '改为修改选中的页'])
      assert.ok(!read(file).includes(term), `${file} names "${term}"`);
  for (const term of ['素材生成', '编辑现有', '生成预览', '操作按钮']) {
    assert.ok(!doc.includes(term), `POWERPOINT.md names "${term}"`);
  }
});

test('DESIGN.md describes the request box, not the screens it replaced', () => {
  const doc = read('DESIGN.md');
  for (const term of [
    // Word and Excel's task switcher, its form and its stale-preview label
    'task switcher',
    'task tabs',
    'pivot tabs',
    'Ctrl+Enter',
    '旧预览',
    // PowerPoint's four modes
    '素材生成',
    '编辑现有',
    '文案与大纲',
    // The Chat page
    'Chat page',
    '清空对话',
    // A confirmation before every write: only a formula over a filled cell or Fill down asks
    '替换选区？',
    '插入报告？',
  ]) {
    assert.ok(!doc.includes(term), `DESIGN.md names "${term}"`);
  }
  assert.doesNotMatch(doc, /\bGenerate\b/, 'DESIGN.md names the old Generate button');
  for (const term of ['发送', '自动', '修改结果', '追问', '换成…', '新对话', '更多工具']) {
    assert.ok(doc.includes(term), `DESIGN.md should name "${term}"`);
  }
});

test('POWERPOINT.md quotes the quick-theme button as the app labels it', () => {
  assert.ok(read('src/components/ThemeDesigner.tsx').includes("t('更新整稿预览', "));
  assert.ok(read('docs/POWERPOINT.md').includes('「更新整稿预览」'));
});

// DESIGN.md's frontmatter states the light theme's values; the app takes them from tokens.css.
test('DESIGN.md states the colours and corners the app uses', () => {
  const css = read('src/ui/tokens.css').replace(/\/\*[\s\S]*?\*\//g, '');
  const light = css.slice(css.indexOf(':root,'), css.indexOf(":root[data-theme='dark']"));
  const token = (name) => new RegExp(`--${name}:\\s*([^;]+);`).exec(light)?.[1].toLowerCase();
  const design = read('DESIGN.md').split('\n---\n')[0];
  const block = (name) => {
    const lines = design.slice(design.indexOf(`\n${name}:\n`) + name.length + 3).split('\n');
    const end = lines.findIndex((line) => !line.startsWith('  '));
    return lines
      .slice(0, end < 0 ? undefined : end)
      .map((line) => /^ {2}"?([a-z0-9-]+)"?: "([^"]+)"$/.exec(line))
      .filter(Boolean)
      .map(([, key, value]) => [key, value.toLowerCase()]);
  };
  const named = [...block('colors'), ...block('rounded')].filter(([key]) => token(key));
  for (const key of ['ground', 'bg', 'surface', 'line', 'muted', 'brand', 'brand-tint', 'danger'])
    assert.ok(
      named.some(([name]) => name === key),
      `DESIGN.md should state ${key}`,
    );
  for (const key of ['radius', 'radius-card', 'radius-small'])
    assert.ok(
      named.some(([name]) => name === key),
      `DESIGN.md should state ${key}`,
    );
  for (const [key, value] of named) assert.equal(value, token(key), `DESIGN.md's ${key}`);
});

test("the add-in's description in Office has no Generate preview or Confirm write", () => {
  const description = /<Description DefaultValue="([^"]*)"/.exec(read('manifest.xml'))[1];
  for (const term of ['生成预览', '确认写入']) {
    assert.ok(!description.includes(term), `manifest.xml's description names "${term}"`);
  }
});

// Settings has no 不使用密钥 (No key) any more: the key is left empty, or a saved one removed.
test('no message or installer points to a choice that settings no longer has', () => {
  for (const path of [
    'src/components/ModelSettings.tsx',
    'src/i18n-errors.ts',
    'src/core/model-ui-messages.ts',
    'scripts/shared-model-store.mjs',
    'scripts/install-local.mjs',
    'scripts/build-local-installers.mjs',
  ])
    assert.doesNotMatch(read(path), /不使用密钥|(?:select|choose) No key/i, path);
});

// TESTING.md's dated records stay as written: this is the SHA-256 of its text before the old
// "## 跨版本 Office 验收清单" at da1c638. Newer records go above the first of them, and the
// checklist after them changes.
const RECORDS_SHA256 = 'ea9d64184a525a8d47e143d8f4a37e330c0ce9e6aa83f851de435f38e831b75b';
const FIRST_RECORD = '\n## 2026-11-29';

const CHECKLIST = '\n## 输入框：真实 Office 验收清单\n';

/** The SHA-256 of TESTING.md's title and those records, up to the request box checklist. */
function recordsDigest(doc) {
  const from = doc.indexOf(FIRST_RECORD),
    at = doc.indexOf(CHECKLIST);
  assert.ok(from > 0, 'TESTING.md should keep its record of 2026-11-29');
  assert.ok(at > from, 'TESTING.md should have the request box checklist');
  return createHash('sha256')
    .update(doc.slice(0, doc.indexOf('\n## ') + 1) + doc.slice(from + 1, at + 1))
    .digest('hex');
}

test('TESTING.md keeps its dated records and checks the request box in real Office', () => {
  const doc = read('docs/TESTING.md');
  assert.ok(!doc.includes('## 跨版本 Office 验收清单'), 'the old checklist is still there');
  assert.equal(recordsDigest(doc), RECORDS_SHA256);
});

// Git on Windows can check text out with CRLF line endings (core.autocrlf).
test('a CRLF checkout of TESTING.md reads as the same dated records', () => {
  const dir = mkdtempSync(join(tmpdir(), 'triobridge-docs-'));
  const copy = join(dir, 'TESTING.md');
  try {
    writeFileSync(copy, read('docs/TESTING.md').replace(/\n/g, '\r\n'));
    assert.equal(recordsDigest(read(pathToFileURL(copy))), RECORDS_SHA256);
  } finally {
    rmSync(copy, { force: true });
    rmdirSync(dir);
  }
});

// The checklist's rows for no model and no selection quote what the app shows, so a tester can
// tell a pass from a fail. Each message must still be in the app's source.
const CHECKLIST_MESSAGES = [
  ['src/components/assistant/Assistant.tsx', '连接你的模型后即可开始。'],
  ['src/office/bridge.ts', '没有读取到内容。请先在文档中选中文字或单元格。'],
];

test('TESTING.md quotes the messages the app shows with no model and no selection', () => {
  const doc = read('docs/TESTING.md');
  const checklist = doc.slice(doc.indexOf(CHECKLIST));
  for (const [source, message] of CHECKLIST_MESSAGES) {
    assert.ok(read(source).includes(message), `${source} no longer shows "${message}"`);
    assert.ok(checklist.includes(`“${message}”`), `the checklist should quote "${message}"`);
  }
});

test("the changelog's 0.17.0 notes say the guides teach the box, in both languages", () => {
  const [en, zh = ''] = section(read('CHANGELOG.md'), '## 0.17.0 — 2026-12-15').split(
    '### 简体中文',
  );
  assert.match(en, /illustrated user guides/i);
  assert.match(zh, /图解使用指南/);
});

test("the changelog's 0.17.2 notes cover PowerPoint's Apply and the Word and Excel messages, in both languages", () => {
  const [en, zh = ''] = section(read('CHANGELOG.md'), '## 0.17.2 — 2026-12-16').split(
    '### 简体中文',
  );
  assert.match(en, /PowerPoint's Apply no longer refuses/);
  assert.match(en, /In Word and Excel, messages no longer point to/);
  assert.match(zh, /PowerPoint 的“应用”不再因为发送后点了别处而拒绝/);
  assert.match(zh, /Word 和 Excel 的提示不再指向/);
});

test("the changelog's 0.17.3 notes cover PowerPoint request box messages in both languages", () => {
  const [en, zh = ''] = section(read('CHANGELOG.md'), '## 0.17.3 — 2026-12-17').split(
    '### 简体中文',
  );
  assert.match(en, /PowerPoint's messages no longer point to a Read step/);
  assert.match(en, /check the slides and try again/);
  assert.match(zh, /输入框中的 PowerPoint 提示不再指向输入框没有的读取步骤/);
  assert.match(zh, /请检查页面后再试/);
});

test("the changelog's 0.17.4 notes explain PowerPoint task pane edits in both languages", () => {
  const [en, zh = ''] = section(read('CHANGELOG.md'), '## 0.17.4 — 2026-12-17').split(
    '### 简体中文',
  );
  assert.match(en, /gradient is saved as a background picture/);
  assert.match(en, /selection becomes unavailable after Apply/);
  assert.match(zh, /渐变将作为背景图片写入/);
  assert.match(zh, /即使无法读取选区，已核对成功的改动也不会误报失败/);
});

test("the changelog's 0.18.0 notes cover the look, setup and PowerPoint in both languages", () => {
  const [en, zh = ''] = section(read('CHANGELOG.md'), '## 0.18.0 — 2026-12-23').split(
    '### 简体中文',
  );
  for (const [english, chinese] of [
    [/A calmer look, in porcelain indigo/, /更沉静的瓷青界面/],
    [/The request box is always in view/, /输入框始终可见/],
    [/Setting up a model starts from a list/, /设置模型从列表开始/],
    [/charts and tables from plain text/, /用文字就能做图表和表格/],
    [/make a crowded slide again/, /把拥挤的页面重做一遍/],
    [/applying many slide changes at once works/, /一次应用多项改动不再失败/],
  ]) {
    assert.match(en, english);
    assert.match(zh, chinese);
  }
});

test("the changelog's 0.18.1 notes cover indigo decks and charts from slides in both languages", () => {
  const [en, zh = ''] = section(read('CHANGELOG.md'), '## 0.18.1 — 2026-12-23').split(
    '### 简体中文',
  );
  for (const [english, chinese] of [
    [/New decks start in indigo/, /新演示稿默认使用靛蓝色/],
    [/Chart colors that can be told apart/, /图表颜色更容易分辨/],
    [/A chart taken from a slide looks like that slide/, /由某一页生成的图表，沿用这一页的样式/],
    [/stay green with it/, /仍保持绿色/],
  ]) {
    assert.match(en, english);
    assert.match(zh, chinese);
  }
});

test("the changelog's 0.18.2 notes cover the smaller downloads and the homepage in both languages", () => {
  const [en, zh = ''] = section(read('CHANGELOG.md'), '## 0.18.2 — 2026-12-24').split(
    '### 简体中文',
  );
  for (const [english, chinese] of [
    [/Smaller downloads/, /安装包更小/],
    [/no longer carries Microsoft's 295 MB WebView2 installer/, /不再附带 295 MB 的微软 WebView2/],
    [/first use should need fewer approvals/, /首次使用需要放行的次数应该更少/],
    [/A new \[homepage\]/, /全新的\[主页\]/],
  ]) {
    assert.match(en, english);
    assert.match(zh, chinese);
  }
});

test("the changelog's 0.19.0 notes cover the new window, what it needs and what carries over in both languages", () => {
  const [en, zh = ''] = section(read('CHANGELOG.md'), '## 0.19.0 — 2026-12-24').split(
    '### 简体中文',
  );
  for (const [english, chinese] of [
    [/about 26 MB on a Mac and under 40 MB on Windows/, /Mac 约 26 MB，Windows 不到 40 MB/],
    [/separate window now needs WebView2/, /独立窗口现在也需要 WebView2/],
    [/needs macOS 13\.5 or later/, /需要 macOS 13\.5 或更高版本/],
    [/Choose \*\*Always Allow\*\* for the keys/, /请选“始终允许”/],
  ]) {
    assert.match(en, english);
    assert.match(zh, chinese);
  }
});

test("the changelog's 0.20.0 notes cover the selected objects, colors, applying again and large decks in both languages", () => {
  const [en, zh = ''] = section(read('CHANGELOG.md'), '## 0.20.0 — 2026-12-24').split(
    '### 简体中文',
  );
  for (const [english, chinese] of [
    [/change only the objects you select/, /可以只改选中的对象/],
    [/\*\*Change the whole slide\*\*/, /\*\*改整页\*\*/],
    [/fill and outline colors/, /填充和边框颜色/],
    [/the same changes again after an undo/, /撤销后再次应用同样的改动/],
    [/any size up to 500 slides/, /最多 500 页的演示稿/],
    [/stops at its own length limit/, /因输出长度上限中断回复/],
    [
      /separate window now knows which objects are selected/,
      /独立窗口现在能识别 PowerPoint 里选中的对象/,
    ],
  ]) {
    assert.match(en, english);
    assert.match(zh, chinese);
  }
});

// The conversation comes first in PowerPoint, then the tools in "+".
test('pages 22 and 23 of both guides show the conversation, page 26 a change of selected objects', () => {
  for (const [lang, pages] of Object.entries({
    en: {
      22: ['Say what the deck needs', 'Nothing to choose first', 'It remembers'],
      23: ['Ask first', 'Auto-edit', 'Apply 3 changes', 'Undo'],
      26: ['Select slides or objects', 'Change selected slides…', 'Apply 3 selected changes'],
    },
    'zh-CN': {
      22: ['直接说要怎么改', '不用先选什么', '它记得前面的内容'],
      23: ['先问我', '自动编辑', '应用 3 项改动', '撤销'],
      26: ['选中页面或对象', '修改选中的页…', '应用所选 3 项改动'],
    },
  })) {
    const { slides } = readDeck(GUIDES[lang], lang);
    for (const [number, words] of Object.entries(pages))
      for (const word of words)
        assert.ok(slides[number - 1].text.includes(word), `${lang} ${number}: ${word}`);
    for (const [i, slide] of slides.entries())
      for (const term of ['Presentation outline', 'Rewrite slide text', '演示大纲', '改写文案'])
        assert.ok(!(slide.text + slide.notes).includes(term), `${lang} ${i + 1} names ${term}`);
  }
});

test("the changelog's 0.21.0 notes cover the conversation, Auto-edit, Undo, what is sent and updates in both languages", () => {
  const [en, zh = ''] = section(read('CHANGELOG.md'), '## 0.21.0 — 2026-12-28').split(
    '### 简体中文',
  );
  for (const [english, chinese] of [
    [/one conversation for the whole deck/, /一个对话处理整份演示稿/],
    [/Auto-edit makes changes without a click on Apply/, /“自动编辑”直接修改，不用点应用/],
    [/\*\*Ask first\*\*/, /\*\*先问我\*\*/],
    [/the thought process/, /思考过程/],
    [/Undo takes back a whole request/, /撤销可以还原整次要求/],
    [/whole deck with each request/, /每次发送整份演示稿的文字/],
    [/speaker notes you wrote aren't sent/, /你写的演讲者备注不发送/],
    [/Change selected slides\*\* still sends only those/, /修改选中的页\*\*仍然只发送选中的页/],
    [/checked against our signature/, /核对我们的签名/],
    [/last one to install by hand/, /最后一个需要手动安装的版本/],
    [/a dark deck arrived on a white page/, /深色的演示稿插入后变成白底/],
  ]) {
    assert.match(en, english);
    assert.match(zh, chinese);
  }
});

test("the changelog's 0.22.0 notes cover the conversation, the figures, Undo, what is sent and the pane's versions in both languages", () => {
  const [en, zh = ''] = section(read('CHANGELOG.md'), '## 0.22.0 — 2026-12-30').split(
    '### 简体中文',
  );
  for (const [english, chinese] of [
    [/one conversation for the whole workbook/, /一个对话处理整个工作簿/],
    [
      /questions are answered from all rows, and change nothing/,
      /问题按全部行计算后回答，不改动工作簿/,
    ],
    [/worked out on your computer/, /在本机算出/],
    [/several sheets at once/, /可以同时处理几张工作表/],
    [/\*\*Ask first\*\*, which a new installation starts with/, /初次使用时是\*\*先问我\*\*/],
    [
      /\*\*Auto-edit\*\* makes them at once, and still asks/,
      /\*\*自动编辑\*\*直接修改，但在这几种情况下仍会先问你/,
    ],
    [/Undo takes back a whole request/, /撤销可以还原整次要求/],
    [/deleting one always asks/, /删除工作表总会先问/],
    [/\+ → Reference files…/, /“\+” → 参考文件…/],
    [/contents of the workbook with each request/, /每次发送工作簿的内容/],
    [/Selected cells only\*\* sends just those/, /只看选中的单元格\*\*只发送这些单元格/],
    [/needs Excel 2021 or Microsoft 365/, /需要 Excel 2021 或 Microsoft 365/],
  ]) {
    assert.match(en, english);
    assert.match(zh, chinese);
  }
});

test("the changelog's 0.23.0 notes cover the conversation, tracked changes, Undo, what is sent and the pane's versions in both languages", () => {
  const [en, zh = ''] = section(read('CHANGELOG.md'), '## 0.23.0 — 2026-12-31').split(
    '### 简体中文',
  );
  for (const [english, chinese] of [
    [/one conversation for the whole document/, /一个对话处理整篇文档/],
    [/changes are Word's own tracked changes/, /改动就是 Word 自己的修订/],
    [/\*\*Accept changes\*\* under an answer/, /回答下方的\*\*接受修订\*\*/],
    [/slips are found on your computer in every paragraph/, /每一段的小错都在本机找出来/],
    [/\*\*Ask first\*\*, which a new installation starts with/, /初次使用时是\*\*先问我\*\*/],
    [
      /\*\*Auto-edit\*\* makes them at once, and still asks/,
      /\*\*自动编辑\*\*直接修改，但在这几种情况下仍会先问你/,
    ],
    [/Undo takes back a whole request/, /撤销可以还原整次要求/],
    [/questions are only answered/, /提问只得到回答/],
    [/text of the document and its comments with each request/, /每次发送文档的正文和批注/],
    [/Headers, footers, footnotes and pictures aren't sent/, /页眉、页脚、脚注和图片不发送/],
    [/Selected text only\*\* sends just that/, /只看选中的文字\*\*只发送这些文字/],
    [/needs Microsoft 365 or Office 2024/, /需要 Microsoft 365 或 Office 2024/],
  ]) {
    assert.match(en, english);
    assert.match(zh, chinese);
  }
});
