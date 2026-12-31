import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { TASKS, buildMessages } from '../src/core/tasks';
import { setUiLanguage } from '../src/i18n';
import { createDemoBridge } from '../src/office/demo';
import { FIXED_SLIDE } from '../src/offline/office';
import { officeUiMessages } from '../src/office/ui-messages';
import { assertSnapshotUnchanged } from '../src/presentation/editing';
import type { PresentationSnapshot } from '../src/presentation/types';

const source = (path: string) => readFileSync(join(__dirname, '..', path), 'utf8');

// Messages only the request box's Word and Excel paths show. The box has no Read, Preview or
// confirm-the-position step: Send reads the selection, so each one sends the person back there.
const MESSAGES = [
  {
    files: ['src/office/bridge.ts'],
    zh: '目标内容或选区在读取后已经变化。请重新选中内容后再发送。',
    en: 'The target or selection changed after it was read. Select the content again and send.',
  },
  {
    files: ['offline/mac/office-mac.js'],
    zh: 'Word 无法定位这份文档的文字范围。请保存并重新打开该文档，选中内容后再发送。',
    en: 'Word could not locate this document’s text range. Save and reopen the document, then select the content and send again.',
  },
  {
    files: ['offline/mac/office-mac.js'],
    zh: '无法确认选区的文字范围。请重新选中内容后再发送。',
    en: 'The text range could not be verified. Select the content again and send.',
  },
  {
    files: ['offline/mac/office-mac.js', 'offline/windows/Office.cs'],
    zh: '目标文档已改变。请重新选中内容后再发送。',
    en: 'The target document changed. Select the content again and send.',
  },
  {
    files: ['offline/mac/office-mac.js', 'offline/windows/Office.cs'],
    zh: '写入位置的段落边界已改变。请重新选中内容后再发送。',
    en: 'The paragraph boundaries at the insertion point changed. Select the content again and send.',
  },
  {
    files: ['offline/mac/office-mac.js'],
    zh: '无法唯一定位目标 Word 文档，请关闭重复副本后重试。',
    en: 'Several open copies match the target document. Close the duplicates and try again.',
  },
  {
    files: ['offline/mac/office-mac.js'],
    zh: '无法唯一定位目标 Word 文档，请关闭同名副本后重试。',
    en: 'Several open documents have the same name. Close the duplicates and try again.',
  },
  {
    files: ['offline/mac/office-mac.js', 'offline/windows/Office.cs'],
    zh: '文档、选区或内容已变化。请重新选中内容后再发送。',
    en: 'The document, selection or content changed. Select the content again and send.',
  },
  {
    files: ['offline/mac/office-mac.js'],
    zh: '选区文字过长。请缩小选区后再发送。',
    en: 'The selected text is too long. Select a shorter passage and send again.',
  },
  {
    files: ['offline/app/office-session.mjs'],
    zh: '写入位置已过期。请重新选中内容后再发送。',
    en: 'The insertion point expired. Select the content again and send.',
  },
];

const RETIRED = [
  '目标内容或选区已经变化。请重新读取选区，再预览并确认写入。',
  'Word 无法定位这份文档的文字范围。请保存并重新打开该文档，再重新读取选区。',
  '无法确认选区的文字范围，请重新读取并确认写入位置。',
  '目标文档已改变，请重新读取并确认写入位置。',
  '写入位置的段落边界已改变，请重新读取并确认写入位置。',
  '无法唯一定位目标 Word 文档，请关闭重复副本后重新读取。',
  '无法唯一定位目标 Word 文档，请关闭同名副本后重新读取。',
];

// Each call to `name` in `text`, from the name to its closing parenthesis.
function calls(text: string, name: string) {
  return [...text.matchAll(new RegExp(`\\b${name}\\(`, 'g'))].map(({ index = 0 }) => {
    let end = index + name.length;
    for (let depth = 0; end < text.length; end++) {
      if (text[end] === '(') depth++;
      else if (text[end] === ')' && --depth === 0) break;
    }
    return text.slice(index, end + 1);
  });
}

// A function's source, from its signature to the next declaration at the same indent.
function body(text: string, signature: string, next: string) {
  const start = text.indexOf(signature);
  expect(start, signature).toBeGreaterThan(-1);
  const end = text.indexOf(next, start + signature.length);
  return text.slice(start, end < 0 ? undefined : end);
}

afterEach(() => setUiLanguage('zh-CN'));

describe("the request box's Word and Excel messages", () => {
  it.each(MESSAGES)('$zh is where it is thrown, with its English', ({ files, zh, en }) => {
    for (const file of files) expect(source(file), file).toContain(zh);
    expect(officeUiMessages[zh]).toBe(en);
  });

  it('are what every Word and Excel change and length check passes, on Mac and Windows', () => {
    // PowerPoint's own checks follow below.
    const mac = source('offline/mac/office-mac.js');
    const windows = source('offline/windows/Office.cs');
    const checks = [
      ...['function wordDocument(', 'function word(', 'function excel('].map((signature) => {
        const text = body(mac, signature, '\nfunction ');
        return [signature, [...calls(text, 'same'), ...calls(text, 'limited')]] as const;
      }),
      ...['static void WordRichText(', 'static object Word(', 'static object Excel('].map(
        (signature) =>
          [signature, calls(body(windows, signature, '\n    static '), 'Same')] as const,
      ),
    ];
    for (const [signature, found] of checks) {
      expect(found.length, signature).toBeGreaterThan(0);
      for (const call of found)
        expect(call).toMatch(/\b(BOX_CHANGED|BOX_TOO_LONG|BoxChanged),?\s*\)$/);
    }
  });

  it('no longer send the person to a Read, Preview or confirm step', () => {
    const producers = [
      'src/office/bridge.ts',
      'offline/mac/office-mac.js',
      'offline/windows/Office.cs',
      'offline/app/office-session.mjs',
    ].map(source);
    for (const old of RETIRED) {
      for (const text of producers) expect(text).not.toContain(old);
      expect(officeUiMessages).not.toHaveProperty([old]);
    }
  });

  it('a sample that changed after it was read sends the person back to Send', async () => {
    for (const [language, message] of [
      ['zh-CN', '示例内容已经变化。请重新选中内容后再发送。'],
      ['en', 'The sample content has changed. Select the content again and send.'],
    ] as const) {
      setUiLanguage(language);
      const bridge = createDemoBridge('word', vi.fn());
      const first = await bridge.readSelection();
      await first.replace!('第一次写入');
      await expect(first.replace!('第二次写入')).rejects.toThrow(message);
    }
  });

  it('a selection over 30,000 characters asks for a smaller one and Send', () => {
    for (const [language, message] of [
      ['zh-CN', '选区内容超过 30,000 字符，请缩小选区后再发送。'],
      ['en', 'The selection exceeds 30,000 characters. Select a smaller range and send again.'],
    ] as const) {
      setUiLanguage(language);
      expect(() => buildMessages(TASKS.word[0], '字'.repeat(30_001), '', '英语')).toThrow(message);
    }
  });
});

describe("the request box's PowerPoint text messages", () => {
  it('are what reading selected slides and adding outline slides pass, on Mac and Windows', () => {
    // Only the box reads PowerPoint's selected text and adds outline slides at the end. Reading
    // slides, Apply and insert are shared with More tools: they keep its wording, and the box
    // rewords them (tests/ppt-box-wording.test.ts).
    const mac = body(
      body(source('offline/mac/office-mac.js'), 'function powerpoint(', '\nfunction '),
      "if (q.op === 'selection')",
      "if (q.op !== 'edit')",
    );
    const windows = body(
      body(source('offline/windows/Office.cs'), 'static object PowerPoint(', '\n    static '),
      'if (op == "selection")',
      'Same(q["guard"], guard);',
    );
    const found = [
      ...calls(mac, 'pptSnapshot'),
      ...calls(mac, 'limited'),
      ...calls(mac, 'same'),
      ...calls(windows, 'Same'),
    ];
    expect(found).toHaveLength(4);
    for (const call of found)
      expect(call).toMatch(/\b(BOX_CHANGED|BOX_TOO_LONG|BoxChanged)(?: })?\)$/);
  });
});

// What PowerPoint's Apply says when the slides a proposal was made from changed or were deleted.
// Apply checks those slides by ID, so neither message names the selection.
const SLIDES = [
  {
    files: ['offline/mac/office-mac.js', 'offline/windows/Office.cs'],
    zh: '页面或内容已变化，尚未应用改动。请重新读取并生成方案。',
    en: 'The slides or their content changed. No changes were applied. Read the slides again and generate a new proposal.',
  },
  {
    files: ['src/office/presentation.ts', 'offline/mac/office-mac.js', 'offline/windows/Office.cs'],
    zh: '目标页面已经删除，请重新读取。',
    en: 'The target slide was deleted. Read the slides again.',
  },
];

// What a window says of a slide that Undo couldn't bring back. The page goes on with the others.
// On Windows the pane inside PowerPoint works the same way, so it is no way out there.
const FIXED = [
  {
    files: ['offline/mac/office-mac.js'],
    zh: '这个窗口没法原样恢复这一页的背景或母版，所以没有删除或复制它。请用 PowerPoint 里的窗格来做，或直接在 PowerPoint 中操作。',
    en: 'This window can’t bring this slide’s background or master back as it is, so the slide wasn’t deleted or copied. Use the pane inside PowerPoint, or do it in PowerPoint yourself.',
  },
  {
    files: ['offline/windows/Office.cs'],
    zh: '没法原样恢复这一页的背景，所以没有删除它。请直接在 PowerPoint 中操作。',
    en: 'This slide’s background can’t be brought back as it is, so the slide wasn’t deleted. Do it in PowerPoint yourself.',
  },
];

describe("PowerPoint's Apply refusals", () => {
  it.each([...SLIDES, ...FIXED])('$zh is thrown on every platform, with its English', (one) => {
    const { files, zh, en } = one;
    for (const file of files) expect(source(file), file).toContain(zh);
    expect(officeUiMessages[zh]).toBe(en);
    expect(zh + en).not.toMatch(/选区|selection/i);
  });

  it('a slide that has to stay is known by what the window says of it', () => {
    for (const { zh } of FIXED) expect(zh).toMatch(FIXED_SLIDE);
    for (const text of Object.keys(officeUiMessages).filter((one) => FIXED_SLIDE.test(one)))
      expect(FIXED.map(({ zh }) => zh)).toContain(text);
  });

  it('a changed slide gives the same refusal in the task pane, in both languages', () => {
    const before: PresentationSnapshot = {
      scope: 'selected',
      size: { width: 720, height: 405 },
      slideIds: ['256', '257'],
      selectedShapeIds: [],
      skipped: 0,
      slides: [],
    };
    for (const [language, { zh, en }] of [
      ['zh-CN', SLIDES[0]],
      ['en', SLIDES[0]],
    ] as const) {
      setUiLanguage(language);
      expect(() =>
        assertSnapshotUnchanged(before, { ...before, slideIds: ['257', '256'] }),
      ).toThrow(new Error(language === 'en' ? en : zh));
    }
  });

  it('no longer name the selection anywhere they are made', () => {
    for (const file of ['src/presentation/editing.ts', 'src/office/ui-messages.ts'])
      expect(source(file), file).not.toMatch(/页面、选区或内容已变化|slides, selection or content/);
  });
});

describe('what the desktop window’s helpers say', () => {
  it.each([
    ['offline/mac/office-mac.js', 6],
    ['offline/mac/workbook-mac.js', 6],
    ['offline/mac/document-mac.js', 5],
    ['offline/windows/Office.cs', 6],
    ['offline/windows/Workbook.cs', 6],
    ['offline/windows/Document.cs', 6],
    ['offline/app/office-session.mjs', 6],
    ['offline/app/workbook-steps.mjs', 3],
    ['offline/app/document-steps.mjs', 3],
  ])('has English for every message: %s', (path, least) => {
    const said = [...source(path).matchAll(/'([^'\n]+)'|"([^"\n]+)"/g)]
      .map(([, single, double]) => single ?? double)
      // Whole sentences: one that begins with a space is put together with an app's name.
      .filter((text) => /[一-龥]/.test(text) && /^\S.*。$/.test(text));
    expect(said.length).toBeGreaterThanOrEqual(least);
    expect(said.filter((text) => !(text in officeUiMessages))).toEqual([]);
  });
});
