import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { TASKS, buildMessages } from '../src/core/tasks';
import { setUiLanguage } from '../src/i18n';
import { createDemoBridge } from '../src/office/demo';
import { officeUiMessages } from '../src/office/ui-messages';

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

afterEach(() => setUiLanguage('zh-CN'));

describe("the request box's Word and Excel messages", () => {
  it.each(MESSAGES)('$zh is where it is thrown, with its English', ({ files, zh, en }) => {
    for (const file of files) expect(source(file), file).toContain(zh);
    expect(officeUiMessages[zh]).toBe(en);
  });

  it('no longer send the person to a Read, Preview or confirm step', () => {
    const producers = [
      'src/office/bridge.ts',
      'offline/mac/office-mac.js',
      'offline/windows/Office.cs',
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
