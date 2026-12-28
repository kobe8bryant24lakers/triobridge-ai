import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { boxPresentation, boxWording } from '../src/components/assistant/powerpoint/wording';
import { setUiLanguage } from '../src/i18n';
import { uiMessage } from '../src/i18n-errors';
import { officeUiMessages } from '../src/office/ui-messages';
import type { PresentationAccess, PresentationSnapshot } from '../src/presentation/types';
import { deckOf, title } from './helpers/deck';
import { fakeDeck } from './helpers/deck-access';

const source = (path: string) => readFileSync(join(__dirname, '..', path), 'utf8');

afterEach(() => setUiLanguage('zh-CN'));

// PowerPoint's refusals that send you to More tools' Read step, as the bridges throw them, and
// what the box says instead. Read and Apply happen on Send, so the box asks for the slides and
// Send again. The deck and chart cards insert where they read just before, so they try again.
const SEND = [
  {
    from: '页面或内容已变化，尚未应用改动。请重新读取并生成方案。',
    to: '页面或内容已变化，尚未应用改动。请重新选中页面后再发送。',
    en: 'The slides or their content changed. No changes were applied. Select the slides again and send.',
  },
  {
    from: '目标页面已经删除，请重新读取。',
    to: '目标页面已经删除。请重新选中页面后再发送。',
    en: 'The target slide was deleted. Select the slides again and send.',
  },
  {
    from: '文档、选区或内容已发生变化。请重新读取并确认写入位置。',
    to: '文档、选区或内容已变化。请重新选中内容后再发送。',
    en: 'The document, selection or content changed. Select the content again and send.',
  },
  {
    from: '文档、选区或内容已变化，请重新读取。',
    to: '文档、选区或内容已变化。请重新选中内容后再发送。',
    en: 'The document, selection or content changed. Select the content again and send.',
  },
  {
    from: '写入位置已过期，请重新读取。',
    to: '写入位置已过期。请重新选中内容后再发送。',
    en: 'The insertion point expired. Select the content again and send.',
  },
  {
    from: '选区文字过长，请缩小选区再读取。',
    to: '选区文字过长。请缩小选区后再发送。',
    en: 'The selected text is too long. Select a shorter passage and send again.',
  },
];
// Whatever a connection can do reaches the box. Copies of slides and speaker notes once didn't.
it('leaves out nothing that a connection to PowerPoint can do', () => {
  const access = fakeDeck(deckOf([[title('One')]]), []);
  const boxed = boxPresentation(access) as unknown as Record<string, unknown>;
  const able = Object.entries(access).filter(([, value]) => typeof value === 'function');
  expect(able.map(([name]) => name)).toEqual(
    expect.arrayContaining(['copy', 'notes', 'remove', 'write', 'erase']),
  );
  for (const [name] of able) expect(typeof boxed[name], name).toBe('function');
  expect(boxed.capabilities).toBe(access.capabilities);
  // What it can't do isn't there either.
  expect(boxPresentation({ ...access, copy: undefined }).copy).toBeUndefined();
});

const NOT_INSERTED = {
  to: '演示稿或插入位置已变化，尚未插入。请检查页面后再试。',
  en: 'The presentation or the insertion point changed. Nothing was inserted. Check the slides and try again.',
};
const INSERT = [
  '文档、选区或内容已发生变化。请重新读取并确认写入位置。',
  '文档、选区或内容已变化，请重新读取。',
  '写入位置已过期，请重新读取。',
  '目标页面已经改变，请重新读取。',
];
// Office.js Apply that may have written part of its changes, before why, in the UI's language.
const PARTIAL = {
  zh: [
    'Office 可能已应用部分改动，尚未确认全部成功。请检查页面，使用 Office 撤销或打开原稿备份；重新读取后再操作。',
    'Office 可能已应用部分改动，尚未确认全部成功。请检查页面，使用 Office 撤销或打开原稿备份，再重新选中页面后发送。',
  ],
  en: [
    'Some changes may have been applied. Check the slides, use Undo or restore a backup, and read the presentation again before retrying.',
    'Some changes may have been applied. Check the slides, use Undo or restore a backup, then select the slides again and send.',
  ],
};
const READ_AGAIN = /重新读取|再读取|read (?:it|them|the \w+(?: \w+)?) again|\bRead\b/;

describe("the box's wording for PowerPoint's shared refusals", () => {
  it.each(SEND)('$from asks for the slides and Send again', ({ from, to, en }) => {
    expect(boxWording(from, 'send')).toBe(to);
    // Office.js throws some in the UI's language: the English form is reworded too.
    expect(boxWording(officeUiMessages[from], 'send')).toBe(to);
    expect(officeUiMessages[to]).toBe(en);
    expect(to + en).not.toMatch(READ_AGAIN);
  });

  it.each(INSERT)('%s, on insert, asks to check the slides and try again', (from) => {
    expect(boxWording(from, 'insert')).toBe(NOT_INSERTED.to);
    expect(officeUiMessages[NOT_INSERTED.to]).toBe(NOT_INSERTED.en);
    // An insert never asks you to send: that would make a new deck.
    expect(NOT_INSERTED.to + NOT_INSERTED.en).not.toMatch(/发送|send/i);
  });

  it('keeps the detail after a partial Apply, in the language it was thrown in', () => {
    for (const [from, to] of [PARTIAL.zh, PARTIAL.en]) {
      expect(boxWording(from, 'send')).toBe(to);
      expect(boxWording(`${from} 页面顺序核对未通过。`, 'send')).toBe(`${to} 页面顺序核对未通过。`);
      expect(to).not.toMatch(READ_AGAIN);
      expect(source('src/office/presentation.ts')).toContain(from);
    }
    // A slide can disappear during verification, after Office started writing.
    expect(boxWording(`${PARTIAL.zh[0]} 目标页面已经删除，请重新读取。`, 'send')).toBe(
      `${PARTIAL.zh[1]} 目标页面已经删除。`,
    );
    expect(
      boxWording(`${PARTIAL.en[0]} The target slide was deleted. Read the slides again.`, 'send'),
    ).toBe(`${PARTIAL.en[1]} The target slide was deleted.`);
  });

  it('leaves every other message as it is', () => {
    for (const message of [
      '请在 PowerPoint 的缩略图中只选中一页，再插入。',
      '选中页已变化，请重新选择插入位置。',
      'The Office operation failed.',
      '',
    ]) {
      expect(boxWording(message, 'send')).toBe(message);
      expect(boxWording(message, 'insert')).toBe(message);
    }
    // Apply's own refusals are not insert's, and the other way round.
    expect(boxWording(SEND[0].from, 'insert')).toBe(SEND[0].from);
    expect(boxWording('目标页面已经改变，请重新读取。', 'send')).toBe(
      '目标页面已经改变，请重新读取。',
    );
  });

  it('rewords every read-again refusal the shared PowerPoint code throws', () => {
    // String literals, and a template's text before its first ${…}, each on one line.
    const literals = (text: string) =>
      [...text.matchAll(/'([^'\n]*)'|"([^"\n]*)"|`([^`$\n]*)/g)].map(
        (match) => match[1] ?? match[2] ?? match[3],
      );
    // Neither reaches the box. The working copy, and More tools' align buttons, read slides.
    const elsewhere = [
      '请先在 PowerPoint 中将当前演示稿保存为本地 PPTX，再读取工作副本。',
      '请在同一页选中至少两个对象，再重新读取选中页。',
    ];
    const found = [
      'offline/mac/office-mac.js',
      'offline/windows/Office.cs',
      'offline/app/office-session.mjs',
      'src/office/presentation.ts',
      'src/presentation/editing.ts',
    ]
      .flatMap((file) => literals(source(file)))
      .filter((text) => /重新读取|再读取/.test(text) && !elsewhere.includes(text));
    expect(found.length).toBeGreaterThanOrEqual(8);
    for (const text of found)
      expect(
        [boxWording(text, 'send'), boxWording(text, 'insert')].some(
          (worded) => !/重新读取|再读取/.test(worded),
        ),
        text,
      ).toBe(true);
  });

  it("says what a selection Mac and Windows can't identify is, without a Read step", () => {
    const zh = '无法识别选中页，请在 PowerPoint 的缩略图中选择目标页。';
    expect(officeUiMessages[zh]).toBe(
      'The selected slides could not be identified. Select the target slides in the PowerPoint thumbnail pane.',
    );
  });
});

const snapshot: PresentationSnapshot = {
  scope: 'selected',
  size: { width: 720, height: 405 },
  slideIds: ['256'],
  selectedShapeIds: [],
  skipped: 0,
  slides: [],
};

function access(): PresentationAccess {
  return {
    capabilities: {
      read: true,
      selected: true,
      reorder: false,
      insert: true,
      create: true,
      thumbnail: false,
      backup: true,
    },
    read: vi.fn().mockResolvedValue(snapshot),
    apply: vi.fn().mockResolvedValue(snapshot),
    prepareInsert: vi.fn().mockResolvedValue({ slideIds: ['256'], size: null }),
    insert: vi.fn().mockResolvedValue(undefined),
    create: vi.fn().mockResolvedValue(undefined),
    thumbnail: vi.fn().mockResolvedValue(''),
    backup: vi.fn().mockResolvedValue(new Blob()),
  };
}

describe("the box's view of PowerPoint", () => {
  it('rewords a read or an Apply refusal, and an insert one its own way', async () => {
    const host = access();
    const box = boxPresentation(host);
    vi.mocked(host.read).mockRejectedValue(new Error(SEND[1].from));
    vi.mocked(host.apply).mockRejectedValue(new Error(SEND[0].from));
    vi.mocked(host.prepareInsert).mockRejectedValue(new Error(INSERT[1]));
    vi.mocked(host.insert).mockRejectedValue(new Error(INSERT[0]));
    await expect(box.read('selected')).rejects.toThrow(SEND[1].to);
    await expect(box.apply(snapshot, { summary: '', changes: [] })).rejects.toThrow(SEND[0].to);
    await expect(box.prepareInsert('selected')).rejects.toThrow(NOT_INSERTED.to);
    await expect(box.insert('x', 1, { slideIds: [], size: null })).rejects.toThrow(NOT_INSERTED.to);
  });

  it("rewords Office.js's English refusal into a message the UI translates", async () => {
    setUiLanguage('en');
    const host = access();
    vi.mocked(host.apply).mockRejectedValue(new Error(officeUiMessages[SEND[0].from]));
    const failure = await boxPresentation(host)
      .apply(snapshot, { summary: '', changes: [] })
      .catch((error: Error) => error);
    expect(uiMessage((failure as Error).message)).toBe(SEND[0].en);
  });

  it('passes every other failure through untouched', async () => {
    const host = access();
    const office = Object.assign(new Error('Office is busy.'), { name: 'RichApi.Error' });
    vi.mocked(host.apply).mockRejectedValue(office);
    vi.mocked(host.read).mockRejectedValue('not an error');
    const box = boxPresentation(host);
    await expect(box.apply(snapshot, { summary: '', changes: [] })).rejects.toBe(office);
    await expect(box.read('all')).rejects.toBe('not an error');
  });

  it('is the same PowerPoint otherwise: the same calls, results and capabilities', async () => {
    const host = access();
    const sameDocument = vi.fn().mockReturnValue(true);
    const focus = vi.fn().mockResolvedValue(undefined);
    const box = boxPresentation({ ...host, sameDocument, focus });
    expect(box.capabilities).toBe(host.capabilities);
    expect(await box.read('all')).toBe(snapshot);
    expect(host.read).toHaveBeenCalledWith('all');
    const proposal = { summary: '', changes: [] };
    expect(await box.apply(snapshot, proposal)).toBe(snapshot);
    expect(host.apply).toHaveBeenCalledWith(snapshot, proposal);
    await box.prepareInsert();
    expect(host.prepareInsert).toHaveBeenCalledWith();
    const target = { slideIds: ['256'], size: null };
    await box.insert('x', 2, target, '256');
    expect(host.insert).toHaveBeenCalledWith('x', 2, target, '256');
    expect(box.sameDocument?.(snapshot, snapshot)).toBe(true);
    expect(sameDocument).toHaveBeenCalledWith(snapshot, snapshot);
    await box.focus?.('256', '1');
    expect(focus).toHaveBeenCalledWith('256', '1');
    await box.create('x');
    await box.thumbnail('256');
    await box.backup();
    expect(host.create).toHaveBeenCalledWith('x');
    expect(host.thumbnail).toHaveBeenCalledWith('256');
    expect(host.backup).toHaveBeenCalled();
    // What PowerPoint can't do, the box can't either.
    const plain = boxPresentation(access());
    expect(plain.sameDocument).toBeUndefined();
    expect(plain.focus).toBeUndefined();
  });
});
