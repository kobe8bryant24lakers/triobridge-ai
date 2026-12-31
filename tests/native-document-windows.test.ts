// The Windows connector for whole documents (offline/windows/Document.cs), against a Word whose
// objects are in this program. It is compiled by the compiler that every Windows has. Elsewhere
// TRIOBRIDGE_REMOTE_WORD can name a program that was compiled from the same sources.
import { execFileSync } from 'node:child_process';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { afterAll, afterEach, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest';
import { REFUSED } from '../src/document/messages';
import type { DocumentInfo, Step } from '../src/document/types';
import { setUiLanguage } from '../src/i18n';
import { carry, documentWith } from './helpers/document';
import { done, plan, textsIn, wholeDocuments } from './helpers/whole-documents';
import {
  WindowsConnector,
  windowsDocument,
  WindowsWord,
  type WindowsUnknowns,
} from './helpers/word-windows';

// A program of its own answers here, which takes several seconds for a test with many documents.
vi.setConfig({ testTimeout: 60_000 });

const isWindows = process.platform === 'win32';
const compiled = process.env.TRIOBRIDGE_REMOTE_WORD?.split(' ');

describe.runIf(isWindows || compiled)('with the connector for Windows', () => {
  let connector: WindowsConnector;
  let folder = '';
  beforeAll(() => {
    if (compiled) return void (connector = new WindowsConnector(compiled[0], compiled.slice(1)));
    folder = mkdtempSync(join(tmpdir(), 'triobridge-word-test-'));
    const program = join(folder, 'RemoteWord.exe');
    execFileSync(
      join(process.env.SystemRoot!, 'Microsoft.NET/Framework/v4.0.30319/csc.exe'),
      [
        ...['/nologo', '/utf8output', '/codepage:65001', '/target:exe', '/platform:anycpu'],
        ...['/main:TrioBridge.RemoteWord', `/out:${program}`],
        ...['Microsoft.CSharp', 'System.Web.Extensions', 'System.Core'].map(
          (name) => `/reference:${name}.dll`,
        ),
        ...['Office', 'Workbook', 'Document'].map((name) => resolve(`offline/windows/${name}.cs`)),
        resolve('tests/native-remote.cs'),
      ],
      { encoding: 'utf8', timeout: 120_000 },
    );
    connector = new WindowsConnector(program);
  }, 130_000);
  afterAll(async () => {
    await connector?.end();
    if (folder) rmSync(folder, { recursive: true, force: true, maxRetries: 10, retryDelay: 200 });
  });
  beforeEach(() => setUiLanguage('en'));
  afterEach(() => setUiLanguage('zh-CN'));
  const open = (
    given: ConstructorParameters<typeof WindowsWord>[0],
    unknowns?: WindowsUnknowns,
  ) => {
    const word = new WindowsWord(given, unknowns);
    return { word, access: windowsDocument(word, connector) };
  };

  wholeDocuments<WindowsUnknowns>({
    name: 'Word for Windows',
    ways: [
      ['with what is deleted in its text', { joinsDeleted: false }],
      ['with nothing in its text that is deleted', { deletedInText: false }],
      [
        'with pictures and merged cells, and nothing that is deleted',
        {
          ...{ deletedInText: false, rowEnds: false, copiesDeleted: false },
          ...{ newFirst: false, joinsDeleted: false },
          ...{ pictures: true, merged: true },
        },
      ],
    ],
    open,
    anew: (word) => windowsDocument(word as WindowsWord, connector),
    other: { name: 'Notes.docx', full: 'C:\\Work\\Notes.docx' },
  });

  describe('what only Word for Windows does', () => {
    const words = (at: number, was: string, text: string): Step => ({
      ...{ do: 'words', at, was, edits: [{ from: 0, to: was.length - 1, text }] },
    });
    it('answers comments, closes them and takes them out with their answers', async () => {
      const doc = documentWith(['We open two shops.'], { author: 'Ben' });
      await carry(doc, [{ do: 'comment', at: 1, was: 'We open two shops.', text: 'Two?' }]);
      const { word, access } = open(doc);
      const { comments, plainComments } = await access.overview();
      expect(plainComments).toBeUndefined();
      const [{ id }] = comments;
      word.author = 'You';
      await done(access, [
        { do: 'reply', id, text: 'Yes, two.' },
        { do: 'resolve', id, on: true },
      ]);
      const answered = (await access.overview()).comments;
      expect(answered).toMatchObject([
        { id, resolved: true, replies: [{ author: 'You', text: 'Yes, two.' }] },
      ]);
      await done(access, [{ do: 'resolve', id, on: false }]);
      expect((await access.overview()).comments[0].resolved).toBeUndefined();
      await done(access, [{ do: 'uncomment', id }]);
      expect(word.notes).toEqual([]);
    });
    it('only writes comments and takes them out in Word 2010', async () => {
      const { access } = open(['One.'], { version: '14.0' });
      const [{ id }] = await done(access, [{ do: 'comment', at: 1, was: 'One.', text: 'Why?' }]);
      const { comments, plainComments } = await access.overview();
      expect([comments[0].id, plainComments]).toEqual([id, true]);
      expect(await access.run([{ do: 'reply', id: id!, text: 'x' }], 'word', false)).toEqual({
        ...{ replies: [], failed: REFUSED },
      });
      await done(access, [{ do: 'uncomment', id: id! }]);
      expect((await access.overview()).comments).toEqual([]);
    });

    it('makes one entry in Word’s own Undo, and leaves its settings as they were', async () => {
      const { word, access } = open(['One.', 'Two.']);
      const seen: string[] = [];
      const { cut } = word;
      word.cut = (start, end) => {
        const { record, SmartCutPaste: smart, ScreenUpdating: screen } = word.settings;
        seen.push(`${record}, ${smart ? 'smart' : 'exact'}, ${screen ? 'shown' : 'hidden'}`);
        return cut.call(word, start, end);
      };
      await done(access, [words(1, 'One.', 'Eins'), words(2, 'Two.', 'Zwei')], true);
      expect([...new Set(seen)]).toEqual(['TrioBridge AI, exact, hidden']);
      expect(word.settings).toEqual({ ScreenUpdating: true, SmartCutPaste: true, record: '' });
      expect(word.tracking).toBe(false);
    });

    it('is read and changed in parts when it takes long', async () => {
      const texts = Array.from({ length: 5 }, (_, i) => `Text ${i + 1}.`);
      const word = new WindowsWord(texts);
      const first = await connector.ask<{ info: DocumentInfo; next: number }>(
        ...[word, { op: 'document' }, 0],
      );
      expect([first.info.paragraphs.length, first.next]).toEqual([1, 1]);
      const more = await connector.ask<{ info: DocumentInfo; next: number }>(
        ...[word, { op: 'document', from: 4 }, 0],
      );
      expect([textsIn(more.info), more.next]).toEqual([['Text 5.'], null]);
      expect(more.info).not.toHaveProperty('tables');
      const access = windowsDocument(word, connector, 0);
      expect(textsIn(await access.overview())).toEqual(texts);
      await done(
        access,
        texts.map((was, i) => words(i + 1, was, 'Line')),
      );
      expect(textsIn(await access.overview())).toEqual(texts.map(() => 'Line.'));
    });

    it('asks little of Word where every sign of the text has a place of its own', async () => {
      const count = async (length: number) => {
        const doc = documentWith([
          ...Array.from({ length }, (_, i) => `Text ${i + 1}.`),
          ...plan().filter(Array.isArray),
        ]);
        const { word, access } = open(doc);
        const [before] = [word.asked, await access.overview()];
        const read = word.asked - before;
        await done(access, [{ do: 'remove', at: 1, was: ['Text 1.'] }]);
        return [read, word.asked - before - read];
      };
      const [[read, removed], [readMore, removedMore]] = [await count(5), await count(105)];
      // For each paragraph its looks, and nothing where only the text is of interest.
      expect((readMore - read) / 100).toBeLessThan(40);
      expect(removedMore).toBe(removed);
    });

    it('says that a document has to be open', async () => {
      const word = new WindowsWord(['One.']);
      const { get } = (word as unknown as { things: { get: Record<string, () => unknown> }[] })
        .things[0];
      const nothing = { get: { Count: () => 0 }, items: () => [] };
      const ask = () => connector.ask(word, { op: 'document' });
      // What is asked goes to the application as it is made anew: its parts are changed there.
      Object.defineProperty(word, 'application', {
        configurable: true,
        get: () => ({ get: { ...get, Documents: () => nothing } }),
      });
      await expect(ask()).rejects.toThrow('请先在 Word 中打开一个文档。');
      Object.defineProperty(word, 'application', {
        configurable: true,
        get: () => ({
          get: {
            ...get,
            Documents: () => nothing,
            ProtectedViewWindows: () => ({ get: { Count: () => 1 } }),
          },
        }),
      });
      await expect(ask()).rejects.toThrow('文档不能编辑。请先允许编辑，再试一次。');
    });
  });
});
