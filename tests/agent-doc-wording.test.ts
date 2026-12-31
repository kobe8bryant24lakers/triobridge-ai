import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import type { DocChange } from '../src/agent/doc/changes';
import type { Why } from '../src/agent/doc/checks';
import { previewOf } from '../src/agent/doc/preview';
import {
  changeLines,
  issueText,
  phaseLabel,
  stepText,
  whatStays,
  whyAsked,
} from '../src/agent/doc/wording';
import type { MemoryDocument } from '../src/document/memory';
import { setUiLanguage } from '../src/i18n';
import { asked, carry, documentWith } from './helpers/document';

beforeEach(() => setUiLanguage('en'));
afterEach(() => setUiLanguage('zh-CN'));

const long =
  'The Supplier delivers the goods within 14 days of the order, and the Customer pays them within 30 days of the invoice, unless both have agreed on something else in writing before that.';
/** ¶1 title, ¶2 Goals, ¶3–¶5, ¶6 Terms, ¶7, two empty ones, ¶10–¶15 a table, ¶16 Dates, ¶17. */
const contract = (): MemoryDocument =>
  documentWith([
    { text: 'Supply contract', style: 'title' },
    '# Goals',
    'We will open two shops. They  are small.',
    '- North by May',
    '- South by June',
    '# Terms',
    long,
    '',
    '',
    [
      ['Item', 'Owner'],
      ['Rent', 'Ann'],
      ['Staff', 'Ben'],
    ],
    '# Dates',
    'The end.',
  ]);
const lines = async (operations: object[], doc = contract()) => {
  const { changes, refused } = await asked(doc, operations);
  expect(refused).toEqual([]);
  return changeLines(changes).map(({ text }) => text);
};

describe('a change in a line', () => {
  it('says which words become which, and under which heading', async () => {
    expect(
      await lines([
        { op: 'edit', p: 3, find: 'two shops', with: 'three shops' },
        { op: 'edit', p: 7, find: 'the goods', with: 'the ordered goods' },
        { op: 'edit', p: 11, find: 'Owner', with: 'Who' },
        { op: 'replace', find: 'the Customer', with: 'the Buyer' },
      ]),
    ).toEqual([
      'Goals: “two” → “three”',
      'Terms: “ordered” added',
      'Terms: “Owner” → “Who”',
      '“the Customer” → “the Buyer”, once',
    ]);
    expect(await lines([{ op: 'edit', p: 2, find: 'Goals', with: 'Aims' }])).toEqual([
      '“Goals” → “Aims”',
    ]);
    expect(await lines([{ op: 'edit', p: 7, find: ' in writing before that', with: '' }])).toEqual([
      'Terms: “in writing before that” deleted',
    ]);
    setUiLanguage('zh-CN');
    expect(
      await lines([
        { op: 'edit', p: 3, find: 'two shops', with: 'three shops' },
        { op: 'replace', find: 'the', with: 'this' },
      ]),
    ).toEqual(['Goals：“two” → “three”', expect.stringMatching(/^“the” → “this”，共 \d+ 处$/)]);
  });

  it('tells a single character with the word it is in', async () => {
    const doc = documentWith(['一个客戶希望安排培训。', '我门在北京见面。', '他跑的很快。']);
    expect(
      await lines(
        [
          { op: 'edit', p: 1, find: '客戶', with: '客户' },
          { op: 'edit', p: 2, find: '我门', with: '我们' },
          { op: 'edit', p: 3, find: '跑的', with: '跑得' },
        ],
        doc,
      ),
    ).toEqual(['“客戶” → “客户”', '“我门” → “我们”', expect.stringMatching(/^“跑?的” → “跑?得”$/)]);
  });

  it('says that a text is new where the words are too many to tell', async () => {
    expect(
      await lines([
        { op: 'rewrite', p: 7, text: 'Delivery takes 14 days. Payment is due after 30.' },
        { op: 'tidy', do: ['spaces', 'empty'] },
      ]),
    ).toEqual(['Terms: a paragraph rewritten', '1 paragraph tidied; 2 empty paragraphs deleted']);
  });

  it('names what is new, what goes and what moves', async () => {
    expect(
      await lines([
        { op: 'insert', after: 1, text: '## Summary\n\nTwo shops.\n\nOne contract.' },
        { op: 'insert', after: 7, text: 'A new sentence.' },
        { op: 'insert', section: 16, text: '| Date | What |\n| --- | --- |\n| May | North |' },
      ]),
    ).toEqual([
      'New: “Summary” with 2 paragraphs',
      'Terms: a new paragraph',
      expect.stringMatching(/: a new table with 2 rows$/),
    ]);
    setUiLanguage('zh-CN');
    const [dates, people] = [
      '| Date | What |\n| --- | --- |\n| May | North |',
      '| Who |\n| --- |\n| Cleo |',
    ];
    expect(
      await lines([
        { op: 'insert', after: 7, text: dates },
        { op: 'insert', after: 3, text: `Rent is due.\n\nStaff comes later.\n\n${people}` },
      ]),
    ).toEqual(['Terms：新增 1 个 2 行的表格', 'Goals：新增 2 段、1 个 2 行的表格']);
    setUiLanguage('en');
    const last = 17;
    expect(await lines([{ op: 'delete', p: last }])).toEqual(['Dates: “The end.” deleted']);
    expect(await lines([{ op: 'delete', section: 'Goals' }])).toEqual([
      'The section “Goals” deleted',
    ]);
    expect(await lines([{ op: 'delete', table: 1 }])).toEqual(['Terms: the table deleted']);
    expect(await lines([{ op: 'move', section: 'Goals', after: last }])).toEqual([
      'The section “Goals” moved to after “The end.”',
    ]);
  });

  it('names what comes with a change in the same line', async () => {
    const doc = documentWith(['# 1. Goals', 'Text.', '# 2. Terms', 'Text.']);
    const { changes } = await asked(doc, [{ op: 'insert', after: 2, text: '# 2. Staff\nTen.' }]);
    expect(changes.map(({ kind }) => kind)).toEqual(['add', 'words']);
    expect(changeLines(changes)).toEqual([
      expect.objectContaining({
        ids: ['c1', 'c1b'],
        text: 'New: “2. Staff” with 1 paragraph; 1 heading renumbered',
      }),
    ]);
  });

  it('names looks as Word does', async () => {
    const all = [
      { op: 'style', p: 3, style: 'Heading 2' },
      { op: 'list', p: [7, 17], kind: 'numbers' },
      { op: 'format', p: 7, on: 'within 14 days', bold: true, color: '#C00000' },
      { op: 'format', p: 7, align: 'justify', line: 1.5 },
    ];
    expect(await lines(all)).toEqual([
      'Goals: Heading 2 for “We will open two shops. They are small.”',
      'A numbered list from 2 paragraphs',
      'Terms: “within 14 days”: bold, text color',
      'Terms: justified, line spacing 1.5',
    ]);
    setUiLanguage('zh-CN');
    expect(await lines(all.slice(0, 3))).toEqual([
      'Goals：“We will open two shops. They are small.”设为标题 2',
      '2 段设为编号列表',
      'Terms：“within 14 days”：加粗、文字颜色',
    ]);
  });

  it('names a heading by its own words, not by the one before it', async () => {
    const doc = () => documentWith(['# 1. Goals', 'Text.', '# 3. Terms', 'Text.', '# 4. Dates']);
    expect(await lines([{ op: 'edit', p: 3, find: '3', with: '2' }], doc())).toEqual([
      '2. Terms: “3” → “2”',
    ]);
    expect(await lines([{ op: 'format', p: 3, color: 'dark blue' }], doc())).toEqual([
      '3. Terms: text color',
    ]);
    expect(await lines([{ op: 'style', p: 3, style: 'Heading 2' }], doc())).toEqual([
      'Heading 2 for “3. Terms”',
    ]);
    expect(await lines([{ op: 'delete', p: 5 }], doc())).toEqual(['“4. Dates” deleted']);
  });

  it('names all of a kind', async () => {
    const doc = () => documentWith(['Pay $5 or $7 by 1 May 2027.']);
    const amounts = { op: 'format', every: 'amount', bold: true };
    expect(await lines([amounts], doc())).toEqual(['2 amounts: bold']);
    expect(await lines([{ ...amounts, every: 'date' }], doc())).toEqual(['1 date: bold']);
    setUiLanguage('zh-CN');
    expect(await lines([amounts], doc())).toEqual(['2 处金额：加粗']);
  });

  it('says once what several operations do alike', async () => {
    const doc = () => documentWith(['# 1. Goals', 'Text.', '# 2. Terms', 'A total.', 'No total.']);
    const blue = { op: 'format', color: '#1F3864' };
    const { changes } = await asked(doc(), [
      { ...blue, p: 1, on: '1. Goals' },
      // Its number belongs to it.
      { ...blue, p: 3, on: 'Terms' },
      { op: 'format', p: 4, on: 'total', bold: true },
      { op: 'format', p: 5, on: 'total', bold: true },
      { op: 'format', p: 2, italic: true },
    ]);
    expect(changeLines(changes).map(({ ids, text }) => [ids, text])).toEqual([
      [['c1', 'c2'], '2 headings: text color'],
      [['c3', 'c4'], '2. Terms: “total”: bold'],
      [['c5'], '1. Goals: italic'],
    ]);
    setUiLanguage('zh-CN');
    expect(changeLines(changes)[0].text).toBe('2 个标题：文字颜色');
  });

  it('names what a pattern found, and not the pattern', async () => {
    const doc = documentWith(['We pay 5,400 euros in May, 1,260 euros in June and 90 later.']);
    const euros = { op: 'format', p: 1, on: '[0-9,]+ euros', bold: true };
    expect(await lines([euros], doc)).toEqual(['“5,400 euros, 1,260 euros”: bold']);
    const many = documentWith([
      Array.from({ length: 9 }, (_, i) => `${i + 1},000 euros`).join(' and '),
    ]);
    expect(await lines([euros], many)).toEqual(['“1,000 euros, 2,000 euros, 3,000 euros…”: bold']);
  });

  it('names what changes in a table and in the margin', async () => {
    const doc = contract();
    await carry(doc, [{ do: 'comment', at: 7, was: long, text: 'Not 21?' }]);
    const [{ id }] = doc.info().comments;
    const own = await lines(
      [
        { op: 'cells', table: 1, set: [{ row: 2, column: 'Owner', text: 'Eve' }] },
        { op: 'rows', table: 1, after: 3, rows: [['Power', 'Ben']] },
        { op: 'rows', table: 1, delete: [2] },
        { op: 'columns', table: 1, after: 'Owner', name: 'Due', values: ['May', 'June'] },
        { op: 'comment', p: 7, on: 'something else', text: 'Such as?' },
        { op: 'reply', comment: id, text: 'No, 14.' },
        { op: 'resolve', comment: id },
      ],
      doc,
    );
    expect(own).toEqual([
      'Table 1: “Ann” → “Eve”',
      'Table 1: 1 new row',
      'Table 1: 1 row deleted',
      'Table 1: new column “Due”',
      'Comment on “something else”: Such as?',
      'Answer to “Not 21?”: No, 14.',
      '1 comment closed',
    ]);
  });

  it('names the look of cells by their table, also where bold is all that is new', async () => {
    const cell = (row: number, text: string) => ({ row, column: 'Owner', text });
    expect(
      await lines([
        { op: 'cells', table: 1, set: [cell(2, '**Ann**'), cell(3, '**Ben**')] },
        { op: 'format', table: 1, row: 1, bold: true, highlight: 'yellow' },
        { op: 'format', table: 1, row: 3, column: 'Item', italic: true },
        { op: 'rewrite', p: 7, text: long.replace('14 days', '**14 days**') },
        { op: 'rewrite', p: 17, text: '**The end.**' },
      ]),
    ).toEqual([
      'Table 1: 2 cells: bold',
      'Table 1: 2 cells: bold, highlighted in yellow',
      'Table 1: “Staff”: italic',
      'Terms: “14 days”: bold',
      'Dates: bold',
    ]);
  });

  it('says that comments go', async () => {
    const doc = contract();
    await carry(doc, [
      { do: 'comment', at: 7, was: long, text: 'Not 21?' },
      { do: 'comment', at: 2, was: 'Goals', text: 'Aims?' },
    ]);
    const [{ id }] = doc.info().comments;
    expect(await lines([{ op: 'delete', comment: id }], doc)).toEqual([
      'The comment “Not 21?” deleted',
    ]);
    expect(await lines([{ op: 'delete', comment: 'all' }], doc)).toEqual(['2 comments deleted']);
  });

  it('says what is taken over or back', async () => {
    const doc = contract();
    await carry(doc, [
      { do: 'words', at: 11, was: 'Owner', edits: [{ from: 0, to: 5, text: 'Who' }] },
    ]);
    expect(await lines([{ op: 'settle', do: 'accept' }], doc)).toEqual([
      '2 tracked changes accepted',
    ]);
    const undo: DocChange = {
      ...{ id: 'c1', op: 0, kind: 'undo', requests: 2, ids: [], steps: [] },
    };
    expect(changeLines([undo])[0].text).toBe('The changes of the last 2 requests taken back');
  });
});

describe('what is to be seen of a change', () => {
  const seen = async (operation: object, doc = contract()) => {
    const [change] = (await asked(doc, [operation])).changes;
    return previewOf(change);
  };

  it('marks what goes and what comes, with some of the words around it', async () => {
    expect(await seen({ op: 'edit', p: 7, find: '30 days', with: '45 days' })).toEqual({
      marked: [
        [
          { text: '… and the Customer pays them within ' },
          { text: '30', how: 'gone' },
          { text: '45', how: 'new' },
          { text: ' days of the invoice, unless both have …' },
        ],
      ],
      more: 0,
    });
    expect(await seen({ op: 'edit', p: 3, find: 'two', with: 'three' })).toEqual({
      marked: [
        [
          { text: 'We will open ' },
          { text: 'two', how: 'gone' },
          { text: 'three', how: 'new' },
          { text: ' shops. They  are small.' },
        ],
      ],
      more: 0,
    });
  });

  it('shows the first of many paragraphs, and says how many more there are', async () => {
    const doc = documentWith(Array.from({ length: 9 }, (_, i) => `The client of case ${i}.`));
    const shown = await seen({ op: 'replace', find: 'client', with: 'customer' }, doc);
    expect(shown?.marked).toHaveLength(4);
    expect(shown?.more).toBe(5);
  });

  it('shows new text as it will look', async () => {
    const text =
      '## Summary\n\nTwo **small** shops.\n\n- North\n- South\n\n> Quoted.\n\n| Date | What |\n| --- | --- |\n| May | North |';
    expect(await seen({ op: 'insert', after: 1, text })).toEqual({
      made: [
        { level: 2, parts: [{ text: 'Summary' }] },
        { parts: [{ text: 'Two ' }, { text: 'small', bold: true }, { text: ' shops.' }] },
        { item: { depth: 0, ordered: false }, parts: [{ text: 'North' }] },
        { item: { depth: 0, ordered: false }, parts: [{ text: 'South' }] },
        { quote: true, parts: [{ text: 'Quoted.' }] },
        {
          rows: [
            ['Date', 'What'],
            ['May', 'North'],
          ],
          more: 0,
        },
      ],
      more: 0,
    });
  });

  it('shows what goes', async () => {
    expect(await seen({ op: 'delete', section: 'Goals' })).toEqual({
      marked: [
        [{ text: 'Goals', how: 'gone' }],
        [{ text: 'We will open two shops. They  are small.', how: 'gone' }],
        [{ text: 'North by May', how: 'gone' }],
        [{ text: 'South by June', how: 'gone' }],
      ],
      more: 0,
    });
    // Its line has all the words already.
    expect(await seen({ op: 'delete', p: 4 })).toBeUndefined();
  });

  it('needs none where the line says it all', async () => {
    expect(await seen({ op: 'comment', p: 7, on: '14 days', text: 'Why?' })).toBeUndefined();
    expect(await seen({ op: 'style', p: 3, style: 'Heading 2' })).toBeUndefined();
  });
});

describe('what else a turn says', () => {
  it('says why an answer went back', () => {
    const back = (...why: Why[]) => stepText({ kind: 'returned', why });
    expect(back('elsewhere', 'misfit')).toBe(
      'Thought again: it changed what wasn’t meant; its texts were for other paragraphs',
    );
    expect(back('place')).toBe('Thought again: it wasn’t where it was to be');
  });

  it('tells its steps', () => {
    expect(stepText({ kind: 'read', paragraphs: 41, words: 1234 })).toBe(
      'Read 41 paragraphs, 1,234 words',
    );
    expect(
      stepText({ kind: 'read', paragraphs: 41, words: 1234, selected: { from: 3, to: 4 } }),
    ).toBe('Read 41 paragraphs, 1,234 words; ¶3–¶4 selected');
    expect(stepText({ kind: 'read', paragraphs: 2, words: 30, only: true })).toBe(
      'Read only the selected text, 30 words',
    );
    expect(stepText({ kind: 'part', part: 2, parts: 5 })).toBe('Went on to part 2 of about 5');
    expect(stepText({ kind: 'returned', why: ['cannot', 'lost'], figures: ['14'] })).toBe(
      'Thought again: something can’t be done; 14 would get lost',
    );
    expect(stepText({ kind: 'made', changes: 3, issues: 0 })).toBe(
      'Made 3 changes and checked the result: nothing looks wrong',
    );
    expect(stepText({ kind: 'made', changes: 1, issues: 2 })).toBe(
      'Made 1 change and checked the result: 2 things look wrong',
    );
    setUiLanguage('zh-CN');
    expect(stepText({ kind: 'read', paragraphs: 41, words: 1234 })).toBe('读了 41 段，1,234 字');
    expect(stepText({ kind: 'made', changes: 3, issues: 0 })).toBe(
      '做了 3 项改动，检查结果：没有发现问题',
    );
  });

  it('says what it is doing', () => {
    expect(phaseLabel({ phase: 'reading' })).toBe('Reading the document');
    expect(phaseLabel({ phase: 'thinking', part: { part: 2, parts: 5 } })).toBe(
      'Thinking, part 2 of about 5',
    );
    expect(phaseLabel({ phase: 'changing', progress: { done: 2, all: 7 } })).toBe(
      'Making change 3 of 7',
    );
  });

  it('names what doesn’t look right', () => {
    expect(issueText({ kind: 'flaw', at: 12, words: 'the the' })).toBe('¶12 has “the the”');
    expect(issueText({ kind: 'term', from: 'client', at: [3, 4, 9] })).toBe(
      '“client” is still in ¶3–¶4, ¶9',
    );
    expect(issueText({ kind: 'numbers', at: [3], words: ['3'] })).toBe(
      'The numbers of the headings are out of order at ¶3',
    );
    expect(issueText({ kind: 'levels', at: [3], words: [] })).toBe(
      'A heading level is left out at ¶3',
    );
    expect(issueText({ kind: 'differs', at: 3, text: 'x' })).toBe(
      '¶3 doesn’t read as it was to. Please check it',
    );
  });

  it('says why it asks', () => {
    expect(whyAsked({ kind: 'question' })).toMatch(/^You asked a question/);
    expect(whyAsked({ kind: 'gone' })).toMatch(/didn’t ask to delete/);
    expect(whyAsked({ kind: 'unknown', figures: ['45', '7%'] })).toMatch(/^45, 7% are in none/);
    expect(whyAsked({ kind: 'settled', count: 3 })).toMatch(/^This would settle 3 tracked/);
  });

  it('says what wasn’t taken back', () => {
    expect(whatStays({ left: 1, stays: [] })).toBe('1 place was changed since and stays.');
    expect(whatStays({ left: 2, stays: ['settled'] })).toBe(
      '2 places were changed since and stay. Tracked changes that were accepted or rejected can’t be brought back.',
    );
  });
});
