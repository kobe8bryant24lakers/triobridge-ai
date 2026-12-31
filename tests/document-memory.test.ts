import { describe, expect, it } from 'vitest';
import { MemoryDocument } from '../src/document/memory';
import { HAS_OBJECTS, LOCKED, OTHER_DOCUMENT, PARAGRAPH_CHANGED } from '../src/document/messages';
import { carry, documentWith, textsOf } from './helpers/document';

const plan = (more = {}) =>
  documentWith(
    [
      '# Plan',
      'We will open two shops.',
      '- North',
      '- South',
      [
        ['Goal', 'Owner'],
        ['Lease', 'Ann'],
      ],
      'The end.',
    ],
    more,
  );

describe('a document in memory', () => {
  it('says what is in it, table cells included', () => {
    const { paragraphs, tables, selected } = plan().info();
    expect(
      paragraphs.map(({ text, key, level, item, cell }) => [text, key, level, item?.sign, cell]),
    ).toEqual([
      ['Plan', 'heading 1', 1, undefined, undefined],
      ['We will open two shops.', 'normal', undefined, undefined, undefined],
      ['North', 'normal', undefined, '•', undefined],
      ['South', 'normal', undefined, '•', undefined],
      ['Goal', 'normal', undefined, undefined, { table: 1, row: 1, column: 1 }],
      ['Owner', 'normal', undefined, undefined, { table: 1, row: 1, column: 2 }],
      ['Lease', 'normal', undefined, undefined, { table: 1, row: 2, column: 1 }],
      ['Ann', 'normal', undefined, undefined, { table: 1, row: 2, column: 2 }],
      ['The end.', 'normal', undefined, undefined, undefined],
    ]);
    expect(tables).toEqual([{ rows: 2, columns: 2, header: true }]);
    expect(selected).toEqual({ from: { at: 1, offset: 0 }, to: { at: 1, offset: 0 } });
  });

  it('calls styles as Word does in the language it is in', () => {
    const doc = documentWith(['# 目标', '正文'], { language: 'zh' });
    expect(doc.info().paragraphs.map(({ style, key }) => [style, key])).toEqual([
      ['标题 1', 'heading 1'],
      ['正文', 'normal'],
    ]);
  });

  it('marks changed words, which can be rejected or accepted', async () => {
    const doc = plan();
    const was = 'We will open two shops.';
    const step = { do: 'words' as const, at: 2, was, edits: [{ from: 13, to: 16, text: 'three' }] };
    await carry(doc, [step]);
    expect(textsOf(doc)[1]).toBe('We will open three shops.');
    expect(doc.info()).toMatchObject({ tracked: 2 });
    expect(doc.markup(2)).toBe('We will open [-two-][+three+] shops.');
    expect(await carry(doc, [{ do: 'tracked', at: 2, count: 1 }])).toEqual([
      {
        tracked: [
          { kind: 'deleted', text: 'two', author: 'You' },
          { kind: 'added', text: 'three', author: 'You' },
        ],
      },
    ]);
    await carry(doc, [{ do: 'settle', at: 2, count: 1, how: 'reject' }]);
    expect([textsOf(doc)[1], doc.info().tracked]).toEqual([was, 0]);
    await carry(doc, [step, { do: 'settle', at: 2, count: 1, how: 'accept' }]);
    expect([doc.markup(2), doc.info().tracked]).toEqual(['We will open three shops.', 0]);
    // Without Track Changes nothing is marked.
    const other = plan();
    await carry(other, [step], false);
    expect([other.markup(2), other.info().tracked]).toEqual(['We will open three shops.', 0]);
  });

  it('gives new words the look of those they take the place of, and leaves the others alone', async () => {
    const doc = documentWith([
      {
        parts: [
          { text: 'Pay ' },
          { text: 'thirty days', look: { bold: true } },
          { text: ' later.' },
        ],
      },
    ]);
    const was = 'Pay thirty days later.';
    await carry(
      doc,
      [{ do: 'words', at: 1, was, edits: [{ from: 4, to: 10, text: 'sixty' }] }],
      false,
    );
    expect(doc.partsAt(1)).toEqual([
      { text: 'Pay ' },
      { text: 'sixty days', look: { bold: true } },
      { text: ' later.' },
    ]);
  });

  it('adds paragraphs beside others, and beside a table when one of its cells is named', async () => {
    const doc = plan();
    const add = (at: number, side: 'before' | 'after', was: string, text: string) => ({
      ...{ do: 'add' as const, at, side, was },
      paragraphs: [{ parts: [{ text }], style: { key: 'normal' as const } }],
    });
    await carry(doc, [
      add(1, 'before', 'Plan', 'Top'),
      add(3, 'after', 'We will open two shops.', 'Below'),
      add(7, 'after', 'Goal', 'Under the table'),
    ]);
    expect(textsOf(doc)).toEqual([
      ...['Top', 'Plan', 'We will open two shops.', 'Below', 'North', 'South'],
      ...['Goal', 'Owner', 'Lease', 'Ann', 'Under the table', 'The end.'],
    ]);
    expect(doc.info().tracked).toBe(3);
    await carry(doc, [{ do: 'settle', at: 1, count: 12, how: 'reject' }]);
    expect(textsOf(doc)).toEqual(textsOf(plan()));
  });

  it('takes paragraphs out: they are gone for the reader, and come back when that is rejected', async () => {
    const doc = plan();
    await carry(doc, [{ do: 'remove', at: 3, was: ['North', 'South'] }]);
    expect(textsOf(doc).slice(1, 4)).toEqual(['We will open two shops.', 'Goal', 'Owner']);
    // What is deleted is right before the paragraph that has this number now.
    const gap = { at: 3, count: 0 };
    expect(await carry(doc, [{ do: 'tracked', ...gap }])).toEqual([
      { tracked: [{ kind: 'deleted', text: 'North\nSouth', author: 'You' }] },
    ]);
    expect((await carry(doc, [{ do: 'tracked', at: 2, count: 2 }]))[0].tracked).toHaveLength(1);
    expect((await carry(doc, [{ do: 'tracked', at: 2, count: 1 }]))[0].tracked).toEqual([]);
    await carry(doc, [{ do: 'settle', ...gap, how: 'reject' }]);
    expect(textsOf(doc)).toEqual(textsOf(plan()));
    expect(doc.info().paragraphs[2].item?.sign).toBe('•');
    // Every document has at least one paragraph.
    const single = documentWith(['Only']);
    await carry(single, [{ do: 'remove', at: 1, was: ['Only'] }], false);
    expect(textsOf(single)).toEqual(['']);
  });

  it('keeps what somebody else had changed before', async () => {
    const doc = plan({ author: 'Ben' });
    const was = 'The end.';
    await carry(doc, [{ do: 'words', at: 9, was, edits: [{ from: 4, to: 7, text: 'finish' }] }]);
    const [{ tracked: before }] = await carry(doc, [{ do: 'tracked', at: 9, count: 1 }]);
    await carry(doc, [
      { do: 'words', at: 9, was: 'The finish.', edits: [{ from: 0, to: 3, text: 'A' }] },
    ]);
    expect(doc.markup(9)).toBe('[-The-][+A+] [-end-][+finish+].');
    await carry(doc, [{ do: 'settle', at: 9, count: 1, how: 'reject', keep: before }]);
    expect(doc.markup(9)).toBe('The [-end-][+finish+].');
  });

  it('gives paragraphs and words another look, which can be rejected as well', async () => {
    const doc = plan();
    await carry(doc, [
      { do: 'dress', at: 2, was: 'We will open two shops.', style: { key: 'heading 2' } },
      { do: 'dress', at: 9, was: 'The end.', look: { bold: true }, part: { from: 4, to: 7 } },
      { do: 'dress', at: 3, was: 'North', item: null, look: { align: 'center' } },
    ]);
    const [, two, three] = doc.info().paragraphs;
    expect([two.level, three.item, three.look.align]).toEqual([2, undefined, 'center']);
    expect(doc.partsAt(9)).toEqual([
      { text: 'The ' },
      { text: 'end', look: { bold: true } },
      { text: '.' },
    ]);
    // Bold in a part only: the paragraph as a whole has no one answer.
    expect(doc.info().paragraphs[8].look.bold).toBeUndefined();
    expect(doc.info().tracked).toBe(3);
    await carry(doc, [{ do: 'settle', at: 1, count: 9, how: 'reject' }]);
    expect(doc.info()).toEqual({ ...plan().info(), id: doc.info().id });
  });

  it('leaves words alone that have a footnote between them, and documents that are locked', async () => {
    const doc = documentWith([
      { parts: [{ text: 'Sales grew' }, { text: '\u0002', object: true }, { text: ' in May.' }] },
    ]);
    const was = 'Sales grew\u0002 in May.';
    const words = (from: number, to: number, text: string) => ({
      ...{ do: 'words' as const, at: 1, was },
      edits: [{ from, to, text }],
    });
    await expect(carry(doc, [words(6, 14, 'fell in')])).rejects.toThrow(HAS_OBJECTS);
    await carry(doc, [words(6, 10, 'fell')]);
    expect(textsOf(doc)).toEqual(['Sales fell\u0002 in May.']);
    const locked = documentWith(['A'], { locked: true });
    await expect(carry(locked, [{ do: 'remove', at: 1, was: ['A'] }])).rejects.toThrow(LOCKED);
  });

  it('counts the lines of a numbered list', async () => {
    const doc = documentWith(['1. One', '1. Two', '- A', 'Text', '1. Again']);
    const signs = () => doc.info().paragraphs.map(({ item }) => item?.sign);
    expect(signs()).toEqual(['1.', '2.', '•', undefined, '1.']);
    const item = { depth: 0, ordered: true };
    await carry(doc, [
      { do: 'dress', at: 4, was: 'Text', item: { ...item, first: true } },
      { do: 'dress', at: 5, was: 'Again', item },
    ]);
    expect(signs()).toEqual(['1.', '2.', '•', '1.', '2.']);
  });

  it('moves paragraphs', async () => {
    const doc = documentWith(['A', 'B', 'C', 'D']);
    await carry(doc, [{ do: 'move', at: 2, was: ['B', 'C'], to: 4, side: 'after', beside: 'D' }]);
    expect(textsOf(doc)).toEqual(['A', 'D', 'B', 'C']);
    await carry(doc, [{ do: 'settle', at: 1, count: 4, how: 'reject' }]);
    expect(textsOf(doc)).toEqual(['A', 'B', 'C', 'D']);
  });

  it('makes tables, and more or fewer rows and columns of them', async () => {
    const doc = plan();
    await carry(doc, [
      { do: 'addRows', table: 1, at: 2, side: 'after', rows: [['Staff', 'Ben']] },
      { do: 'addColumn', table: 1, at: 2, side: 'after', cells: ['Due', 'May', 'June'] },
      { do: 'removeRows', table: 1, at: 2, count: 1 },
      { do: 'removeColumn', table: 1, at: 1 },
    ]);
    expect(doc.info().tables[0]).toMatchObject({ rows: 2, columns: 2 });
    expect(doc.tableTexts(1)).toEqual([
      ['Owner', 'Due'],
      ['Ben', 'June'],
    ]);
    const rows = [
      ['a', 'b'],
      ['1', '2'],
    ];
    await carry(doc, [{ do: 'addTable', at: 1, side: 'after', was: 'Plan', rows }], false);
    expect([doc.info().tables.length, doc.tableTexts(1)]).toEqual([2, rows]);
    await carry(doc, [{ do: 'removeTable', table: 1 }], false);
    expect(doc.tableTexts(1)[0]).toEqual(['Owner', 'Due']);
  });

  it('has comments, with answers', async () => {
    const doc = plan();
    const part = { from: 13, to: 22 };
    const [{ id }] = await carry(doc, [
      { do: 'comment', at: 2, was: 'We will open two shops.', part, text: 'Which ones?' },
    ]);
    await carry(doc, [
      { do: 'reply', id: id!, text: 'North and South.' },
      { do: 'resolve', id: id!, on: true },
    ]);
    expect(doc.info().comments).toEqual([
      {
        ...{ id, at: 2, on: 'two shops', text: 'Which ones?', author: 'You', resolved: true },
        replies: [{ author: 'You', text: 'North and South.' }],
      },
    ]);
    await carry(doc, [{ do: 'uncomment', id: id! }]);
    expect(doc.info().comments).toEqual([]);
  });

  it('can be made of what was read, and knows its paragraphs again wherever they are', async () => {
    const own = documentWith(
      [
        { text: '目标', style: 'heading 1', look: { color: '#008000' } },
        '- 北方',
        { parts: [{ text: '很' }, { text: '重要', look: { bold: true } }] },
        [
          ['甲', '乙'],
          ['丙', '丁'],
        ],
        { text: '条款', style: '合同条款' },
        '1. 一',
        '1. 二',
      ],
      { language: 'zh', name: '计划.docx' },
    );
    const { id: _, ...info } = own.info();
    const copy = MemoryDocument.of(own.info());
    expect(copy.info()).toMatchObject(info);
    expect(copy.ids()).toEqual(Array.from({ length: 10 }, (_one, i) => `p${i + 1}`));
    await carry(
      copy,
      [
        { do: 'move', at: 9, was: ['一', '二'], to: 1, side: 'after', beside: '目标' },
        { do: 'remove', at: 4, was: ['北方'] },
        {
          ...{ do: 'add', at: 1, side: 'before', was: '目标' },
          paragraphs: [{ parts: [{ text: '新' }], style: { key: 'heading 1' } }],
        },
        { do: 'addRows', table: 1, at: 1, side: 'after', rows: [['x', 'y']] },
      ],
      false,
    );
    expect(copy.ids()).toEqual([
      ...['n1', 'p1', 'p9', 'p10', 'p3', 'p4', 'p5', 'n2', 'n3', 'p6', 'p7', 'p8'],
    ]);
    // A heading that is new looks like those of its style that are there.
    expect(copy.info().paragraphs[0]).toMatchObject({
      style: '标题 1',
      look: { color: '#008000' },
    });
    // What differed within a paragraph isn't known, and stays so.
    expect(copy.info().paragraphs[4].look.bold).toBeUndefined();
  });

  it('refuses a step whose paragraph reads otherwise by now, after doing those before it', async () => {
    const doc = plan();
    const { id } = doc.info();
    const result = await doc.run(
      [
        { do: 'words', at: 1, was: 'Plan', edits: [{ from: 0, to: 4, text: 'Aim' }] },
        { do: 'words', at: 2, was: 'Something else', edits: [] },
        { do: 'remove', at: 3, was: ['North'] },
      ],
      id,
      true,
    );
    expect(result).toEqual({ replies: [{}], failed: PARAGRAPH_CHANGED });
    expect(textsOf(doc).slice(0, 3)).toEqual(['Aim', 'We will open two shops.', 'North']);
    expect(await doc.run([], 'another', true)).toEqual({ replies: [], failed: OTHER_DOCUMENT });
  });
});

describe('the selection', () => {
  it('stays on the words it is on, as in Word', async () => {
    const doc = documentWith(['# Terms', 'We open two shops soon.', 'The end.']);
    const text = 'We open two shops soon.';
    doc.selected = { from: { at: 2, offset: 8 }, to: { at: 2, offset: 17 } };
    await carry(doc, [
      {
        ...{ do: 'add', at: 1, side: 'before', was: 'Terms' },
        paragraphs: [{ parts: [{ text: 'Top' }], style: { key: 'normal' } }],
      },
      {
        ...{ do: 'words', at: 3, was: text },
        edits: [
          { from: 0, to: 2, text: 'All of us' },
          { from: 8, to: 11, text: 'three' },
        ],
      },
    ]);
    expect(doc.selected).toEqual({ from: { at: 3, offset: 15 }, to: { at: 3, offset: 26 } });
    await carry(doc, [{ do: 'remove', at: 3, was: ['All of us open three shops soon.'] }]);
    expect(doc.selected).toEqual({ from: { at: 3, offset: 0 }, to: { at: 3, offset: 0 } });
  });
});
