import { describe, expect, it } from 'vitest';
import type { Given, MemoryDocument } from '../src/document/memory';
import { asked, carry, change, documentWith, textsOf } from './helpers/document';

const long = 'This paragraph has quite a few words in it, as the text of a document does.';
const plan = (): MemoryDocument =>
  documentWith([
    { text: 'Operating plan', style: 'title' },
    '# Goals',
    'We will open two shops. The shops are small.',
    '- North by May',
    '- South by June',
    '# Budget',
    long,
    [
      ['Item', 'Owner', 'Cost'],
      ['Rent', 'Ann', '1,200'],
      ['Staff', 'Ben', '3,400'],
    ],
    'The end.',
  ]);
const refused = async (doc: MemoryDocument, ...operations: object[]) =>
  (await asked(doc, operations)).refused;

describe('other words', () => {
  it('changes some words of a paragraph', async () => {
    const doc = plan();
    const { changes } = await change(doc, [
      { op: 'edit', p: 3, find: 'two shops', with: 'three shops' },
      { op: 'edit', p: '¶7', find: 'quite a few', with: 'many' },
    ]);
    expect(textsOf(doc)[2]).toBe('We will open three shops. The shops are small.');
    expect(textsOf(doc)[6]).toBe(long.replace('quite a few', 'many'));
    expect(changes[0]).toMatchObject({
      ...{ id: 'c1', op: 0, kind: 'words', what: 'edit' },
      texts: [{ id: 'p3', was: 'We will open two shops. The shops are small.' }],
    });
    // Only the word that differs is written.
    expect(changes[0].steps).toEqual([
      {
        ...{ do: 'words', at: 3, was: 'We will open two shops. The shops are small.' },
        edits: [{ from: 13, to: 16, text: 'three' }],
      },
    ]);
  });

  it('finds words however their quotes and spaces are written, and in the paragraph they are in', async () => {
    const doc = documentWith(['He said “don’t” twice\u00a0today.', 'Another one.', '第三段。']);
    await change(doc, [
      { op: 'edit', p: 1, find: '"don\'t" twice today', with: '“never” once' },
      // Models miscount: these words are in one paragraph only.
      { op: 'edit', p: 3, find: 'Another', with: 'One more' },
    ]);
    expect(textsOf(doc)).toEqual(['He said “never” once.', 'One more one.', '第三段。']);
  });

  it('says what it can’t find, or finds several times', async () => {
    const doc = plan();
    expect(
      await refused(
        doc,
        { op: 'edit', p: 3, find: 'four shops', with: 'five' },
        { op: 'edit', p: 3, find: 'shops', with: 'stores' },
        { op: 'edit', p: 99, find: 'a', with: 'b' },
        { op: 'edit', p: 3, find: 'two', with: 'two' },
        { op: 'dance', p: 3 },
      ),
    ).toEqual([
      '1 edit: ¶3 doesn’t have “four shops”. It reads: “We will open two shops. The shops are small.”',
      '2 edit: “shops” is 2 times in ¶3. Give more of the words around it, or "all":true.',
      '3 edit: there is no ¶99. The document has ¶1–¶17.',
      '5 dance: there is no such operation.',
    ]);
    // What is like that already is no mistake.
    expect((await asked(doc, [{ op: 'edit', p: 3, find: 'two', with: 'two' }])).same).toBe(1);
    await change(doc, [{ op: 'edit', p: 3, find: 'shops', with: 'stores', all: true }]);
    expect(textsOf(doc)[2]).toBe('We will open two stores. The stores are small.');
  });

  it('writes a paragraph anew and changes only what differs, several with a line for each', async () => {
    const doc = plan();
    const { changes } = await change(doc, [
      { op: 'rewrite', p: 3, text: 'We will open two small shops.' },
      { op: 'rewrite', p: '4-5', text: '- North by April\n- South by June' },
    ]);
    expect(textsOf(doc).slice(2, 5)).toEqual([
      ...['We will open two small shops.', 'North by April', 'South by June'],
    ]);
    expect(changes[1]).toMatchObject({ kind: 'words', what: 'rewrite', texts: [{ id: 'p4' }] });
    // More lines are new paragraphs, and fewer take the others out.
    await change(doc, [{ op: 'rewrite', p: 3, text: 'One.\n\nTwo.' }]);
    expect(textsOf(doc).slice(2, 5)).toEqual(['One.', 'Two.', 'North by April']);
    await change(doc, [{ op: 'rewrite', p: '3-4', text: 'Both.' }]);
    expect(textsOf(doc).slice(2, 4)).toEqual(['Both.', 'North by April']);
  });

  it('writes what comes after a heading or a title as text, and headings as such', async () => {
    const doc = plan();
    await change(doc, [
      { op: 'rewrite', p: 1, text: '# Operating plan 2027\n\nIt is about two shops.' },
      { op: 'rewrite', p: 7, text: 'Money is short.\n\n## Costs\n\n- Rent\n- Staff' },
    ]);
    const { paragraphs } = doc.info();
    expect(paragraphs.slice(0, 2).map(({ key, text }) => [key, text])).toEqual([
      ['title', 'Operating plan 2027'],
      ['normal', 'It is about two shops.'],
    ]);
    expect(
      paragraphs.slice(7, 12).map(({ level, item, text }) => [level, item?.sign, text]),
    ).toEqual([
      [undefined, undefined, 'Money is short.'],
      [2, undefined, 'Costs'],
      [undefined, '•', 'Rent'],
      [undefined, '•', 'Staff'],
      [undefined, undefined, 'Item'],
    ]);
  });

  it('takes a paragraph out whose new text is that of the next one', async () => {
    const doc = documentWith(['Dear Ann,', 'We are late.', 'We are sorry.', 'Hausmann GmbH']);
    // The first text has the second paragraph in it, and all others are one too early.
    const { changes } = await change(doc, [
      { op: 'rewrite', p: 1, text: 'Dear Ann,\n\nWe are a little late.' },
      { op: 'rewrite', p: 2, text: 'We are very sorry.' },
      { op: 'rewrite', p: 3, text: 'Hausmann GmbH' },
    ]);
    expect(textsOf(doc)).toEqual([
      ...['Dear Ann,', 'We are a little late.', 'We are very sorry.', 'Hausmann GmbH'],
    ]);
    expect(changes[2]).toMatchObject({ kind: 'remove', texts: ['We are sorry.'] });
  });

  it('puts text of another form in the place of what it is about', async () => {
    const notes = ['- lease signed, 84 sqm', '- hiring: 5 of 12', '- next meeting 23 march'];
    const text =
      '# Minutes\n\n**Date:** 9 March\n\n## Decisions\n\n- The lease is signed.\n\n| Owner | Task |\n| --- | --- |\n| Ben | Hire 7 |';
    const doc = documentWith(['Before.', ...notes, 'After.']);
    const { changes } = await change(doc, [{ op: 'rewrite', p: '2-4', text }]);
    const { paragraphs } = doc.info();
    expect(
      paragraphs.map(({ level, item, cell, text: own }) => [
        level ?? (item ? '•' : cell ? '|' : ''),
        own,
      ]),
    ).toEqual([
      ['', 'Before.'],
      [1, 'Minutes'],
      ['', 'Date: 9 March'],
      [2, 'Decisions'],
      ['•', 'The lease is signed.'],
      ...['Owner', 'Task', 'Ben', 'Hire 7'].map((own) => ['|', own]),
      ['', 'After.'],
    ]);
    expect(changes.map(({ kind, op }) => [kind, op])).toEqual([
      ['add', 0],
      ['remove', 0],
    ]);
    // One paragraph keeps its first line, and the rest comes after it.
    const single = documentWith(['We need two people.', 'After.']);
    await change(single, [
      { op: 'rewrite', p: 1, text: 'We need:\n\n| Who | When |\n| --- | --- |\n| Ann | May |' },
    ]);
    expect(textsOf(single)).toEqual(['We need:', 'Who', 'When', 'Ann', 'May', 'After.']);
  });

  it('makes a paragraph a list that is written anew as one', async () => {
    const items = (doc: MemoryDocument) =>
      doc.info().paragraphs.map(({ text, item }) => (item ? `${item.sign} ${text}` : text));
    const doc = documentWith([long, 'After it.']);
    const { changes } = await change(doc, [
      { op: 'rewrite', p: 1, text: '- One shop\n- Two people\n- Three months' },
      // Models like to say it once more.
      { op: 'list', p: 1, kind: 'bullets' },
    ]);
    expect(items(doc)).toEqual(['• One shop', '• Two people', '• Three months', 'After it.']);
    expect(new Set(changes.map(({ op }) => op))).toEqual(new Set([0]));
    const numbers = documentWith([long, long]);
    await change(numbers, [{ op: 'rewrite', p: '1-2', text: '1. One\n2. Two\n3. Three' }]);
    expect(items(numbers)).toEqual(['1. One', '2. Two', '3. Three']);
    // A sign that is typed there stays typed, and one line is no list.
    const typed = documentWith([{ text: '- One shop' }, { text: '- Two people' }]);
    await change(typed, [{ op: 'rewrite', p: '1-2', text: '- One shop\n- Three people' }]);
    expect(items(typed)).toEqual(['- One shop', '- Three people']);
    const single = documentWith([long]);
    await change(single, [{ op: 'rewrite', p: 1, text: '- 5 degrees is too cold.' }]);
    expect(items(single)).toEqual(['- 5 degrees is too cold.']);
  });

  it('takes the marks of the listing for what they are', async () => {
    const doc = plan();
    await change(doc, [
      { op: 'edit', p: 2, find: '# Goals', with: '# Aims' },
      { op: 'edit', p: 4, find: '- North by May', with: '- North by April' },
      { op: 'edit', p: 3, find: '¶3 We will open', with: 'We open' },
    ]);
    expect(textsOf(doc).slice(1, 4)).toEqual([
      ...['Aims', 'We open two shops. The shops are small.', 'North by April'],
    ]);
  });

  it('makes words bold that are marked so, unless the text has such marks itself', async () => {
    const doc = documentWith(['Pay within 30 days.', 'x ** y']);
    await change(doc, [
      { op: 'rewrite', p: 1, text: 'Pay **within 14 days**.' },
      { op: 'rewrite', p: 2, text: 'x ** y ** z' },
    ]);
    expect(doc.partsAt(1)).toEqual([
      { text: 'Pay ' },
      { text: 'within 14 days', look: { bold: true } },
      { text: '.' },
    ]);
    expect(textsOf(doc)[1]).toBe('x ** y ** z');
  });

  it('replaces a term everywhere, in tables and headings as well', async () => {
    const doc = documentWith([
      '# 客户须知',
      '客户请使用客户端。',
      [
        ['客户', '数量'],
        ['甲', '3'],
      ],
      '没有别的。',
    ]);
    const { changes } = await change(doc, [
      { op: 'replace', find: '客户', with: '用户', except: ['客户端'] },
    ]);
    expect(textsOf(doc)).toEqual([
      '用户须知',
      '用户请使用客户端。',
      '用户',
      '数量',
      '甲',
      '3',
      '没有别的。',
    ]);
    expect(changes).toHaveLength(1);
    expect(changes[0]).toMatchObject({
      what: 'replace',
      term: { from: '客户', to: '用户', count: 3 },
    });
    expect(await refused(doc, { op: 'replace', find: '客户方', with: '甲方' })).toEqual([
      '1 replace: “客户方” is nowhere in the document.',
    ]);
    // Only in some paragraphs, and several ways to write it at once.
    const mail = documentWith(['An e-mail.', 'E-mail us, or email.', 'e-mail']);
    await change(mail, [{ op: 'replace', find: ['e-mail', 'E-mail'], with: 'email', in: '1-2' }]);
    expect(textsOf(mail)).toEqual(['An email.', 'Email us, or email.', 'e-mail']);
  });

  it('tidies all paragraphs, or some, and what is asked for only', async () => {
    const messy = () =>
      documentWith(['In the  the end , yes.', '', '', 'Fine.', '做为代表,出席会议.']);
    const doc = messy();
    const { changes } = await change(doc, [{ op: 'tidy' }]);
    expect(textsOf(doc)).toEqual(['In the end, yes.', 'Fine.', '作为代表，出席会议。']);
    expect(changes.map(({ kind }) => kind)).toEqual(['words', 'remove']);
    const some = messy();
    await change(some, [{ op: 'tidy', p: 1, do: ['spaces'] }]);
    expect(textsOf(some)[0]).toBe('In the the end, yes.');
    const typed = documentWith([
      long,
      { text: '- one' },
      { text: '- two' },
      { text: '1) a' },
      { text: '2) b' },
    ]);
    await change(typed, [{ op: 'tidy', do: ['lists'] }]);
    expect(typed.info().paragraphs.map(({ text, item }) => [text, item?.sign])).toEqual([
      [long, undefined],
      ...[
        ['one', '•'],
        ['two', '•'],
        ['a', '1.'],
        ['b', '2.'],
      ],
    ]);
    expect((await asked(plan(), [{ op: 'tidy' }])).same).toBe(1);
  });

  it('knows what is to be tidied by other names', async () => {
    const doc = documentWith(['In  the the end .', '', 'Fine.', '', '', 'Yes.']);
    await change(doc, [{ op: 'tidy', do: ['empty paragraphs', 'double spaces'] }]);
    expect(textsOf(doc)).toEqual(['In the the end.', 'Fine.', 'Yes.']);
    await change(doc, [{ op: 'tidy', do: 'repeated words, punctuation' }]);
    expect(textsOf(doc)[0]).toBe('In the end.');
    const blank = documentWith(['A.', '', 'B.']);
    await change(blank, [{ op: 'tidy', do: '空行' }]);
    expect(textsOf(blank)).toEqual(['A.', 'B.']);
  });

  it('puts numbers of headings in order that are only bold text', async () => {
    const bold = (text: string): Given => ({ text, look: { bold: true } });
    const doc = documentWith([bold('一、甲'), long, bold('二、乙'), long, bold('四、丙'), long]);
    await change(doc, [{ op: 'renumber' }]);
    expect(textsOf(doc)[4]).toBe('三、丙');
  });

  it('puts typed numbers of headings in order', async () => {
    const doc = documentWith(['# 1. Plan', '## 1.1 Goals', '## 1.3 Shops', '# 3. Budget']);
    await change(doc, [{ op: 'renumber' }]);
    expect(textsOf(doc)).toEqual(['1. Plan', '1.1 Goals', '1.2 Shops', '2. Budget']);
  });
});

describe('paragraphs that come, go and move', () => {
  it('puts new ones where they are wanted, looking like those that are there', async () => {
    const doc = documentWith([
      { text: 'Plan', style: 'title' },
      { text: 'Goals', style: 'heading 1', look: { color: '#008000' } },
      { text: long, look: { font: 'Arial', size: 10 } },
      { text: 'one', item: { depth: 0, ordered: false } },
    ]);
    const { changes } = await change(doc, [
      { op: 'insert', after: 1, text: '# Summary\n\nWe **grow**.\n\n- two' },
    ]);
    const { paragraphs } = doc.info();
    expect(paragraphs.map(({ text }) => text)).toEqual([
      'Plan',
      'Summary',
      'We grow.',
      'two',
      'Goals',
      long,
      'one',
    ]);
    expect(paragraphs[1]).toMatchObject({ level: 1, look: { color: '#008000' } });
    expect(paragraphs[2]).toMatchObject({ key: 'normal', look: { font: 'Arial', size: 10 } });
    expect(paragraphs[3].item).toMatchObject({ depth: 0, ordered: false });
    expect(doc.partsAt(3)[1]).toMatchObject({ text: 'grow', look: { bold: true } });
    expect(changes[0]).toMatchObject({ kind: 'add', ids: ['n1', 'n2', 'n3'] });
  });

  it('makes the first list of plain text, as Word’s buttons do', async () => {
    const doc = documentWith(['Plan', long]);
    await change(doc, [{ op: 'insert', after: 2, text: '1. one\n2. two' }]);
    // Its styles for lists have no levels, and count on from one list to the next.
    expect(doc.info().paragraphs.slice(2)).toMatchObject([
      { text: 'one', key: 'normal', item: { depth: 0, ordered: true, sign: '1.' } },
      { text: 'two', key: 'normal', item: { depth: 0, ordered: true, sign: '2.' } },
    ]);
  });

  it('knows the start and the end, and what is before a paragraph', async () => {
    const doc = documentWith(['A', 'B']);
    await change(doc, [
      { op: 'insert', at: 'start', text: 'First' },
      { op: 'insert', before: 2, text: 'Between' },
      { op: 'insert', at: 'end', text: 'Last' },
      { op: 'insert', after: 1, text: 'After A' },
    ]);
    expect(textsOf(doc)).toEqual(['First', 'A', 'After A', 'Between', 'B', 'Last']);
  });

  it('writes tables, and what comes after them', async () => {
    const doc = documentWith(['Before', 'After']);
    await change(doc, [
      {
        op: 'insert',
        after: 1,
        text: 'Owners:\n\n| Goal | Owner |\n| --- | --- |\n| Lease | Ann |\n\nThat is all.',
      },
    ]);
    expect(textsOf(doc)).toEqual([
      'Before',
      'Owners:',
      'Goal',
      'Owner',
      'Lease',
      'Ann',
      'That is all.',
      'After',
    ]);
    expect(doc.tableTexts(1)).toEqual([
      ['Goal', 'Owner'],
      ['Lease', 'Ann'],
    ]);
  });

  it('fills an empty document, and takes the place of the empty paragraph with the cursor', async () => {
    const blank = documentWith(['']);
    await change(blank, [{ op: 'insert', at: 'end', text: '# Letter\n\nDear Ann,' }]);
    expect(textsOf(blank)).toEqual(['Letter', 'Dear Ann,', '']);
    const doc = documentWith(['A', '', 'B']);
    const cursor = { at: 2, offset: 0 };
    doc.selected = { from: cursor, to: cursor };
    await change(doc, [{ op: 'insert', after: 2, text: 'New' }]);
    expect(textsOf(doc)).toEqual(['A', 'New', 'B']);
    // Without the cursor in it, it is there for the room.
    const spaced = documentWith(['A', '', 'B']);
    await change(spaced, [{ op: 'insert', after: 2, text: 'New' }]);
    expect(textsOf(spaced)).toEqual(['A', '', 'New', 'B']);
  });

  it('adds nothing that is there already, unless it is to be there twice', async () => {
    const doc = plan();
    const { same, refused: why } = await asked(doc, [
      { op: 'insert', after: 1, text: long },
      { op: 'insert', after: 1, text: `## Summary\n\n${long}` },
    ]);
    expect(same).toBe(1);
    expect(why).toEqual([
      '2 insert: most of this is there already, at ¶7. To change it use rewrite or edit, to move it move. If it is to be there twice, add "again":true.',
    ]);
    await change(doc, [{ op: 'insert', at: 'end', text: long, again: true }]);
    expect(textsOf(doc).filter((text) => text === long)).toHaveLength(2);
  });

  it('takes a line for a heading that has a number like the other headings', async () => {
    const bold = (text: string): Given => ({ text, look: { bold: true, size: 15 } });
    const doc = documentWith([bold('一、经营情况'), long, bold('二、主要工作'), long]);
    await change(doc, [{ op: 'insert', after: 4, text: '三、下月计划\n\n招聘四名夜班员工。' }]);
    const { paragraphs } = doc.info();
    expect(paragraphs[4].look).toMatchObject({ bold: true, size: 15 });
    expect(paragraphs[5].look).toMatchObject({ bold: false, size: 11 });
    const real = documentWith(['## 第一条 服务', long, '## 第二条 期限', long]);
    await change(real, [{ op: 'insert', after: 4, text: '第三条 费用\n\n每年 48,000 元。' }]);
    expect(real.info().paragraphs.map(({ level }) => level)).toEqual([
      ...[2, undefined, 2, undefined, 2, undefined],
    ]);
  });

  it('puts slips of form right in new text, unless the document has them everywhere', async () => {
    const own = '本次活动持续三天，具体流程如下。';
    const doc = documentWith([own, own, '# 时间']);
    await change(doc, [
      { op: 'insert', after: 3, text: '**上午**:免费试饮,仅限会员 。\n\n- 下午:剪彩' },
      { op: 'rewrite', p: 1, text: '活动持续三天,流程如下 。' },
    ]);
    expect(textsOf(doc)).toEqual([
      ...['活动持续三天，流程如下。', own, '时间', '上午：免费试饮，仅限会员。', '下午：剪彩'],
    ]);
    expect(doc.partsAt(4).map(({ text, look }) => [text, look?.bold ?? false])).toEqual([
      ['上午', true],
      ['：免费试饮，仅限会员。', false],
    ]);
    const half = documentWith(['本次活动持续三天,流程如下.', '时间:三天,地点:店内.', '# 时间']);
    await change(half, [{ op: 'insert', after: 3, text: '上午:免费试饮.' }]);
    expect(textsOf(half)[3]).toBe('上午:免费试饮.');
  });

  it('puts what is to be at the top behind the title, with a heading of its own', async () => {
    const title = { text: 'Operating plan', style: 'title' };
    const summary = `Executive summary\n\n${long}`;
    const heads = (doc: MemoryDocument) =>
      doc.info().paragraphs.map(({ key, text }) => [key, text.slice(0, 17)]);
    for (const place of [{ before: 1 }, { at: 'start' }]) {
      const doc = documentWith([title, '# Goals', 'Two shops.']);
      await change(doc, [{ op: 'insert', ...place, text: summary }]);
      expect(heads(doc)).toEqual([
        ['title', 'Operating plan'],
        ['heading 1', 'Executive summary'],
        ['normal', long.slice(0, 17)],
        ['heading 1', 'Goals'],
        ['normal', 'Two shops.'],
      ]);
    }
    // A letter has lines of its own at the beginning.
    const letter = documentWith(['']);
    const lines = 'Anna Berg\n\nDear tenants,\n\nThe heating is new.';
    await change(letter, [{ op: 'insert', at: 'start', text: lines }]);
    expect(heads(letter).slice(0, 3)).toEqual([
      ...[
        ['normal', 'Anna Berg'],
        ['normal', 'Dear tenants,'],
      ],
      ['normal', 'The heating is ne'],
    ]);
  });

  it('keeps tables apart: two that touch are one', async () => {
    const table = [
      ['a', 'b'],
      ['1', '2'],
    ];
    const markdown = '| x | y |\n| --- | --- |\n| 3 | 4 |';
    const shape = (doc: MemoryDocument) =>
      doc.info().paragraphs.map(({ text, cell }) => (cell ? `${cell.table}:${text}` : text));
    const after = documentWith(['Before.', table, 'After.']);
    await change(after, [{ op: 'insert', after: 1, text: markdown }]);
    expect(shape(after)).toEqual([
      ...['Before.', '1:x', '1:y', '1:3', '1:4', '', '2:a', '2:b', '2:1', '2:2', 'After.'],
    ]);
    const behind = documentWith(['Before.', table, 'After.']);
    await change(behind, [{ op: 'insert', after: 5, text: markdown }]);
    expect(shape(behind)).toEqual([
      ...['Before.', '1:a', '1:b', '1:1', '1:2', '', '2:x', '2:y', '2:3', '2:4', 'After.'],
    ]);
    // What stands between two of them leaves an empty line when it goes.
    const between = documentWith([table, '# Costs', 'Gone.', table, 'After.']);
    await change(between, [{ op: 'delete', p: '5-6' }]);
    expect(shape(between).slice(4, 6)).toEqual(['', '2:a']);
    expect(between.info().paragraphs[4].key).toBe('normal');
    const moved = documentWith([table, 'Goes.', table, 'After.']);
    await change(moved, [{ op: 'move', p: 5, after: 10 }]);
    expect(shape(moved).slice(4, 6)).toEqual(['', '2:a']);
    expect(shape(moved).slice(-2)).toEqual(['After.', 'Goes.']);
  });

  it('writes nothing twice that is there right before or behind', async () => {
    const doc = documentWith([
      '甲方应在收到发票后及时付款。',
      'Pay within 14 days of the invoice.',
    ]);
    await change(doc, [
      { op: 'edit', p: 1, find: '及时', with: '收到发票后 15 天内' },
      { op: 'edit', p: 2, find: '14 days', with: '21 days of the invoice' },
    ]);
    expect(textsOf(doc)).toEqual([
      ...['甲方应在收到发票后 15 天内付款。', 'Pay within 21 days of the invoice.'],
    ]);
  });

  it('gives new text a style that is named', async () => {
    const doc = documentWith(['Dear tenants,', long]);
    await change(doc, [
      { op: 'insert', at: 'start', text: '# The new heating', style: 'Title' },
      { op: 'insert', at: 'end', text: 'Well said.', style: 'Quote' },
    ]);
    const { paragraphs } = doc.info();
    expect(paragraphs.map(({ key }) => key)).toEqual(['title', 'normal', 'normal', 'quote']);
    expect(await refused(doc, { op: 'insert', at: 'end', text: 'x', style: 'Fancy' })).toHaveLength(
      1,
    );
  });

  it('doesn’t repeat a heading that is there', async () => {
    const doc = documentWith(['# Summary', '# Plan', long]);
    await change(doc, [{ op: 'insert', after: 1, text: '## Summary\nWe grow.' }]);
    expect(textsOf(doc)).toEqual(['Summary', 'We grow.', 'Plan', long]);
  });

  it('puts what is said to go into a table beside it', async () => {
    const doc = plan();
    await change(doc, [{ op: 'insert', after: 12, text: 'Under the table.' }]);
    expect(textsOf(doc).slice(-2)).toEqual(['Under the table.', 'The end.']);
  });

  it('takes out paragraphs, a section by its heading, and a table', async () => {
    const doc = plan();
    const { changes } = await change(doc, [
      { op: 'delete', p: 5 },
      { op: 'delete', section: 6 },
    ]);
    expect(textsOf(doc)).toEqual([
      ...[
        'Operating plan',
        'Goals',
        'We will open two shops. The shops are small.',
        'North by May',
      ],
    ]);
    expect(changes[1]).toMatchObject({ kind: 'remove', section: 'Budget', table: true });
    const other = plan();
    await change(other, [
      { op: 'delete', table: 1 },
      { op: 'delete', section: 'Goals' },
    ]);
    expect(textsOf(other)).toEqual(['Operating plan', 'Budget', long, 'The end.']);
    expect(await refused(plan(), { op: 'delete', p: 10 })).toEqual([
      '1 delete: ¶10 is a cell of table 1. Empty it with cells, or take its row out with rows.',
    ]);
  });

  it('moves paragraphs and sections, and keeps typed numbers in order', async () => {
    const doc = documentWith([
      ...['# 1. Goals', long, '# 2. Budget', 'Money.', '# 3. Risks', 'Rain.'],
    ]);
    const { changes } = await change(doc, [{ op: 'move', section: 5, before: 1 }]);
    expect(textsOf(doc)).toEqual(['1. Risks', 'Rain.', '2. Goals', long, '3. Budget', 'Money.']);
    expect(changes.map(({ kind, op }) => [kind, op])).toEqual([
      ['move', 0],
      ['words', 0],
    ]);
    expect(await refused(doc, { op: 'move', p: '1-2', after: 2 })).toEqual([
      '1 move: ¶2 is one of those that move. Name another place.',
    ]);
    // A new heading among numbered ones gets a number, and those after it another one.
    await change(doc, [{ op: 'insert', after: 2, text: '# Staff\n\nTen people.' }]);
    expect(textsOf(doc).filter((text) => /^\d/.test(text))).toEqual([
      ...['1. Risks', '2. Staff', '3. Goals', '4. Budget'],
    ]);
    // One before the first of them, such as a summary, has none.
    await change(doc, [{ op: 'insert', at: 'start', text: '# Summary\n\nAll is well.' }]);
    expect(textsOf(doc).slice(0, 3)).toEqual(['Summary', 'All is well.', '1. Risks']);
  });

  it('moves and takes out what is under a heading that is only bold text', async () => {
    const bold = (text: string): Given => ({ text, look: { bold: true } });
    const doc = () =>
      documentWith([
        bold('一、经营'),
        long,
        bold('二、问题'),
        long,
        bold('三、计划'),
        'Hire four.',
        long,
      ]);
    const moved = doc();
    const { changes } = await change(moved, [{ op: 'move', section: '计划', before: '问题' }]);
    expect(textsOf(moved)).toEqual([
      ...['一、经营', long, '二、计划', 'Hire four.', long, '三、问题', long],
    ]);
    expect(changes[0]).toMatchObject({ kind: 'move', section: '三、计划' });
    const less = doc();
    await change(less, [{ op: 'delete', section: 3 }]);
    expect(textsOf(less)).toEqual(['一、经营', long, '二、计划', 'Hire four.', long]);
  });

  it('works operations out one after the other, by the numbers the model was shown', async () => {
    const doc = documentWith(['A', 'B', 'C', 'D']);
    await change(doc, [
      { op: 'delete', p: 1 },
      { op: 'insert', after: 2, text: 'New' },
      { op: 'edit', p: 4, find: 'D', with: 'Last' },
      { op: 'edit', p: 2, find: 'B', with: 'First' },
    ]);
    expect(textsOf(doc)).toEqual(['First', 'New', 'C', 'Last']);
    expect(
      await refused(doc, { op: 'delete', p: 2 }, { op: 'edit', p: 2, find: 'New', with: 'x' }),
    ).toEqual(['2 edit: ¶2 is gone: an operation before this one deletes it.']);
  });
});

describe('how it looks', () => {
  it('gives styles by any of their names', async () => {
    const doc = documentWith(['Goals', long, 'Said.', { text: 'x', style: 'Clause' }], {
      language: 'en',
    });
    await change(doc, [
      { op: 'style', p: 1, style: 'Heading 2' },
      { op: 'style', p: 3, style: '引用' },
      { op: 'style', p: 2, style: 'clause' },
    ]);
    const { paragraphs } = doc.info();
    expect(paragraphs.map(({ style, level }) => [style, level])).toEqual([
      ['Heading 2', 2],
      ['Clause', undefined],
      ['Quote', undefined],
      ['Clause', undefined],
    ]);
    expect(await refused(doc, { op: 'style', p: 1, style: 'Fancy' })).toEqual([
      '1 style: there is no style “Fancy”. There are Normal, Title, Subtitle, Heading 1 to 9, Quote, Caption, List Bullet, List Number, Clause.',
    ]);
  });

  it('makes lists, takes signs away that were typed, and ends lists', async () => {
    const doc = documentWith([{ text: '- one' }, { text: '- two' }, 'three', '- four']);
    await change(doc, [
      { op: 'list', p: '1-3', kind: 'numbers' },
      { op: 'list', p: 4, kind: 'none' },
    ]);
    expect(doc.info().paragraphs.map(({ text, item }) => [text, item?.sign])).toEqual([
      ...[
        ['one', '1.'],
        ['two', '2.'],
        ['three', '3.'],
        ['four', undefined],
      ],
    ]);
  });

  it('formats paragraphs, or some words wherever they are', async () => {
    const doc = documentWith(['Pay 25% now.', 'The 25% is a deposit.', long]);
    const { changes } = await change(doc, [
      { op: 'format', on: '25%', bold: true, color: 'red' },
      { op: 'format', p: 3, align: 'center', size: 12, highlight: 'yellow' },
    ]);
    expect(doc.partsAt(1)[1]).toEqual({ text: '25%', look: { bold: true, color: '#C00000' } });
    expect(doc.partsAt(2)[1]).toEqual({ text: '25%', look: { bold: true, color: '#C00000' } });
    expect(doc.info().paragraphs[2].look).toMatchObject({
      align: 'center',
      size: 12,
      highlight: 'yellow',
    });
    expect(changes[0]).toMatchObject({ kind: 'dress', words: '25%', count: 2 });
    expect(
      await refused(doc, { op: 'format', p: 1 }, { op: 'format', p: 1, color: 'sky' }),
    ).toEqual([
      '1 format: say how it is to look, such as "bold":true.',
      '2 format: “sky” is no color. Give one such as "#C00000".',
    ]);
  });

  it('formats all of a kind, several words, and what a pattern finds', async () => {
    const given: Given[] = [
      '收入 86.4 万元，成本 27.9 万元，占 32.3%。',
      '每月约 6,000 元。',
      [
        ['月份', '收入（万元）', '会员'],
        ['一月', '82.0', '980'],
      ],
    ];
    const bold = (doc: MemoryDocument) =>
      doc
        .info()
        .paragraphs.flatMap((_, i) =>
          doc.partsAt(i + 1).flatMap(({ text, look }) => (look?.bold ? [text] : [])),
        );
    const all = documentWith(given);
    const { changes } = await change(all, [{ op: 'format', every: 'amounts', bold: true }]);
    // In a column of amounts the unit is in its heading.
    expect(bold(all)).toEqual(['86.4 万元', '27.9 万元', '6,000 元', '82.0']);
    expect(changes[0]).toMatchObject({ kind: 'dress', every: 'amount', count: 4 });
    const some = documentWith(given);
    await change(some, [{ op: 'format', p: 1, on: ['86.4 万元', '32.3%'], bold: true }]);
    expect(bold(some)).toEqual(['86.4 万元', '32.3%']);
    // Models like to give a pattern.
    const pattern = documentWith(given);
    await change(pattern, [{ op: 'format', on: '\\d+(\\.\\d+)? ?万?元', bold: true }]);
    expect(bold(pattern)).toEqual(['86.4 万元', '27.9 万元', '000 元']);
    expect(
      await refused(
        documentWith(given),
        { op: 'format', on: '(a+)+\\d', bold: true },
        { op: 'format', every: 'date', bold: true },
      ),
    ).toEqual([
      '1 format: “(a+)+\\d” is nowhere in the document.',
      '2 format: there is no date in the document.',
    ]);
  });

  it('knows what is meant with a table by what is said of it', async () => {
    const doc = plan();
    await change(doc, [
      { op: 'table', table: 1, set: [{ row: 2, column: 'Owner', text: 'Cid' }] },
      { op: 'table', table: 1, after: 'Cost', name: 'Due', values: ['May', 'June'] },
      { op: 'table', table: 1, rows: [['Power', 'Dee', '90', 'July']] },
      { op: 'table', after: 3, text: '| A | B |\n| --- | --- |\n| 1 | 2 |' },
    ]);
    expect(doc.tableTexts(1)).toEqual([
      ['A', 'B'],
      ['1', '2'],
    ]);
    expect(doc.tableTexts(2)).toEqual([
      ['Item', 'Owner', 'Cost', 'Due'],
      ['Rent', 'Cid', '1,200', 'May'],
      ['Staff', 'Ben', '3,400', 'June'],
      ['Power', 'Dee', '90', 'July'],
    ]);
  });

  it('gives a font to whole paragraphs, though only their first words are named', async () => {
    const doc = documentWith(['Shop manager, Kiel', 'Led a team of nine.', 'BA in Business']);
    await change(doc, [
      { op: 'format', p: 1, on: 'all', font: 'Arial' },
      { op: 'format', p: 2, on: 'Led', font: 'Arial', size: 12 },
      { op: 'format', p: 3, on: 'BA', bold: true },
    ]);
    const looks = doc.info().paragraphs.map(({ look }) => [look.font, look.size, look.bold]);
    expect(looks).toEqual([
      ['Arial', 11, false],
      ['Arial', 12, false],
      ['Calibri', 11, undefined],
    ]);
  });

  it('formats rows and columns of a table', async () => {
    const doc = plan();
    const { changes } = await change(doc, [
      { op: 'format', table: 1, row: 1, bold: true },
      { op: 'format', table: 1, column: 'Cost', align: 'right' },
      {
        ...{ op: 'cells', table: 1 },
        set: [{ row: 2, column: 'Owner', text: 'Ann', format: { italic: true } }],
      },
    ]);
    const looks = doc
      .info()
      .paragraphs.slice(7, 16)
      .map(({ look }) => look);
    expect(looks.map(({ bold }) => bold)).toEqual([
      ...[true, true, true],
      ...[false, false, false, false, false, false],
    ]);
    expect(looks.map(({ align }) => align === 'right')).toEqual([
      ...[false, false, true],
      ...[false, false, true],
      ...[false, false, true],
    ]);
    expect(looks[4].italic).toBe(true);
    expect(changes.map(({ kind, op }) => [kind, op])).toEqual([
      ...[
        ['dress', 0],
        ['dress', 1],
        ['dress', 2],
      ],
    ]);
    expect(
      await refused(doc, { op: 'columns', table: 1, name: 'Cost', format: { bold: true } }),
    ).toEqual([
      '1 columns: table 1 has a column “Cost” already. To change its cells use cells, and for their look format with "table" and "column".',
    ]);
  });

  it('gives paragraphs the look of another one, or of most of their kind', async () => {
    const odd = { font: 'Times New Roman', size: 12, align: 'justify' as const };
    const given: Given[] = [long, long, { text: long, look: odd }, long, '# A', '# B', '# C'];
    const doc = documentWith([...given, { text: 'D', style: 'heading 1', look: { size: 20 } }]);
    await change(doc, [{ op: 'format', p: 'all', like: 'most' }]);
    const looks = doc.info().paragraphs.map(({ look }) => [look.font, look.size, look.align]);
    expect(looks[2]).toEqual(looks[0]);
    expect(looks[7]).toEqual(looks[4]);
    const other = documentWith(given);
    await change(other, [{ op: 'format', p: 1, like: 3 }]);
    expect(other.info().paragraphs[0].look).toMatchObject(odd);
  });
});

describe('tables and comments', () => {
  it('fills cells by row and column', async () => {
    const doc = plan();
    const { changes } = await change(doc, [
      {
        op: 'cells',
        table: 1,
        set: [
          { row: 2, column: 'Owner', text: 'Cid' },
          { row: 3, column: 3, text: '3,500' },
        ],
      },
    ]);
    expect(doc.tableTexts(1)).toEqual([
      ['Item', 'Owner', 'Cost'],
      ['Rent', 'Cid', '1,200'],
      ['Staff', 'Ben', '3,500'],
    ]);
    expect(changes).toHaveLength(1);
    expect(
      await refused(
        doc,
        { op: 'cells', table: 1, row: 9, column: 'Owner', text: 'x' },
        { op: 'cells', table: 1, row: 2, column: 'Price', text: 'x' },
        { op: 'cells', table: 2, row: 1, column: 1, text: 'x' },
      ),
    ).toEqual([
      '1 cells: table 1 has rows 1 to 3.',
      '2 cells: table 1 has no column “Price”. It has Item, Owner, Cost.',
      '3 cells: there is no table 2. There is table 1.',
    ]);
  });

  it('adds rows and columns, and takes them out', async () => {
    const doc = plan();
    await change(doc, [
      {
        op: 'rows',
        table: 1,
        after: 2,
        rows: [['Power', 'Dee', '90'], { Item: 'Water', Cost: '40' }],
      },
      { op: 'rows', table: 1, delete: 3 },
      { op: 'columns', table: 1, after: 'Item', name: 'Due', values: ['May', 'June'] },
      { op: 'columns', table: 1, delete: 'Owner' },
    ]);
    expect(doc.tableTexts(1)).toEqual([
      ['Item', 'Due', 'Cost'],
      ['Rent', 'May', '1,200'],
      ['Power', 'June', '90'],
      ['Water', '', '40'],
    ]);
  });

  it('writes comments, answers and closes them, and settles tracked changes', async () => {
    const doc = plan();
    await change(doc, [{ op: 'comment', p: 3, on: 'two shops', text: 'Which ones?' }]);
    const [{ id, on, at }] = doc.info().comments;
    expect([on, at]).toEqual(['two shops', 3]);
    await change(doc, [
      { op: 'reply', comment: id, text: 'North and South.' },
      { op: 'resolve', comment: id },
    ]);
    expect(doc.info().comments[0]).toMatchObject({
      resolved: true,
      replies: [{ text: 'North and South.' }],
    });
    expect(await refused(doc, { op: 'reply', comment: 'c9', text: 'x' })).toEqual([
      `1 reply: there is no comment c9. There is ${id}.`,
    ]);
    expect(await refused(doc, { op: 'settle', do: 'accept' })).toEqual([
      '1 settle: there are no tracked changes.',
    ]);
    await change(doc, [{ op: 'edit', p: 3, find: 'two', with: 'three' }], { track: true });
    const { changes } = await change(doc, [{ op: 'settle', do: 'accept' }]);
    expect(changes[0]).toMatchObject({ kind: 'settle', how: 'accept' });
    expect(doc.info().tracked).toBe(0);
  });

  it('neither answers nor closes comments where Word can’t be asked to', async () => {
    const doc = documentWith(['We open two shops.'], { plainComments: true });
    await carry(doc, [{ do: 'comment', at: 1, was: 'We open two shops.', text: 'Three?' }]);
    const [{ id }] = doc.info().comments;
    const why =
      'comments can’t be answered or closed here. Say it in a comment of its own, or take the comment out with delete.';
    const operations = [
      { op: 'reply', comment: id, text: 'No.' },
      { op: 'resolve', comment: id },
    ];
    expect(await refused(doc, ...operations)).toEqual([`1 reply: ${why}`, `2 resolve: ${why}`]);
    await change(doc, [{ op: 'delete', comment: id }]);
    expect(doc.info().comments).toEqual([]);
  });

  it('takes comments out', async () => {
    const doc = plan();
    await change(doc, [
      { op: 'comment', p: 3, on: 'two shops', text: 'Which ones?' },
      { op: 'comment', p: 7, text: 'Too long.' },
      { op: 'comment', p: 2, text: 'Aims?' },
    ]);
    const [{ id }] = doc.info().comments;
    const { changes } = await change(doc, [{ op: 'delete', comment: id }]);
    expect(changes[0]).toMatchObject({
      kind: 'uncomment',
      comments: [{ on: 'two shops', text: 'Which ones?' }],
    });
    expect(doc.info().comments).toHaveLength(2);
    await change(doc, [{ op: 'uncomment', comments: 'all' }]);
    expect(doc.info().comments).toEqual([]);
    expect(await refused(doc, { op: 'delete', comment: 'all' })).toEqual([
      '1 delete: there are no comments.',
    ]);
    // No answer is no way to do it.
    await change(doc, [{ op: 'comment', p: 3, text: 'Which ones?' }]);
    const [again] = doc.info().comments;
    expect(await refused(doc, { op: 'reply', comment: again.id, text: '' })).toEqual([
      '1 reply: say in text what the answer says. To take the comment out use delete with "comment".',
    ]);
  });

  it('names no paragraphs by their numbers in what others read', async () => {
    const doc = plan();
    await change(doc, [
      { op: 'comment', p: 7, on: 'quite a few', text: 'Does ¶3 mean this, or ¶4–¶5?' },
      { op: 'insert', after: 7, text: 'More is in ¶7 and in ¶1.' },
      { op: 'edit', p: 9, find: 'Owner', with: 'Owner (see ¶2)' },
    ]);
    expect(doc.info().comments[0].text).toBe('Does “Goals” mean this, or “Goals”?');
    expect(textsOf(doc)[7]).toBe('More is in “Budget” and in “Operating plan”.');
    expect(textsOf(doc)[9]).toBe('Owner (see “Goals”)');
    // What only says where something is from isn't for them at all.
    await change(doc, [
      { op: 'insert', at: 'end', text: 'We open in June. (¶3, ¶5) The rent is due（¶7–¶8）.' },
    ]);
    expect(textsOf(doc)[textsOf(doc).length - 1]).toBe('We open in June. The rent is due.');
    const own = documentWith(['See ¶3 of the act.', 'Other text.']);
    await change(own, [{ op: 'rewrite', p: 2, text: 'As in ¶3 of the act.' }]);
    expect(textsOf(own)[1]).toBe('As in ¶3 of the act.');
  });

  it('takes no broken table for text, and no row for a paragraph', async () => {
    const doc = plan();
    expect(
      await refused(
        doc,
        { op: 'insert', after: 7, text: '| Budget |\n\n| --- |\n\n|  |\n\n| 5 |' },
        { op: 'insert', after: 'row 1', text: 'Text.' },
        { op: 'delete', p: 'table 1' },
      ),
    ).toEqual([
      '1 insert: this is no table: its lines have to follow each other, with | --- | under the first. For a column or a row of a table that is there use columns or rows.',
      '2 insert: “row 1” names no paragraph. Give its number, such as 12.',
      '3 delete: “table 1” names no paragraph. Give its number, such as 12 or "12-15".',
    ]);
  });
});

describe('what may be changed', () => {
  it('leaves out what is outside the selected words', async () => {
    const doc = plan();
    const only = { from: { at: 3, offset: 0 }, to: { at: 3, offset: 23 } };
    const { changes, beyond } = await asked(
      doc,
      [
        { op: 'edit', p: 3, find: 'two', with: 'three' },
        { op: 'edit', p: 3, find: 'small', with: 'large' },
        { op: 'edit', p: 7, find: 'quite a few', with: 'many' },
        { op: 'insert', after: 3, text: 'New.' },
        { op: 'insert', at: 'end', text: 'New.' },
        { op: 'replace', find: 'shops', with: 'stores' },
      ],
      { only },
    );
    expect(changes.map(({ op }) => op)).toEqual([0, 3, 5]);
    expect(beyond.map(({ op }) => op)).toEqual([1, 2, 4]);
    expect(changes[2]).toMatchObject({
      texts: [{ now: 'We will open three stores. The shops are small.' }],
    });
  });

  it('takes a request back only where there is one', async () => {
    const doc = plan();
    expect(await refused(doc, { op: 'undo' })).toEqual(['1 undo: there is nothing to take back.']);
    const { changes } = await asked(doc, [{ op: 'undo', requests: 2 }], { can: { undo: true } });
    expect(changes).toEqual([{ id: 'c1', op: 0, kind: 'undo', requests: 2, ids: [], steps: [] }]);
  });
});

describe('what a model means and says in another way', () => {
  it('finds words that are in another paragraph than the one it names', async () => {
    const doc = plan();
    await change(doc, [{ op: 'format', p: 3, on: 'quite a few', bold: true }]);
    expect(doc.partsAt(7).find(({ look }) => look?.bold)?.text).toBe('quite a few');
    // In several others it could be any of them.
    const [why] = await refused(plan(), { op: 'format', p: 7, on: 'shops', bold: true });
    expect(why).toBeUndefined();
    const twice = documentWith(['One shop.', 'Two shops.', 'Many shops.']);
    expect(await refused(twice, { op: 'format', p: 1, on: 'shops', bold: true })).toEqual([
      '1 format: “shops” is in none of these paragraphs. It is in ¶2, ¶3.',
    ]);
  });

  it('finds a place by the words of a paragraph that is no heading', async () => {
    const doc = documentWith(['Dear Anna,', long, 'Hausmann GmbH']);
    await change(doc, [{ op: 'insert', before: 'Hausmann GmbH', text: 'Kind regards' }]);
    await change(doc, [{ op: 'insert', after: 'dear anna', text: 'Good morning.' }]);
    expect(textsOf(doc)).toEqual([
      ...['Dear Anna,', 'Good morning.', long, 'Kind regards', 'Hausmann GmbH'],
    ]);
    const [why] = await refused(doc, { op: 'insert', after: 'Yours', text: 'x y' });
    expect(why).toBe('1 insert: there is no heading and no paragraph “Yours”');
  });

  it('puts new text where an operation before it deletes a paragraph', async () => {
    const doc = documentWith(['One.', 'Two.', 'Three.', 'Four.']);
    await change(doc, [
      { op: 'delete', p: '2-3' },
      { op: 'insert', after: 3, text: 'Both in one.' },
    ]);
    expect(textsOf(doc)).toEqual(['One.', 'Both in one.', 'Four.']);
    await change(doc, [
      { op: 'delete', p: 1 },
      { op: 'insert', before: 1, text: 'First.\n\nSecond.' },
    ]);
    expect(textsOf(doc)).toEqual(['First.', 'Second.', 'Both in one.', 'Four.']);
    // What is to change is really gone.
    const [why] = await refused(doc, { op: 'delete', p: 1 }, { op: 'rewrite', p: 1, text: 'x' });
    expect(why).toBe('2 rewrite: ¶1 is gone: an operation before this one deletes it.');
  });

  it('adds no table twice, and nothing that is only a number', async () => {
    const markdown = '| Item | Due |\n| --- | --- |\n| Rent | May |';
    const doc = documentWith(['# Costs', long, '# Dates', long + ' More.']);
    const { same } = await change(doc, [
      { op: 'insert', after: 2, text: markdown },
      { op: 'insert', after: 4, text: markdown },
    ]);
    expect([same, doc.info().tables.length]).toEqual([1, 1]);
    const { same: once } = await change(doc, [{ op: 'insert', at: 'end', text: markdown }]);
    expect(once).toBe(1);
    for (const text of ['## 三、', '3.'])
      expect(await refused(doc, { op: 'insert', after: 2, text })).toEqual([
        '1 insert: “' +
          text.replace('## ', '') +
          '” is only a number. renumber puts typed numbers in order.',
      ]);
  });

  it('moves text that is written anew in one place and deleted in another', async () => {
    const doc = documentWith(['# Summary', long, '# Terms', 'Text.']);
    const { refused: none } = await asked(doc, [
      { op: 'insert', after: 4, text: `# Summary\n\n${long}` },
      { op: 'delete', p: '1-2' },
    ]);
    expect(none).toEqual([]);
    const { refused: twice } = await asked(doc, [{ op: 'insert', after: 4, text: long }]);
    expect(twice).toEqual([]);
    await change(doc, [
      { op: 'insert', after: 4, text: `# Summary\n\n${long}` },
      { op: 'delete', section: 1 },
    ]);
    expect(textsOf(doc)).toEqual(['Terms', 'Text.', 'Summary', long]);
  });

  it('takes looks for cells one by one, and the look of most others for tidying', async () => {
    const doc = plan();
    const cell = (row: number) => ({ row, column: 3, text: 'x', format: { bold: true } });
    await change(doc, [{ op: 'format', table: 1, set: [cell(2), cell(3)] }]);
    expect([doc.partsAt(13)[0].look?.bold, doc.partsAt(16)[0].look?.bold]).toEqual([true, true]);
    expect(textsOf(doc)[12]).toBe('1,200');
    const looks = documentWith([long, long, { text: long, look: { font: 'Arial' } }, long]);
    await change(looks, [{ op: 'tidy', p: 3, do: ['font'] }]);
    expect(looks.info().paragraphs[2].look.font).toBe('Calibri');
  });

  it('finds a row by what is in it', async () => {
    const doc = plan();
    await change(doc, [
      { op: 'rows', table: 1, after: 'Rent', rows: [['Power', 'Ben', '90']] },
      { op: 'rows', table: 1, delete: 'staff' },
      { op: 'cells', table: 1, set: [{ row: 'Rent', column: 'Owner', text: 'Eve' }] },
    ]);
    expect(doc.tableTexts(1)).toEqual([
      ['Item', 'Owner', 'Cost'],
      ['Rent', 'Eve', '1,200'],
      ['Power', 'Ben', '90'],
    ]);
    const [why] = await refused(doc, { op: 'rows', table: 1, delete: 'Water' });
    expect(why).toBe('1 rows: table 1 has rows 1 to 3, and none of them begins with “Water”');
  });

  it('keeps the size of headings that text gets another one with', async () => {
    const doc = plan();
    const looks = () => doc.info().paragraphs.map(({ look }) => [look.font, look.size]);
    const [title, heading] = looks();
    const { changes } = await change(doc, [
      { op: 'format', p: '1-7', font: 'Arial', size: 10, line: 1.5 },
    ]);
    expect(looks().slice(0, 4)).toEqual([
      ['Arial', title[1]],
      ['Arial', heading[1]],
      ['Arial', 10],
      ['Arial', 10],
    ]);
    expect(changes).toHaveLength(1);
    await change(doc, [{ op: 'format', p: [2, 6], size: 14 }]);
    expect([looks()[1], looks()[5]]).toEqual([
      ['Arial', 14],
      ['Arial', 14],
    ]);
  });

  it('makes no list of a paragraph that holds several things', async () => {
    const skills = 'Languages: English, German. Tools: Excel, Shopify. Other: first aid.';
    const doc = documentWith(['# Skills', skills, '# Hobbies', 'Chess']);
    expect(await refused(doc, { op: 'list', p: 2, kind: 'bullets' })).toEqual([
      '1 list: one paragraph makes one item. To make a list of what is in it give rewrite with a line for each: "- first\\n- second".',
    ]);
    await change(doc, [{ op: 'list', p: 4 }]);
    expect(doc.info().paragraphs[3].item).toMatchObject({ ordered: false });
    await change(doc, [
      { op: 'rewrite', p: 2, text: '- Languages: English, German\n- Tools: Excel, Shopify' },
    ]);
    const own = doc.info().paragraphs.slice(1, 3);
    expect(own.map(({ text, item }) => [text, item?.ordered])).toEqual([
      ['Languages: English, German', false],
      ['Tools: Excel, Shopify', false],
    ]);
  });
});

describe('a table that is written anew', () => {
  const rows = [
    ['Posten', 'Wer', 'Kosten'],
    ['Miete', 'Ann', '1,200'],
    ['Personal', 'Ben', '3,400'],
  ];
  it('takes a line for each of its rows, however its cells are kept apart', async () => {
    const written = [
      rows.map((row) => row.join('\t')).join('\n'),
      rows.map((row) => row.join(' | ')).join('\n'),
      `| ${rows[0].join(' | ')} |\n| --- | --- | --- |\n| ${rows[1].join(' | ')} |\n| ${rows[2].join(' | ')} |`,
      rows.map((row, i) => `row ${i + 1}: ${row.join(' | ')}`).join('\n'),
    ];
    for (const text of written)
      for (const p of ['8-16', 8]) {
        const doc = plan();
        const { changes } = await change(doc, [{ op: 'rewrite', p, text }]);
        expect(doc.tableTexts(1), text).toEqual(rows);
        expect(changes).toMatchObject([{ kind: 'words', what: 'cells', table: 1 }]);
        expect(changes[0]).toHaveProperty('texts.length', 5);
      }
    // One row only, and a line for each cell.
    const doc = plan();
    await change(doc, [
      { op: 'rewrite', p: 11, text: rows[1].join('\t') },
      { op: 'rewrite', p: '14-16', text: rows[2].join('\n') },
    ]);
    expect(doc.tableTexts(1)).toEqual([['Item', 'Owner', 'Cost'], ...rows.slice(1)]);
  });

  it('comes along with the paragraphs around it', async () => {
    const doc = plan();
    const text = ['Budget', 'Mehr Text.', ...rows.map((row) => row.join(' | ')), 'Ende.'];
    await change(doc, [{ op: 'rewrite', p: '6-17', text: text.join('\n') }]);
    expect(doc.tableTexts(1)).toEqual(rows);
    expect([textsOf(doc)[6], textsOf(doc)[16]]).toEqual(['Mehr Text.', 'Ende.']);
  });

  it('takes no text that is for another paragraph', async () => {
    const doc = plan();
    expect(await refused(doc, { op: 'rewrite', p: 13, text: 'IV. Existing issues' })).toEqual([
      '1 rewrite: ¶13 is a cell of table 1 with “1,200” in it, in row 2 (¶11–¶13). Look up the number of the paragraph that is meant.',
    ]);
    expect(await refused(doc, { op: 'rewrite', p: 8, text: 'Item\tOwner' })).toEqual([
      '1 rewrite: ¶8 is a cell of table 1, in row 1 (¶8–¶10). A line for a row has its 3 cells, with | between them.',
    ]);
    expect(await refused(doc, { op: 'rewrite', p: '7-10', text: 'One.\nTwo.' })).toEqual([
      '1 rewrite: table 1 is ¶8–¶16. Give a line for each paragraph and one for each row, its cells with | between them.',
    ]);
    // A number may be left open.
    await change(doc, [{ op: 'rewrite', p: 13, text: 'not known' }]);
    expect(textsOf(doc)[12]).toBe('not known');
  });
});
