import { describe, expect, it } from 'vitest';
import type { Given, MemoryDocument } from '../src/document/memory';
import { asked, change, documentWith, textsOf } from './helpers/document';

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
