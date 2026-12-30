import { describe, expect, it } from 'vitest';
import { docListing, namedIn, tellNoticed } from '../src/agent/doc/map';
import { readDocument } from '../src/agent/doc/read';
import type { Given } from '../src/document/memory';
import { carry, documentWith } from './helpers/document';

const read = (given: Given[], options = {}) => readDocument(documentWith(given, options));
const listed = async (given: Given[], options = {}) =>
  docListing(await read(given, options)).text.split('\n');

describe('a document as the model sees it', () => {
  it('numbers its paragraphs and says what each of them is', async () => {
    expect(
      await listed([
        { text: 'Operating plan', style: 'title' },
        '# Goals',
        'We want to open two shops.',
        '- North',
        { text: 'by May', item: { depth: 1, ordered: false } },
        '1. Lease',
        { text: 'Well said.', style: 'quote' },
        { text: 'The tenant pays.', style: 'Clause' },
        '',
        'The end.',
      ]),
    ).toEqual([
      '¶1 (Title) Operating plan',
      '¶2 # Goals',
      '¶3 We want to open two shops.',
      '¶4 • North',
      '¶5   ◦ by May',
      '¶6 1. Lease',
      '¶7 (Quote) Well said.',
      '¶8 (Clause) The tenant pays.',
      '¶9 (empty)',
      '¶10 The end.',
    ]);
  });

  it('shows a table row by row, with its number', async () => {
    expect(
      await listed([
        'Before',
        [
          ['Milestone', 'Owner'],
          ['Lease', 'Ann'],
        ],
        'After',
      ]),
    ).toEqual([
      '¶1 Before',
      'TABLE 1, ¶2–¶5, 2 rows × 2 columns',
      '  row 1 (¶2–¶3): Milestone | Owner',
      '  row 2 (¶4–¶5): Lease | Ann',
      '¶6 After',
    ]);
  });

  it('has comments at the words they are on, and says where changes are tracked', async () => {
    const doc = documentWith(['We open two shops.', 'The end.'], { author: 'Ben' });
    const was = 'We open two shops.';
    const [{ id }] = await carry(doc, [
      { do: 'comment', at: 1, was, part: { from: 8, to: 17 }, text: 'Which ones?' },
      { do: 'words', at: 2, was: 'The end.', edits: [{ from: 4, to: 7, text: 'finish' }] },
    ]);
    await carry(doc, [{ do: 'reply', id: id!, text: 'North.' }]);
    const { text } = docListing(await readDocument(doc));
    expect(text.split('\n')).toEqual([
      `¶1 We open two shops. [comment ${id} by Ben on “two shops”: Which ones? — Ben: North.]`,
      '¶2 The finish. {tracked changes}',
    ]);
  });

  it('leaves out what Word makes by itself', async () => {
    const doc = documentWith(['# A', 'Text', '# B']);
    const own = await readDocument(doc);
    own.info.paragraphs.splice(
      1,
      1,
      ...['A 1', 'B 2'].map((text) => ({
        text,
        style: 'TOC 1',
        key: 'contents' as const,
        look: {},
      })),
    );
    expect(docListing(own).text.split('\n')).toEqual([
      '¶1 # A',
      '¶2–¶3 (table of contents, made by Word)',
      '¶4 # B',
    ]);
  });

  const chapter = (n: number): Given[] => [
    `# Chapter ${n}`,
    ...Array.from(
      { length: 30 },
      (_, i) => `Paragraph ${i + 1} of chapter ${n}. ${'word '.repeat(60)}`,
    ),
  ];
  const book = () => read(Array.from({ length: 12 }, (_, i) => chapter(i + 1)).flat());

  it('shows a long one in parts, with an outline, and what is asked for', async () => {
    const own = await book();
    const first = docListing(own, { most: 20_000 });
    expect(first.text.length).toBeLessThan(21_000);
    expect(first.text).toContain('OUTLINE\n¶1 # Chapter 1 (¶1–¶31)\n¶32 # Chapter 2 (¶32–¶62)');
    // A part ends before a heading, where there is one near its end.
    expect(first.shown).toEqual({ from: 1, to: 31 });
    expect(first).toMatchObject({ next: 32, parts: 12, part: 1 });
    expect(first.text).toContain('PART 1 of about 12: ¶1–¶31 of ¶1–¶372');
    const second = docListing(own, {
      most: 20_000,
      from: first.next,
      asked: [{ from: 360, to: 361 }],
    });
    expect(second.shown).toEqual({ from: 32, to: 62 });
    expect(second.text).toMatch(/ALSO SHOWN\n¶360 Paragraph 18 of chapter 12/);
    const last = docListing(own, { most: 20_000, from: 342 });
    expect([last.shown.to, last.next]).toEqual([372, undefined]);
    // What fits goes whole.
    expect(docListing(own, { most: 500_000 })).toMatchObject({
      parts: 1,
      shown: { from: 1, to: 372 },
    });
  });

  it('finds what a request names: paragraphs by their order, sections, tables and quoted words', async () => {
    const own = await read([
      { text: 'Plan', style: 'title' },
      '# Goals',
      'First text.',
      'Second text.',
      '',
      '# 预算',
      '第三段的内容，客户很重要。',
      [
        ['a', 'b'],
        ['c', 'd'],
      ],
      '客户的客户。',
    ]);
    const named = (words: string) => namedIn(words, own).map(({ words: one, at }) => [one, at]);
    expect(named('Shorten the second paragraph')).toEqual([
      ['second paragraph', [{ from: 4, to: 4 }]],
    ]);
    expect(named('把第三段改短一点')).toEqual([['第三段', [{ from: 7, to: 7 }]]]);
    expect(named('Rewrite the last paragraph and paragraph 1')).toEqual([
      ['last paragraph', [{ from: 12, to: 12 }]],
      ['paragraph 1', [{ from: 3, to: 3 }]],
    ]);
    expect(named('把“客户”改成“用户”')).toEqual([
      [
        '客户',
        [
          { from: 7, to: 7 },
          { from: 12, to: 12 },
        ],
      ],
    ]);
    expect(named('预算部分太长了')).toEqual([['预算', [{ from: 6, to: 12 }]]]);
    expect(named('Move the Goals section to the end')).toEqual([['Goals', [{ from: 2, to: 5 }]]]);
    expect(named('Add a row to the first table')).toEqual([['first table', [{ from: 8, to: 11 }]]]);
    expect(named('表1加一行，图表 1 不用管')).toEqual([['表1', [{ from: 8, to: 11 }]]]);
    expect(named('Make it shorter')).toEqual([]);
  });

  it('takes short bold lines for the headings they are', async () => {
    const bold = (text: string, size = 15): Given => ({ text, look: { bold: true, size } });
    const long = '这一段是正文，写得比标题长，也有标点符号，用来说明情况。';
    const given = [
      bold('月度报告', 22),
      long,
      bold('一、经营情况'),
      long,
      long,
      bold('二、计划'),
      long,
    ];
    const own = await read(given);
    expect(docListing(own).text.split('\n').slice(0, 4)).toEqual([
      '¶1 **月度报告**',
      `¶2 ${long}`,
      '¶3 **一、经营情况**',
      `¶4 ${long}`,
    ]);
    const named = (words: string) => namedIn(words, own).map(({ at }) => at);
    expect(named('经营情况那段改短')).toEqual([[{ from: 3, to: 5 }]]);
    expect(named('第二节')).toEqual([[{ from: 6, to: 7 }]]);
    expect(named('第二段')).toEqual([[{ from: 4, to: 4 }]]);
    // Among real headings they are below the one they are under.
    const both = await read(['# Terms', long, bold('Rent'), long, '# Dates', long]);
    const under = (words: string) => namedIn(words, both).map(({ at }) => at);
    expect(under('the Terms section')).toEqual([[{ from: 1, to: 4 }]]);
    expect(under('the Rent section')).toEqual([[{ from: 3, to: 4 }]]);
  });

  it('takes “this paragraph” for the one with the cursor, or for what is selected', async () => {
    const at = async (words: string, from: number, to = from) => {
      const doc = documentWith([{ text: 'A plan', style: 'title' }, 'One.', 'Two.', '', 'Four.']);
      doc.selected = { from: { at: from, offset: 0 }, to: { at: to, offset: to > from ? 3 : 0 } };
      return namedIn(words, await readDocument(doc)).map(({ at: places }) => places);
    };
    for (const words of ['这段太长了，拆成两段', '把这一段改短', 'Split this paragraph in two'])
      expect([words, await at(words, 3)]).toEqual([words, [[{ from: 3, to: 3 }]]]);
    expect(await at('Merge these paragraphs', 2, 3)).toEqual([[{ from: 2, to: 3 }]]);
    // At the title or in an empty line the cursor says nothing.
    expect(await at('这段太长了', 1)).toEqual([]);
    expect(await at('这段太长了', 4)).toEqual([]);
    expect(await at('这段时间很忙，写短一点', 3)).toEqual([]);
  });

  it('knows several paragraphs in a row, and some of them', async () => {
    // Text is in ¶2, ¶3, ¶5, ¶6 and ¶7.
    const own = await read(['# Goals', 'One.', 'Two.', '# Terms', 'Three.', 'Four.', 'Five.']);
    const named = (words: string) => namedIn(words, own).map(({ at }) => at);
    const row = (from: number, to: number) => [[{ from, to }]];
    for (const words of [
      ...[
        'Shorten paragraphs 2 to 4',
        'Shorten paragraphs 2–4',
        'Translate paragraphs 2 through 4',
      ],
      ...['第二到第四段翻译成英文', '把第2-4段改短', '缩短第二至四段', '第二段到第四段合并'],
    ])
      expect([words, named(words)]).toEqual([words, row(3, 6)]);
    for (const words of ['Merge the first two paragraphs', '前两段合并成一段', '把前2段删掉'])
      expect([words, named(words)]).toEqual([words, row(2, 3)]);
    for (const words of ['Delete the last three paragraphs', '删掉最后三段', '后三段太长'])
      expect([words, named(words)]).toEqual([words, row(5, 7)]);
    const both = [
      { from: 3, to: 3 },
      { from: 6, to: 6 },
    ];
    for (const words of [
      ...['Shorten paragraphs 2 and 4', 'the second and fourth paragraphs', '第二、四段改短'],
      '缩短第二和第四段',
    ])
      expect([words, named(words).flat()]).toEqual([words, both]);
    expect(named('Delete paragraphs 8 to 9')).toEqual([]);
    expect(named('分成三段，后半段短一点')).toEqual([]);
  });

  it('takes a short title within other words for none', async () => {
    const own = await read(['# 第一条 费用', 'A', '# 第二条 期限', 'B']);
    const named = (words: string) => namedIn(words, own).map(({ words: one }) => one);
    expect(named('把付款那条改明确，付款期限写成 15 天')).toEqual([]);
    for (const words of ['把期限那条改明确', '期限部分短一点', '费用和期限都改短', '改一下期限'])
      expect([words, named(words)]).toEqual([words, expect.arrayContaining(['期限'])]);
  });

  it('takes “the third one” for a paragraph, after a request about another one', async () => {
    const own = await read(['# Plan', 'One.', 'Two.', 'Three.', 'Four.']);
    const at = (words: string, before?: string) =>
      namedIn(words, own, before).flatMap((one) => one.at.map(({ from }) => from));
    expect(at('Now the third one', 'Make the second paragraph shorter')).toEqual([4]);
    expect(at('第三个也改一下', '把第二段改短')).toEqual([4]);
    expect(at('最后一个呢', '把第二段改短')).toEqual([5]);
    expect(at('Now the third one', 'What are the risks?')).toEqual([]);
    expect(at('第三个问题呢', '把第二段改短')).toEqual([]);
    expect(at('Now the third one')).toEqual([]);
  });

  it('tells what it noticed, a line for each kind', async () => {
    const own = await read(['# Plan', 'In the the end.  ', 'Call [name].', 'An e-mail, an email.']);
    expect(tellNoticed(own)).toBe(
      [
        'WORDS TWICE: ¶2 (the the)',
        'STRAY SPACES: ¶2 (end. )',
        'STILL TO BE FILLED IN: ¶3 ([name])',
        'SEVERAL SPELLINGS: ¶4 (e-mail ×1, email ×1)',
      ].join('\n'),
    );
    expect(tellNoticed(await read(['# Plan', 'All is well.']))).toBe('');
  });
});

describe('a part of a document', () => {
  it('is all that is shown when nothing else may be seen', async () => {
    const doc = documentWith([
      '# Secret',
      'Some private words.',
      [
        ['Item', 'Price'],
        ['Rent', '900'],
      ],
      'The end is hidden.',
    ]);
    await carry(doc, [{ do: 'comment', at: 2, was: 'Some private words.', text: 'Hush' }]);
    const read = await readDocument(doc);
    const only = { from: { at: 2, offset: 5 }, to: { at: 4, offset: 5 } };
    expect(docListing(read, { only })).toEqual({
      text: '¶2 private words.\nTABLE 1, ¶3–¶6, 2 rows × 2 columns\n  row 1 (¶3–¶4): Item | Price\n  row 2 (¶5–¶6): … | …',
      ...{ shown: { from: 2, to: 4 }, part: 1, parts: 1 },
    });
  });

  it('can be so long that it takes several parts itself', async () => {
    const texts = Array.from({ length: 60 }, (_, i) => `Text ${i + 1} ${'word '.repeat(20)}.`);
    const read = await readDocument(documentWith(['# One', ...texts, '# Two', ...texts]));
    const only = { from: { at: 10, offset: 5 }, to: { at: 59, offset: 7 } };
    const first = docListing(read, { only, most: 2000 });
    expect(first.text).toMatch(/^PART 1 of about 3: ¶10–¶\d+ of ¶10–¶59, in full\n¶10 9 word/);
    const last = docListing(read, { only, most: 2000, from: 50, part: 3 });
    expect(last.text).toMatch(/\n¶59 Text 58$/);
    expect(last.next).toBeUndefined();
    // A section that is named: from its heading to its end.
    const scope = { from: 62, to: 122 };
    const named = docListing(read, { scope, most: 6000 });
    expect(named.text).toContain('PART 1 of about 2: ¶62–');
    expect(named.text).toContain('OUTLINE\n¶1 # One (¶1–¶61)');
    const rest = docListing(read, { scope: { from: 1, to: 61 }, from: 45, most: 6000, part: 2 });
    expect([rest.shown.to, rest.next]).toEqual([61, undefined]);
  });
});
