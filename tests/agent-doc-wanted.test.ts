import { describe, expect, it } from 'vitest';
import { resolveChanges } from '../src/agent/doc/changes';
import { readDocument } from '../src/agent/doc/read';
import { Wanted } from '../src/agent/doc/wanted';
import type { Given } from '../src/document/memory';
import { documentWith } from './helpers/document';

const terms =
  'The Supplier delivers the goods within 14 days, and the Customer pays 1,200 euros on receipt.';
async function wants(words: string, given: Given[], operations: object[] = [], more = {}) {
  const read = await readDocument(documentWith(given));
  const resolved = resolveChanges(operations, read);
  expect(resolved.refused).toEqual([]);
  const wanted = new Wanted({
    ...{
      words,
      read,
      turns: [],
      context: { materials: [], includeImages: false },
      today: '2026-12-30',
    },
    ...more,
  });
  return { wanted, changes: resolved.changes, resolved };
}

describe('what a request for a document wants', () => {
  it('takes proofreading for a task, and a question for one', async () => {
    const question = async (words: string) => (await wants(words, ['A'])).wanted.question;
    for (const words of [
      'Proofread this document.',
      '检查全文的错别字和前后不一致的术语',
      'Check it for mistakes',
    ])
      expect([words, await question(words)]).toEqual([words, false]);
    for (const words of [
      'Are there any typos?',
      '有没有错别字？',
      'Summarize this document',
      '这份合同有什么风险？',
    ])
      expect([words, await question(words)]).toEqual([words, true]);
  });

  it('misses figures that a rewrite loses, unless it is to be shorter or without them', async () => {
    const lost = async (words: string, text: string) => {
      const { wanted, changes } = await wants(words, [terms], [{ op: 'rewrite', p: 1, text }]);
      return wanted.lostFigures(changes).flatMap(({ figures }) => figures);
    };
    const without =
      'The Supplier delivers the goods within two weeks, and the Customer pays on receipt.';
    expect(await lost('Make it clearer', without)).toEqual(['14', '1,200']);
    expect(await lost('Shorten this', without)).toEqual([]);
    expect(await lost('Take out the 1,200 euros', without)).toEqual(['14']);
    expect(await lost('Make it clearer', terms.replace('delivers', 'ships'))).toEqual([]);
  });

  it('misses figures of text that goes where other text comes', async () => {
    const lost = async (words: string, text: string) => {
      const { wanted, changes } = await wants(
        words,
        ['# Notes', '- 84 sqm, keys on 1 feb', '- 5 of 12 people'],
        [{ op: 'rewrite', p: '2-3', text }],
      );
      return wanted.lostFigures(changes).flatMap(({ figures }) => figures);
    };
    expect(await lost('Turn this into minutes', '# Minutes\n\nThe lease is signed.')).toEqual([
      ...['84', '1', '5', '12'],
    ]);
    const all = '# Minutes\n\nLease: 84 sqm, 1 February.\n\n5 of 12 are found.';
    expect(await lost('Turn this into minutes', all)).toEqual([]);
  });

  it('asks where figures of new text are from', async () => {
    const from = async (words: string, text: string, more = {}) => {
      const { wanted, changes } = await wants(
        words,
        ['# Plan', terms],
        [{ op: 'insert', after: 1, text }],
        more,
      );
      return wanted.fromNowhere(changes);
    };
    expect(await from('Add a summary', 'Goods come within 14 days for 1,200 euros.')).toEqual([]);
    expect(await from('Add a summary', 'Costs fell by 37%, in 2 steps.')).toEqual(['37%']);
    expect(await from('Add that costs fell by 37%', 'Costs fell by 37%.')).toEqual([]);
    expect(await from('Say when it starts, in May', 'It starts on May 15th.')).toEqual(['15']);
    expect(await from('Say that it starts on 15 May', 'It starts on May 15th.')).toEqual([]);
    expect(await from('Date it', 'Berlin, December 30, 2026')).toEqual([]);
    const material = { id: 'M1', name: 'a.txt', text: 'Costs fell by 37%.', tables: [] };
    expect(
      await from('Add it', 'Costs fell by 37%.', {
        context: { materials: [material], includeImages: false },
      }),
    ).toEqual([]);
  });

  it('notices what goes though nobody asked for it, and what stays in other words', async () => {
    const gone = async (words: string, operations: object[]) => {
      const { wanted, changes } = await wants(
        words,
        ['# Goals', terms, 'Short one.', '# End'],
        operations,
      );
      return wanted.unasked(changes).map(({ kind }) => kind);
    };
    expect(await gone('Make it nicer', [{ op: 'delete', p: 2 }])).toEqual(['remove']);
    expect(await gone('Delete the second paragraph', [{ op: 'delete', p: 2 }])).toEqual([]);
    expect(
      await gone('Make it clearer', [{ op: 'rewrite', p: 2, text: 'Goods come soon.' }]),
    ).toEqual(['words']);
    expect(
      await gone('Summarize it in one sentence', [
        { op: 'rewrite', p: 2, text: 'Goods come soon.' },
      ]),
    ).toEqual([]);
    // Its words are still there, in a table.
    const table =
      '| Who | What |\n| --- | --- |\n| Supplier | delivers the goods within 14 days |\n| Customer | pays 1,200 euros on receipt |';
    expect(
      await gone('Put it into a table', [
        { op: 'insert', after: 1, text: table },
        { op: 'delete', p: 2 },
      ]),
    ).toEqual([]);
    expect(await gone('Tidy it', [{ op: 'tidy' }])).toEqual([]);
    // Something new takes nothing away, though “a summary” sounds like less.
    for (const words of [
      'Write an executive summary at the top.',
      'Add a short summary',
      '在开头加一段摘要',
      '写一个总结放在最后',
    ])
      expect([words, await gone(words, [{ op: 'delete', p: '2-3' }])]).toEqual([words, ['remove']]);
  });

  it('knows when a request is about form, and slips are of interest', async () => {
    const form = async (words: string) => (await wants(words, ['A'])).wanted.aboutForm;
    for (const words of [
      ...['Proofread this', 'Fix the numbering', 'Clean up the formatting', 'Any typos?'],
      ...['检查错别字', '统一标题格式', '删掉空行', '有什么问题？', 'Make it consistent'],
    ])
      expect([words, await form(words)]).toEqual([words, true]);
    for (const words of [
      ...['Delete the comments again', 'Put those questions into the document as comments'],
      ...['Shorter', 'Translate it into German', '加一段摘要', '付款期限写成 15 天'],
    ])
      expect([words, await form(words)]).toEqual([words, false]);
  });

  it('notices when hardly anything would be left', async () => {
    const text = [terms, terms.replace('Supplier', 'Seller'), terms.replace('Customer', 'Buyer')];
    const gone = async (words: string, operations: object[]) => {
      const { wanted, changes } = await wants(words, ['# Goals', ...text, '# End'], operations);
      return wanted.unasked(changes).length > 0;
    };
    const all = { op: 'delete', p: '2-4' };
    const five = { op: 'insert', after: 1, text: 'Goods and money change hands.' };
    // Shorter isn't gone, and a summary is to be read, not to take the place of all of it.
    expect(await gone('Shorter', [all])).toBe(true);
    expect(await gone('Summarize this document in one sentence', [all, five])).toBe(true);
    expect(await gone('删掉重复的内容', [all])).toBe(true);
    expect(await gone('Shorter', [{ op: 'delete', p: '3-4' }])).toBe(false);
    // Unless that is what they want.
    expect(await gone('Delete everything', [all])).toBe(false);
    expect(await gone('把正文全部删掉', [all])).toBe(false);
    expect(await gone('Delete paragraphs 2 to 4', [all])).toBe(false);
    // In another language it has other words, and as many.
    const chinese = '供应商在十四天内交货，客户收到货物后支付一千二百欧元。';
    expect(
      await gone('Shorter, and in Chinese', [
        { op: 'rewrite', p: '2-4', text: [chinese, chinese, chinese].join('\n') },
      ]),
    ).toBe(false);
  });

  it('knows a date in another form', async () => {
    const from = async (text: string) => {
      const { wanted, changes } = await wants(
        'Translate the letter into German',
        ['The new date is 22 April 2027. Please answer by 28 March 2027.'],
        [{ op: 'rewrite', p: 1, text }],
      );
      return wanted.fromNowhere(changes);
    };
    expect(await from('Der neue Termin ist der 22.04.2027. Antwort bis 28.03.2027.')).toEqual([]);
    expect(await from('Neu: 2027-04-22, Antwort bis 28.3.')).toEqual([]);
    expect(await from('Der neue Termin ist der 23.04.2027.')).toEqual(['23.04']);
  });

  it('misses paragraphs that a translation leaves as they are', async () => {
    const letter = [
      ...['Dear Mr. Lindqvist,', 'The goods come later than we had agreed on.'],
      ...['Please tell us by Friday whether that is fine with you.', 'Hausmann GmbH'],
    ];
    const left = async (words: string, operations: object[]) => {
      const { wanted, changes, resolved } = await wants(words, letter, operations);
      return wanted.untranslated(changes, resolved.before.info.paragraphs);
    };
    const all = { op: 'rewrite', p: '1-3', text: 'Hallo,\nDie Ware kommt später.\nPasst das?' };
    expect(await left('Translate the letter into German', [all])).toEqual([]);
    // All of it in place of the first paragraph.
    const first = { ...all, p: 1 };
    expect(await left('Translate the letter into German', [first])).toEqual([2, 3]);
    expect(await left('Translate the first paragraph into German', [first])).toEqual([]);
    expect(await left('Make it friendlier', [first])).toEqual([]);
    expect(await left('Translate the letter into German', [])).toEqual([]);
  });

  it('notices another language', async () => {
    const strange = async (words: string, given: Given[], operations: object[]) => {
      const { wanted, changes } = await wants(words, given, operations);
      return wanted.inAnotherLanguage(changes);
    };
    const chinese = '供应商应在十四天内交付货物，客户在收货时付款，双方另有约定的除外。';
    expect(
      await strange(
        '改正式一点',
        [chinese],
        [{ op: 'rewrite', p: 1, text: 'The supplier delivers within fourteen days.' }],
      ),
    ).toEqual(['Chinese']);
    expect(
      await strange(
        '翻译成英文',
        [chinese],
        [{ op: 'rewrite', p: 1, text: 'The supplier delivers within fourteen days.' }],
      ),
    ).toEqual([]);
    expect(
      await strange(
        '在开头加一段摘要',
        [terms, terms],
        [{ op: 'insert', at: 'start', text: chinese }],
      ),
    ).toEqual(['English']);
    expect(
      await strange(
        'Add a summary',
        [terms],
        [{ op: 'insert', at: 'start', text: 'Goods come soon, and are paid.' }],
      ),
    ).toEqual([]);
  });

  it('notices when proofreading writes a text anew', async () => {
    const much = async (words: string, text: string) => {
      const { wanted, changes } = await wants(words, [terms], [{ op: 'rewrite', p: 1, text }]);
      return wanted.tooMuch(changes).length;
    };
    const anew =
      'Goods are shipped in 14 days by our partner; payment of 1,200 euros is then expected from buyers.';
    expect(await much('Proofread this', anew)).toBe(1);
    expect(await much('Improve the wording', anew)).toBe(0);
    expect(await much('Proofread this', terms.replace('on receipt', 'upon receipt'))).toBe(0);
  });

  it('knows a term that is to go, and where it still is', async () => {
    const left = async (words: string, given: Given[], operations: object[]) => {
      const { wanted, resolved } = await wants(words, given, operations);
      return wanted.termsLeft(resolved.after.paragraphs);
    };
    const texts = ['客户须知', '客户请使用客户端。', '没有别的。'];
    expect(
      await left('把所有“客户”改成“用户”', texts, [
        { op: 'edit', p: 1, find: '客户', with: '用户' },
      ]),
    ).toEqual([{ from: '客户', to: '用户', at: [2] }]);
    expect(
      await left('把所有“客户”改成“用户”', texts, [
        { op: 'replace', find: '客户', with: '用户', except: ['客户端'] },
      ]),
    ).toEqual([]);
    expect(
      await left(
        'Replace “client” with “customer” everywhere',
        ['The client.', 'Clients.'],
        [{ op: 'edit', p: 1, find: 'client', with: 'customer' }],
      ),
    ).toEqual([{ from: 'client', to: 'customer', at: [2] }]);
    expect(await left('Make it shorter', ['The client.'], [])).toEqual([]);
  });

  it('wants what is to be at the top there', async () => {
    const given: Given[] = [{ text: 'Plan', style: 'title' }, '# Goals', terms, '# End', terms];
    const wrong = async (words: string, operation: object) => {
      const { wanted, changes, resolved } = await wants(words, given, [operation]);
      return wanted.isMisplaced(changes, resolved.ids, resolved.after.paragraphs);
    };
    const text = '# Summary\n\nGoods come soon.';
    expect(
      await wrong('Write an executive summary at the top.', { op: 'insert', at: 'end', text }),
    ).toBe(true);
    expect(
      await wrong('Write an executive summary at the top.', { op: 'insert', after: 1, text }),
    ).toBe(false);
    expect(await wrong('在开头加一段摘要', { op: 'insert', after: 3, text })).toBe(true);
    expect(await wrong('Add a summary', { op: 'insert', at: 'end', text })).toBe(false);
  });

  it('finds words about the text in the text', async () => {
    const meta = async (text: string) => {
      const { wanted, changes } = await wants(
        'Make it clearer',
        [terms],
        [{ op: 'rewrite', p: 1, text }],
      );
      return wanted.aboutItself(changes);
    };
    expect(await meta(`Here is the revised paragraph: ${terms}`)).toHaveLength(1);
    expect(await meta(`${terms} (Note: I shortened this.)`)).toHaveLength(1);
    expect(await meta(terms.replace('delivers', 'ships'))).toHaveLength(0);
  });

  const plan: Given[] = ['# Goals', 'A', 'B', '# Terms', 'C', 'D', '# Dates', 'E'];
  it('knows when every paragraph is meant, and of which part', async () => {
    const through = async (words: string) => {
      const { goesThrough, scope } = (await wants(words, plan)).wanted;
      return goesThrough ? (scope ?? 'all') : undefined;
    };
    for (const words of [
      'Proofread this document',
      'Proofread',
      'Translate the whole text into German',
      'Make the whole document more formal',
      '把全文翻译成英文',
      '翻译成英文',
      '检查全文的错别字',
    ])
      expect([words, await through(words)]).toEqual([words, 'all']);
    for (const words of [
      'Make it shorter',
      'Rewrite the second paragraph',
      'Translate the second paragraph into German',
      '把这段翻译成英文',
      '在开头加一段摘要',
      'What is the notice period?',
    ])
      expect([words, await through(words)]).toEqual([words, undefined]);
    expect(await through('Proofread the section Terms')).toEqual({ from: 4, to: 6 });
    expect(await through('Polish Terms and Dates')).toEqual({ from: 4, to: 8 });
  });

  it('names no other place with “this paragraph”', async () => {
    const elsewhere = async (words: string) => {
      const doc = documentWith([terms, terms]);
      doc.selected = { from: { at: 2, offset: 0 }, to: { at: 2, offset: 12 } };
      const read = await readDocument(doc);
      const context = { materials: [], includeImages: false };
      return new Wanted({ words, read, turns: [], context, today: '2026-12-30' }).isElsewhere;
    };
    expect(await elsewhere('Shorten this sentence')).toBe(false);
    expect(await elsewhere('把这一段改短')).toBe(false);
    expect(await elsewhere('Shorten the first paragraph')).toBe(true);
  });

  it('knows when all has to be read before anything can be said or written', async () => {
    const needs = async (words: string) => (await wants(words, plan)).wanted.needsAll;
    for (const words of [
      'Summarize this document',
      'Write an executive summary at the top.',
      'Organize this operating plan into goals, owners and milestones.',
      'What are the risks in this contract?',
      'Are there any typos?',
      '在开头加一段摘要',
      '列出所有截止日期',
      '这份文档讲了什么？',
    ])
      expect([words, await needs(words)]).toEqual([words, true]);
    for (const words of [
      'Proofread this document',
      'What is the notice period?',
      'Summarize the section Terms',
      'Summarize this section',
      'Make the second paragraph shorter',
      '把标题改短一点',
    ])
      expect([words, await needs(words)]).toEqual([words, false]);
  });

  it('notices changes to what the request isn’t about', async () => {
    const strays = async (words: string, operations: object[], turns: object[] = []) => {
      const { wanted, changes } = await wants(words, plan, operations, { turns });
      return wanted.elsewhere(changes).at;
    };
    const both = [
      { op: 'rewrite', p: 5, text: 'C again' },
      { op: 'rewrite', p: 2, text: 'A again' },
    ];
    expect(await strays('Make the section Terms clearer', both)).toEqual([2]);
    expect(await strays('把第二段改短', [{ op: 'format', p: '1-3', bold: true }])).toEqual([1, 2]);
    expect(await strays('Delete the last paragraph', [{ op: 'delete', p: '7-8' }])).toEqual([7]);
    // What comes from there may go anywhere, and so may a remark.
    expect(
      await strays('Sum up the section Terms at the top', [
        { op: 'insert', at: 'start', text: 'C and D.' },
        { op: 'comment', p: 1, text: 'Which ones?' },
      ]),
    ).toEqual([]);
    for (const words of ['Make it clearer', 'Shorten the whole document', 'Polish all but Terms'])
      expect([words, await strays(words, both)]).toEqual([words, []]);
    // “Shorter” goes on with what was changed last, where that is one place.
    const after = (...places: string[]) => [{ words: 'x', say: '', done: ['x'], places }];
    for (const words of [
      'Shorter',
      'a bit friendlier please',
      'As three bullet points',
      '再短一点',
    ])
      expect([words, await strays(words, both, after('¶5 “C”', '¶6 “D”'))]).toEqual([words, [2]]);
    expect(await strays('改成英文', both, after('¶5 “C”'))).toEqual([2]);
    expect(await strays('Shorter', both, after('¶2 “A”', '¶8 “E”'))).toEqual([]);
    expect(await strays('Shorter', both, after('¶5 “It read otherwise”'))).toEqual([]);
    expect(await strays('Shorter', both)).toEqual([]);
    expect(await strays('Proofread the document', both, after('¶5 “C”'))).toEqual([]);
    expect(await strays('Add a summary', both, after('¶5 “C”'))).toEqual([]);
  });

  it('holds texts of several languages against each other by how much they say', async () => {
    const gone = async (words: string, given: Given[], operations: object[]) => {
      const { wanted, changes, resolved } = await wants(words, given, operations);
      return wanted.unasked(changes, resolved).length > 0;
    };
    const chinese = '供应商在十四天内交货，客户收到货物后支付一千二百欧元。';
    const rewrite = (text: string) => [{ op: 'rewrite', p: 1, text }];
    expect(await gone('翻译成中文', [terms], rewrite(chinese))).toBe(false);
    expect(await gone('Translate it', [chinese], rewrite(terms))).toBe(false);
    expect(await gone('翻译成中文', [terms], rewrite('供应商交货。'))).toBe(true);
    // One that is deleted and written anew at its place is rewritten.
    const anew = (after: number) => [
      { op: 'delete', p: 2 },
      { op: 'insert', after, text: chinese },
    ];
    const given = ['# Terms', terms, 'Another one.', 'The end.'];
    expect(await gone('Translate it into Chinese', given, anew(2))).toBe(false);
    expect(await gone('Say it in your own words', given, anew(1))).toBe(false);
    expect(await gone('Say it in your own words', given, anew(4))).toBe(true);
  });

  it('misses what a paragraph loses that is split', async () => {
    const [first, second] = [
      '当然，这个办法并不适合所有的团队。值班的同事仍然需要轮班，遇到紧急故障的时候，规则也要让步。',
      '但是，大多数时候，我们缺的不是时间，而是一段不被打断的时间。',
    ];
    const gone = async (...texts: string[]) => {
      const operations = [
        { op: 'delete', p: 2 },
        ...texts.map((text) => ({ op: 'insert', after: 2, text })),
      ];
      const given = ['# 总结', first + second, '谢谢。'];
      const { wanted, changes, resolved } = await wants('这段太长了，拆成两段', given, operations);
      return wanted.unasked(changes, resolved).length > 0;
    };
    // The second half is gone, and nobody says so.
    expect(await gone(first)).toBe(true);
    expect(await gone(second)).toBe(true);
    expect(await gone(first, second)).toBe(false);
    expect(
      await gone(
        '这个办法不是每个团队都能用：有人要值班，有急事也得处理。真正难得的是整块的时间。',
      ),
    ).toBe(false);
  });

  it('notices texts that are for other paragraphs', async () => {
    const letter = ['Dear Mr. Lindqvist,', terms, 'Hausmann GmbH'];
    const wrong = async (words: string, ...texts: string[]) => {
      const { wanted, changes, resolved } = await wants(
        words,
        letter,
        texts.map((text, i) => ({ op: 'rewrite', p: i + 1, text })),
      );
      const strange = wanted.misfits(changes).map(({ was }) => was);
      expect(wanted.unasked(changes, resolved).length > 0).toBe(strange.length > 0);
      return strange;
    };
    const german = 'Der Lieferant liefert in 14 Tagen, und der Kunde zahlt 1.200 Euro bei Erhalt.';
    const all = 'Translate the letter into German';
    expect(await wrong(all, 'Sehr geehrter Herr Lindqvist,', german, 'Hausmann GmbH')).toEqual([]);
    expect(await wrong(all, german, 'Hausmann GmbH')).toEqual(['Dear Mr. Lindqvist,']);
    expect(await wrong('Shorter', letter[0], terms.slice(0, 60), german)).toEqual([letter[2]]);
    // More words for the same are no others.
    const more = 'Dear Mr. Lindqvist, we hope that this letter finds you well after a long year.';
    expect(await wrong('Make it friendlier', more)).toEqual([]);
    expect(await wrong('Replace the greeting with a sentence', german)).toEqual([]);
  });

  it('knows whether what is to be moved is where it is wanted', async () => {
    const wrong = async (words: string, ...operations: object[]) => {
      const { wanted, resolved } = await wants(words, plan, operations);
      return wanted.notBeside(resolved);
    };
    const words = 'Move “Dates” before “Terms”';
    expect(await wrong(words)).toEqual(
      '“Dates” is still behind “Terms”, and is to come before it: {"op":"move","section":7,"before":4} does that.',
    );
    expect(await wrong(words, { op: 'move', section: 7, before: 4 })).toBeUndefined();
    expect(await wrong('把“Dates”移到“Goals”后面', { op: 'move', p: 8, after: 3 })).toEqual(
      '“Dates” isn’t right behind “Goals”: {"op":"move","section":7,"after":3} puts it there.',
    );
    expect(await wrong('Move the last paragraph after the first paragraph')).toEqual(
      '“E” isn’t right behind “A”: {"op":"move","p":8,"after":2} puts it there.',
    );
    expect(
      await wrong(words, { op: 'delete', section: 7 }, { op: 'insert', after: 3, text: '# Dates' }),
    ).toEqual(
      '“Dates” is to be moved as it is, not deleted and written anew: {"op":"move","section":7,"before":4} does that.',
    );
    expect(await wrong('Move “Goals” before “Terms”')).toBeUndefined();
    expect(await wrong('Move the photo before the text')).toBeUndefined();
  });

  it('knows longer words that a term is a part of', async () => {
    const texts = ['客户须知', '客户请使用客户端。', '大客户和客户群另有约定。', '没有别的。'];
    const inside = async (operation: object) => {
      const { wanted, changes } = await wants('把“客户”改成“用户”', texts, [operation]);
      return wanted.compounds(changes);
    };
    const replace = { op: 'replace', find: '客户', with: '用户' };
    expect(await inside(replace)).toEqual({ term: '客户', words: ['客户端'], at: [2] });
    expect(await inside({ ...replace, except: ['客户端'] })).toBeUndefined();
    expect(await inside({ ...replace, find: '约定', with: '协议' })).toBeUndefined();
  });

  it('knows which slips a request is about', async () => {
    const kinds = async (words: string) => (await wants(words, ['A'])).wanted.noticing?.join(' ');
    expect(await kinds('删掉空行')).toBe('empty');
    expect(await kinds('标题编号不对，改一下')).toBe('headings levels uneven numbers');
    expect(await kinds('Fix the typos')).toContain('slip');
    expect(await kinds('Fix the typos')).not.toContain('looks');
    expect(await kinds('Adjust the headings, numbering and formatting.')).toContain('looks');
    for (const words of ['Clean it up', 'What is wrong with it?', '检查一下'])
      expect([words, await kinds(words)]).toEqual([words, undefined]);
  });
});
