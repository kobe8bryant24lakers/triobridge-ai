import { describe, expect, it } from 'vitest';
import { memoryDocument, type Given } from '../src/document/memory';
import { headingNumbers, noticed, type Noticed } from '../src/document/noticed';

const seen = (given: Given[]) => noticed(memoryDocument(given).info().paragraphs);
const of = (given: Given[], kind: Noticed['kind']) =>
  seen(given).filter((one) => one.kind === kind);
const long = 'This paragraph has quite a few words in it, as the text of a document does.';
const bold = (text: string): Given => ({ text, look: { bold: true } });

describe('what looks wrong in a document as a whole', () => {
  it('says nothing about one that is in order', () => {
    expect(
      seen(['# Plan', long, '## Goals', long, '- North', '- South', '## Budget', long]),
    ).toEqual([]);
  });

  it('gathers slips of form with the paragraphs they are in', () => {
    expect(
      seen(['# Plan', `In the the end, ${long}`, `${long}  And so on.`, 'Call [name].']),
    ).toEqual([
      { kind: 'repeated', at: [2], words: ['the the'] },
      { kind: 'blank', at: [4], words: ['[name]'] },
    ]);
  });

  it('finds one term in several spellings', () => {
    expect(
      of(
        [
          'Send an e-mail to the team. Each email is answered.',
          'The colour of the logo. One color only. An email again.',
          'The Customer signs. Then the Customer pays, and the customer gets the goods.',
          'We sign up and signed-up people sign.',
        ],
        'spellings',
      ),
    ).toEqual([
      { kind: 'spellings', at: [1, 2], words: ['email ×2', 'e-mail ×1'] },
      { kind: 'spellings', at: [2], words: ['colour ×1', 'color ×1'] },
      { kind: 'spellings', at: [3], words: ['Customer ×2', 'customer ×1'] },
    ]);
    // Now and then a capital is meant: a term has one mostly.
    expect(
      of(
        ['The title of the slide. Press the Title key, the Title.', 'Each title, any title.'],
        'spellings',
      ),
    ).toEqual([]);
    expect(of(['请用账号登录，帐号不要告诉别人。', '其它问题和其他要求。'], 'spellings')).toEqual([
      { kind: 'spellings', at: [2], words: ['其它 ×1', '其他 ×1'] },
    ]);
  });

  it('finds headings that are none, and levels that are left out', () => {
    expect(of(['# Plan', long, bold('Goals'), long, bold('Budget'), long], 'headings')).toEqual([
      { kind: 'headings', at: [3, 5], words: ['Goals', 'Budget'] },
    ]);
    // A sentence in bold is no heading, and neither is one line before nothing.
    expect(
      of([long, bold('This is really important for all of us.'), long, bold('End')], 'headings'),
    ).toEqual([]);
    expect(of(['# Plan', '### Details', long], 'levels')).toEqual([
      { kind: 'levels', at: [2], words: ['from 1 to 3'] },
    ]);
    // Typed like the other numbered ones, it is one of them.
    expect(of(['# 1 Plan', long, '2 Budget', long, '# 3 Staff', long], 'headings')).toEqual([
      { kind: 'headings', at: [3], words: ['2 Budget'] },
    ]);
  });

  it('finds headings that are counted together and have different levels', () => {
    expect(
      of(['# 1. Plan', long, '## 2. Goals', long, '# 3. Terms', '# 4. Dates', long], 'uneven'),
    ).toEqual([{ kind: 'uneven', at: [3], words: ['level 2, most have level 1'] }]);
    // Nobody can tell which one is right where there are only two, but they don't belong together.
    expect(of(['# 一、登录', '## 二、反馈', long], 'uneven')).toEqual([
      { kind: 'uneven', at: [1, 2], words: ['levels 1 and 2'] },
    ]);
    const deep = ['# 1. Plan', '## 1.1 Goals', '## 1.2 Shops', '# 2. Terms', '## 2.1 Rent'];
    expect(of(deep, 'uneven')).toEqual([]);
    // Counted anew under each chapter.
    expect(of(['# First', '## 1. A', '## 2. B', '# Second', '## 1. C'], 'uneven')).toEqual([]);
    expect(of(['# 1. A', '## Part', '### 1. B', '### 2. C', '# 2. D'], 'uneven')).toEqual([]);
  });

  it('counts typed numbers of headings', () => {
    const wrong = ['# 1. Plan', '## 1.1 Goals', '## 1.3 Shops', '# 3. Budget', '# 4. Staff'];
    expect(of(wrong, 'numbers')).toEqual([
      { kind: 'numbers', at: [3, 4, 5], words: ['1.3 → 1.2', '3. → 2.', '4. → 3.'] },
    ]);
    expect(of(['# 一、目标', '# 二、预算', '# 四、人员'], 'numbers')).toEqual([
      { kind: 'numbers', at: [3], words: ['四、 → 三、'] },
    ]);
    expect(of(['# 第一章 目标', '# 第三章 预算'], 'numbers')).toEqual([
      { kind: 'numbers', at: [2], words: ['第三章 → 第二章'] },
    ]);
    // Years, single numbers and a list that begins elsewhere are none.
    expect(of(['# 2025 in short', '# Outlook', '# 2027 in short'], 'numbers')).toEqual([]);
    expect(of(['# 4 Scope', '# 5 Terms', '# 6 End'], 'numbers')).toEqual([]);
    expect(of(['## 0.21.0 — May', '## 0.20.0 — April', '## 0.9.1 — March'], 'numbers')).toEqual([]);
    const { paragraphs } = memoryDocument(wrong).info();
    expect([...headingNumbers(paragraphs)]).toEqual([
      [3, { from: 0, to: 3, text: '1.2' }],
      [4, { from: 0, to: 2, text: '2.' }],
      [5, { from: 0, to: 2, text: '3.' }],
    ]);
  });

  it('counts numbers of headings that are only bold text, where there are no others', () => {
    const plain = [bold('一、经营'), long, bold('二、工作'), long, bold('四、问题'), long];
    expect(of([...plain, bold('五、计划'), long], 'numbers')).toEqual([
      { kind: 'numbers', at: [5, 7], words: ['四、 → 三、', '五、 → 四、'] },
    ]);
    expect(of(plain.slice(0, 4), 'numbers')).toEqual([]);
  });

  it('counts them as they were counted before something moved', () => {
    const texts = (given: Given[]) => memoryDocument(given).info().paragraphs;
    const before = texts(['# 2. A', '# 3. B', '# 4. C']);
    const moved = texts(['# 4. C', '# 2. A', '# 3. B']);
    const now = [...headingNumbers(moved, before)].map(([at, { text }]) => [at, text]);
    expect(now).toEqual([
      [1, '2.'],
      [2, '3.'],
      [3, '4.'],
    ]);
    const chapters = ['# 一、甲', '# 二、乙', '# 三、丙'];
    const [a, b, c] = chapters;
    expect(
      [...headingNumbers(texts([c, a, b]), texts(chapters))].map(([, { text }]) => text),
    ).toEqual(['一、', '二、', '三、']);
    // Two parts that each begin with 1 still do.
    const parts = ['# 1. A', '# 2. B', '# 1. C', '# 2. D'];
    expect(headingNumbers(texts(parts), texts(parts)).size).toBe(0);
  });

  it('finds lists that are typed', () => {
    expect(of([long, '- one', '- two'], 'dashes')).toEqual([]);
    expect(
      of(
        [long, { text: '- one' }, { text: '- two' }, long, { text: '1) a' }, { text: '2) b' }],
        'dashes',
      ),
    ).toEqual([{ kind: 'dashes', at: [2, 3, 5, 6], words: ['- one', '1) a'] }]);
    expect(of([long, { text: '- a dash of salt' }, long], 'dashes')).toEqual([]);
  });

  it('finds paragraphs that look different from most of their kind', () => {
    const other = { text: long, look: { font: 'Times New Roman', size: 12 } };
    expect(
      of(
        [
          long,
          long,
          other,
          long,
          '# A',
          '# B',
          '# C',
          { text: 'D', style: 'heading 1', look: { size: 20 } },
        ],
        'looks',
      ),
    ).toEqual([
      { kind: 'looks', at: [3], words: ['Times New Roman 12, most have Calibri 11'] },
      { kind: 'looks', at: [8], words: ['size 20, most have 16'] },
    ]);
    // Two of each: neither is the rule.
    expect(of([long, long, other, other], 'looks')).toEqual([]);
  });

  it('finds dates and quotes that are written in several ways', () => {
    expect(of(['Due on 5 March 2026 and 1 May 2026.', 'Signed on 2026-03-05.'], 'dates')).toEqual([
      { kind: 'dates', at: [2], words: ['5 March 2026 ×2', '2026-03-05 ×1'] },
    ]);
    expect(of(['合同于2026年3月5日签订。', '截止日期 2026/5/1。'], 'dates')).toHaveLength(1);
    expect(of(['Due on 5 March 2026.', 'Room 2026-B, 10/12 of them.'], 'dates')).toEqual([]);
    expect(of(['“One” and “two”', 'He said "three".'], 'quotes')).toEqual([
      { kind: 'quotes', at: [2], words: ['“ ” ×2', '" " ×1'] },
    ]);
  });

  it('finds empty paragraphs that are there for the room between others', () => {
    expect(of([long, '', '', long, '', long], 'empty')).toEqual([
      { kind: 'empty', at: [2, 3, 5], words: [] },
    ]);
    // The last one is always there.
    expect(of([long, ''], 'empty')).toEqual([]);
  });
});
