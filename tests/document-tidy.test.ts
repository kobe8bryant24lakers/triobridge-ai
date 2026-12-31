import { describe, expect, it } from 'vitest';
import { flaws, tidied } from '../src/document/tidy';

const found = (text: string) => flaws(text).map(({ kind, words }) => [kind, words]);

describe('what is wrong with the form of a text', () => {
  it('finds words that come twice, and leaves those that may', () => {
    expect(found('We met in the the office.')).toEqual([['repeated', 'the the']]);
    expect(found('He had had enough. I know that that is so.')).toEqual([]);
    expect(found('这是我们的的产品。大家常常看看，谢谢。')).toEqual([['repeated', '的的']]);
    expect(tidied('In in the end, the the end.')).toBe('In the end, the end.');
    expect(tidied('这是我们的的产品。')).toBe('这是我们的产品。');
  });

  it('finds stray spaces', () => {
    expect(found('Two  spaces and one before , here ')).toEqual([
      ['spaces', 'Two  spaces'],
      ['spaces', 'before ,'],
      ['spaces', 'here '],
    ]);
    expect(tidied('Two  spaces and one before , here ')).toBe('Two spaces and one before, here');
    // Between Chinese characters there is none, but beside Latin words there may be one.
    expect(tidied('我们 的产品 支持 Word 和 Excel。')).toBe('我们的产品支持 Word 和 Excel。');
    expect(found('Section 1.  Two spaces after a full stop.')).toEqual([]);
    // After the first sentence there may be one, as after a heading in the line.
    expect(found('更小的安装包。 以前要大得多， 现在不用了。')).toEqual([['spaces', '， 现']]);
    // An address keeps its form, and so does what is lined up with spaces.
    expect(found('Name:      Ann')).toEqual([]);
    expect(found('目  录')).toEqual([]);
  });

  it('finds half-width punctuation among Chinese characters', () => {
    expect(found('我们测试了三项,结果良好.')).toEqual([
      ['punctuation', '项,'],
      ['punctuation', '好.'],
    ]);
    expect(tidied('我们测试了三项,结果良好.(见附件)')).toBe('我们测试了三项，结果良好。（见附件）');
    // Numbers, times, file names and English sentences keep theirs.
    const fine = '增长 12.5%，10:30 开始，见 plan.docx。Sales grew, too.';
    expect([found(fine), tidied(fine)]).toEqual([[], fine]);
  });

  it('leaves English sentences alone that only quote something', () => {
    const fine = 'Say “tidy this”, “go on” or 改回去, and it is done.';
    expect([found(fine), tidied(fine)]).toEqual([[], fine]);
  });

  it('does only what is asked', () => {
    const text = 'the the  end , 好,的的';
    expect(tidied(text, ['spaces'])).toBe('the the end, 好,的的');
    expect(tidied(text, ['repeated'])).toBe('the  end , 好,的');
    expect(tidied('', ['spaces'])).toBe('');
  });

  it('finds brackets and quotes that are open', () => {
    expect(found('The offer (see page 3 is valid.')).toEqual([['open', '(see page 3 is valid.']]);
    expect(found('他说“明天见。')).toEqual([['open', '“明天见。']]);
    expect(found('All (is) “well” (here [and] there).')).toEqual([]);
    // A list of the form a) b) has no opening ones.
    expect(found('a) first, b) second :)')).toEqual([]);
  });

  it('finds places that are still to be filled in', () => {
    expect(found('Signed by [name] on XX May. Budget: TBD. 负责人：待定')).toEqual([
      ['blank', '[name]'],
      ['blank', 'XX'],
      ['blank', 'TBD'],
      ['blank', '待定'],
    ]);
    expect(found('See [1] and [Smith 2020], item XXL.')).toEqual([]);
    expect(found('Call [Range.insertText] or [update].')).toEqual([]);
  });

  it('finds common slips of Chinese words', () => {
    expect(found('请登陆系统修改帐号，其它问题联系我们。')).toEqual([
      ['slip', '登陆系统 → 登录系统'],
      ['slip', '帐号 → 账号'],
    ]);
    expect(found('部队在诺曼底登陆。')).toEqual([]);
  });
});

describe('several words that come twice', () => {
  it('are found in a row, in Chinese and in English', () => {
    expect(tidied('应在收到发票后收到发票后 15 天内付款。')).toBe('应在收到发票后 15 天内付款。');
    expect(tidied('Pay at the end of the end of the month.')).toBe('Pay at the end of the month.');
    for (const text of [
      '讨论讨论再说。',
      '一步一步来。',
      'They had had enough of it.',
      '哈哈哈哈！',
    ])
      expect(tidied(text)).toBe(text);
  });
});
