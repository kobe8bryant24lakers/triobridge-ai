import { describe, expect, it } from 'vitest';
import { blocksOf, partsOf } from '../src/document/blocks';

const words = (parts: { text: string }[]) => parts.map(({ text }) => text).join('');
const shape = (text: string) =>
  blocksOf(text).map((block) =>
    block.kind === 'table'
      ? block.rows
      : [block.role, block.level ?? block.item, words(block.parts)],
  );

describe('new text from Markdown', () => {
  it('makes headings, paragraphs and lists of it', () => {
    expect(
      shape('## Summary\n\nSales grew.\n\n- North\n- South\n  - Leeds\n\n1. First\n2. Second'),
    ).toEqual([
      ['heading', 2, 'Summary'],
      ['body', undefined, 'Sales grew.'],
      ['item', { depth: 0, ordered: false }, 'North'],
      ['item', { depth: 0, ordered: false }, 'South'],
      ['item', { depth: 1, ordered: false }, 'Leeds'],
      ['item', { depth: 0, ordered: true }, 'First'],
      ['item', { depth: 0, ordered: true }, 'Second'],
    ]);
  });

  it('keeps every line a paragraph of its own, as models mean them', () => {
    expect(shape('Dear Ann,\nthank you for the offer.\n\nBest regards\nBen')).toEqual([
      ['body', undefined, 'Dear Ann,'],
      ['body', undefined, 'thank you for the offer.'],
      ['body', undefined, 'Best regards'],
      ['body', undefined, 'Ben'],
    ]);
    expect(shape('第一段。\n第二段。')).toHaveLength(2);
    expect(blocksOf('  \n ')).toEqual([]);
  });

  it('makes tables of rows with as many cells as the first', () => {
    expect(
      shape('| Goal | Owner |\n| --- | --- |\n| Open **two** shops | Ann |\n| Hire |'),
    ).toEqual([
      [
        ['Goal', 'Owner'],
        ['Open two shops', 'Ann'],
        ['Hire', ''],
      ],
    ]);
  });

  it('keeps bold, italic and struck words, links and code, and nothing else', () => {
    expect(
      partsOf('Pay **within 30 days** by *bank transfer*, see [the terms](https://a.example/t).'),
    ).toEqual([
      { text: 'Pay ' },
      { text: 'within 30 days', look: { bold: true } },
      { text: ' by ' },
      { text: 'bank transfer', look: { italic: true } },
      { text: ', see ' },
      { text: 'the terms', link: 'https://a.example/t' },
      { text: '.' },
    ]);
    expect(partsOf('***both*** ~~gone~~')).toEqual([
      { text: 'both', look: { bold: true, italic: true } },
      { text: ' ' },
      { text: 'gone', look: { strike: true } },
    ]);
    // Only web addresses are links, and markup of a page is text.
    expect(partsOf('[here](javascript:alert(1)) <b>x</b>').map(({ link }) => link)).toEqual(
      expect.not.arrayContaining([expect.stringContaining('javascript')]),
    );
    expect(words(partsOf('a <b>x</b> b'))).toBe('a <b>x</b> b');
  });

  it('takes a year or a number at the start of a line for words, not for a list', () => {
    expect(shape('2026. That was the year.')).toEqual([
      ['body', undefined, '2026. That was the year.'],
    ]);
    expect(shape('3. Third')).toEqual([['item', { depth: 0, ordered: true }, 'Third']]);
  });

  it('knows quotes and rules, and leaves out what a page would show otherwise', () => {
    expect(shape('> Well said.\n\n---\n\n```\nx = 1\ny = 2\n```')).toEqual([
      ['quote', undefined, 'Well said.'],
      ['body', undefined, 'x = 1'],
      ['body', undefined, 'y = 2'],
    ]);
    // A model may put all of it into a fence.
    expect(shape('```markdown\n# A\n\nText\n```')).toEqual([
      ['heading', 1, 'A'],
      ['body', undefined, 'Text'],
    ]);
  });

  it('leaves what is in brackets as it is: a blank is no link', () => {
    const text = '- [开始]:[结束]：开业剪彩。\n- [开始]:[结束]：免费试饮，仅限 [人数] 名。';
    expect(blocksOf(text).map((block) => (block.kind === 'paragraph' ? block.parts : []))).toEqual([
      [{ text: '[开始]:[结束]：开业剪彩。' }],
      [{ text: '[开始]:[结束]：免费试饮，仅限 [人数] 名。' }],
    ]);
  });
});
