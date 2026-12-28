import { describe, expect, it } from 'vitest';
import { withCells } from '../src/agent/book/formula';
import { readBook } from '../src/agent/book/read';
import { bookWith } from './helpers/book';

const block = async (heads: string[]) => {
  const read = await readBook(
    bookWith({ S: [heads, heads.map((_, i) => i), heads.map(() => 2)] }),
    {
      words: '',
    },
  );
  return read.blocks.get('S')![0];
};

describe('a formula with the names of columns', () => {
  it('gets the cells of its row, in brackets or not', async () => {
    const own = await block(['Unit price', 'Units', '单价', 'Price']);
    expect(withCells('=[Unit price]*Units', own, 2)).toBe('=A2*B2');
    expect(withCells('=Orders[@[Unit price]]*Orders[@Units]', own, 5)).toBe('=A5*B5');
    expect(withCells('=IF(单价>5,"单价",Units)', own, 3)).toBe('=IF(C3>5,"单价",B3)');
    expect(withCells('=unit price-B2', own, 2)).toBe('=A2-B2');
  });
  it('keeps what only looks like one', async () => {
    const own = await block(['Sum', '2026', 'Q1', 'Jan', 'Rate']);
    expect(withCells('=SUM(D2:D9)*2026', own, 2)).toBe('=SUM(D2:D9)*2026');
    expect(withCells("=Q1+[Q1]+Jan!B2+'Jan'!B2+Jan", own, 2)).toBe("=Q1+C2+Jan!B2+'Jan'!B2+D2");
    expect(withCells('=RATE(1,2,3)+Rates', own, 2)).toBe('=RATE(1,2,3)+Rates');
    expect(withCells('=[2026]*[Other]', own, 2)).toBe('=B2*[Other]');
  });
});
