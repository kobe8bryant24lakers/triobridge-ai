import { describe, expect, it } from 'vitest';
import { withCells } from '../src/agent/book/formula';
import { readBook } from '../src/agent/book/read';
import { wrongArguments } from '../src/workbook/calc';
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

describe('a formula with too few or too many arguments', () => {
  // Excel doesn’t take it, and says little about why.
  it('is told apart, with what the function takes', () => {
    expect(wrongArguments('=SUMIFS(A:A,B:B,1)/COUNTIFS(A:A,B:B,1)')).toBe(
      'COUNTIFS takes a range and a criterion, and more such pairs, and has 3 arguments here',
    );
    expect(wrongArguments('=SUMIFS(A:A,B:B)')).toBe(
      'SUMIFS takes the range to add up, then a range and a criterion, and more such pairs, and has 2 arguments here',
    );
    expect(wrongArguments('=IFERROR(A1)')).toBe('IFERROR takes 2 arguments, and has 1 here');
    expect(wrongArguments('=ROUND(SUM(A1:A3),1,2)')).toBe(
      'ROUND takes 2 arguments, and has 3 here',
    );
    expect(wrongArguments('=IF(A1)')).toBe('IF takes 2 to 3 arguments, and has 1 here');
    for (const right of [
      '=IF(A1>0,COUNTIFS(A:A,1,B:B,"x,y"),"")',
      '=SUM(A1:A3,5)+ROW()+TODAY()+MADE.UP(1,2)',
      '=VLOOKUP(A1,B:C,2)&TEXT(A1,"#,##0")',
      '=IF(A1,,1)',
      'no formula',
    ])
      expect(wrongArguments(right)).toBeUndefined();
  });
});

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
  it('leaves the name of a column of another sheet to those who know that one', async () => {
    const own = await block(['Region', 'Revenue']);
    expect(withCells('=Revenue/COUNTIF(Sales!Region,Region)', own, 2)).toBe(
      '=B2/COUNTIF(Sales!Region,A2)',
    );
  });
  it('gets the whole column where a function takes many cells', async () => {
    const own = await block(['Region', 'Revenue', 'Q1', 'Q2']);
    const all = (formula: string) => withCells(formula, own, 3);
    expect(all('=[Revenue]/SUM([Revenue])')).toBe('=B3/SUM($B$2:$B$3)');
    expect(all('=SUMIFS([Revenue],[Region],[@Region])')).toBe('=SUMIFS($B$2:$B$3,$A$2:$A$3,A3)');
    // Said without the sign for the row, what is looked for is that of the row all the same.
    expect(all('=SUMIFS([Revenue], [Region], [Region], [Q1], ">0")')).toBe(
      '=SUMIFS($B$2:$B$3, $A$2:$A$3, A3, $C$2:$C$3, ">0")',
    );
    expect(all('=RANK([Revenue],[Revenue])')).toBe('=RANK(B3,$B$2:$B$3)');
    expect(all('=COUNTIF(Region,Region)>1')).toBe('=COUNTIF($A$2:$A$3,A3)>1');
    expect(all('=INDEX([Revenue],MATCH("North",[Region],0))')).toBe(
      '=INDEX($B$2:$B$3,MATCH("North",$A$2:$A$3,0))',
    );
    // Several columns are added up in each row, and so is what is worked out.
    expect(all('=SUM([Q1],[Q2])')).toBe('=SUM(C3,D3)');
    expect(all('=IF([Q1]=0,"",MAX([Q1]-[Q2],0))')).toBe('=IF(C3=0,"",MAX(C3-D3,0))');
    expect(all('=AVERAGE([@Revenue])')).toBe('=AVERAGE(B3)');
  });
});
