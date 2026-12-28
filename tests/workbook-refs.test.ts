import { describe, expect, it } from 'vitest';
import {
  MOST_COLUMNS,
  MOST_ROWS,
  addressOf,
  columnName,
  columnNumber,
  overlaps,
  parseArea,
  referencesIn,
  relativeTo,
  shifted,
} from '../src/workbook/refs';

const at = (text: string) => parseArea(text, 'Sales');

describe('addresses', () => {
  it('names columns as Excel does', () => {
    expect([1, 26, 27, 702, 703, MOST_COLUMNS].map(columnName)).toEqual([
      ...['A', 'Z', 'AA', 'ZZ', 'AAA', 'XFD'],
    ]);
    expect(['A', 'z', 'AA', 'XFD'].map(columnNumber)).toEqual([1, 26, 27, MOST_COLUMNS]);
  });

  it('reads cells, ranges, whole columns and rows, with or without a sheet', () => {
    expect(at('B2')).toEqual({ sheet: 'Sales', top: 2, left: 2, bottom: 2, right: 2 });
    expect(at('$C$5:$B$2')).toEqual({ sheet: 'Sales', top: 2, left: 2, bottom: 5, right: 3 });
    expect(at('Costs!a1:c3')).toMatchObject({ sheet: 'Costs', bottom: 3, right: 3 });
    expect(at("'It''s Q1 2026'!D4")).toMatchObject({ sheet: "It's Q1 2026", top: 4 });
    // As models write it.
    expect(at('Q1 2026!D4')).toMatchObject({ sheet: 'Q1 2026', top: 4 });
    expect(at('销售汇总!B:B')).toEqual({
      ...{ sheet: '销售汇总', top: 1, left: 2, bottom: MOST_ROWS, right: 2 },
    });
    expect(at('5:7')).toMatchObject({ top: 5, bottom: 7, left: 1, right: MOST_COLUMNS });
    for (const wrong of ['', 'Sales', 'A0', 'XFE1', 'A1048577', 'B2:', 'Sales!', '1:0'])
      expect(at(wrong), wrong).toBeUndefined();
  });

  it('writes them back, with quotes where Excel needs them', () => {
    const back = (text: string) => addressOf(at(text)!);
    expect(back('B2:C5')).toBe('Sales!B2:C5');
    expect(back('销售汇总!B:C')).toBe('销售汇总!B:C');
    expect(back("'It''s Q1'!5:5")).toBe("'It''s Q1'!5:5");
    expect(back('2026!A1')).toBe("'2026'!A1");
    // It would be a cell otherwise.
    expect(back("'AB12'!A1")).toBe("'AB12'!A1");
    expect(addressOf(at('Costs!B2')!, false)).toBe('B2');
  });

  it('knows which ones overlap', () => {
    expect(overlaps(at('A1:C3')!, at('C3:D4')!)).toBe(true);
    expect(overlaps(at('A1:C3')!, at('D1:D9')!)).toBe(false);
    expect(overlaps(at('A1')!, at('Costs!A1')!)).toBe(false);
  });
});

describe('references in a formula', () => {
  const found = (formula: string) =>
    referencesIn(formula, 'Sales').map((area) => addressOf(area, area.sheet !== 'Sales'));

  it('finds them, and nothing that only looks like one', () => {
    expect(found('=SUM(B2:B9)-$C$3*2')).toEqual(['B2:B9', 'C3']);
    expect(found("=VLOOKUP(A2,Prices!A:C,3,0)&'Q1 2026'!B2")).toEqual([
      ...['A2', 'Prices!A:C', "'Q1 2026'!B2"],
    ]);
    // A function, a text, a name and a column of a table.
    expect(found('=LOG10(A1)&"B2"&Tax_B2&Table1[C3]&TRUE')).toEqual(['A1']);
    expect(found('=SUM(3:4)/1.5E10')).toEqual(['3:4']);
    expect(found('=IF(#REF!>1,"a ""B1""",'.concat("'B2'!C1)"))).toEqual(["'B2'!C1"]);
  });
});

describe('a formula in another place', () => {
  it('moves what is relative, and leaves the rest', () => {
    expect(shifted('=C2/B2', 3, 0)).toBe('=C5/B5');
    expect(shifted('=$C2/B$2+$D$1', 3, 2)).toBe('=$C5/D$2+$D$1');
    expect(shifted('=SUM(\'Q1 2026\'!A1:B2)&"A1"', 1, 1)).toBe('=SUM(\'Q1 2026\'!B2:C3)&"A1"');
    expect(shifted('=SUM(A:A)+SUM(2:2)', 1, 1)).toBe('=SUM(B:B)+SUM(3:3)');
    expect(shifted('=LOG10(A1)', 1, 0)).toBe('=LOG10(A2)');
    // Off the sheet, as in Excel.
    expect(shifted('=A1+B2', -1, 0)).toBe('=#REF!+B1');
  });

  it('is the same formula wherever it stands', () => {
    // C2/B2 in D2 and C9/B9 in D9 do the same.
    expect(relativeTo('=C2/B2', 2, 4)).toBe(relativeTo('=C9/B9', 9, 4));
    expect(relativeTo('=C2/$B$1', 2, 4)).not.toBe(relativeTo('=C9/B9', 9, 4));
    expect(relativeTo('=sum(a2:C2)', 2, 4)).toBe(relativeTo('=SUM(A3:C3)', 3, 4));
  });
});
