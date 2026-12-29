import { describe, expect, it } from 'vitest';
import { dateFormatOf, evaluate, malformed, meets, type Sheets } from '../src/workbook/calc';
import type { Cell } from '../src/workbook/types';

const cells: Record<string, Cell[][]> = {
  Sales: [
    ['Region', 'Product', 'Units', 'Price', 'Cost'],
    ['North', 'Tea', 10, 4, 1],
    ['South', 'Tea', 5, 4, 1],
    ['north', 'Coffee', 8, 5, 2],
    ['East', 'Coffee', null, 5, 2],
    ['South', 'Mug', 0, 9, '#N/A'],
  ],
  'Q1 2026': [
    ['Tea', 1.5],
    ['Coffee', 2],
  ],
};
const book: Sheets = {
  cell: (sheet, row, column) => cells[sheet]?.[row - 1]?.[column - 1] ?? null,
  extent: (sheet) => cells[sheet] && { rows: cells[sheet].length, columns: cells[sheet][0].length },
};
const gives = (formula: string, row = 2, column = 7) =>
  evaluate(formula, { sheet: 'Sales', row, column }, book);

describe('formulas worked out here', () => {
  it.each<[string, Cell]>([
    ['=1+2*3', 7],
    ['=(1+2)*3^2', 27],
    // Excel takes the sign first.
    ['=-2^2', 4],
    ['=10%*50', 5],
    ['=ROW()-1', 1],
    ['=ROW(A7)+COLUMN()+ROWS(A2:A6)+COLUMNS(A:C)', 7 + 7 + 5 + 3],
    ['=DATEDIF(DATE(2024,1,31),DATE(2026,3,1),"y")', 2],
    ['=DATEDIF(DATE(2024,1,31),DATE(2026,3,1),"m")', 25],
    ['=DATEDIF(DATE(2026,1,5),DATE(2026,1,9),"d")', 4],
    ['=DAYS(DATE(2026,1,9),DATE(2026,1,5))', 4],
    // Monday the 5th to Friday the 16th, and ten working days after the 5th.
    ['=NETWORKDAYS(DATE(2026,1,5),DATE(2026,1,16))', 10],
    ['=WORKDAY(DATE(2026,1,5),10)-DATE(2026,1,5)', 14],
    ['=TRUNC(-2.78,1)', -2.7],
    ['=CEILING(12.1,5)+FLOOR(12.9,5)', 25],
    ['=ROUND(PMT(0.06/12,12,-1000),2)', 86.07],
    ['=ROUND(STDEV(D2:D6),3)', 2.074],
    ['=7-2-1', 4],
    ['="a"&1+1&"b"', 'a2b'],
    ['=C2*D2', 40],
    ['=C5*D5', 0],
    ['=C2>5', true],
    ['="Tea"="TEA"', true],
    ['=C2/C6', '#DIV/0!'],
    ['=A2*2', '#VALUE!'],
    ['=E6+1', '#N/A'],
    ['=IFERROR(C2/C6,"none")', 'none'],
  ])('%s is %s', (formula, value) => expect(gives(formula)).toBe(value));

  it.each<[string, Cell]>([
    ['=SUM(C2:C6)', 23],
    ['=SUM(C:C)', 23],
    ['=AVERAGE(C2:C6)', 5.75],
    ['=COUNT(C1:C6)', 4],
    ['=COUNTA(A1:A6)', 6],
    ['=COUNTBLANK(C2:C6)', 1],
    ['=MAX(C2:C6)-MIN(C2:C6)', 10],
    ['=SUM(E2:E6)', '#N/A'],
    ['=ROUND(10/3,2)', 3.33],
    ['=ROUND(2.5,0)', 3],
    ['=ROUND(-2.5,0)', -3],
    ['=SUMIF(A2:A6,"North",C2:C6)', 18],
    ['=SUMIFS(C2:C6,A2:A6,"South",B2:B6,"T*")', 5],
    ['=COUNTIFS(C2:C6,">=5",B2:B6,"<>Mug")', 3],
    ['=AVERAGEIF(A2:A6,A3,C2:C6)', 2.5],
    ['=SUMPRODUCT(C2:C6,D2:D6)', 100],
    ['=SUBTOTAL(109,C2:C6)', 23],
    ['=LARGE(C2:C6,2)', 8],
  ])('%s is %s', (formula, value) => expect(gives(formula)).toBe(value));

  it.each<[string, Cell]>([
    ['=IF(C2>5,"many","few")', 'many'],
    ['=IF(AND(C2>5,NOT(D2>5)),1,0)', 1],
    ["=VLOOKUP(B2,'Q1 2026'!A:B,2,FALSE)", 1.5],
    ['=VLOOKUP("Milk",\'Q1 2026\'!A1:B2,2,0)', '#N/A'],
    ["=INDEX('Q1 2026'!B1:B2,MATCH(B4,'Q1 2026'!A1:A2,0))", 2],
    ['=UPPER(LEFT(B2,1))&MID("coffee",2,9)', 'Toffee'],
    ['=TRIM("  a   b ")', 'a b'],
    ['=LEN(SUBSTITUTE("a-b-c","-",""))', 3],
    ['=YEAR(DATE(2026,3,5))*100+MONTH(DATE(2026,3,5))', 202603],
    ['=DAY(EOMONTH(DATE(2026,1,31),1))', 28],
    ['=TEXT(0.256,"0.0%")', '25.6%'],
    ['=DATEVALUE("2026-03-05")', 46086],
    ['=DATEVALUE("soon")', '#VALUE!'],
    ['=MROUND(13.13,0.05)', 13.15],
    ['=MROUND(-7,5)', '#NUM!'],
    ['=REPLACE("XS1001",1,2,"No. ")', 'No. 1001'],
    ['=ISBLANK(C5)', true],
  ])('%s is %s', (formula, value) => expect(gives(formula)).toBe(value));

  it('reads dates and shares in a condition as Excel does', () => {
    const days: Cell[] = [46081, 46096, 46127, '2026-03-15', null];
    const counted = (condition: string, cells = days) =>
      cells.filter((cell) => meets(condition)(cell)).length;
    expect(counted('>=2026-03-15')).toBe(2);
    expect(counted('<2026/3/15')).toBe(1);
    // A text that says it counts for “is”, as a number that is one does.
    expect(counted('2026-03-15')).toBe(2);
    expect(counted('<>2026-03-15')).toBe(3);
    expect(counted('>=50%', [0.5, 0.49, 1, '60%'])).toBe(2);
    // Months are labels of their own.
    expect(counted('2026-03', ['2026-03', '2026-04', 46082])).toBe(1);
  });

  it('tells which formulas give a date, and how that one looks', () => {
    // Column B holds dates here, and the third column of the sheet Tasks.
    const formatAt = ({ sheet, left }: { sheet: string; left: number }) =>
      (sheet === 'Tasks' ? left === 3 : left === 2) ? 'd.m.yyyy' : undefined;
    const format = (formula: string) => dateFormatOf(formula, 'S', formatAt);
    for (const formula of [
      ...['=B2', '=B2+C2', '=C2+B2-1', '=IF(B2="","",B2+C2)', '=MAX(B2:B9)', '=EDATE(B2,3)'],
      ...['=IFERROR(VLOOKUP(A2,Tasks!A:C,3,0),"")', '=INDEX(Tasks!C:C,MATCH(A2,Tasks!A:A,0))'],
    ])
      expect([formula, format(formula)]).toEqual([formula, 'd.m.yyyy']);
    for (const formula of ['=TODAY()+7', '=DATE(2026,1,C2)'])
      expect([formula, format(formula)]).toEqual([formula, 'yyyy-mm-dd']);
    for (const formula of [
      ...['=B3-B2', '=YEAR(B2)', '=C2*D2', '=COUNT(B2:B9)', '=TEXT(B2,"mmm")', '=B2>C2', '=NOW('],
      '=SUMIFS(C:C,B:B,">="&B2)',
    ])
      expect([formula, format(formula)]).toEqual([formula, undefined]);
  });

  it('leaves to Excel what it doesn’t know', () => {
    for (const formula of ['=XIRR(A1:A2,B1:B2)', '=Table1[Units]', '=MyRate*2', '=FILTER(A1:A6,1)'])
      expect(gives(formula), formula).toBeUndefined();
    expect(gives('=Nowhere!A1')).toBe('#REF!');
  });

  it('says what no formula can be, and nothing of what it only doesn’t know', () => {
    for (const wrong of ['=SUM(A1:A3', '=A1+*2', '=A1 A2 +', '=IF(,)+', '=)', '=', '=1,2'])
      expect(malformed(wrong), wrong).toBe(true);
    for (const right of [
      ...[
        '=SUM(A1:A3)',
        '=-A1%',
        '=Table1[[#This Row],[a (b)]]*2',
        '={1,2;3,4}',
        '=A1#',
        '=@A1:A3',
      ],
      ...[
        '=LET(x,1,x+1)',
        '=SUM((A1,B2))',
        '=IF(A1,,2)',
        '=SUM(A1:A9 A3:B3)',
        '=TRUE',
        '=INDEX(A:A,1):A9',
      ],
    ])
      expect(malformed(right), right).toBe(false);
  });
});
