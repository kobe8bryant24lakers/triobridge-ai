import { describe, expect, it } from 'vitest';
import { parseArea, type Shift } from '../src/workbook/refs';
import { followed, shiftOf } from '../src/workbook/steps';
import type { Step } from '../src/workbook/types';

const at = (range: string) => parseArea(range, 'S')!;
const gone = (range: string, along: Shift['along'] = 'rows'): Shift => ({
  area: at(range),
  added: false,
  along,
});
const come = (range: string, along: Shift['along'] = 'rows'): Shift => ({
  area: at(range),
  added: true,
  along,
});

describe('steps after cells have come or gone', () => {
  it('go where their cells are now', () => {
    const style: Step = { do: 'style', sheet: 'S', range: 'A5:C9', look: { bold: true } };
    expect(followed(style, [gone('2:3')])).toEqual([{ ...style, range: 'A3:C7' }]);
    expect(followed(style, [gone('2:3'), come('1:1')])).toEqual([{ ...style, range: 'A4:C8' }]);
    // Nothing is left of them.
    expect(followed(style, [gone('5:9')])).toEqual([]);
    expect(followed({ ...style, sheet: 'T' }, [gone('2:3')])).toEqual([{ ...style, sheet: 'T' }]);
  });

  it('write what is left, with its references, in as many parts as it takes', () => {
    const write: Step = {
      ...{ do: 'write', sheet: 'S', range: 'A4:B6' },
      cells: [
        [1, '=A4*2'],
        [2, '=A5*2'],
        [3, '=A6*2'],
      ],
    };
    expect(followed(write, [gone('5:5')])).toEqual([
      {
        ...write,
        range: 'A4:B5',
        cells: [
          [1, '=A4*2'],
          [3, '=A5*2'],
        ],
      },
    ]);
    // A column has come between the two.
    expect(followed(write, [come('B:B', 'columns')])).toEqual([
      { ...write, range: 'A4:A6', cells: [[1], [2], [3]] },
      { ...write, range: 'C4:C6', cells: [['=A4*2'], ['=A5*2'], ['=A6*2']] },
    ]);
    // Formulas on other sheets follow as well.
    expect(
      followed({ do: 'write', sheet: 'T', range: 'A1', cells: [['=S!A9']] }, [gone('2:3')]),
    ).toEqual([{ do: 'write', sheet: 'T', range: 'A1', cells: [['=S!A7']] }]);
  });

  it('keep charts, rules and the order of rows with their cells', () => {
    expect(
      followed(
        {
          ...{ do: 'addChart', sheet: 'T' },
          chart: {
            type: 'column',
            title: 'x',
            labels: 'S!A2:A9',
            series: [{ nameAt: 'S!C1', values: 'S!C2:C9' }],
            at: 'B2',
            width: 1,
            height: 1,
          },
        },
        [gone('3:4'), come('B:B', 'columns')],
      ),
    ).toMatchObject([
      { chart: { labels: 'S!A2:A7', series: [{ nameAt: 'S!D1', values: 'S!D2:D7' }], at: 'B2' } },
    ]);
    expect(
      followed({ do: 'sort', sheet: 'S', range: 'A2:C9', by: [{ column: 2, down: true }] }, [
        come('B:B', 'columns'),
      ]),
    ).toEqual([{ do: 'sort', sheet: 'S', range: 'A2:D9', by: [{ column: 3, down: true }] }]);
    expect(
      followed(
        {
          do: 'addRule',
          sheet: 'S',
          range: 'C5:C9',
          rule: { when: { is: 'formula', formula: '=C5>$B$1' } },
        },
        [gone('2:3')],
      ),
    ).toMatchObject([{ range: 'C3:C7', rule: { when: { formula: '=C3>$B$1' } } }]);
  });

  it('are known by the cells that come and go with them', () => {
    expect(shiftOf({ do: 'insert', sheet: 'S', range: '3:4', move: 'down' })).toMatchObject({
      added: true,
      along: 'rows',
      area: { top: 3, bottom: 4 },
    });
    expect(shiftOf({ do: 'delete', sheet: 'S', range: 'B2:B9', move: 'left' })).toMatchObject({
      added: false,
      along: 'columns',
    });
    expect(shiftOf({ do: 'select', sheet: 'S', range: 'B2' })).toBeUndefined();
  });
});
