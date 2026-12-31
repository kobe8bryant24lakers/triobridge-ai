import { describe, expect, it } from 'vitest';
import {
  asDollars,
  codeFor,
  dateIn,
  fromParts,
  isDateFormat,
  isoOf,
  kept,
  numberIn,
  partsOf,
  shownAs,
  signOf,
  withOwnSign,
} from '../src/workbook/numbers';

describe('the sign of a currency', () => {
  it('is known in all the ways that a code has it', () => {
    for (const [code, sign] of [
      ...[['$#,##0.00', '$'] as const, ['"¥"#,##0', '¥'] as const, ['\\€#,##0', '€'] as const],
      ...[['[$$-409]#,##0.00', '$'] as const, ['[$€-2] #,##0.00', '€'] as const],
      ['_("¥"* #,##0.00_);_("¥"* (#,##0.00)', '¥'] as const,
    ])
      expect(signOf(code)).toBe(sign);
    for (const code of ['General', '0.00%', '[$-F800]dddd, mmmm dd, yyyy', '[Red]0', '#,##0 "pcs"'])
      expect(signOf(code)).toBeUndefined();
  });

  it('is the one that is shown where Excel says $ for its own', () => {
    expect(withOwnSign('$#,##0.00', '¥')).toBe('"¥"#,##0.00');
    expect(withOwnSign('_($* #,##0_);_("$"* (#,##0)', '€')).toBe('_("€"* #,##0_);_("€"* (#,##0)');
    for (const code of ['\\$0', '[$$-409]0', '"US$"0', 'General'])
      expect(withOwnSign(code, '¥')).toBe(code);
    expect(withOwnSign('$#,##0.00', '$')).toBe('$#,##0.00');
    expect(withOwnSign('$#,##0.00', undefined)).toBe('$#,##0.00');
  });

  it('stays one of dollars where Excel would take it for another', () => {
    expect(asDollars('$#,##0.00', '¥')).toBe('[$$-409]#,##0.00');
    expect(asDollars('"$"#,##0;[Red]-"$"#,##0', '¥')).toBe('[$$-409]#,##0;[Red]-[$$-409]#,##0');
    for (const code of ['\\$0', '[$$-409]0', '[$€-2] 0', '"US$"0', '¥#,##0', 'General'])
      expect(asDollars(code, '¥')).toBe(code);
    expect(asDollars('$#,##0.00', '$')).toBe('$#,##0.00');
    expect(asDollars('$#,##0.00', undefined)).toBe('$#,##0.00');
    expect(shownAs(1234.5, asDollars('$#,##0.00', '¥'))).toBe('$1,234.50');
  });
});

describe('dates as Excel counts them', () => {
  it('go both ways', () => {
    expect(fromParts(2026, 3, 5)).toBe(46086);
    expect(partsOf(46086.5)).toMatchObject({ year: 2026, month: 3, day: 5, hour: 12 });
    expect(isoOf(46086)).toBe('2026-03-05');
    expect(isoOf(46086.604166667)).toBe('2026-03-05 14:30');
    // Months carry over.
    expect(isoOf(fromParts(2026, 14, 1))).toBe('2027-02-01');
  });

  it('are told by their format', () => {
    for (const code of [
      'yyyy-mm-dd',
      'm/d/yy',
      'd-mmm',
      'yyyy"年"m"月"d"日"',
      '[$-409]d-mmm-yy;@',
      'h:mm',
    ])
      expect(isDateFormat(code), code).toBe(true);
    for (const code of ['General', '0.00', '#,##0 "days"', '[Red]0', '@', '"y"0', '0.00E+00'])
      expect(isDateFormat(code), code).toBe(false);
  });

  it('are read from texts, and told apart where day and month could be either', () => {
    const read = (text: string) => {
      const found = dateIn(text);
      return (
        found &&
        ('value' in found ? isoOf(found.value) : [isoOf(found.dayFirst), isoOf(found.monthFirst)])
      );
    };
    for (const text of [
      '2026-03-05',
      '2026/3/5',
      '2026.3.5',
      '2026年3月5日',
      '20260305',
      '5 Mar 2026',
      'March 5, 2026',
      '5-Mar-26',
      ' 2026-03-05 ',
    ])
      expect(read(text), text).toBe('2026-03-05');
    expect(read('25/3/2026')).toBe('2026-03-25');
    expect(read('3/25/2026')).toBe('2026-03-25');
    expect(read('3/5/2026')).toEqual(['2026-05-03', '2026-03-05']);
    for (const text of [
      '',
      'March',
      '2026',
      '31/2/2026',
      '2026-13-01',
      '1.5',
      'Q1 2026',
      '12/2026',
    ])
      expect(read(text), text).toBeUndefined();
  });
});

describe('numbers', () => {
  it('are read from texts', () => {
    const read = (text: string) => numberIn(text)?.value;
    expect(
      [
        '1,200',
        ' 12.5 ',
        '-3',
        '(45)',
        '12%',
        '¥1,200.50',
        '$ 30',
        '１２',
        '1 200',
        '30元',
        '€5',
      ].map(read),
    ).toEqual([...[1200, 12.5, -3, -45, 0.12, 1200.5, 30, 12, 1200, 30, 5]]);
    for (const text of [
      '',
      'abc',
      '12 apples',
      '1,20',
      '00123',
      '010-5555',
      '1.2.3',
      '13800138000',
      '3/4',
    ])
      expect(read(text), text).toBeUndefined();
  });

  it('look as their format says', () => {
    const shown = (value: number, code: string) => shownAs(value, code);
    expect(shown(1234.5, 'General')).toBe('1234.5');
    expect(shown(0.1 + 0.2, 'General')).toBe('0.3');
    expect(shown(1234.5, '#,##0')).toBe('1,235');
    expect(shown(1234.5, '#,##0.00')).toBe('1,234.50');
    expect(shown(0.4521, '0.0%')).toBe('45.2%');
    expect(shown(-1234, '"$"#,##0;("$"#,##0)')).toBe('($1,234)');
    expect(shown(1200, '[$¥-804]#,##0.00')).toBe('¥1,200.00');
    expect(shown(-5, '0;[Red]-0')).toBe('-5');
    expect(shown(0, '#,##0;-#,##0;"-"')).toBe('-');
    expect(shown(1234567, '#,##0,"k"')).toBe('1,235k');
    expect(shown(7, '00')).toBe('07');
    expect(shown(46086, 'yyyy-mm-dd')).toBe('2026-03-05');
    expect(shown(46086, 'yyyy"年"m"月"d"日"')).toBe('2026年3月5日');
    expect(shown(46086.604166667, 'm/d/yy h:mm')).toBe('3/5/26 14:30');
    expect(shown(46086, 'd-mmm')).toBe('5-Mar');
    // What isn't followed here isn't guessed.
    expect(shown(0.5, '# ?/?')).toBeUndefined();
  });

  it('are told from texts that Excel would change', () => {
    for (const text of [
      '00123',
      '1-2',
      '1/2',
      '12:30',
      '9 am',
      '1E5',
      'Mar 5',
      '5 Mar',
      'MARCH1',
      '3月5日',
      '=A1',
      '-',
      '@x',
      'TRUE',
      '#N/A',
      '12%',
      '¥5',
      "'a",
    ])
      expect(kept(text), text).toBe(`'${text}`);
    for (const text of [
      'May',
      'North',
      '3 items',
      'Q1 2026',
      'Room 5',
      'Marketing',
      '',
      'a-1',
      'Marc 12b',
    ])
      expect(kept(text), text).toBe(text);
    expect(kept(12)).toBe(12);
  });

  it('have names for the usual formats', () => {
    expect(codeFor('percent')).toBe('0.0%');
    expect(codeFor('date')).toBe('yyyy-mm-dd');
    expect(codeFor('#,##0.0')).toBe('#,##0.0');
    expect(codeFor('currency', '¥')).toBe('¥#,##0.00');
    // Letters that are no format.
    expect(codeFor('pretty')).toBeUndefined();
  });
});
