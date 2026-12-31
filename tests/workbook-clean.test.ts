import { describe, expect, it } from 'vitest';
import { dateOrder, tidied, type Tidy } from '../src/workbook/clean';
import { fromParts } from '../src/workbook/numbers';
import type { Cell } from '../src/workbook/types';

const make = (value: Cell, ...how: Tidy[]) => tidied(value, how).value;

describe('cells that are tidied', () => {
  it('lose stray spaces and get one case, names in mixed case stay', () => {
    expect(make('  North \u00a0 west\u3000', 'spaces')).toBe('North west');
    expect(make('north WEST', 'title')).toBe('North West');
    expect(make('usa and McDonald in the UK', 'title')).toBe('Usa And McDonald In The UK');
    expect(make('PAID IN FULL', 'sentence')).toBe('Paid in full');
    expect(make('ab-12', 'upper')).toBe('AB-12');
    // Nothing of that is for numbers.
    expect(make(12, 'spaces', 'upper')).toBe(12);
    expect(make(null, 'spaces')).toBe(null);
  });

  it('become numbers and dates where they say one', () => {
    expect(tidied('1,200', ['number'])).toEqual({ value: 1200 });
    expect(tidied('12%', ['number'])).toEqual({ value: 0.12, format: '0%' });
    expect(tidied('12.5%', ['number'])).toEqual({ value: 0.125, format: '0.0%' });
    expect(tidied('¥1,200.50', ['number'])).toEqual({ value: 1200.5, format: '¥#,##0.00' });
    expect(tidied('about 12', ['number'])).toEqual({ value: 'about 12' });
    expect(tidied(' 2026/3/5 ', ['date'])).toEqual({ value: fromParts(2026, 3, 5) });
  });

  it('take day or month first as the other dates of the column do, and say when nobody can tell', () => {
    expect(dateOrder(['25/3/2026', '3/5/2026'])).toBe('dayFirst');
    expect(dateOrder(['3/25/2026', '3/5/2026'])).toBe('monthFirst');
    expect(dateOrder(['3/5/2026', '2026-03-05'])).toBeUndefined();
    expect(dateOrder(['25/3/2026', '3/25/2026'])).toBeUndefined();
    expect(tidied('3/5/2026', ['date'], 'dayFirst')).toEqual({ value: fromParts(2026, 5, 3) });
    expect(tidied('3/5/2026', ['date'])).toEqual({ value: '3/5/2026', unclear: true });
  });
});
