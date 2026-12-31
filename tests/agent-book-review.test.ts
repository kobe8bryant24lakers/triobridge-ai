import { describe, expect, it } from 'vitest';
import { bookListing } from '../src/agent/book/map';
import { readBook } from '../src/agent/book/read';
import { brokenCells, drift, tellBroken } from '../src/agent/book/review';
import { issueText } from '../src/agent/book/wording';
import { setUiLanguage } from '../src/i18n';
import { addressOf, parseArea } from '../src/workbook/refs';
import type { Step } from '../src/workbook/types';
import { asked, bookWith, type SheetsGiven } from './helpers/book';

const shop = (): SheetsGiven => ({
  Sales: [
    ['Item', 'Price', 'Units', 'Each', 'Old'],
    ['A', 10, 2, '=B2/C2', '=B2/0'],
    ['B', 12, 0, 6, 1],
    ['C', 9, 0, 3, 1],
    ['D', 8, 4, 2, 1],
  ],
  Notes: [['First', '=Sales!B2']],
});
const words = { words: '' };

describe('a look at what changes bring about', () => {
  it('finds new errors, with what is behind them, and leaves the old ones', async () => {
    const book = bookWith(shop());
    const before = await readBook(book, words);
    const { after, shifts } = await asked(book, [
      { op: 'set', range: 'D2:D5', formula: '=B2/C2' },
      { op: 'delete', rows: '2:2' },
      { op: 'set', range: 'F1', formula: '=XLOOKUPS(A3)' },
    ]);
    const broken = brokenCells(before, after, shifts);
    expect(broken.map(({ at, error }) => [addressOf(at), error])).toEqual([
      ...[
        ['Sales!D2:D3', '#DIV/0!'],
        ['Notes!B1', '#REF!'],
      ],
    ]);
    expect(tellBroken(broken[0])).toBe(
      'Sales!D2 =B2/C2 gives #DIV/0!; B2 is 12; C2 is 0 (and the same down to D3)',
    );
  });

  it('finds formulas that Excel has kept as texts', async () => {
    const book = bookWith(shop());
    const before = await readBook(book, words);
    book.carryOut([
      { do: 'style', sheet: 'Sales', range: 'F2:F3', look: { number: '@' } },
      { do: 'write', sheet: 'Sales', range: 'F2:F3', cells: [['=B2*2'], ['=B3*2']] },
    ]);
    const after = await readBook(book, words);
    const broken = brokenCells(before, after, []);
    expect(broken.map(({ at }) => addressOf(at))).toEqual(['Sales!F2', 'Sales!F3']);
    expect(tellBroken(broken[0])).toBe(
      'Sales!F2 has "=B2*2" as a text, not as a formula: give it the format general, and write the formula again',
    );
    setUiLanguage('en');
    expect(issueText(broken[0])).toBe('Sales!F2 shows the formula itself, not what it gives');
    setUiLanguage('zh-CN');
    expect(brokenCells(after, after, [])).toEqual([]);
  });

  it('doesn’t take errors for new ones when their rows change places', async () => {
    const book = bookWith(shop());
    const before = await readBook(book, words);
    const { after, shifts } = await asked(book, [{ op: 'sort', by: 'Price' }]);
    expect(brokenCells(before, after, shifts)).toEqual([]);
  });

  it('knows the sums of a table that is shown whole', async () => {
    const text = bookListing(await readBook(bookWith(shop()), words));
    expect(text).toContain('Sums: Price 39, Units 6');
  });
});

describe('what the person did in the meantime', () => {
  const after = async (...steps: Step[]) => {
    const book = bookWith(shop());
    const before = await readBook(book, words);
    book.carryOut(steps);
    return drift(before, await readBook(book, words));
  };
  it('is told from two looks at the workbook', async () => {
    expect(await after()).toEqual({ shifts: [], edited: [] });
    expect(await after({ do: 'insert', sheet: 'Sales', range: '3:4', move: 'down' })).toMatchObject(
      {
        shifts: [{ area: { top: 3, bottom: 4 }, added: true, along: 'rows' }],
        edited: [],
      },
    );
    expect(await after({ do: 'delete', sheet: 'Sales', range: '3:3', move: 'up' })).toMatchObject({
      shifts: [{ area: { top: 3, bottom: 3 }, added: false }],
    });
    expect(
      await after({ do: 'insert', sheet: 'Sales', range: 'B:B', move: 'right' }),
    ).toMatchObject({ shifts: [{ area: { left: 2, right: 2 }, added: true, along: 'columns' }] });
    const typed = await after({ do: 'write', sheet: 'Sales', range: 'B3:C3', cells: [[7, null]] });
    expect(typed?.edited.map((area) => addressOf(area))).toEqual(['Sales!B3']);
  });
  it('isn’t an empty line below or beside the contents, which Excel may count as well', async () => {
    const book = bookWith(shop());
    const before = await readBook(book, words);
    const overview = async () => {
      const info = await book.overview();
      const [first, ...others] = info.sheets;
      const own = parseArea(first.used!, first.name)!;
      const used = addressOf({ ...own, bottom: own.bottom + 1, right: own.right + 1 }, false);
      return { ...info, sheets: [{ ...first, used }, ...others] };
    };
    const now = await readBook({ overview, run: (...given) => book.run(...given) }, words);
    expect(drift(before, now)).toEqual({ shifts: [], edited: [] });
    expect(drift(now, before)).toEqual({ shifts: [], edited: [] });
  });
  it('is too much when another sheet stands there', async () => {
    const other = Array.from({ length: 5 }, (_, r) =>
      Array.from({ length: 5 }, (_one, c) => `other ${r}${c}`),
    );
    expect(
      await after({ do: 'write', sheet: 'Sales', range: 'A1:E5', cells: other }),
    ).toBeUndefined();
  });
});
