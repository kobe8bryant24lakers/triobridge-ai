// Requests people make of an assistant in Excel, five of them from OpenAI's own pages about theirs.
// Each goes the whole way, in the pane and in the separate window: what the model is told holds
// what it needs, an answer in the form it is asked for is carried out as it stands, and Undo takes
// it back. What a model makes of a request can't be tested here; a script answers as the rules say.
import { describe, expect, it } from 'vitest';
import { BookTurn } from '../src/agent/book/turn';
import type { ChatMessage } from '../src/core/types';
import type { MemoryWorkbook } from '../src/workbook/memory';
import type { Entry } from '../src/workbook/types';
import { bookWith, rows, shown, stateOf, written, type SheetsGiven } from './helpers/book';
import { windowOn } from './helpers/window';

interface Case {
  words: string;
  sheets: SheetsGiven;
  /** What the model has to have been shown, for each of its answers. */
  shown: string[][];
  answers: object[];
  /** The kinds of changes that are made. */
  done: string[];
  /** What the person is told besides the answer. */
  notes?: string[];
  check?: (book: MemoryWorkbook, turn: BookTurn) => void;
}

const orders = rows(143, (i): Entry[] => [
  ...[`No. ${i + 1}`, `=D${i + 2}/C${i + 2}`, (i % 7) + 1, ((i % 7) + 1) * 12],
]);
const messy: Entry[][] = [
  ['Region', 'State', 'Ordered', 'Amount'],
  ['North', 'Paid', '2026-01-05', 120],
  ['north ', 'paid', '2026/1/12', '1,200'],
  ['South', 'Open', 46041, 80],
  ['South', 'Open', 46041, 80],
  [' South', 'PAID', '2026-02-03', 95],
  ['North', 'Paid', 46060, 310],
];
const year = (first: number, by: number): Entry[][] => [
  ['Month', 'Revenue'],
  ...['Jan', 'Feb', 'Mar', 'Apr'].map((month, i): Entry[] => [month, first + i * by]),
];
const shops: Entry[][] = [
  ['门店', '收入', '成本'],
  ['中关村', 1200, 900],
  ['望京', 800, 700],
  ['国贸', 1500, 990],
];

const cases: Case[] = [
  {
    words: 'Why am I getting an error in cell B145?',
    sheets: {
      Orders: [
        ['Order', 'Price', 'Units', 'Amount'],
        ...orders,
        ['No. 144', '=D145/C145', null, 60],
        ['No. 145', '=D146/C146', 2, 30],
      ],
    },
    shown: [['B145', '#DIV/0!', '=D145/C145', 'C145']],
    answers: [
      {
        think: 'B145 divides the amount by the units, and C145 is empty.',
        say: 'B145 divides the amount by the units in Orders!C145, which is empty. Enter the units there, and the price appears.',
        changes: [],
      },
    ],
    done: [],
    check: (_, turn) =>
      expect(turn.cellsIn(turn.state.say).map(({ area }) => [area.top, area.left])).toEqual([
        ...[
          [145, 2],
          [145, 3],
        ],
      ]),
  },
  {
    words: 'Clean up this sheet: fix labels, remove duplicates and standardize the formatting.',
    sheets: { Sales: { cells: messy, formats: { 'C4:C5': 'yyyy-mm-dd', C7: 'd/m/yyyy' } } },
    shown: [['"north " for "North"', '"PAID" for "Paid"', 'C3 "2026/1/12"', 'REPEATED ROWS: 5']],
    answers: [
      {
        think: 'Labels, dates and one number are uneven, and one order is there twice.',
        say: 'Labels, dates and amounts are written the same way in every row now, and the order that was there twice is there once.',
        changes: [
          { op: 'clean', range: 'Sales' },
          { op: 'dedupe', table: 'Sales' },
          { op: 'format', range: 'A1:D1', bold: true, fill: '#E9EEF8' },
          { op: 'format', range: 'D2:D7', number: '#,##0' },
        ],
      },
    ],
    done: ['clean', 'format', 'format', 'delete'],
    check: (book) => {
      expect(shown(book, 'A1:D7')).toEqual([
        ['Region', 'State', 'Ordered', 'Amount'],
        ['North', 'Paid', 46027, 120],
        ['North', 'Paid', 46034, 1200],
        ['South', 'Open', 46041, 80],
        ['South', 'Paid', 46056, 95],
        ['North', 'Paid', 46060, 310],
        [null, null, null, null],
      ]);
      const [{ blocks }] = book.carryOut([
        { do: 'looks', sheet: 'Sales', range: 'C2:C6', keys: ['number'] },
      ]);
      expect(blocks).toEqual([{ range: 'C2:C6', look: { number: 'yyyy-mm-dd' } }]);
    },
  },
  {
    words: 'Compare trends across the three tabs.',
    sheets: { '2024': year(100, 10), '2025': year(150, 5), '2026': year(170, -10) },
    shown: [
      ["Sheet '2024'", "Sheet '2025'", "Sheet '2026'", 'Jan | 100', 'Jan | 150', 'Jan | 170'],
      ['sum Revenue\n460', 'sum Revenue\n630', 'sum Revenue\n620'],
    ],
    answers: [
      {
        think: 'Each tab is a year with the same months. I have the sums worked out.',
        say: '',
        changes: [],
        read: ['2024', '2025', '2026'].map((from) => ({ from, show: 'sum Revenue' })),
      },
      {
        think: '2024 and 2025 rise, 2026 falls.',
        say: 'Revenue rose from 460 in 2024 to 630 in 2025, and stands at 620 in 2026. Within the years it rose in the first two, and fell from 170 to 140 this year.',
        changes: [],
      },
    ],
    done: [],
  },
  {
    words: 'Build a formatted monthly budget with categories, totals, and charts.',
    sheets: { Sheet1: [] },
    shown: [['Sheet1', 'empty']],
    answers: [
      {
        think: 'There is nothing to start from, so I set the budget up with usual amounts.',
        say: 'The budget is on a new sheet, with totals and a chart of plan and actual.',
        changes: [
          {
            op: 'sheet',
            name: 'Budget',
            headers: ['Category', 'Plan', 'Actual', 'Left'],
            rows: [
              ['Housing', 1200, 1180, '=B2-C2'],
              ['Food', 450, 470, '=B3-C3'],
              ['Transport', 160, 120, '=B4-C4'],
            ],
            formats: [null, 'currency', 'currency', 'currency'],
            total: true,
          },
          { op: 'chart', type: 'column', data: 'Budget', values: ['Plan', 'Actual'] },
          { op: 'highlight', range: 'Budget!D2:D4', when: '< 0' },
        ],
      },
    ],
    done: ['sheet', 'highlight', 'chart'],
    notes: ['新工作表里的数字是示例'],
    check: (book) => {
      expect(shown(book, 'Budget!A1:D5')).toEqual([
        ['Category', 'Plan', 'Actual', 'Left'],
        ['Housing', 1200, 1180, 20],
        ['Food', 450, 470, -20],
        ['Transport', 160, 120, 40],
        ['Total', 1810, 1770, 40],
      ]);
      const own = book.info().sheets.find(({ name }) => name === 'Budget');
      expect(own?.charts).toHaveLength(1);
      expect(book.info().active).toBe('Budget');
    },
  },
  {
    words: 'Update the table for a 5% price increase.',
    sheets: {
      Prices: [
        ['Item', 'Price', 'Units', 'Revenue'],
        ['Beans', 12, 40, '=B2*C2'],
        ['Filters', 3.5, 100, '=B3*C3'],
        ['Total', null, null, '=SUM(D2:D3)'],
      ],
    },
    shown: [['Beans | 12 | 40', '=B2*C2']],
    answers: [
      {
        think: 'The prices are in B, and revenue follows by its formula.',
        say: 'All prices are 5% higher, and revenue follows.',
        changes: [{ op: 'compute', range: 'B2:B3', times: 1.05, round: 2 }],
      },
    ],
    done: ['compute'],
    check: (book) => {
      expect(shown(book, 'B2:B3')).toEqual([[12.6], [3.68]]);
      expect(written(book, 'D2:D4')).toEqual([['=B2*C2'], ['=B3*C3'], ['=SUM(D2:D3)']]);
      expect(shown(book, 'D4')).toEqual([[872]]);
    },
  },
  {
    words: '把这张表的日期格式统一，删除重复行',
    sheets: {
      订单: {
        cells: [
          ['日期', '客户', '金额'],
          ['2026/1/5', '甲', 100],
          ['2026年1月6日', '乙', 200],
          [46029, '丙', 300],
          [46029, '丙', 300],
        ],
        formats: { 'A4:A5': 'yyyy/m/d' },
      },
    },
    shown: [['A3 "2026年1月6日"', 'REPEATED ROWS: 5']],
    answers: [
      {
        think: '日期有三种写法，丙的一行重复。',
        say: '日期都改成同一种格式，重复的一行删掉了。',
        changes: [
          { op: 'clean', range: 'A2:A5', do: ['date'], format: 'yyyy-mm-dd' },
          { op: 'dedupe', table: '订单' },
        ],
      },
    ],
    done: ['clean', 'delete'],
    check: (book) =>
      expect(shown(book, 'A1:C5')).toEqual([
        ['日期', '客户', '金额'],
        [46027, '甲', 100],
        [46028, '乙', 200],
        [46029, '丙', 300],
        [null, null, null],
      ]),
  },
  {
    words: '加一列毛利率，并画一张柱形图',
    sheets: { 门店: shops },
    shown: [['中关村 | 1200 | 900']],
    answers: [
      {
        think: '收入在 B、成本在 C，毛利率用公式算，再画图比较。',
        say: '加了毛利率一列，并在旁边画了柱形图。',
        changes: [
          {
            op: 'column',
            table: '门店',
            name: '毛利率',
            formula: '=(B2-C2)/B2',
            format: 'percent',
          },
          { op: 'chart', type: 'column', data: '门店', labels: '门店', values: ['毛利率'] },
        ],
      },
    ],
    done: ['column', 'chart'],
    check: (book) => {
      expect(written(book, 'D1:D4')).toEqual([
        ['毛利率'],
        ['=(B2-C2)/B2'],
        ['=(B3-C3)/B3'],
        ['=(B4-C4)/B4'],
      ]);
      expect(shown(book, 'D2:D4').flat()).toEqual([0.25, 0.125, 0.34]);
      expect(book.sheets[0].charts).toMatchObject([{ series: [{ values: '门店!D2:D4' }] }]);
    },
  },
  {
    words: '把负数标成红色',
    sheets: {
      利润: [
        ['月份', '利润'],
        ['1月', 120],
        ['2月', -35],
        ['3月', 60],
      ],
    },
    shown: [['2月 | -35']],
    answers: [
      {
        think: '以后数字会变，所以用条件格式。',
        say: '利润为负的格子显示为红色，数字变了颜色也跟着变。',
        changes: [{ op: 'highlight', range: 'B2:B4', when: '< 0', color: '#C00000' }],
      },
    ],
    done: ['highlight'],
    check: (book) =>
      expect(book.sheets[0].rules).toMatchObject([
        { range: 'B2:B4', rule: { when: { is: 'below', value: 0 }, color: '#C00000' } },
      ]),
  },
  {
    words: '按部门汇总，放到新工作表',
    sheets: {
      费用: [
        ['部门', '项目', '金额'],
        ['市场', '广告', 300],
        ['研发', '设备', 900],
        ['市场', '差旅', 120],
        ['行政', '办公', 80],
      ],
    },
    shown: [['市场 | 广告 | 300']],
    answers: [
      {
        think: '一行一笔费用，按部门加总。',
        say: '各部门的金额汇总在新工作表“按部门”里，用的是公式。',
        changes: [
          { op: 'summarize', from: '费用', by: '部门', show: ['sum 金额', 'count'], to: '按部门' },
        ],
      },
    ],
    done: ['summary'],
    check: (book) => {
      const all = shown(book, '按部门!A1:C5');
      // The largest first.
      expect(all.slice(1, 4)).toEqual([
        ['研发', 900, 1],
        ['市场', 420, 2],
        ['行政', 80, 1],
      ]);
      expect(all[4].slice(1)).toEqual([1400, 4]);
      expect(String(written(book, '按部门!B2')[0][0])).toMatch(/^=SUMIFS?\(/);
      expect(book.info().active).toBe('按部门');
    },
  },
];

describe.each(['pane', 'separate window'])('requests in Excel, in the %s', (where) => {
  it.each(cases)('$words', async ({ words, sheets, answers, done, notes = [], check, ...own }) => {
    const book = bookWith(sheets);
    const before = stateOf(book);
    const access = where === 'pane' ? book : windowOn(book).access;
    const asked: ChatMessage[][] = [];
    const turn = new BookTurn({
      ...{ words, automatic: true, access, turns: [] },
      context: { materials: [], includeImages: false },
      request: async (messages) => {
        asked.push(messages);
        return JSON.stringify(answers[asked.length - 1]);
      },
      onChange: () => undefined,
    });
    await turn.run(new AbortController().signal);
    // Nothing had to be corrected, and nothing waits.
    expect(asked).toHaveLength(answers.length);
    expect(turn.state).toMatchObject({ phase: 'done', issues: [] });
    expect(turn.state.proposal).toBeUndefined();
    expect(turn.state.steps.map(({ kind }) => kind)).not.toContain('returned');
    own.shown.forEach((all, i) => {
      const told = String(asked[i][asked[i].length - 1].content);
      for (const one of all) expect(told).toContain(one);
    });
    const made = turn.state.rounds.flatMap(({ changes }) => changes);
    expect(made.map(({ kind }) => kind)).toEqual(done);
    const said = turn.state.omitted.map((note) => note());
    expect(said).toHaveLength(notes.length);
    notes.forEach((part, i) => expect(said[i]).toContain(part));
    check?.(book, turn);
    expect(turn.canUndo).toBe(done.length > 0);
    if (done.length) await turn.undo();
    expect(stateOf(book)).toEqual(before);
  });
});
