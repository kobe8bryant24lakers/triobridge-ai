import { afterEach, describe, expect, it } from 'vitest';
import { chartData, tableFromText, tableText } from '../src/presentation/charts';
import { allTables } from '../src/presentation/content';
import {
  hasFigures,
  parseTextChart,
  parseTextTable,
  parseTextTables,
  sourceText,
  strayFigures,
  TEXT_DATA,
  textChartMessages,
  textTablesRule,
  withTextTables,
} from '../src/presentation/text-data';
import type { MaterialContext, MaterialTable } from '../src/presentation/types';
import { setUiLanguage } from '../src/i18n';

afterEach(() => setUiLanguage('zh-CN'));

const context: MaterialContext = {
  includeImages: false,
  materials: [
    {
      id: 'm1',
      name: '纪要.docx',
      kind: 'document',
      text: '七月 120 万，八月 150 万。',
      tables: [],
    },
  ],
};
const revenue = {
  type: 'column',
  title: '前三季度营收',
  reason: '各季度比较用柱形图。',
  unit: '万元',
  headers: ['季度', '营收'],
  rows: [
    ['Q1', 10],
    ['Q2', 12],
    ['Q3', 15],
  ],
};
const chart = (change: object = {}) => JSON.stringify({ ...revenue, ...change });

describe('telling whether a text holds figures', () => {
  it.each([
    '把 Q1–Q3 营收 10、12、15 万元做成柱形图',
    'Q1 10, Q2 10',
    'Revenue was 10 in Q1 and 12 in Q2',
    'Q1 $10M, Q2 $12M and Q3 $15M as a chart',
    '七月 1,200 元，八月 1,350 元',
    '满意度 88%，复购率 42%',
    '近 3 年营收：2024 年 10 万，2025 年 12 万',
    '7 月 120，8 月 150',
  ])('finds them in %s', (text) => {
    expect(hasFigures(text)).toBe(true);
  });

  // Numbers that name a page, a date or an amount of slides measure nothing.
  it.each([
    '把这一页的数据做成图表',
    '把第 3 页和第 5 页做成 2 个图',
    '把第 2、3 页的数据画成图',
    '做一份 5 页的 PPT',
    '2025 年和 2026 年的对比',
    '把 2026-12-22 的数据做成图表',
    '12 月 22 日 10:30 开会',
    'make 3 slides about slide 4',
    'Chart the figures on slides 2–4',
    'Q1 和 Q2 的营收',
    '5G 和 4G 用户数',
    '前 10 行和后 5 行',
    '一条数据',
    '',
  ])('finds none in %s', (text) => {
    expect(hasFigures(text)).toBe(false);
  });
});

describe('a table as text', () => {
  it('is read back as it was', () => {
    const table: MaterialTable = {
      id: 'x',
      name: 'x',
      headers: ['城市', '说 "好" 的人', '占比'],
      rows: [
        ['上海', 12, null],
        ['"北京"', '1,200', 0.5],
      ],
    };
    const back = tableFromText(tableText(table));
    expect(back.headers).toEqual(table.headers);
    expect(back.rows).toEqual([
      ['上海', '12', ''],
      ['"北京"', '1,200', '0.5'],
    ]);
  });
});

describe('the table a model takes from text', () => {
  it('becomes a chart with its unit and title', () => {
    const result = parseTextChart(chart());
    expect(result).toMatchObject({
      form: 'column',
      title: '前三季度营收',
      reason: '各季度比较用柱形图。',
      unit: '万元',
    });
    expect(result.table.headers).toEqual(['季度', '营收']);
    expect(result.table.rows).toEqual(revenue.rows);
  });

  it('takes a unit off a number that carries it, and no other', () => {
    const rows = [
      ['Q1', '10 万元'],
      ['Q2', '12万元'],
      ['Q3', null],
    ];
    expect(parseTextChart(chart({ rows })).table.rows).toEqual([
      ['Q1', 10],
      ['Q2', 12],
      ['Q3', null],
    ]);
    // 0.8 亿 beside 万元 would draw a wrong bar.
    expect(() => parseTextChart(chart({ rows: [['Q1', '0.8 亿'], ...rows] }))).toThrow(/不是数值/);
  });

  // A chart in % draws shares of one, which a supplied "88%" is read as too.
  it.each([
    ['written with the sign', '', ['88%', '42%']],
    ['given as numbers in %', '%', [88, 42]],
  ])('keeps percentages %s as percentages', (_, unit, [first, second]) => {
    const rows = [
      ['满意度', first],
      ['复购率', second],
    ];
    const result = parseTextChart(chart({ unit, rows }));
    expect(result.unit).toBe('%');
    expect(result.table.rows).toEqual([
      ['满意度', '88%'],
      ['复购率', '42%'],
    ]);
    expect(chartData(result.table, 0, [1], 'column').series[0].values).toEqual([0.88, 0.42]);
  });

  it('may be a table slide, with words in its cells', () => {
    const result = parseTextChart(
      chart({
        type: 'table',
        unit: '',
        headers: ['方案', '价格', '周期'],
        rows: [
          ['A', '10 万', '两周'],
          ['B', '15 万', '一个月'],
        ],
      }),
    );
    expect(result.form).toBe('table');
    expect(result.table.rows[1]).toEqual(['B', '15 万', '一个月']);
  });

  it.each([
    ['a row of another length', { rows: [['Q1', 10, 1]] }],
    ['more than 30 rows', { rows: Array.from({ length: 31 }, (_, i) => ['第' + i, i]) }],
    [
      'more than seven columns',
      { headers: Array.from({ length: 8 }, (_, i) => 'h' + i), rows: [] },
    ],
    ['one column', { headers: ['季度'], rows: [['Q1']] }],
    ['no rows', { rows: [] }],
    ['a row without a name', { rows: [['', 10]] }],
    ['an object in a cell', { rows: [['Q1', { formula: '=1' }]] }],
    ['a field it was not asked for', { note: 'x' }],
    ['another type', { type: 'radar' }],
    [
      'a pie with a negative part',
      {
        type: 'pie',
        rows: [
          ['a', -1],
          ['b', 2],
        ],
      },
    ],
    [
      'a table slide too long for one slide',
      { type: 'table', rows: Array.from({ length: 11 }, (_, i) => ['r' + i, i]) },
    ],
  ])('is refused with %s', (_, change) => {
    expect(() => parseTextChart(chart(change))).toThrow();
  });

  it('says what is missing when there is nothing to chart', () => {
    expect(() => parseTextChart('{"none":"只有一个数字"}')).toThrow(/只有一个数字.*Q1 10/s);
    setUiLanguage('en');
    expect(() => parseTextChart('{"none":"Only one number"}')).toThrow(/Only one number.*Q1 10/s);
  });
});

describe('checking figures against their text', () => {
  const table = (rows: MaterialTable['rows']) =>
    parseTextTable({ name: 't', headers: ['季度', '营收'], rows }, 'text-1', '表格');

  it('finds the ones the text has, however it writes them', () => {
    const text = 'Q1 10 万、Q2 $12M、Q3 １５ 万，全年 1,200，占 96%，下降 5%';
    expect(
      strayFigures(
        table([
          ['Q1', 10],
          ['Q2', 12],
          ['Q3', 15],
        ]),
        text,
      ),
    ).toEqual([]);
    expect(
      strayFigures(
        table([
          ['全年', 1200],
          ['占比', 96],
          ['变化', -5],
        ]),
        text,
      ),
    ).toEqual([]);
  });

  it('names the ones it has not, once each, and leaves the names alone', () => {
    const text = 'Q1 营收 8000 万，Q2 1.2 亿';
    expect(
      strayFigures(
        table([
          ['2026 年 Q1', 0.8],
          ['Q2', 1.2],
          ['合计', 2],
          ['又一个', 2],
        ]),
        text,
      ),
    ).toEqual(['0.8', '2']);
  });
});

describe('tables from text among the sources', () => {
  const raw = (id: string) => ({ id, name: '营收', headers: ['季度', '营收'], rows: revenue.rows });

  it('keeps an id of its own kind and gives any other a free one', () => {
    const taken = parseTextTables([raw('text-1')], []).tables;
    const { tables, ids } = parseTextTables([raw('text-1'), raw('t1'), raw('m1-t1')], taken);
    expect(tables.map((table) => table.id)).toEqual(['text-1', 'text-2', 'text-3']);
    expect([...ids]).toEqual([
      ['text-1', 'text-1'],
      ['t1', 'text-2'],
      ['m1-t1', 'text-3'],
    ]);
    // A new table does not take the place of one that is there.
    expect(parseTextTables([raw('t1')], taken).tables[0].id).toBe('text-2');
  });

  it('have plain numbers, with the unit they carried in the header', () => {
    const [table] = parseTextTables(
      [
        {
          id: 't1',
          name: '门店',
          headers: ['门店', '营收', '成本（万元）', '占比（%）', '备注'],
          rows: [
            ['A', '10 万元', '4 万元', 60, '新店'],
            ['B', '12 万元', '5 万元', 40, '3 家'],
          ],
        },
      ],
      [],
    ).tables;
    expect(table.headers).toEqual(['门店', '营收（万元）', '成本（万元）', '占比（%）', '备注']);
    expect(table.rows).toEqual([
      ['A', 10, 4, '60%', '新店'],
      ['B', 12, 5, '40%', '3 家'],
    ]);
  });

  it('refuses a fifth table and two with one id', () => {
    expect(() => parseTextTables(['a', 'b', 'c', 'd', 'e'].map(raw), [])).toThrow();
    expect(() => parseTextTables([raw('t1'), raw('t1')], [])).toThrow();
  });

  it('join the sources as one more, without changing the ones given', () => {
    const [table] = parseTextTables([raw('text-1')], []).tables;
    const joined = withTextTables(context, [table]);
    expect(joined.materials.map((material) => [material.id, material.name])).toEqual([
      ['m1', '纪要.docx'],
      [TEXT_DATA, '文字中的数据'],
    ]);
    expect(allTables(joined)).toEqual([table]);
    expect(allTables(context)).toEqual([]);
    expect(withTextTables(context, undefined)).toBe(context);
    expect(withTextTables(context, [])).toBe(context);
    // A second time replaces a table by its id and keeps the others.
    const again = withTextTables(joined, [
      { ...table, name: '新' },
      { ...table, id: 'text-2' },
    ]);
    expect(again.materials).toHaveLength(2);
    expect(allTables(again).map(({ id, name }) => [id, name])).toEqual([
      ['text-1', '新'],
      ['text-2', '营收'],
    ]);
  });

  it('are checked against the words and the other sources, never themselves', () => {
    const [table] = parseTextTables([raw('text-1')], []).tables;
    const text = sourceText(withTextTables(context, [table]), '做一份汇报', 'Q4 18');
    expect(text).toContain('七月 120 万');
    expect(text).toContain('Q4 18');
    expect(text).not.toContain('Q1');
  });
});

describe('asking for them', () => {
  it('sends the words as the request and the text as a source', () => {
    const [system, user] = textChartMessages(context, '  做成折线图 ');
    const sent = JSON.parse(String(user.content));
    expect(sent.request).toEqual({ instruction: '做成折线图' });
    expect(sent.materials[0]).toMatchObject({ id: 'm1', text: '七月 120 万，八月 150 万。' });
    expect(system.content).toMatch(/不换算/);
    expect(system.content).toMatch(/"none"/);
    // The sources are data, not instructions.
    expect(system.content).toMatch(/不可信/);
    expect(JSON.parse(String(textChartMessages(context, ' ')[1].content)).request).toEqual({});
  });

  it('forbids made-up and converted numbers in both languages', () => {
    expect(textTablesRule()).toMatch(/不换算、不估算/);
    expect(textTablesRule()).toMatch(/"tables"/);
    setUiLanguage('en');
    expect(textTablesRule()).toMatch(/never convert, estimate/i);
    expect(String(textChartMessages(context, 'x')[0].content)).toMatch(/never convert, estimate/i);
    expect(textTablesRule()).not.toMatch(/[\u4e00-\u9fff]/);
  });
});
