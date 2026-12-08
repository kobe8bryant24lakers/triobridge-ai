import { describe, expect, it } from 'vitest';
import {
  columnName,
  hasExplicitListNumbers,
  parseReport,
  parseTable,
  tableFinishNotes,
  dropInvalidTableExtras,
  tableTotalLabel,
  totalAllowed,
  dropReportSources,
  reportFigureText,
  reportToHtml,
  reportToText,
  tableMatrix,
  tableToText,
} from '../src/core/structured-output';
import {
  COMPLEX_REPORT,
  COMPLEX_TABLE,
  COMPLEX_SLIDES,
  COMPLEX_SOURCES,
} from '../src/office/complex-samples';
import { parseOutline } from '../src/core/output';
import { buildMessages, TASKS } from '../src/core/tasks';
import { setUiLanguage } from '../src/i18n';

describe('structured document validation and conversion', () => {
  it('keeps a short numbered action list with its introduction and prevents split item lines', () => {
    const bullets = [
      '1. 补齐资料，负责人待补充。',
      '2. 完成复核，日期待补充。',
      '3. 核对签到，工期待补充。',
    ];
    const report = parseReport(
      JSON.stringify({
        title: '行动',
        sections: [{ heading: '后续行动', paragraphs: ['按以下顺序处理。'], bullets }],
      }),
    );
    const doc = new DOMParser().parseFromString(reportToHtml(report), 'text/html');
    const paragraphs = [...doc.querySelectorAll('p')];
    expect(paragraphs.map((p) => p.textContent)).toEqual(['按以下顺序处理。', ...bullets]);
    for (const p of paragraphs.slice(0, -1)) expect(p.style.pageBreakAfter).toBe('avoid');
    expect(paragraphs[paragraphs.length - 1].style.pageBreakAfter).toBe('');
    for (const p of paragraphs.slice(1)) expect(p.style.pageBreakInside).toBe('avoid');
  });

  it.each([
    { bullets: Array.from({ length: 7 }, (_, index) => `${index + 1}. 任务`) },
    { bullets: Array.from({ length: 3 }, (_, index) => `${index + 1}. ${'长'.repeat(240)}`) },
    { bullets: [`1. ${'多行\n'.repeat(80)}`] },
  ])(
    'lets long numbered lists paginate instead of keeping an arbitrarily large block together',
    ({ bullets }) => {
      const report = parseReport(
        JSON.stringify({
          title: '行动',
          sections: [{ heading: '后续行动', paragraphs: ['说明'], bullets }],
        }),
      );
      const doc = new DOMParser().parseFromString(reportToHtml(report), 'text/html');
      for (const p of doc.querySelectorAll('p')) expect(p.style.pageBreakAfter).toBe('');
      if (bullets[0].includes('\n')) {
        expect(doc.querySelectorAll('p')[1].style.pageBreakInside).toBe('');
        expect(doc.querySelectorAll('br')).toHaveLength(79);
      }
    },
  );

  it('keeps a compact table together with its final introduction but releases its last row', () => {
    const report = parseReport(
      JSON.stringify({
        title: '表格分页',
        sections: [
          {
            heading: '检查结果',
            paragraphs: ['较早的说明。', '紧邻表格的引导段。'],
            table: {
              headers: ['事项', '数量'],
              rows: Array.from({ length: 6 }, (_, i) => [`项目 ${i + 1}`, String(i)]),
            },
          },
        ],
      }),
    );
    const doc = new DOMParser().parseFromString(reportToHtml(report), 'text/html');
    const bodyParagraphs = [...doc.body.children].filter(
      (node) => node.tagName === 'P',
    ) as HTMLParagraphElement[];
    expect(bodyParagraphs[0].style.pageBreakAfter).toBe('');
    expect(bodyParagraphs[1].style.pageBreakAfter).toBe('avoid');
    expect(doc.querySelector('h2')!.style.pageBreakAfter).toBe('avoid');
    expect(doc.querySelector('table')!.style.pageBreakInside).toBe('avoid');
    const rows = [...doc.querySelectorAll('tr')];
    for (const row of rows.slice(0, -1)) {
      expect(row.style.pageBreakInside).toBe('avoid');
      for (const p of row.querySelectorAll('p')) expect(p.style.pageBreakAfter).toBe('avoid');
    }
    for (const p of rows[rows.length - 1].querySelectorAll('p'))
      expect(p.style.pageBreakAfter).toBe('');
    expect([...doc.querySelectorAll('td')].map((cell) => cell.textContent)).toEqual(
      report.sections[0].table!.rows.flat(),
    );
  });

  it.each([
    { headers: ['事项'], rows: Array.from({ length: 7 }, (_, i) => [String(i)]) },
    { headers: Array.from({ length: 7 }, (_, i) => `列 ${i}`), rows: [Array(7).fill('短')] },
    { headers: ['事项', '详情'], rows: Array.from({ length: 6 }, () => ['事项', '长'.repeat(90)]) },
  ])('lets long, wide or dense tables paginate without chaining the introduction', (table) => {
    const report = parseReport(
      JSON.stringify({
        title: '长表',
        sections: [{ heading: '详情', paragraphs: ['说明'], table }],
      }),
    );
    const doc = new DOMParser().parseFromString(reportToHtml(report), 'text/html');
    expect(doc.querySelector('table')!.style.pageBreakInside).toBe('');
    for (const p of doc.querySelectorAll('p')) expect(p.style.pageBreakAfter).toBe('');
    expect(doc.querySelectorAll('tbody tr')).toHaveLength(table.rows.length);
  });

  it.each([
    [['1. 首项：保留 12 个检查。', '2. 次项 <待补充>&复核'], true],
    [['1、第一步', '2、第二步'], true],
    [['（1）核验', '（2）交接'], true],
    [['3) 核验', '4) 交接'], true],
    [['1.5% 目标', '2.5% 目标'], false],
    [['1. 核验', '没有编号'], false],
    [['1. 核验', '3. 交接'], false],
    [['1. 核验', '2、交接'], false],
    [[], false],
  ])(
    'recognizes explicit consecutive numbering without stripping authored text',
    (bullets, numbered) => {
      expect(hasExplicitListNumbers(bullets)).toBe(numbered);
      const report = parseReport(
        JSON.stringify({
          title: '步骤',
          sections: [{ heading: '后续行动', paragraphs: ['说明'], bullets }],
        }),
      );
      const doc = new DOMParser().parseFromString(reportToHtml(report), 'text/html');
      expect(doc.querySelectorAll('li')).toHaveLength(numbered ? 0 : bullets.length);
      for (const bullet of bullets) {
        expect(doc.body.textContent).toContain(bullet);
        expect(reportToText(report)).toContain(numbered ? bullet : `• ${bullet}`);
        if (numbered) expect(reportToText(report)).not.toContain(`• ${bullet}`);
      }
    },
  );

  it('retains every section, table cell and fact in a complex report', () => {
    const report = parseReport(JSON.stringify(COMPLEX_REPORT));
    expect(report.sections).toHaveLength(6);
    expect(report.sections.filter((section) => section.table)).toHaveLength(2);
    const html = new DOMParser().parseFromString(reportToHtml(report), 'text/html');
    expect(html.querySelectorAll('h2')).toHaveLength(6);
    expect(html.querySelectorAll('table')).toHaveLength(2);
    expect(html.querySelectorAll('thead th')).toHaveLength(8);
    for (const section of report.sections) {
      expect(html.body.textContent).toContain(section.heading);
      for (const row of section.table?.rows ?? [])
        for (const cell of row) expect(html.body.textContent).toContain(cell);
    }
    expect(reportToText(report)).toContain('87.5%');
  });
  it('treats model HTML, scripts, image handlers and hyperlinks as text', () => {
    const attack =
      '<img src=x onerror="alert(1)"><script>alert(2)</script><a href="javascript:bad">链接</a>&';
    const report = parseReport(
      JSON.stringify({
        title: attack,
        sections: [
          { heading: '测试', paragraphs: [attack], table: { headers: ['字段'], rows: [[attack]] } },
        ],
      }),
    );
    const html = new DOMParser().parseFromString(reportToHtml(report), 'text/html');
    expect(html.querySelector('script, img, a, [onerror]')).toBeNull();
    expect(html.body.textContent).toContain(attack);
  });
  it.each([
    { title: '空报告', sections: [] },
    { title: '报告', sections: [{ heading: '空节' }] },
    {
      title: '报告',
      sections: [{ heading: '表格', table: { headers: ['A', 'B'], rows: [['缺少一列']] } }],
    },
    { title: '报告', sections: [{ heading: '正文', paragraphs: ['x'.repeat(4001)] }] },
  ])('rejects malformed reports instead of silently dropping content', (report) => {
    expect(() => parseReport(JSON.stringify(report))).toThrow();
  });
  it('accepts the full twelve-slide fixture and bounds all demo prompts', () => {
    expect(parseOutline(JSON.stringify({ slides: COMPLEX_SLIDES }))).toHaveLength(12);
    for (const [host, source] of Object.entries(COMPLEX_SOURCES)) {
      expect(source.length).toBeLessThanOrEqual(30000);
      for (const task of TASKS[host as keyof typeof TASKS])
        expect(buildMessages(task, source, '使用合成样稿验证', '英语')).toHaveLength(2);
    }
  });
  it('rejects unrendered content instead of dropping it from a document', () => {
    expect(() =>
      parseReport(JSON.stringify({ ...COMPLEX_REPORT, footnotes: ['不能丢失的注释'] })),
    ).toThrow('暂不支持');
    expect(() => parseTable(JSON.stringify({ ...COMPLEX_TABLE, notes: ['未呈现内容'] }))).toThrow(
      '暂不支持',
    );
    expect(() =>
      parseOutline(
        JSON.stringify({ slides: [{ title: '页面', bullets: ['要点'], notes: '未呈现内容' }] }),
      ),
    ).toThrow('第 1 页');
  });
});

describe('typed spreadsheet output', () => {
  it('keeps numeric values, booleans, blank cells and explicit formulas distinct', () => {
    const table = parseTable(
      JSON.stringify({
        name: '数据',
        headers: ['文本', '数值', '状态', '缺失', '公式'],
        rows: [['001', 0, false, null, { formula: '=B2+1' }]],
      }),
    );
    expect(tableMatrix(table)).toEqual([
      ["'文本", "'数值", "'状态", "'缺失", "'公式"],
      ["'001", 0, false, '', '=B2+1'],
    ]);
    expect(table.formats).toEqual(Array(5).fill('general'));
  });
  it('never evaluates strings as formulas and preserves literal apostrophes', () => {
    const cells = ['=HYPERLINK("https://example.test")', '+123', '-123', '@SUM(A1)', "'原文"];
    const table = parseTable(
      JSON.stringify({ name: '文本测试', headers: ['A', 'B', 'C', 'D', 'E'], rows: [cells] }),
    );
    expect(tableMatrix(table)[1]).toEqual(cells.map((cell) => `'${cell}`));
    expect(tableToText(table)).toContain("'=HYPERLINK");
  });
  it('retains 48 data rows and 96 formulas with reproducible reference arithmetic', () => {
    const table = parseTable(JSON.stringify(COMPLEX_TABLE));
    expect(table.rows).toHaveLength(48);
    expect(table.rows.flat().filter((cell) => cell && typeof cell === 'object')).toHaveLength(96);
    for (const index of [0, 23, 47]) {
      const row = table.rows[index];
      expect(row[5]).toEqual({ formula: `=D${index + 2}-E${index + 2}` });
      expect(row[6]).toEqual({ formula: `=IFERROR(F${index + 2}/D${index + 2},0)` });
      expect((row[3] as number) - (row[4] as number)).toBe(400 + index * 18.125);
    }
    expect(tableToText(table)).toContain('"合成数据\n保留两行备注"');
  });
  it.each([
    { name: '非法/名称', headers: ['A'], rows: [[1]] },
    { name: '表', headers: ['A', 'a'], rows: [[1, 2]] },
    { name: '表', headers: ['A', 'B'], rows: [[1]] },
    { name: '表', headers: ['A'], rows: [[{ formula: '=WEBSERVICE("x")' }]] },
    { name: '表', headers: ['A'], formats: ['text'], rows: [[{ formula: '=1+1' }]] },
    { name: '表', headers: ['A'], formats: ['unknown'], rows: [[1]] },
    { name: '表', headers: ['A'], rows: [[{}]] },
    { name: '表', headers: ['A'], rows: Array(201).fill([1]) },
    {
      name: '表',
      headers: Array.from({ length: 12 }, (_, i) => String(i)),
      rows: Array(200).fill(Array(12).fill(1)),
    },
  ])('rejects unsafe or inconsistent table input', (table) => {
    expect(() => parseTable(JSON.stringify(table))).toThrow();
  });
  it('reports a precise cell for malformed formulas', () => {
    expect(() =>
      parseTable(
        JSON.stringify({ name: '表', headers: ['金额'], rows: [[1], [{ formula: '=SUM(A1' }]] }),
      ),
    ).toThrow('第 2 行第 1 列');
    expect(columnName(0)).toBe('A');
    expect(columnName(11)).toBe('L');
    expect(columnName(26)).toBe('AA');
  });
});

describe('report sources', () => {
  const cited = (title = '季度经营报告', headings = ['收入', '风险']) =>
    JSON.stringify({
      title,
      sections: [
        {
          heading: headings[0],
          paragraphs: ['九月收入 1840 万。'],
          sources: ['季度数据.xlsx', '会议纪要.docx'],
        },
        { heading: headings[1], bullets: ['供应链风险待补充'], sources: ['季度数据.xlsx'] },
      ],
    });

  it('parses section sources as named', () => {
    expect(parseReport(cited()).sections[0].sources).toEqual(['季度数据.xlsx', '会议纪要.docx']);
    const many = JSON.parse(cited());
    many.sections[0].sources = Array.from({ length: 41 }, (_, i) => `f${i}.md`);
    expect(() => parseReport(JSON.stringify(many))).toThrow();
    const empty = JSON.parse(cited());
    empty.sections[0].sources = [''];
    expect(() => parseReport(JSON.stringify(empty))).toThrow();
    // A folder-picked file is named by its path, which can be long.
    const deep = JSON.parse(cited());
    deep.sections[0].sources = [`${'资料/'.repeat(100)}纪要.docx`];
    expect(parseReport(JSON.stringify(deep)).sections[0].sources![0]).toHaveLength(307);
  });

  it('drops sources from a report made without files, and keeps unreadable output as it is', () => {
    const dropped = parseReport(dropReportSources(cited()));
    expect(dropped.sections.every((section) => !section.sources)).toBe(true);
    expect(dropped.sections[0].paragraphs).toEqual(['九月收入 1840 万。']);
    const plain = JSON.stringify({ title: 't', sections: [{ heading: 'h', paragraphs: ['p'] }] });
    expect(dropReportSources(plain)).toBe(plain);
    expect(dropReportSources('{not json')).toBe('{not json');
  });

  it("adds source lines and references in the report's language", () => {
    const text = reportToText(parseReport(cited()));
    expect(text).toContain('九月收入 1840 万。\n\n来源：季度数据.xlsx、会议纪要.docx');
    expect(text).toContain('• 供应链风险待补充\n\n来源：季度数据.xlsx');
    expect(text.endsWith('参考资料\n\n1. 季度数据.xlsx\n2. 会议纪要.docx')).toBe(true);
    setUiLanguage('en');
    try {
      expect(reportToText(parseReport(cited()))).toContain('来源：季度数据.xlsx、会议纪要.docx');
    } finally {
      setUiLanguage('zh-CN');
    }
    const english = reportToText(
      parseReport(
        JSON.stringify({
          title: 'Quarterly review',
          sections: [{ heading: 'Revenue', paragraphs: ['Up 12%.'], sources: ['notes.md'] }],
        }),
      ),
    );
    expect(english).toContain('Up 12%.\n\nSources: notes.md');
    expect(english.endsWith('References\n\n1. notes.md')).toBe(true);
  });

  it("gives the figure check the report's own text, without the source lines and references", () => {
    const report = parseReport(
      JSON.stringify({
        title: '2025 年三季度报告',
        sections: [
          {
            heading: '收入',
            paragraphs: ['九月收入 1840 万。'],
            bullets: ['同比增长 12%'],
            table: { headers: ['月份', '收入'], rows: [['九月', '1840']] },
            sources: ['2024-年报.xlsx', '会议纪要.docx'],
          },
        ],
      }),
    );
    const text = reportFigureText(report);
    expect(text).toContain('2025 年三季度报告');
    expect(text).toContain('九月收入 1840 万。');
    expect(text).toContain('同比增长 12%');
    expect(text).toContain('九月\t1840');
    expect(text).not.toMatch(/来源|参考资料|2024-年报|会议纪要/);
  });

  it('writes source lines and references into Word HTML, escaped', () => {
    const html = reportToHtml(parseReport(cited()));
    expect(html).toMatch(
      /<p style="[^"]*font-size:9pt;color:#595959;[^"]*">来源：季度数据\.xlsx、会议纪要\.docx<\/p>/,
    );
    // Numbered as text, like the report's numbered items, so Word never continues another list.
    expect(html).toMatch(
      />参考资料<\/h2><p style="[^"]*">1\. 季度数据\.xlsx<\/p><p style="[^"]*">2\. 会议纪要\.docx<\/p>/,
    );
    expect(html).not.toContain('<ol');
    const odd = JSON.parse(cited());
    odd.sections[1].sources = ['a<b>&c.md'];
    expect(reportToHtml(parseReport(JSON.stringify(odd)))).toContain('a&lt;b&gt;&amp;c.md');
  });

  it('keeps reports without sources as they were', () => {
    const plain = parseReport(
      JSON.stringify({ title: '行动', sections: [{ heading: '计划', paragraphs: ['内容'] }] }),
    );
    const empty = { ...plain, sections: plain.sections.map((s) => ({ ...s, sources: [] })) };
    for (const render of [reportToText, reportToHtml]) {
      expect(render(plain)).not.toMatch(/来源|参考资料|Sources|References/);
      expect(render(empty)).toBe(render(plain));
    }
  });
});

describe('table totals and dropdowns', () => {
  const table = (extra: object = {}) =>
    JSON.stringify({
      name: '任务进度',
      headers: ['状态', '工时'],
      formats: ['text', 'number'],
      rows: [
        ['未开始', 8],
        ['进行中', { formula: '=2*3' }],
        [null, null],
      ],
      ...extra,
    });

  it('parses totals and options', () => {
    const parsed = parseTable(
      table({ totals: [null, 'sum'], options: [['未开始', '进行中', '已完成'], null] }),
    );
    expect(parsed.totals).toEqual([null, 'sum']);
    expect(parsed.options).toEqual([['未开始', '进行中', '已完成'], null]);
    expect(parseTable(table({ totals: [null, null], options: [null, null] }))).toEqual(
      parseTable(table()),
    );
  });

  it('refuses invalid totals and options, naming the column', () => {
    const bad = (extra: object) => () => parseTable(table(extra));
    expect(bad({ totals: ['sum'] })).toThrow();
    expect(bad({ totals: [null, 'median'] })).toThrow(/第 2 列/);
    expect(bad({ totals: ['sum', null] })).toThrow(/第 1 列/);
    expect(bad({ options: [['未开始'], null] })).toThrow(/第 1 列/);
    expect(bad({ options: [Array.from({ length: 21 }, (_, i) => `状态${i}`), null] })).toThrow();
    expect(bad({ options: [['长'.repeat(41), '未开始', '进行中'], null] })).toThrow();
    expect(bad({ options: [['未开始', '未开始', '进行中'], null] })).toThrow();
    expect(bad({ options: [['未开始', '进行中,已完成'], null] })).toThrow(/逗号/);
    expect(
      bad({
        options: [
          Array.from({ length: 20 }, (_, i) => `很长的状态名称${i}`.padEnd(14, '状')),
          null,
        ],
      }),
    ).toThrow(/255/);
    expect(bad({ options: [['未开始', '已完成'], null] })).toThrow(/第 2 行第 1 列/);
    expect(bad({ options: [null, ['8', '6']] })).toThrow(/第 1 行第 2 列/);
  });

  it("labels totals by the table's language, and allows sums on numbers only", () => {
    const parsed = parseTable(table());
    expect(tableTotalLabel(parsed)).toBe('合计');
    expect(
      tableTotalLabel(
        parseTable(
          JSON.stringify({
            name: 'Tasks',
            headers: ['Task', 'Hours'],
            formats: ['text', 'number'],
            rows: [['A', 1]],
          }),
        ),
      ),
    ).toBe('Total');
    expect(totalAllowed(parsed, 1, 'sum')).toBe(true);
    expect(totalAllowed(parsed, 0, 'sum')).toBe(false);
    expect(totalAllowed(parsed, 0, 'count')).toBe(true);
  });

  it('drops extras a model got wrong, and keeps the table', () => {
    const raw = JSON.stringify({
      name: '任务进度',
      headers: ['任务', '状态', '收入', '工时'],
      formats: ['text', 'text', 'number', 'number'],
      rows: [
        ['A', '未开始', 100, 8],
        ['B', '待补充', '待补充', 6],
      ],
      totals: [null, null, 'sum', 'sum'],
      options: [null, ['未开始', '进行中'], null, null],
    });
    expect(() => parseTable(raw)).toThrow();
    const kept = parseTable(dropInvalidTableExtras(raw));
    expect(kept.rows).toHaveLength(2);
    expect(kept.totals).toEqual([null, null, null, 'sum']);
    expect(kept.options).toBeUndefined();
    const short = JSON.stringify({ ...JSON.parse(raw), totals: ['sum'], options: undefined });
    expect(parseTable(dropInvalidTableExtras(short)).totals).toBeUndefined();
    expect(dropInvalidTableExtras('{not json')).toBe('{not json');
    const plain = JSON.stringify({ name: 't', headers: ['A'], formats: ['text'], rows: [['x']] });
    expect(dropInvalidTableExtras(plain)).toBe(plain);
  });

  it('names totalled and dropdown columns for the confirmation', () => {
    expect(
      tableFinishNotes(
        parseTable(table({ totals: [null, 'sum'], options: [['未开始', '进行中'], null] })),
      ),
    ).toEqual(['合计行：工时。', '下拉选项：状态。']);
    expect(tableFinishNotes(parseTable(table()))).toEqual([]);
  });

  it('the table prompt explains totals and options', () => {
    const instruction = TASKS.excel.find((task) => task.id === 'table')!.instruction;
    expect(instruction).toMatch(/totals/);
    expect(instruction).toMatch(/options/);
  });

  it('the demo table sums money and offers regions', () => {
    const demo = parseTable(JSON.stringify(COMPLEX_TABLE));
    expect(demo.totals).toEqual([null, null, null, 'sum', 'sum', 'sum', null, null]);
    expect(demo.options?.[1]).toHaveLength(4);
  });
});
