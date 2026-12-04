import { describe, expect, it } from 'vitest';
import {
  applyReportPlan,
  citeReportSources,
  cleanReportPlan,
  demoReportFromPlan,
  demoReportPlan,
  parseReportPlan,
  reportFromPlanMessages,
  reportMessages,
  reportPlanMessages,
  reportPlanProblems,
  reportTableName,
  reportTables,
  type ReportPlan,
} from '../src/core/report-plan';
import { parseReport } from '../src/core/structured-output';
import type { MaterialContext, MaterialTable } from '../src/presentation/types';

// Reports from files, with an outline (piece 4b).
const context: MaterialContext = {
  includeImages: false,
  materials: [
    {
      id: 'm1',
      name: '经营数据.xlsx',
      kind: 'spreadsheet',
      text: '',
      tables: [
        {
          id: 'm1-t1',
          name: '收入',
          headers: ['月份', '收入'],
          rows: [
            ['七月', 1280],
            ['八月', null],
            ['九月', 1840],
          ],
        },
        {
          id: 'm1-t2',
          name: '明细',
          headers: ['a', 'b', 'c', 'd', 'e', 'f', 'g', 'h', 'i'],
          rows: [[1, 2, 3, 4, 5, 6, 7, 8, 9]],
        },
      ],
    },
    { id: 'm2', name: '会议纪要.docx', kind: 'document', text: '九月收入 1840 万。', tables: [] },
  ],
};
const onlyNotes: MaterialContext = { includeImages: false, materials: [context.materials[1]] };
const outline = (
  sections: unknown[] = [
    { heading: '收入回顾', points: ['九月收入 1840 万'], sources: ['m1', 'm2'], tableId: 'm1-t1' },
    { heading: '下一步', points: ['待补充'], sources: [] },
  ],
) => JSON.stringify({ title: '三季度经营报告', sections });
const request = { requirements: '写三季度经营报告', documentContent: '选中的文字' };

describe('report tables from files', () => {
  it('offers only tables that fit a report table', () => {
    expect(reportTables(context).map((table) => table.id)).toEqual(['m1-t1']);
    const offered = (table: MaterialTable) =>
      reportTables({
        includeImages: false,
        materials: [{ ...context.materials[0], tables: [table] }],
      }).length;
    const table = (headers: string[], rows: MaterialTable['rows']) => ({
      id: 'x',
      name: 'x',
      headers,
      rows,
    });
    expect(offered(table(['A', 'a'], [[1, 2]]))).toBe(0);
    expect(
      offered(
        table(
          ['A'],
          Array.from({ length: 61 }, () => [1]),
        ),
      ),
    ).toBe(0);
    expect(offered(table(['长'.repeat(81)], [[1]]))).toBe(0);
    expect(offered(table(['A'], [['长'.repeat(501)]]))).toBe(0);
    expect(offered(table(['A'], []))).toBe(0);
    expect(offered(table(['A', 'B'], [[1, 2]]))).toBe(1);
  });
});

describe('report outlines', () => {
  it('parses an outline', () => {
    expect(parseReportPlan(outline(), context)).toEqual({
      title: '三季度经营报告',
      sections: [
        {
          heading: '收入回顾',
          points: ['九月收入 1840 万'],
          sources: ['m1', 'm2'],
          tableId: 'm1-t1',
        },
        { heading: '下一步', points: ['待补充'], sources: [] },
      ],
    });
    const one = (section: object) => outline([{ heading: '标题', points: ['要点'], ...section }]);
    expect(() => parseReportPlan(outline([]), context)).toThrow();
    expect(() =>
      parseReportPlan(
        outline(Array.from({ length: 13 }, () => ({ heading: 'x', points: ['y'], sources: [] }))),
        context,
      ),
    ).toThrow();
    expect(() => parseReportPlan(one({ sources: ['m9'] }), context)).toThrow(/未知/);
    expect(() => parseReportPlan(one({ tableId: 'm1-t2' }), context)).toThrow();
    expect(() => parseReportPlan(one({ points: [] }), context)).toThrow();
  });

  it('lists problems by section', () => {
    const plan = parseReportPlan(outline(), context);
    expect(reportPlanProblems(plan, context)).toEqual([]);
    const broken: ReportPlan = {
      title: '',
      sections: [
        { ...plan.sections[0], heading: ' ' },
        { ...plan.sections[1], points: ['a', 'b', 'c', 'd', 'e'] },
        { heading: '三', points: ['长'.repeat(121)], sources: [] },
      ],
    };
    const texts = reportPlanProblems(broken, context).map((problem) => problem.text);
    expect(texts.some((text) => /报告标题/.test(text))).toBe(true);
    expect(texts.some((text) => text.startsWith('第 1 节'))).toBe(true);
    expect(texts.some((text) => /^第 2 节.*4/.test(text))).toBe(true);
    expect(texts.some((text) => /^第 3 节.*120/.test(text))).toBe(true);
    const moved = { ...plan, sections: [plan.sections[1], plan.sections[0]] };
    expect(
      reportPlanProblems(moved, onlyNotes).some((problem) =>
        problem.text.startsWith('第 2 节的表格已不可用'),
      ),
    ).toBe(true);
  });

  it('cleans unchecked sources and blank points', () => {
    expect(
      cleanReportPlan(
        { title: 'x', sections: [{ heading: 'h', points: ['a', ' ', ''], sources: ['m1', 'm2'] }] },
        onlyNotes,
      ).sections[0],
    ).toEqual({ heading: 'h', points: ['a'], sources: ['m2'] });
  });

  it('sends the files, request and offered tables for an outline', () => {
    const messages = reportPlanMessages(context, request);
    const user = JSON.parse(String(messages[1].content));
    expect(user.request).toMatchObject({
      ...request,
      tables: [{ id: 'm1-t1', name: '经营数据.xlsx · 收入', columns: 2, rows: 3 }],
    });
    expect(user.materials.map((material: { id: string }) => material.id)).toEqual(['m1', 'm2']);
    expect(String(messages[0].content)).toMatch(/提纲/);
  });

  it('names a CSV table by its file alone', () => {
    const csv: MaterialContext = {
      includeImages: false,
      materials: [
        {
          id: 'm1',
          name: 'data.csv',
          kind: 'text',
          text: '',
          tables: [{ id: 'm1-t1', name: 'data.csv', headers: ['A'], rows: [['1']] }],
        },
      ],
    };
    const user = JSON.parse(String(reportPlanMessages(csv, request)[1].content));
    expect(user.request.tables[0].name).toBe('data.csv');
    expect(reportTableName(csv, csv.materials[0].tables[0])).toBe('data.csv');
  });

  it('binds the build to the confirmed outline', () => {
    const plan = parseReportPlan(outline(), context);
    const messages = reportFromPlanMessages(context, request, plan);
    expect(JSON.parse(String(messages[1].content)).request.plan).toEqual(
      cleanReportPlan(plan, context),
    );
    expect(String(messages[0].content)).toMatch(/request\.plan/);
    expect(String(messages[0].content)).toMatch(/sources/);
    const direct = reportMessages(context, request);
    expect(String(direct[0].content)).toMatch(/sources/);
    expect(JSON.parse(String(direct[1].content)).request.plan).toBeUndefined();
  });

  it('words the limit error for reports', () => {
    const big: MaterialContext = {
      includeImages: false,
      materials: [
        { id: 'm1', name: 'a.txt', kind: 'text', text: '长'.repeat(35_000), tables: [] },
        { id: 'm2', name: 'b.txt', kind: 'text', text: '长'.repeat(35_000), tables: [] },
      ],
    };
    expect(() => reportMessages(big, request)).toThrow(/60,000/);
    expect(() => reportMessages(big, request)).not.toThrow(/页面/);
  });
});

describe('reports built from an outline', () => {
  const plan = parseReportPlan(outline(), context);
  const built = parseReport(
    JSON.stringify({
      title: '模型标题',
      sections: [
        {
          heading: '模型改的标题',
          paragraphs: ['九月收入 1840 万。'],
          table: { headers: ['月份', '收入'], rows: [['七月', '9999']] },
          sources: ['m2'],
        },
        { heading: '另一个', bullets: ['待补充'] },
      ],
    }),
  );

  it('applies the outline', () => {
    const applied = applyReportPlan(built, plan, context);
    expect(applied.title).toBe('三季度经营报告');
    expect(applied.sections.map((section) => section.heading)).toEqual(['收入回顾', '下一步']);
    expect(applied.sections[0].table).toEqual({
      headers: ['月份', '收入'],
      rows: [
        ['七月', '1280'],
        ['八月', ''],
        ['九月', '1840'],
      ],
    });
    expect(applied.sections[0].sources).toEqual(['经营数据.xlsx', '会议纪要.docx']);
    expect(applied.sections[1].sources).toBeUndefined();
    expect(parseReport(JSON.stringify(applied))).toEqual(applied);
    expect(() =>
      applyReportPlan({ ...built, sections: built.sections.slice(0, 1) }, plan, context),
    ).toThrow(/按提纲需要 2 节/);
  });

  it('cites only checked files, by name', () => {
    const report = parseReport(
      JSON.stringify({
        title: 't',
        sections: [
          {
            heading: 'h',
            paragraphs: ['p'],
            sources: ['m2', 'm9', '经营数据.xlsx', 'other.pdf', 'm2'],
          },
        ],
      }),
    );
    expect(citeReportSources(report, context).sections[0].sources).toEqual([
      '会议纪要.docx',
      '经营数据.xlsx',
    ]);
    expect(citeReportSources(report, { includeImages: false, materials: [] })).toEqual(report);
    const unknown = parseReport(
      JSON.stringify({
        title: 't',
        sections: [{ heading: 'h', paragraphs: ['p'], sources: ['m9'] }],
      }),
    );
    expect(citeReportSources(unknown, context).sections[0].sources).toBeUndefined();
  });

  it('demo outline and report follow the files', () => {
    const demo = demoReportPlan(context);
    expect(demo.sections.some((section) => section.sources.includes('m1'))).toBe(true);
    expect(demo.sections.some((section) => section.tableId === 'm1-t1')).toBe(true);
    expect(reportPlanProblems(demo, context)).toEqual([]);
    const report = parseReport(JSON.stringify(demoReportFromPlan(demo, context)));
    const applied = applyReportPlan(report, demo, context);
    expect(applied.sections[0].sources?.length).toBeGreaterThan(0);
    const bare = demoReportPlan({ includeImages: false, materials: [] });
    expect(bare.sections.every((section) => !section.sources.length && !section.tableId)).toBe(
      true,
    );
  });
});
