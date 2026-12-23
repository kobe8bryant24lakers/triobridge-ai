import { afterEach, describe, expect, it, vi } from 'vitest';
import {
  formulaSource,
  refineExample,
  resultCount,
  resultText,
  resultTitle,
  writeOptions,
} from '../src/components/assistant/result-meta';
import { assistantTasks } from '../src/core/tasks';
import { setUiLanguage } from '../src/i18n';
import type { FormulaTarget, HostBridge, HostKind, SelectionSnapshot } from '../src/core/types';

const task = (host: 'word' | 'excel', id: string) =>
  assistantTasks(host).find((candidate) => candidate.id === id)!;

const bridge = (host: HostKind, extra: Partial<HostBridge> = {}): HostBridge =>
  ({
    host,
    mode: 'office',
    capabilities: {
      read: true,
      replace: host === 'word',
      insert: host === 'word',
      document: host === 'word',
      formula: host === 'excel',
      table: host === 'excel',
      slides: host === 'powerpoint',
    },
    readSelection: vi.fn(),
    prepareWrite: vi.fn(),
    ...extra,
  }) as HostBridge;

const selection: SelectionSnapshot = { text: '原文', label: '选区', replace: vi.fn() };

const target: FormulaTarget = {
  address: '销售汇总!B6',
  worksheetId: 'ws',
  context: JSON.stringify({
    target: 'B6',
    table: 'A1:D13',
    values: Array.from({ length: 50 }, (_, r) => [`区域${r}`, r * 100]),
  }),
  label: '销售汇总!B6 · 表格 A1:D13',
};

describe('resultTitle names each result', () => {
  it.each([
    ['word', 'rewrite', '草稿'],
    ['word', 'summarize', '摘要'],
    ['word', 'translate', '译文'],
    ['word', 'generate', '草稿'],
    ['word', 'report', '报告'],
    ['word', 'ask', '回答'],
    ['excel', 'formula', '公式'],
    ['excel', 'explain', '回答'],
    ['excel', 'ask', '回答'],
    ['excel', 'analyze', '回答'],
    ['excel', 'table', '新工作表'],
  ] as const)('%s %s → %s', (host, id, title) => {
    expect(resultTitle(task(host, id), host)).toBe(title);
  });
});

describe('resultCount', () => {
  it('counts characters in text and says nothing for a formula', () => {
    expect(resultCount(task('word', 'rewrite'), {}, '一二三')).toBe('3 字符');
    expect(resultCount(task('excel', 'formula'), {}, '=SUM(A1:A3)')).toBeUndefined();
  });

  it('counts sections and tables in a report, rows and formulas in a sheet', () => {
    expect(
      resultCount(
        task('word', 'report'),
        {
          report: {
            title: '报告',
            sections: [
              { heading: '一', paragraphs: ['甲'], bullets: [] },
              {
                heading: '二',
                paragraphs: [],
                bullets: [],
                table: { headers: ['a'], rows: [['1']] },
              },
            ],
          },
        },
        '',
      ),
    ).toBe('2 节 · 1 张表');
    expect(
      resultCount(
        task('excel', 'table'),
        {
          table: {
            name: '进度',
            headers: ['任务', '天数', '合计'],
            rows: [
              ['甲', 2, { formula: '=B2*2' }],
              ['乙', 3, { formula: '=B3*2' }],
            ],
            formats: ['text', 'integer', 'integer'],
          },
        },
        '',
      ),
    ).toBe('2 行 · 3 列 · 2 个公式');
  });
});

describe('refineExample: a change that fits what is on screen', () => {
  afterEach(() => setUiLanguage('zh-CN'));
  it.each([
    ['text', '要怎么改？例如：再短一点', 'e.g. make it shorter'],
    ['formula', '要怎么改？例如：改成求平均', 'e.g. average them instead'],
    ['table', '要怎么改？例如：加一列负责人', 'e.g. add an owner column'],
    ['document', '要怎么改？例如：加一节风险', 'e.g. add a section on risks'],
    ['outline', '要怎么改？例如：加一页下一步', 'e.g. add a slide on next steps'],
    ['deck', '要怎么改？例如：第 3 页换成对比', 'e.g. make slide 3 a comparison'],
  ] as const)('%s', (kind, zh, en) => {
    expect(refineExample(kind)).toBe(zh);
    setUiLanguage('en');
    expect(refineExample(kind)).toBe(en);
  });
});

describe('writeOptions: the main way to use a result', () => {
  it('replaces a Word selection, with Insert at cursor as the alternative', () => {
    expect(writeOptions(task('word', 'rewrite'), bridge('word'), selection)).toEqual({
      primary: { kind: 'replace', label: '替换选区' },
      insert: true,
      fill: false,
      copyPrimary: false,
    });
  });

  it('inserts a Word draft at the cursor when nothing can be replaced', () => {
    expect(writeOptions(task('word', 'generate'), bridge('word'), undefined)).toEqual({
      primary: { kind: 'insert', label: '插入到光标处' },
      insert: false,
      fill: false,
      copyPrimary: false,
    });
  });

  it('copies a Word answer, never replacing the selection it read', () => {
    expect(writeOptions(task('word', 'ask'), bridge('word'), selection)).toEqual({
      primary: undefined,
      insert: true,
      fill: false,
      copyPrimary: true,
    });
  });

  it('answers offer Copy and never Replace selection, in every app', () => {
    for (const host of ['word', 'excel', 'powerpoint'] as const) {
      const ask = assistantTasks(host).find((candidate) => candidate.id === 'ask')!;
      const canReplace = bridge(host);
      canReplace.capabilities.replace = true;
      const options = writeOptions(ask, canReplace, selection);
      expect(options.primary, host).toBeUndefined();
      expect(options.copyPrimary, host).toBe(true);
      expect(options.insert, host).toBe(host === 'word');
    }
  });

  it('inserts a Word report', () => {
    expect(writeOptions(task('word', 'report'), bridge('word'), undefined).primary).toEqual({
      kind: 'document',
      label: '插入报告',
    });
  });

  it('writes an Excel formula to its target, and can fill the column', () => {
    const excel = bridge('excel', { formulaTarget: vi.fn() });
    expect(writeOptions(task('excel', 'formula'), excel, undefined, target)).toEqual({
      primary: { kind: 'formula', label: '写入 销售汇总!B6' },
      insert: false,
      fill: true,
      copyPrimary: false,
    });
  });

  it('writes to the selected cell where the host captures no target', () => {
    expect(writeOptions(task('excel', 'formula'), bridge('excel'), undefined)).toEqual({
      primary: { kind: 'formula', label: '写入选中单元格' },
      insert: false,
      fill: false,
      copyPrimary: false,
    });
  });

  it('creates a sheet for a table, and copies an Excel answer', () => {
    expect(writeOptions(task('excel', 'table'), bridge('excel'), undefined).primary).toEqual({
      kind: 'table',
      label: '创建新工作表',
    });
    expect(writeOptions(task('excel', 'ask'), bridge('excel'), selection)).toMatchObject({
      primary: undefined,
      copyPrimary: true,
    });
  });
});

describe('formulaSource: the table around a formula, with what was read', () => {
  it('sends the target context alone when nothing was read', () => {
    expect(formulaSource(target, '  ')).toBe(target.context);
  });

  it('adds pasted text as text, and a read selection as data', () => {
    expect(JSON.parse(formulaSource(target, '毛利 = 销售额 - 成本'))).toMatchObject({
      target: 'B6',
      selection: '毛利 = 销售额 - 成本',
    });
    const read = JSON.stringify({ address: 'Sheet1!A1:B2', values: [[1, 2]] });
    expect(JSON.parse(formulaSource(target, read))).toMatchObject({
      target: 'B6',
      selection: { address: 'Sheet1!A1:B2' },
    });
  });

  it('drops the table values when both are too long, then sends the selection alone', () => {
    const long = '说明'.repeat(14_950);
    const brief = JSON.parse(formulaSource(target, long));
    expect(brief).toMatchObject({ target: 'B6', table: 'A1:D13', selection: long });
    expect(brief.values).toBeUndefined();
    const pasted = '"\n'.repeat(9_999);
    expect(formulaSource(target, pasted)).toBe(pasted);
  });
});

describe('resultText', () => {
  it('reads a report and a table as text, and anything else as it is', () => {
    const report = JSON.stringify({
      title: '周报',
      sections: [{ heading: '进展', paragraphs: ['完成上线'], bullets: [] }],
    });
    const table = JSON.stringify({
      name: '跟踪表',
      headers: ['任务', '负责人'],
      rows: [
        ['上线', '王'],
        ['复盘', '李'],
      ],
      formats: ['text', 'text'],
    });
    expect(resultText('document', report)).toContain('完成上线');
    expect(resultText('document', report)).not.toContain('{');
    expect(resultText('table', table)).toContain('任务\t负责人');
    expect(resultText('text', '原样')).toBe('原样');
    expect(resultText('formula', '=SUM(A1:A2)')).toBe('=SUM(A1:A2)');
  });

  it('keeps a result it cannot read as it is', () => {
    expect(resultText('document', '不是 JSON')).toBe('不是 JSON');
  });
});
