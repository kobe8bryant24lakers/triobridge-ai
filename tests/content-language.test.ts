import { afterEach, expect, it, vi } from 'vitest';
import { buildMessages, TASKS } from '../src/core/tasks';
import { setUiLanguage } from '../src/i18n';
import { getComplexSamples } from '../src/office/complex-samples';
import { parseTable, parseReport } from '../src/core/structured-output';
import { parseOutline } from '../src/core/output';
import { createDemoBridge } from '../src/office/demo';

// What the model receives, and the samples, follow the interface language.
afterEach(() => setUiLanguage('zh-CN'));

it('localizes Excel tasks and keeps explicit user instructions and workbook values intact', () => {
  setUiLanguage('en');
  const task = TASKS.excel.find((t) => t.id === 'table')!;
  expect(task.label).toBe('Create a Table');
  const messages = buildMessages(task, '费用\t16', '用日语生成表格。', '');
  expect(messages[0].content).toContain('Follow any language explicitly requested');
  expect(JSON.parse(messages[1].content)).toMatchObject({
    documentContent: '费用\t16',
    requirements: '用日语生成表格。',
  });
  expect(messages[0].content).toContain('2,000 cells');
  setUiLanguage('zh-CN');
  expect(TASKS.excel.find((t) => t.id === 'table')?.label).toBe('创建数据表');
});

it('creates complete English teaching documents while preserving existing samples when switching', async () => {
  const excel = createDemoBridge('excel', vi.fn(), 'complex');
  const ppt = createDemoBridge('powerpoint', vi.fn());
  setUiLanguage('en');
  const sample = getComplexSamples();
  expect(parseReport(JSON.stringify(sample.report)).sections).toHaveLength(6);
  expect(parseTable(JSON.stringify(sample.table)).rows).toHaveLength(48);
  expect(parseOutline(JSON.stringify({ slides: sample.slides }))).toHaveLength(12);
  expect(Object.values(sample.sources).join(' ')).not.toMatch(/[\u3400-\u9fff]/);
  const before = await excel.readSelection();
  const originalSlides = await ppt.presentation!.read('all');
  expect(originalSlides.slides[0].title).toBe('Quarterly business review');
  setUiLanguage('zh-CN');
  expect((await excel.readSelection()).text).toBe(before.text);
  expect((await ppt.presentation!.read('all')).slides).toEqual(originalSlides.slides);
});
