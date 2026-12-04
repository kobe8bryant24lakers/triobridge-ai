import { act, fireEvent, render, screen, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { TableEditor } from '../src/components/TableEditor';
import { parseTable } from '../src/core/structured-output';
import type { TableContent } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';

// A column's total and dropdown values in the table editor (piece 4c).
beforeEach(() => {
  act(() => setUiLanguage('zh-CN'));
});
const base = (extra: object = {}) =>
  parseTable(
    JSON.stringify({
      name: '任务进度',
      headers: ['状态', '工时'],
      formats: ['text', 'number'],
      rows: [
        ['未开始', 8],
        ['进行中', 6],
      ],
      ...extra,
    }),
  );
function setup(table: TableContent, onPendingChange = vi.fn()) {
  const onChange = vi.fn();
  render(
    <TableEditor
      table={table}
      disabled={false}
      onChange={onChange}
      onPendingChange={onPendingChange}
    />,
  );
  return onChange;
}
const last = (onChange: ReturnType<typeof vi.fn>) => onChange.mock.lastCall![0] as TableContent;

describe('column totals in the table editor', () => {
  it("changes a column's total", async () => {
    const onChange = setup(base());
    await userEvent.click(screen.getByRole('button', { name: /^B2 / }));
    await userEvent.selectOptions(screen.getByLabelText('本列合计'), 'sum');
    expect(last(onChange).totals).toEqual([null, 'sum']);
  });

  it('drops the totals row when the last total is removed', async () => {
    const onChange = setup(base({ totals: [null, 'sum'] }));
    await userEvent.click(screen.getByRole('button', { name: /^B2 / }));
    await userEvent.selectOptions(screen.getByLabelText('本列合计'), '');
    expect(last(onChange).totals).toBeUndefined();
  });

  it('offers sum and average only where they are allowed', () => {
    setup(base());
    const select = screen.getByLabelText('本列合计');
    expect(within(select).getByRole('option', { name: '求和' })).toBeDisabled();
    expect(within(select).getByRole('option', { name: '平均' })).toBeDisabled();
    expect(within(select).getByRole('option', { name: '计数' })).toBeEnabled();
  });

  it('refuses text in a summed column', async () => {
    const onChange = setup(base({ totals: [null, 'sum'] }));
    await userEvent.click(screen.getByRole('button', { name: /^B2 / }));
    await userEvent.selectOptions(screen.getByLabelText('单元格类型'), 'text');
    fireEvent.change(screen.getByLabelText('单元格内容'), { target: { value: '八小时' } });
    await userEvent.click(screen.getByRole('button', { name: '应用单元格修改' }));
    expect(screen.getByRole('alert')).toHaveTextContent(/求和或平均/);
    expect(onChange).not.toHaveBeenCalled();
  });
});

describe('column dropdowns in the table editor', () => {
  it("edits a column's dropdown values", () => {
    const onChange = setup(base());
    fireEvent.change(screen.getByLabelText('下拉选项（每行一个）'), {
      target: { value: '未开始\n进行中\n' },
    });
    expect(last(onChange).options).toEqual([['未开始', '进行中'], null]);
    expect(screen.getByLabelText('下拉选项（每行一个）')).toHaveValue('未开始\n进行中\n');
  });

  it('removes the dropdowns when the last list is cleared', () => {
    const onChange = setup(base({ options: [['未开始', '进行中'], null] }));
    fireEvent.change(screen.getByLabelText('下拉选项（每行一个）'), { target: { value: '' } });
    expect(last(onChange).options).toBeUndefined();
  });

  it('shows why a list cannot be used', () => {
    setup(base());
    fireEvent.change(screen.getByLabelText('下拉选项（每行一个）'), {
      target: { value: '未开始' },
    });
    expect(screen.getByRole('alert')).toHaveTextContent('下拉选项需要 2–20 个取值。');
  });

  it('holds a list that leaves out values in use, and blocks finishing', () => {
    const pending = vi.fn();
    const onChange = setup(base(), pending);
    fireEvent.change(screen.getByLabelText('下拉选项（每行一个）'), {
      target: { value: '未开始\n已完成' },
    });
    expect(screen.getByRole('alert')).toHaveTextContent('A3 进行中');
    expect(onChange).not.toHaveBeenCalled();
    expect(pending).toHaveBeenLastCalledWith(true);
    fireEvent.change(screen.getByLabelText('下拉选项（每行一个）'), {
      target: { value: '未开始\n进行中\n已完成' },
    });
    expect(last(onChange).options).toEqual([['未开始', '进行中', '已完成'], null]);
    expect(pending).toHaveBeenLastCalledWith(false);
  });

  it('refuses a cell outside its dropdown', async () => {
    const onChange = setup(base({ options: [['未开始', '进行中', '已完成'], null] }));
    fireEvent.change(screen.getByLabelText('单元格内容'), { target: { value: '处理中' } });
    await userEvent.click(screen.getByRole('button', { name: '应用单元格修改' }));
    expect(screen.getByRole('alert')).toHaveTextContent('未开始、进行中、已完成');
    expect(onChange).not.toHaveBeenCalled();
  });
});
