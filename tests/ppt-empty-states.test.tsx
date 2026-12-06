import { fireEvent, render, screen } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { describe, expect, it, vi } from 'vitest';
import { DataChart } from '../src/components/DataChart';
import { PresentationEdit } from '../src/components/PresentationEdit';
import type { PresentationRuntime } from '../src/components/presentation-runtime';
import { createDemoPresentation } from '../src/office/presentation-demo';

function runtime(): PresentationRuntime {
  return {
    access: createDemoPresentation(vi.fn()),
    context: { materials: [], includeImages: false },
    busy: false,
    demo: false,
    modelStamp: 'model',
    run: async (_label, work) => work(new AbortController().signal),
    request: vi.fn<PresentationRuntime['request']>().mockResolvedValue(
      JSON.stringify({
        summary: '改标题',
        changes: [{ slideId: 'demo-1', shapeId: 'title', text: '新标题' }],
      }),
    ),
    notify: vi.fn(),
  };
}

describe('empty result columns', () => {
  it('Edit slides says what to do until a proposal exists', async () => {
    render(<PresentationEdit {...runtime()} />);
    const empty = '读取页面后，填写编辑要求并生成修改方案。';
    expect(screen.getByText(empty)).toBeInTheDocument();
    await userEvent.click(screen.getByRole('button', { name: '读取页面与对象' }));
    fireEvent.change(screen.getByLabelText('编辑要求'), { target: { value: '改标题' } });
    await userEvent.click(screen.getByRole('button', { name: '生成局部修改方案' }));
    await screen.findByRole('region', { name: '改动预览' });
    expect(screen.queryByText(empty)).not.toBeInTheDocument();
  });

  it('Charts says what to do until there is data', () => {
    render(<DataChart {...runtime()} />);
    const empty = '粘贴含表头的数据，或选择素材中的表格。';
    expect(screen.getByText(empty)).toBeInTheDocument();
    fireEvent.change(screen.getByLabelText('含表头的数据'), {
      target: { value: '月份\t营收\n一月\t128\n二月\t156' },
    });
    expect(screen.getByRole('region', { name: '图表预览' })).toBeInTheDocument();
    expect(screen.queryByText(empty)).not.toBeInTheDocument();
  });
});
