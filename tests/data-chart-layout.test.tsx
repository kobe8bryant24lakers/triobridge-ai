import { beforeEach, describe, expect, it, vi } from 'vitest';
import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { DataChart } from '../src/components/DataChart';
import type { PresentationRuntime } from '../src/components/presentation-runtime';
import type { PresentationAccess } from '../src/presentation/types';

vi.mock('../src/presentation/render', async (original) => ({
  ...(await original<typeof import('../src/presentation/render')>()),
  renderDeck: vi.fn().mockResolvedValue('rendered-pptx'),
}));

function setup(insert = true) {
  const access: PresentationAccess = {
    capabilities: {
      read: true,
      selected: true,
      reorder: true,
      insert,
      create: false,
      thumbnail: false,
      backup: false,
    },
    read: vi.fn(),
    prepareInsert: vi
      .fn()
      .mockResolvedValue({ slideIds: ['a', 'b'], size: { width: 720, height: 540 } }),
    insert: vi.fn().mockResolvedValue(undefined),
    apply: vi.fn(),
    create: vi.fn(),
    thumbnail: vi.fn(),
    backup: vi.fn(),
  };
  const props: PresentationRuntime = {
    context: { materials: [], includeImages: false },
    access,
    busy: false,
    demo: true,
    modelStamp: 'test-model',
    run: async (_label, work) => work(new AbortController().signal),
    request: vi.fn(async (_messages, _signal, demoResult) => demoResult),
    notify: vi.fn(),
  };
  render(<DataChart {...props} />);
  return { access };
}
function paste(value = '月份\t营收\n一月\t128\n二月\t156') {
  fireEvent.change(screen.getByLabelText('含表头的数据'), { target: { value } });
}
const bar = () => within(screen.getByRole('group', { name: '使用这张图表' }));

beforeEach(() => vi.clearAllMocks());

describe('Charts on the PowerPoint layout', () => {
  it("pins the chart's insert bar", () => {
    setup();
    paste();
    expect(bar().getByRole('button', { name: '下载图表 PPT' })).toBeInTheDocument();
    expect(bar().getByRole('button', { name: '插入可编辑图表' })).toBeInTheDocument();
    // Where to insert sits with the insert.
    expect(bar().getByRole('spinbutton', { name: '插在第几页之后' })).toBeInTheDocument();
  });

  it('charts data pasted over a wider table', async () => {
    setup();
    paste('月份\t营收\t成本\n一月\t128\t60\n二月\t156\t70');
    await userEvent.click(screen.getByRole('checkbox', { name: '成本' }));
    // The new data has no third column to choose or to leave out.
    paste('月份\t营收\n三月\t90\n四月\t95');
    expect(bar().getByRole('button', { name: '插入可编辑图表' })).toBeEnabled();
    expect(screen.queryByText(/^请选择分类列/)).toBeNull();
  });

  it('names its categories from the first column when theirs is gone', async () => {
    setup();
    paste('营收\t成本\t月份\n128\t60\t一月\n156\t70\t二月');
    await userEvent.selectOptions(screen.getByRole('combobox', { name: '分类列' }), '月份');
    await userEvent.click(screen.getByRole('checkbox', { name: '营收' }));
    paste('月份\t营收\n三月\t90\n四月\t95');
    expect(bar().getByRole('button', { name: '插入可编辑图表' })).toBeEnabled();
  });

  it('offers only the download where PowerPoint cannot insert', () => {
    setup(false);
    paste();
    expect(bar().getByRole('button', { name: '下载图表 PPT' })).toBeInTheDocument();
    expect(bar().queryByRole('button', { name: '插入可编辑图表' })).not.toBeInTheDocument();
    expect(bar().queryByRole('spinbutton')).not.toBeInTheDocument();
  });

  it('confirms in the bar and returns focus to the insert button after 返回预览', async () => {
    setup();
    paste();
    const insert = bar().getByRole('button', { name: '插入可编辑图表' });
    await userEvent.click(insert);
    expect(bar().getByRole('button', { name: '确认插入图表页' })).toBeInTheDocument();
    await userEvent.click(bar().getByRole('button', { name: '返回预览' }));
    await waitFor(() => expect(insert).toHaveFocus());
  });

  it('drops the chart heading', () => {
    setup();
    expect(screen.queryByRole('heading', { name: '把数据变成可编辑图表' })).not.toBeInTheDocument();
  });

  it('shows a parse error as a warning message bar', () => {
    setup();
    paste();
    fireEvent.change(screen.getByLabelText('起始数据行'), { target: { value: '9' } });
    const status = screen.getByRole('status');
    expect(status).toHaveTextContent('起始数据行超过总行数 2。');
    expect(status).toHaveClass('ui-message-bar--warning');
  });
});
