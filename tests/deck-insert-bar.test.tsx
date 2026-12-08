import { beforeEach, describe, expect, it, vi } from 'vitest';
import { render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { DeckGenerator } from '../src/components/DeckGenerator';
import type { PresentationRuntime } from '../src/components/presentation-runtime';
import type { PresentationAccess } from '../src/presentation/types';

vi.mock('../src/presentation/render', async (original) => ({
  ...(await original<typeof import('../src/presentation/render')>()),
  renderDeck: vi.fn().mockResolvedValue('rendered-pptx'),
}));

function setup(capabilities: Partial<PresentationAccess['capabilities']> = {}) {
  const access: PresentationAccess = {
    capabilities: {
      read: true,
      selected: true,
      reorder: true,
      insert: true,
      create: false,
      thumbnail: false,
      backup: false,
      ...capabilities,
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
  render(<DeckGenerator {...props} onEditCopy={vi.fn()} />);
  return { access };
}
async function generate() {
  await userEvent.type(screen.getByLabelText('演示要求'), '季度简报');
  await userEvent.click(screen.getByRole('button', { name: '生成整套 PPT' }));
  return within(await screen.findByRole('group', { name: '使用这份草稿' }));
}
const toggle = () => screen.getByRole('button', { name: '更多使用方式' });
const menuItems = () => screen.getAllByRole('menuitem').map((item) => item.textContent);

beforeEach(() => vi.clearAllMocks());

describe('the deck insert bar', () => {
  it('offers the main insert and the other ways behind the split button', async () => {
    setup();
    const bar = await generate();
    expect(bar.getByRole('button', { name: '插入到选中页后' })).toBeInTheDocument();
    expect(bar.getByRole('button', { name: '下载完整 PPT' })).toBeInTheDocument();
    expect(
      bar.getByText('插入时以 PowerPoint 中选中的页为准，之后的页面顺延。'),
    ).toBeInTheDocument();
    await userEvent.click(toggle());
    expect(menuItems()).toEqual(['插入当前演示稿末尾', '在工作副本中继续编辑']);
  });

  it('falls back to append when nothing is selected', async () => {
    setup({ selected: false });
    const bar = await generate();
    expect(bar.getByRole('button', { name: '插入当前演示稿末尾' })).toBeInTheDocument();
    expect(bar.getByText('新页面添加在当前演示稿末尾。')).toBeInTheDocument();
  });

  it("drops the main action's note while another way is being confirmed", async () => {
    setup();
    const bar = await generate();
    const note = '插入时以 PowerPoint 中选中的页为准，之后的页面顺延。';
    await userEvent.click(toggle());
    await userEvent.click(screen.getByRole('menuitem', { name: '插入当前演示稿末尾' }));
    await screen.findByRole('button', { name: /^确认插入/ });
    expect(bar.getByText(/将在当前演示稿末尾新增/)).toBeInTheDocument();
    expect(bar.queryByText(note)).not.toBeInTheDocument();
    await userEvent.click(screen.getByRole('button', { name: '返回预览' }));
    expect(bar.getByText(note)).toBeInTheDocument();
  });

  it('returns focus to the split toggle after 返回预览', async () => {
    setup();
    await generate();
    await userEvent.click(toggle());
    await userEvent.click(screen.getByRole('menuitem', { name: '插入当前演示稿末尾' }));
    await userEvent.click(await screen.findByRole('button', { name: '返回预览' }));
    await waitFor(() => expect(toggle()).toHaveFocus());
  });

  it('disables inserting while busy, outdated or already inserted', async () => {
    const { access } = setup();
    const bar = await generate();
    await userEvent.click(toggle());
    await userEvent.click(screen.getByRole('menuitem', { name: '插入当前演示稿末尾' }));
    await userEvent.click(await screen.findByRole('button', { name: /^确认插入/ }));
    await waitFor(() => expect(access.insert).toHaveBeenCalledTimes(1));
    expect(bar.getByRole('button', { name: '插入到选中页后' })).toBeDisabled();
    await userEvent.click(toggle());
    expect(screen.getByRole('menuitem', { name: '插入当前演示稿末尾' })).toHaveAttribute(
      'aria-disabled',
      'true',
    );
  });
});
