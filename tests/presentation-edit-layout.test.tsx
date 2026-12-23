import { beforeEach, describe, expect, it, vi } from 'vitest';
import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { PresentationEdit } from '../src/components/PresentationEdit';
import type { PresentationRuntime } from '../src/components/presentation-runtime';
import type { PresentationAccess } from '../src/presentation/types';
import { createDemoPresentation } from '../src/office/presentation-demo';

/** A proposal that retitles the given demo slides. */
const retitle = (ids: string[]) =>
  JSON.stringify({
    summary: '改标题',
    changes: ids.map((slideId) => ({ slideId, shapeId: 'title', text: '新标题 ' + slideId })),
  });

function setup(
  capabilities: Partial<PresentationAccess['capabilities']> = {},
  reply = retitle(['demo-1']),
) {
  const access = createDemoPresentation(vi.fn());
  Object.assign(access.capabilities, capabilities);
  const props: PresentationRuntime = {
    access,
    context: { materials: [], includeImages: false },
    busy: false,
    demo: false,
    modelStamp: 'model',
    run: async (_label, work) => work(new AbortController().signal),
    request: vi.fn<PresentationRuntime['request']>().mockResolvedValue(reply),
    notify: vi.fn(),
  };
  render(<PresentationEdit {...props} />);
  return { access };
}

/** Reads the slides, asks for a proposal and returns the apply bar. */
async function propose(scope?: 'all') {
  if (scope)
    await userEvent.selectOptions(screen.getByRole('combobox', { name: '页面范围' }), scope);
  await userEvent.click(screen.getByRole('button', { name: '读取页面与对象' }));
  fireEvent.change(screen.getByLabelText('编辑要求'), { target: { value: '改标题' } });
  await userEvent.click(screen.getByRole('button', { name: '生成局部修改方案' }));
  return within(await screen.findByRole('group', { name: '应用改动' }));
}

beforeEach(() => vi.clearAllMocks());

describe('Edit slides on the PowerPoint toolbar', () => {
  it('puts the slide tools in a toolbar', async () => {
    setup();
    expect(screen.queryByRole('group', { name: '页面工具' })).not.toBeInTheDocument();
    await userEvent.click(screen.getByRole('button', { name: '读取页面与对象' }));
    const toolbar = await screen.findByRole('group', { name: '页面工具' });
    const tools = within(toolbar);
    expect(tools.getByRole('button', { name: '直接改文字' })).toBeInTheDocument();
    expect(tools.getByRole('button', { name: '换主题' })).toBeInTheDocument();
    expect(tools.getByRole('button', { name: '布局' })).toBeInTheDocument();
    // First in the workflow, above the inputs.
    expect(toolbar.parentElement?.firstElementChild).toBe(toolbar);
  });

  it('pins the apply bar', async () => {
    setup({ backup: true });
    const bar = await propose();
    expect(bar.getByRole('button', { name: '应用所选 1 项改动' })).toBeEnabled();
    expect(bar.getByRole('button', { name: '下载原稿备份' })).toBeInTheDocument();
    expect(bar.getByText('应用到当前 PowerPoint 演示稿的第 1 页。')).toBeInTheDocument();
  });

  it('confirms in the bar and returns focus to the apply button after 返回检查', async () => {
    setup({}, retitle(['demo-1', 'demo-2']));
    const bar = await propose('all');
    const apply = bar.getByRole('button', { name: '应用所选 2 项改动' });
    await userEvent.click(apply);
    expect(bar.getByRole('button', { name: '确认应用改动' })).toBeInTheDocument();
    await userEvent.click(bar.getByRole('button', { name: '返回检查' }));
    await waitFor(() => expect(apply).toHaveFocus());
  });

  it('says after an apply what was left out, until the next proposal', async () => {
    const { access } = setup();
    vi.spyOn(access, 'apply').mockImplementation(async (before) => ({
      snapshot: before,
      left: [],
      differs: [{ slideId: 'demo-1', shapeId: 'title', key: 'text', now: '别的' }],
    }));
    const bar = await propose();
    await userEvent.click(bar.getByRole('button', { name: '应用所选 1 项改动' }));
    expect(await screen.findByText('PowerPoint 调整了 1 处')).toBeInTheDocument();
    await userEvent.click(screen.getByRole('button', { name: '生成局部修改方案' }));
    await screen.findByRole('group', { name: '应用改动' });
    expect(screen.queryByText('PowerPoint 调整了 1 处')).toBeNull();
  });

  it('drops what was left out when the slides are read again', async () => {
    const { access } = setup();
    vi.spyOn(access, 'apply').mockResolvedValue({
      left: [{ slideId: 'demo-1', shapeId: 'title', why: 'refused' }],
      differs: [],
    });
    const bar = await propose();
    await userEvent.click(bar.getByRole('button', { name: '应用所选 1 项改动' }));
    expect(await screen.findByText(/^没有应用 1 项：/)).toBeInTheDocument();
    await userEvent.click(screen.getByRole('button', { name: '重新读取页面' }));
    await waitFor(() => expect(screen.queryByText(/没有应用/)).toBeNull());
  });

  it('shows read warnings as message bars, pointing to 工作副本', () => {
    setup({ read: false });
    expect(screen.getByRole('status')).toHaveTextContent(
      '当前 PowerPoint 无法读取页面。可在「工作副本」打开本地 PPTX 后编辑。',
    );
  });
});
