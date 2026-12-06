import { describe, expect, it, vi } from 'vitest';
import { render, screen, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { Workbench } from '../src/components/Workbench';
import { DeckGenerator } from '../src/components/DeckGenerator';
import type { PresentationRuntime } from '../src/components/presentation-runtime';
import type { HostBridge, HostKind } from '../src/core/types';
import { createDemoBridge } from '../src/office/demo';
import { createDemoPresentation } from '../src/office/presentation-demo';

function renderWorkbench(bridge: HostBridge) {
  const onSettings = vi.fn();
  render(
    <Workbench
      bridge={bridge}
      profiles={{ profiles: [], activeId: '' }}
      onChooseModel={vi.fn()}
      onSettings={onSettings}
      onBusyChange={vi.fn()}
    />,
  );
  return { onSettings };
}
const demo = (host: HostKind) => createDemoBridge(host, vi.fn());
const generate = () => screen.getByRole('button', { name: '生成预览' });

describe('result and write flow', () => {
  it('ends the result with the write footer, after the one-line refine', async () => {
    const user = userEvent.setup();
    renderWorkbench(demo('word'));
    await user.click(screen.getByRole('button', { name: '读取示例选区' }));
    await user.click(generate());
    const footer = await screen.findByRole('group', { name: '写入' });
    const followUp = screen.getByLabelText('继续调整');
    expect(
      followUp.compareDocumentPosition(footer) & Node.DOCUMENT_POSITION_FOLLOWING,
    ).toBeTruthy();
    expect(within(footer).getByRole('button', { name: '替换选区' })).toBeInTheDocument();
  });
});

describe('a disabled Generate button says what is missing', () => {
  it('asks for a source first', () => {
    renderWorkbench(demo('word'));
    expect(generate()).toBeDisabled();
    expect(generate()).toHaveAccessibleDescription('先读取选区，或在上方粘贴参考内容。');
  });

  it('treats a whitespace-only source as missing', async () => {
    renderWorkbench(demo('word'));
    await userEvent.type(screen.getByLabelText('参考内容'), '   ');
    expect(generate()).toBeDisabled();
    expect(generate()).toHaveAccessibleDescription('先读取选区，或在上方粘贴参考内容。');
  });

  it('asks for required instructions', async () => {
    renderWorkbench(demo('excel'));
    await userEvent.click(screen.getByRole('button', { name: '读取示例选区' }));
    expect(generate()).toBeDisabled();
    expect(generate()).toHaveAccessibleDescription('先填写具体要求。');
  });

  it('links to Model Settings when Office has no model', async () => {
    const { onSettings } = renderWorkbench({ ...demo('word'), mode: 'office' });
    expect(generate()).toHaveAccessibleDescription('还没有可用的模型。');
    await userEvent.click(screen.getByRole('button', { name: '添加模型' }));
    expect(onSettings).toHaveBeenCalledTimes(1);
  });

  it('drops the explanation once Generate is enabled', async () => {
    renderWorkbench(demo('word'));
    await userEvent.click(screen.getByRole('button', { name: '读取示例选区' }));
    expect(generate()).toBeEnabled();
    expect(generate()).not.toHaveAttribute('aria-describedby');
  });

  it('asks for a deck brief first', () => {
    const runtime: PresentationRuntime = {
      context: { materials: [], includeImages: false },
      access: createDemoPresentation(vi.fn()),
      busy: false,
      demo: false,
      modelStamp: 'model',
      request: vi.fn(),
      notify: vi.fn(),
      run: async (_label, work) => work(new AbortController().signal),
    };
    render(<DeckGenerator {...runtime} />);
    const button = screen.getByRole('button', { name: '生成整套 PPT' });
    expect(button).toBeDisabled();
    expect(button).toHaveAccessibleDescription('先填写演示要求。');
  });
});
