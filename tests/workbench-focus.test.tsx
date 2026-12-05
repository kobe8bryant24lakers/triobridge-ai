import { describe, expect, it, vi } from 'vitest';
import { render, screen, waitFor } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { Workbench } from '../src/components/Workbench';
import { complete } from '../src/core/model-client';
import { emptyProfile } from '../src/core/profile-store';
import type { HostBridge } from '../src/core/types';

vi.mock('../src/core/model-client', async (original) => ({
  ...(await original<typeof import('../src/core/model-client')>()),
  complete: vi.fn(),
}));
const reply = vi.mocked(complete);

function renderWorkbench() {
  const profile = {
    ...emptyProfile(),
    name: 'Focus test model',
    model: 'test-model',
    baseUrl: 'https://example.test/v1',
  };
  const bridge: HostBridge = {
    host: 'word',
    mode: 'office',
    capabilities: { read: true, replace: true, insert: true, formula: false, slides: false },
    readSelection: vi.fn().mockResolvedValue({
      text: '原文：项目已完成第一阶段。',
      label: '测试选区',
      replace: vi.fn(),
      dispose: vi.fn().mockResolvedValue(undefined),
    }),
    prepareWrite: vi.fn(),
  };
  render(
    <Workbench
      bridge={bridge}
      profiles={{ profiles: [profile], activeId: profile.id }}
      onChooseModel={vi.fn()}
      onSettings={vi.fn()}
      onBusyChange={vi.fn()}
    />,
  );
}

// A model request that only settles when the user presses Stop.
const untilAborted: typeof complete = (_model, _messages, signal) =>
  new Promise((_, reject) =>
    signal?.addEventListener('abort', () => reject(new DOMException('Aborted', 'AbortError'))),
  );

describe('keyboard focus while generating', () => {
  it('moves focus to Stop while generating and to the result after', async () => {
    let finish!: (text: string) => void;
    reply.mockImplementationOnce(() => new Promise((resolve) => (finish = resolve)));
    renderWorkbench();
    await userEvent.click(screen.getByRole('button', { name: '读取选区' }));
    await userEvent.click(screen.getByRole('button', { name: '生成预览' }));
    await waitFor(() => expect(screen.getByRole('button', { name: '停止' })).toHaveFocus());
    finish('新结果');
    await waitFor(() => expect(screen.getByRole('region', { name: '结果预览' })).toHaveFocus());
  });

  it('returns focus to Generate again after Stop and keeps the previous result', async () => {
    reply.mockResolvedValueOnce('旧结果').mockImplementationOnce(untilAborted);
    renderWorkbench();
    await userEvent.click(screen.getByRole('button', { name: '读取选区' }));
    await userEvent.click(screen.getByRole('button', { name: '生成预览' }));
    const result = await screen.findByRole('region', { name: '结果内容' });
    expect(result).toHaveTextContent('旧结果');
    await userEvent.click(screen.getByRole('button', { name: '重新生成' }));
    await userEvent.click(await screen.findByRole('button', { name: '停止' }));
    await waitFor(() => expect(screen.getByRole('button', { name: '重新生成' })).toHaveFocus());
    expect(screen.getByRole('region', { name: '结果内容' })).toHaveTextContent('旧结果');
  });
});
