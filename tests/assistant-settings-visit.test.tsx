import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import App from '../src/App';
import { complete } from '../src/core/model-client';
import { emptyProfile, saveProfiles } from '../src/core/profile-store';
import type { HostBridge, SelectionSnapshot } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';
import { openPage } from './helpers/shell';

vi.mock('../src/core/model-client', async (original) => ({
  ...(await original<typeof import('../src/core/model-client')>()),
  complete: vi.fn(),
}));
const reply = vi.mocked(complete);

beforeEach(() => {
  act(() => setUiLanguage('zh-CN'));
  reply.mockReset();
});

function modelState() {
  const profile = {
    ...emptyProfile(),
    name: 'Editing test model',
    model: 'test-model',
    baseUrl: 'https://example.test/v1',
  };
  return { profiles: [profile], activeId: profile.id };
}

function officeWord(): HostBridge {
  const snapshot: SelectionSnapshot = {
    text: '原文：项目已完成第一阶段，下一步进行用户测试。',
    label: '测试选区',
    replace: vi.fn(),
    dispose: vi.fn().mockResolvedValue(undefined),
  };
  return {
    host: 'word',
    mode: 'office',
    capabilities: { read: true, replace: true, insert: true, formula: false, slides: false },
    readSelection: vi.fn().mockResolvedValue(snapshot),
    prepareWrite: vi.fn(),
  };
}

describe('the box across a visit to Settings', () => {
  it('keeps the thread, the live answer and the typed follow-up across a visit to Settings', async () => {
    saveProfiles(modelState());
    const bridge = officeWord();
    reply
      .mockResolvedValueOnce('重点是第一阶段已完成。')
      .mockResolvedValueOnce('下一步是用户测试。');
    render(<App officeBridge={bridge} />);
    const box = () => screen.getByRole('textbox', { name: '输入要求' });
    const answer = () => screen.getByRole('region', { name: '回答' });
    fireEvent.change(box(), { target: { value: '这段的重点是什么？' } });
    fireEvent.keyDown(box(), { key: 'Enter' });
    expect(await screen.findByRole('region', { name: '回答' })).toHaveTextContent(
      '重点是第一阶段已完成。',
    );
    fireEvent.change(box(), { target: { value: '下一步是什么？' } });
    await openPage(userEvent, '模型设置');
    expect(screen.getByRole('heading', { level: 1, name: '模型设置' })).toBeInTheDocument();
    await userEvent.click(screen.getByRole('button', { name: '返回工作台' }));
    expect(box()).toHaveValue('下一步是什么？');
    expect(answer()).toHaveTextContent('重点是第一阶段已完成。');
    expect(screen.getByRole('log', { name: '对话记录' })).toHaveTextContent('这段的重点是什么？');
    expect(bridge.readSelection).toHaveBeenCalledTimes(1);
    // The kept words ask a follow-up of the live answer.
    expect(screen.getByRole('button', { name: '操作：追问' })).toBeInTheDocument();
    fireEvent.keyDown(box(), { key: 'Enter' });
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(2));
    const request = reply.mock.calls[1][1];
    expect(request[1]).toEqual({ role: 'user', content: '这段的重点是什么？' });
    expect(request[2]).toEqual({ role: 'assistant', content: '重点是第一阶段已完成。' });
    await waitFor(() => expect(answer()).toHaveTextContent('下一步是用户测试。'));
    expect(
      within(screen.getByRole('log', { name: '对话记录' })).getByRole('group', { name: '回答' }),
    ).toHaveTextContent('重点是第一阶段已完成。');
  });
});
