import { act, fireEvent, render, screen, waitFor } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import App from '../src/App';
import { complete } from '../src/core/model-client';
import { emptyProfile, saveProfiles } from '../src/core/profile-store';
import type { ChatMessage, HostBridge, SelectionSnapshot } from '../src/core/types';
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

function officeFixture() {
  const snapshot: SelectionSnapshot = {
    text: '原文：项目已完成第一阶段，下一步进行用户测试。',
    label: '测试选区',
    replace: vi.fn(),
    dispose: vi.fn().mockResolvedValue(undefined),
  };
  const bridge: HostBridge = {
    host: 'word',
    mode: 'office',
    capabilities: { read: true, replace: true, insert: true, formula: false, slides: false },
    readSelection: vi.fn().mockResolvedValue(snapshot),
    prepareWrite: vi.fn(),
  };
  return { bridge };
}

const text = (messages: ChatMessage[]) => JSON.stringify(messages);

describe('the box across a visit to Chat', () => {
  it('keeps the thread, the live result and the typed refinement across a visit to Chat', async () => {
    saveProfiles(modelState());
    const fixture = officeFixture();
    reply
      .mockResolvedValueOnce('文档模式初稿。')
      .mockResolvedValueOnce('这是对话模式的回答。')
      .mockResolvedValueOnce('文档模式第二稿。');
    render(<App officeBridge={fixture.bridge} />);
    const box = () => screen.getByRole('textbox', { name: '输入要求' });
    fireEvent.change(box(), { target: { value: '改成正式的项目进度说明。' } });
    fireEvent.keyDown(box(), { key: 'Enter' });
    expect(await screen.findByRole('region', { name: '草稿' })).toHaveTextContent('文档模式初稿。');
    fireEvent.change(box(), { target: { value: '保留在文档模式的修改要求。' } });
    await openPage(userEvent, '对话模式');
    fireEvent.change(screen.getByLabelText('你的问题'), {
      target: { value: '插件支持哪些模型？' },
    });
    await userEvent.click(screen.getByRole('button', { name: '发送' }));
    await screen.findByText('这是对话模式的回答。');
    await userEvent.click(screen.getByRole('button', { name: '返回工作台' }));
    expect(box()).toHaveValue('保留在文档模式的修改要求。');
    expect(screen.getByRole('region', { name: '草稿' })).toHaveTextContent('文档模式初稿。');
    expect(screen.getByRole('log', { name: '对话记录' })).toHaveTextContent(
      '改成正式的项目进度说明。',
    );
    expect(fixture.bridge.readSelection).toHaveBeenCalledTimes(1);
    // The kept words refine the live draft; the Chat page's conversation stays out of it.
    expect(screen.getByRole('button', { name: '操作：修改结果' })).toBeInTheDocument();
    fireEvent.keyDown(box(), { key: 'Enter' });
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(3));
    const request = text(reply.mock.calls[2][1]);
    expect(request).toContain('文档模式初稿。');
    expect(request).toContain('保留在文档模式的修改要求。');
    expect(request).not.toContain('插件支持哪些模型');
    expect(request).not.toContain('这是对话模式的回答');
    expect(fixture.bridge.readSelection).toHaveBeenCalledTimes(1);
    await openPage(userEvent, '对话模式');
    expect(screen.getByRole('log', { name: '对话记录' })).toHaveTextContent('这是对话模式的回答。');
  });
});
