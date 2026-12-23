import { afterEach, describe, expect, it, vi } from 'vitest';
import { render, screen, waitFor } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import App from '../src/App';
import { ModelSettings } from '../src/components/ModelSettings';
import { setUiLanguage } from '../src/i18n';
import { MODEL_PRESETS } from '../src/core/model-presets';
import { emptyProfile, PROFILE_KEY } from '../src/core/profile-store';
import { chooseService, openAdvanced, openPage } from './helpers/shell';

const OPENAI = MODEL_PRESETS.find(({ id }) => id === 'openai')!;

afterEach(() => vi.unstubAllGlobals());

describe('quick model setup', () => {
  it('switches validation, service presets and key controls without clearing the current draft', async () => {
    const props = { state: { profiles: [], activeId: '' }, onSave: vi.fn() };
    const user = userEvent.setup();
    const view = render(<ModelSettings {...props} />);
    try {
      await chooseService(user, 'DeepSeek');
      await user.click(screen.getByRole('button', { name: '连接并开始' }));
      expect(screen.getByRole('alert')).toHaveTextContent('请填写所选服务的 API Key。');
      setUiLanguage('en');
      view.rerender(<ModelSettings {...props} />);
      expect(screen.getByRole('alert')).toHaveTextContent('Enter the API key for this service.');
      expect(screen.getByRole('radio', { name: 'DeepSeek' })).toBeChecked();
      expect(screen.getByRole('radio', { name: 'Qwen (Beijing)' })).toBeInTheDocument();
      await user.type(screen.getByLabelText('API Key'), 'fixture-key');
      await user.click(screen.getByRole('button', { name: 'Show API key' }));
      expect(screen.getByRole('button', { name: 'Hide API key' })).toHaveAttribute(
        'aria-pressed',
        'true',
      );
      setUiLanguage('zh-CN');
      view.rerender(<ModelSettings {...props} />);
      expect(screen.getByRole('button', { name: '隐藏密钥' })).toHaveAttribute(
        'aria-pressed',
        'true',
      );
      expect(screen.getByLabelText('API Key')).toHaveValue('fixture-key');
      expect(props.onSave).not.toHaveBeenCalled();
    } finally {
      setUiLanguage('zh-CN');
    }
  });

  it('reveals the key only on explicit keyboard action without submitting or persisting it', async () => {
    const fetcher = vi.fn();
    vi.stubGlobal('fetch', fetcher);
    const save = vi.fn();
    const user = userEvent.setup();
    render(<ModelSettings state={{ profiles: [], activeId: '' }} onSave={save} />);
    await chooseService(user, 'DeepSeek');
    const key = screen.getByLabelText('API Key');
    await user.type(key, 'synthetic-visibility-key');
    expect(key).toHaveAttribute('type', 'password');
    await user.tab();
    expect(screen.getByRole('button', { name: '显示密钥' })).toHaveFocus();
    await user.keyboard('{Enter}');
    expect(key).toHaveAttribute('type', 'text');
    expect(key).toHaveValue('synthetic-visibility-key');
    expect(screen.getByRole('button', { name: '隐藏密钥' })).toHaveAttribute(
      'aria-pressed',
      'true',
    );
    expect(screen.queryByRole('status')).not.toBeInTheDocument();
    await user.keyboard(' ');
    expect(key).toHaveAttribute('type', 'password');
    expect(screen.getByRole('button', { name: '显示密钥' })).toHaveAttribute(
      'aria-pressed',
      'false',
    );
    expect(fetcher).not.toHaveBeenCalled();
    expect(save).not.toHaveBeenCalled();
    expect(localStorage.getItem(PROFILE_KEY) ?? '').not.toContain('synthetic-visibility-key');
  });

  it('hides the key again when changing profiles, providers or reopening settings', async () => {
    const profiles = ['first', 'second'].map((id) => ({
      ...emptyProfile(),
      id,
      name: id,
      model: 'custom-model',
      apiKey: `${id}-synthetic-key`,
    }));
    const props = { state: { profiles, activeId: 'first' }, onSave: vi.fn() };
    const user = userEvent.setup();
    const view = render(<ModelSettings {...props} />);
    await user.click(screen.getByRole('button', { name: '显示密钥' }));
    await user.selectOptions(screen.getByLabelText('已保存的模型'), 'second');
    expect(screen.getByLabelText('API Key')).toHaveAttribute('type', 'password');
    expect(screen.getByLabelText('API Key')).toHaveValue('second-synthetic-key');
    await user.click(screen.getByRole('button', { name: '显示密钥' }));
    await user.click(screen.getByRole('button', { name: '换一家' }));
    await chooseService(user, 'DeepSeek');
    expect(screen.getByLabelText('API Key')).toHaveAttribute('type', 'password');
    expect(screen.getByLabelText('API Key')).toHaveValue('');
    await user.click(screen.getByRole('button', { name: '显示密钥' }));
    view.unmount();
    render(<ModelSettings {...props} />);
    expect(screen.getByLabelText('API Key')).toHaveAttribute('type', 'password');
  });

  it('connects and saves with only a provider and key, without persisting the key by default', async () => {
    const fetcher = vi
      .fn()
      .mockResolvedValue(
        new Response(JSON.stringify({ choices: [{ message: { content: 'OK' } }] })),
      );
    vi.stubGlobal('fetch', fetcher);
    const user = userEvent.setup();
    render(<App />);
    await openPage(user, '模型设置');
    expect(screen.queryByLabelText('API Base URL')).not.toBeInTheDocument();
    expect(screen.queryByLabelText('已保存的模型')).not.toBeInTheDocument();
    await chooseService(user, 'OpenAI');
    await user.type(screen.getByLabelText('API Key'), ' test-private-key ');
    expect(fetcher).not.toHaveBeenCalled();
    await user.click(screen.getByRole('button', { name: '连接并开始' }));
    // Connected and saved: the workspace is back.
    expect(await screen.findByRole('textbox', { name: '输入要求' })).toBeVisible();
    expect(fetcher).toHaveBeenCalledOnce();
    const [url, options] = fetcher.mock.calls[0];
    expect(url).toBe('https://api.openai.com/v1/chat/completions');
    expect(JSON.parse(options.body)).toMatchObject({
      model: OPENAI.model,
      messages: [{ role: 'user', content: 'Reply with OK.' }],
    });
    const saved = localStorage.getItem(PROFILE_KEY)!;
    expect(JSON.parse(saved).profiles).toHaveLength(1);
    expect(saved).not.toContain('test-private-key');
    await user.click(screen.getByRole('button', { name: /^当前模型：/ }));
    expect(
      screen.getByRole('menuitemradio', { name: `OpenAI · ${OPENAI.model}` }),
    ).toBeInTheDocument();
  });

  it('keeps a failed connection unsaved and clears credentials when changing destinations', async () => {
    const fetcher = vi.fn().mockResolvedValue(new Response('{}', { status: 401 }));
    vi.stubGlobal('fetch', fetcher);
    const save = vi.fn();
    const user = userEvent.setup();
    render(<ModelSettings state={{ profiles: [], activeId: '' }} onSave={save} />);
    await chooseService(user, 'DeepSeek');
    await user.click(screen.getByRole('button', { name: '连接并开始' }));
    expect(fetcher).not.toHaveBeenCalled();
    await user.type(screen.getByLabelText('API Key'), 'first-service-key');
    await user.click(screen.getByRole('button', { name: '连接并开始' }));
    expect(await screen.findByRole('alert')).toHaveTextContent('API Key 无效');
    expect(save).not.toHaveBeenCalled();
    await user.click(screen.getByLabelText('在本机记住 API Key'));
    await chooseService(user, '其他兼容服务');
    expect(screen.getByLabelText('API Key')).toHaveValue('');
    expect(screen.getByLabelText('在本机记住 API Key')).not.toBeChecked();
    await user.type(screen.getByLabelText('API Base URL'), 'https://example.test/v1');
    await user.type(screen.getByLabelText('API Key'), 'second-service-key');
    await user.click(screen.getByLabelText('在本机记住 API Key'));
    // Another address, or the same one in another format, is another service.
    await user.type(screen.getByLabelText('API Base URL'), '/other');
    expect(screen.getByLabelText('API Key')).toHaveValue('');
    expect(screen.getByLabelText('在本机记住 API Key')).not.toBeChecked();
    await user.type(screen.getByLabelText('API Key'), 'third-service-key');
    await openAdvanced(user);
    await user.selectOptions(screen.getByLabelText('接口格式'), 'anthropic');
    expect(screen.getByLabelText('API Key')).toHaveValue('');
  });

  it('saves a connected local model when its probe hits the server output limit and explains the limit', async () => {
    vi.stubGlobal(
      'fetch',
      vi
        .fn()
        .mockResolvedValue(
          Response.json({ choices: [{ finish_reason: 'length', message: { content: null } }] }),
        ),
    );
    const save = vi.fn();
    const user = userEvent.setup();
    render(<ModelSettings state={{ profiles: [], activeId: '' }} onSave={save} />);
    await chooseService(user, '本机模型');
    await user.clear(screen.getByLabelText('API Base URL'));
    await user.type(screen.getByLabelText('API Base URL'), 'http://127.0.0.1:8001/v1');
    await user.type(screen.getByLabelText('模型 ID'), 'local-reasoner');
    await user.click(screen.getByRole('button', { name: '连接并开始' }));
    expect(await screen.findByRole('status')).toHaveTextContent('连接成功，配置已保存');
    expect(screen.getByRole('status')).toHaveTextContent('服务端输出长度上限');
    expect(save).toHaveBeenCalledWith(
      expect.objectContaining({
        profiles: [
          expect.objectContaining({
            name: '本机模型',
            baseUrl: 'http://127.0.0.1:8001/v1',
            model: 'local-reasoner',
          }),
        ],
      }),
    );
    expect(screen.queryByRole('alert')).not.toBeInTheDocument();
  });

  it('cancels connection without saving and allows retry', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn(
        (_url, options) =>
          new Promise((_resolve, reject) => {
            options.signal.addEventListener('abort', () =>
              reject(new DOMException('Aborted', 'AbortError')),
            );
          }),
      ),
    );
    const save = vi.fn();
    const user = userEvent.setup();
    render(<ModelSettings state={{ profiles: [], activeId: '' }} onSave={save} />);
    await chooseService(user, 'OpenAI');
    await user.type(screen.getByLabelText('API Key'), 'test-key');
    await user.click(screen.getByRole('button', { name: '连接并开始' }));
    for (const field of [...screen.getAllByRole('radio'), screen.getByLabelText('API Key')])
      expect(field).toBeDisabled();
    await user.click(screen.getByRole('button', { name: '取消测试' }));
    await waitFor(() => expect(screen.getByRole('button', { name: '连接并开始' })).toBeEnabled());
    expect(screen.getByLabelText('API Key')).toHaveValue('test-key');
    expect(save).not.toHaveBeenCalled();
  });
});
