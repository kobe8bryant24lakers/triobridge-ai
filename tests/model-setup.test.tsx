import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { afterEach, describe, expect, it, vi } from 'vitest';
import App from '../src/App';
import { ModelSettings } from '../src/components/ModelSettings';
import { MODEL_PRESETS } from '../src/core/model-presets';
import { emptyProfile, PROFILE_KEY } from '../src/core/profile-store';
import type {
  LocalProfileState,
  SharedModelActions,
  SharedProfileState,
} from '../src/core/profile-store';
import type { HostBridge, ModelProfile, SharedModelProfile } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';
import { chooseService, openPage } from './helpers/shell';

const [DEEPSEEK] = MODEL_PRESETS;
const SERVICES: [string, string][] = [
  ['DeepSeek', 'api.deepseek.com'],
  ['通义千问（北京）', 'dashscope.aliyuncs.com'],
  ['OpenAI', 'api.openai.com'],
  ['Claude', 'api.anthropic.com'],
  ['OpenRouter', 'openrouter.ai'],
  ['本机模型', 'Ollama、LM Studio 等'],
  ['其他兼容服务', '填写地址和模型 ID'],
];

afterEach(() => {
  act(() => setUiLanguage('zh-CN'));
  vi.unstubAllGlobals();
});

const reply = (content = 'OK', extra = {}) =>
  Response.json({ choices: [{ message: { content }, ...extra }] });
function answerWith(...responses: Response[]) {
  const fetcher = vi.fn();
  for (const response of responses) fetcher.mockResolvedValueOnce(response);
  vi.stubGlobal('fetch', fetcher);
  return fetcher;
}

/** The settings page over a list of its own, as the browser keeps it. */
function renderLocal(
  profiles: ModelProfile[] = [],
  props: Partial<Parameters<typeof ModelSettings>[0]> = {},
) {
  const user = userEvent.setup();
  const onSave = vi.fn();
  const onConnected = vi.fn();
  const state: LocalProfileState = { profiles, activeId: profiles[0]?.id ?? '' };
  const view = render(
    <ModelSettings state={state} onSave={onSave} onConnected={onConnected} {...props} />,
  );
  return { user, onSave, onConnected, ...view };
}
const saved = (profile: Partial<ModelProfile> = {}): ModelProfile => ({
  ...emptyProfile(),
  id: 'saved',
  name: 'Saved',
  baseUrl: DEEPSEEK.baseUrl,
  model: DEEPSEEK.model,
  apiKey: 'saved-synthetic-key',
  timeoutSeconds: 60,
  ...profile,
});
const officeWord: HostBridge = {
  host: 'word',
  mode: 'office',
  capabilities: { read: true, replace: true, insert: true, formula: false, slides: false },
  readSelection: vi.fn(),
  prepareWrite: vi.fn(),
};
const services = () => screen.getByRole('radiogroup', { name: '模型服务' });
const key = () => screen.getByLabelText('API Key');
const advanced = () => screen.getByRole('button', { name: '高级设置' });

describe('setting up the first model', () => {
  it('asks which service before anything else', () => {
    renderLocal();
    expect(screen.getByRole('heading', { name: '你用哪家的模型？' })).toBeInTheDocument();
    const rows = within(services()).getAllByRole('radio');
    expect(rows).toHaveLength(SERVICES.length);
    rows.forEach((row, i) => {
      const [name, address] = SERVICES[i];
      expect(row).toHaveAccessibleName(name);
      expect(row).toHaveAccessibleDescription(address);
      expect(row).not.toBeChecked();
    });
    expect(screen.queryByLabelText('API Key')).not.toBeInTheDocument();
    expect(screen.queryByRole('button', { name: /^连接并/ })).not.toBeInTheDocument();
    // There is nothing saved to choose from yet.
    expect(screen.queryByRole('region', { name: '模型' })).not.toBeInTheDocument();
  });

  it('opens the chosen service under its row, with where to get a key and what is sent', async () => {
    const { user } = renderLocal();
    await chooseService(user, 'DeepSeek');
    expect(screen.getByRole('radio', { name: 'DeepSeek' })).toBeChecked();
    await waitFor(() => expect(key()).toHaveFocus());
    expect(key()).toHaveAttribute('placeholder', '粘贴 DeepSeek 的 API Key');
    expect(screen.getByRole('link', { name: 'platform.deepseek.com' })).toHaveAttribute(
      'href',
      DEEPSEEK.keyUrl,
    );
    expect(screen.getByText(new RegExp(`${DEEPSEEK.model} 发一句测试文字`))).toBeInTheDocument();
    expect(screen.getByRole('button', { name: '连接并开始' })).toBeEnabled();
    expect(advanced()).toHaveAttribute('aria-expanded', 'false');
    expect(screen.queryByLabelText('模型 ID')).not.toBeInTheDocument();
    // Another service opens under its own row, and nothing is left of the first.
    await chooseService(user, 'Claude');
    expect(key()).toHaveAttribute('placeholder', '粘贴 Claude 的 API Key');
    expect(screen.queryByRole('link', { name: 'platform.deepseek.com' })).not.toBeInTheDocument();
  });

  it('goes on to the key even where the browser focuses the radio button last', async () => {
    renderLocal();
    const radio = screen.getByRole('radio', { name: 'DeepSeek' });
    fireEvent.mouseDown(radio);
    fireEvent.click(radio);
    // At once, so that nothing typed right after the click is lost.
    expect(key()).toHaveFocus();
    // WebKit on Linux does this for a click on the row's words, once the click is handled.
    act(() => radio.focus());
    await waitFor(() => expect(key()).toHaveFocus());
  });

  it('moves between services with the arrow keys, keeping the focus on them', async () => {
    const { user } = renderLocal();
    screen.getByRole('radio', { name: 'DeepSeek' }).focus();
    await user.keyboard(' ');
    await user.keyboard('{ArrowDown}');
    expect(screen.getByRole('radio', { name: '通义千问（北京）' })).toBeChecked();
    // Give a wrong focus move its frame.
    await act(() => new Promise((done) => requestAnimationFrame(() => done(undefined))));
    expect(screen.getByRole('radio', { name: '通义千问（北京）' })).toHaveFocus();
    expect(key()).toHaveAttribute('placeholder', '粘贴通义千问（北京）的 API Key');
  });

  it.each([
    ['the browser demo', undefined],
    ['Office, whose box waits for a model', officeWord],
  ])('goes straight to the workspace, ready to type, from %s', async (_, officeBridge) => {
    const fetcher = answerWith(reply());
    const user = userEvent.setup();
    render(<App officeBridge={officeBridge} />);
    if (officeBridge) await user.click(screen.getByRole('button', { name: '添加模型' }));
    else await openPage(user, '模型设置');
    await chooseService(user, 'DeepSeek');
    await user.type(key(), ' first-synthetic-key ');
    await user.click(screen.getByRole('button', { name: '连接并开始' }));
    const box = screen.getByRole('textbox', { name: '输入要求' });
    await waitFor(() => expect(box).toHaveFocus());
    expect(screen.queryByRole('heading', { name: '模型设置' })).not.toBeInTheDocument();
    expect(
      screen.getByRole('button', { name: `当前模型：DeepSeek · ${DEEPSEEK.model}` }),
    ).toBeInTheDocument();
    const [url, request] = fetcher.mock.calls[0];
    expect(url).toBe('https://api.deepseek.com/chat/completions');
    expect(request.headers.Authorization).toBe('Bearer first-synthetic-key');
    expect(JSON.parse(request.body)).toEqual({
      model: DEEPSEEK.model,
      messages: [{ role: 'user', content: 'Reply with OK.' }],
      stream: false,
    });
    expect(localStorage.getItem(PROFILE_KEY)).not.toContain('first-synthetic-key');
  });

  it.each(MODEL_PRESETS.map((preset) => [preset.name, preset] as const))(
    'asks %s where, how and for which model its row says',
    async (name, preset) => {
      const claude = preset.apiFormat === 'anthropic';
      const fetcher = claude
        ? answerWith(
            Response.json({ max_tokens: 1000 }),
            Response.json({ stop_reason: 'end_turn', content: [{ type: 'text', text: 'OK' }] }),
          )
        : answerWith(reply());
      const { user, onSave, onConnected } = renderLocal();
      await chooseService(user, name);
      await user.type(key(), 'synthetic-key');
      await user.click(screen.getByRole('button', { name: '连接并开始' }));
      await waitFor(() => expect(onConnected).toHaveBeenCalledOnce());
      const [url, request] = fetcher.mock.calls[fetcher.mock.calls.length - 1];
      expect(new URL(url).hostname).toBe(preset.host);
      expect(url.endsWith(claude ? '/v1/messages' : '/chat/completions')).toBe(true);
      expect(JSON.parse(request.body).model).toBe(preset.model);
      expect(request.headers[claude ? 'x-api-key' : 'Authorization']).toContain('synthetic-key');
      expect(onSave.mock.calls[0][0].profiles).toEqual([
        expect.objectContaining({
          name,
          baseUrl: preset.baseUrl,
          apiFormat: preset.apiFormat,
          model: preset.model,
          timeoutSeconds: 180,
        }),
      ]);
    },
  );

  it('stays on the page to show what the test warned about', async () => {
    answerWith(
      Response.json({ choices: [{ finish_reason: 'length', message: { content: null } }] }),
    );
    const { user, onSave, onConnected } = renderLocal();
    await chooseService(user, 'DeepSeek');
    await user.type(key(), 'synthetic-key');
    await user.click(screen.getByRole('button', { name: '连接并开始' }));
    expect(await screen.findByRole('status')).toHaveTextContent('服务端输出长度上限');
    expect(onSave).toHaveBeenCalledOnce();
    expect(onConnected).not.toHaveBeenCalled();
  });

  it('puts the caret where something is missing', async () => {
    const fetcher = answerWith();
    const { user } = renderLocal();
    await chooseService(user, 'DeepSeek');
    await user.click(screen.getByRole('button', { name: '连接并开始' }));
    expect(screen.getByRole('alert')).toHaveTextContent('请填写所选服务的 API Key。');
    expect(key()).toHaveFocus();
    await chooseService(user, '本机模型');
    await user.click(screen.getByRole('button', { name: '连接并开始' }));
    expect(screen.getByRole('alert')).toHaveTextContent('请填写模型 ID。');
    expect(screen.getByLabelText('模型 ID')).toHaveFocus();
    await chooseService(user, '其他兼容服务');
    await user.click(screen.getByRole('button', { name: '连接并开始' }));
    expect(screen.getByRole('alert')).toHaveTextContent('API Base URL');
    expect(screen.getByLabelText('API Base URL')).toHaveFocus();
    expect(fetcher).not.toHaveBeenCalled();
  });

  it('puts the caret back in a key the service refused', async () => {
    answerWith(new Response('{}', { status: 401 }));
    const { user, onSave } = renderLocal();
    await chooseService(user, 'DeepSeek');
    await user.type(key(), 'wrong-synthetic-key');
    await user.click(screen.getByRole('button', { name: '连接并开始' }));
    expect(await screen.findByRole('alert')).toHaveTextContent(
      'API Key 无效或已过期，请核对后重新粘贴。',
    );
    await waitFor(() => expect(key()).toHaveFocus());
    const field = key() as HTMLInputElement;
    expect([field.selectionStart, field.selectionEnd]).toEqual([0, 'wrong-synthetic-key'.length]);
    expect(onSave).not.toHaveBeenCalled();
  });

  it('has no links where a window cannot open them', async () => {
    window.trioWorkbench = { host: 'word' } as typeof window.trioWorkbench;
    vi.stubGlobal('location', {
      ...window.location,
      protocol: 'file:',
      href: 'file:///offline.html',
    });
    try {
      const { user } = renderLocal();
      await chooseService(user, 'DeepSeek');
      expect(screen.getByText(/在 platform\.deepseek\.com 创建/)).toBeInTheDocument();
      await user.click(advanced());
      expect(screen.queryByRole('link')).not.toBeInTheDocument();
    } finally {
      delete window.trioWorkbench;
    }
  });
});

describe('a local model', () => {
  it('needs an address and a model ID only', async () => {
    const fetcher = answerWith(reply());
    const { user, onSave, onConnected } = renderLocal();
    await chooseService(user, '本机模型');
    const address = screen.getByLabelText('API Base URL');
    expect(address).toHaveValue('http://127.0.0.1:11434/v1');
    expect(screen.getByRole('button', { name: 'Ollama' })).toHaveAttribute('aria-pressed', 'true');
    // The address is filled in, so typing starts at the model.
    await waitFor(() => expect(screen.getByLabelText('模型 ID')).toHaveFocus());
    await user.click(screen.getByRole('button', { name: 'LM Studio' }));
    expect(address).toHaveValue('http://127.0.0.1:1234/v1');
    expect(screen.getByRole('button', { name: 'LM Studio' })).toHaveAttribute(
      'aria-pressed',
      'true',
    );
    expect(address).toHaveAccessibleDescription(
      /http:\/\/127\.0\.0\.1:1234\/v1\/chat\/completions/,
    );
    await user.type(screen.getByLabelText('模型 ID'), 'qwen/qwen3-8b');
    await user.click(screen.getByRole('button', { name: '连接并开始' }));
    await waitFor(() => expect(onConnected).toHaveBeenCalledOnce());
    expect(fetcher.mock.calls[0][0]).toBe('http://127.0.0.1:1234/v1/chat/completions');
    expect(fetcher.mock.calls[0][1].headers).not.toHaveProperty('Authorization');
    expect(onSave.mock.calls[0][0].profiles[0]).toMatchObject({
      name: 'LM Studio',
      baseUrl: 'http://127.0.0.1:1234/v1',
      model: 'qwen/qwen3-8b',
      apiKey: '',
    });
  });

  it('keeps a name typed for it, and says which name it gets otherwise', async () => {
    answerWith(reply());
    const { user, onSave } = renderLocal();
    await chooseService(user, '其他兼容服务');
    await user.type(screen.getByLabelText('API Base URL'), 'https://models.example.test/v1');
    await user.type(screen.getByLabelText('模型 ID'), 'team-model');
    await user.click(advanced());
    expect(screen.getByLabelText('服务名称')).toHaveAttribute('placeholder', 'models.example.test');
    await user.type(screen.getByLabelText('服务名称'), '团队模型');
    await user.click(screen.getByRole('button', { name: '仅保存配置' }));
    expect(onSave.mock.calls[0][0].profiles[0]).toMatchObject({ name: '团队模型' });
  });
});

describe('a saved model', () => {
  const v0174: [string, Partial<ModelProfile>, string][] = [
    ['another model on a known service', { model: 'configured-model' }, 'DeepSeek'],
    ['an address with a slash after it', { baseUrl: 'https://api.deepseek.com/' }, 'DeepSeek'],
    [
      'a full endpoint as its address',
      { baseUrl: 'https://api.openai.com/v1/chat/completions' },
      'OpenAI',
    ],
    [
      'Claude at /v1',
      { baseUrl: 'https://api.anthropic.com/v1', apiFormat: 'anthropic' },
      'Claude',
    ],
    ['a local model with a key', { baseUrl: 'http://127.0.0.1:8001/v1' }, '本机模型'],
    [
      'a local model in the Claude format',
      { baseUrl: 'http://localhost:8001', apiFormat: 'anthropic', apiKey: '' },
      '本机模型',
    ],
    [
      'the development proxy, with no key',
      { baseUrl: '/model-proxy/v1', apiKey: '' },
      '其他兼容服务',
    ],
    ['another service', { baseUrl: 'https://models.example.test/v1' }, '其他兼容服务'],
  ];

  it.each(v0174)('%s opens on its service and saves back unchanged', async (_, shape, service) => {
    const profile = saved({ rememberKey: true, ...shape });
    const { user, onSave } = renderLocal([profile]);
    const connection = screen.getByRole('region', { name: '连接' });
    expect(within(connection).getByText(service)).toBeInTheDocument();
    expect(within(connection).queryByRole('radio')).not.toBeInTheDocument();
    await user.click(advanced());
    await user.click(screen.getByRole('button', { name: '仅保存配置' }));
    expect(onSave).toHaveBeenCalledWith({ profiles: [profile], activeId: profile.id });
  });

  it.each(v0174)('%s does so in the shared edition too', async (_, shape, service) => {
    const { apiKey, rememberKey: _remember, ...details } = saved(shape);
    const profile: SharedModelProfile = {
      ...details,
      kind: 'shared',
      hasKey: Boolean(apiKey),
      revision: 3,
    };
    const { user, actions } = renderShared([profile]);
    expect(
      within(screen.getByRole('region', { name: '连接' })).getByText(service),
    ).toBeInTheDocument();
    await user.click(advanced());
    await user.click(screen.getByRole('button', { name: '仅保存配置' }));
    await waitFor(() => expect(actions.upsert).toHaveBeenCalledOnce());
    expect(actions.upsert).toHaveBeenCalledWith(
      {
        expectedRevision: 3,
        profile: {
          id: profile.id,
          name: profile.name,
          baseUrl: profile.baseUrl,
          apiFormat: profile.apiFormat,
          model: profile.model,
          timeoutSeconds: 60,
        },
        credential: { action: apiKey ? 'keep' : 'remove' },
        activate: true,
        testConnection: false,
      },
      expect.any(AbortSignal),
    );
  });

  it('shows its own service, and the others when asked', async () => {
    const { user } = renderLocal([saved()]);
    const connection = screen.getByRole('region', { name: '连接' });
    expect(within(connection).getByText('api.deepseek.com')).toBeInTheDocument();
    expect(key()).toHaveValue('saved-synthetic-key');
    await user.click(screen.getByRole('button', { name: '换一家' }));
    expect(within(services()).getAllByRole('radio')).toHaveLength(SERVICES.length);
    expect(screen.getByRole('radio', { name: 'DeepSeek' })).toBeChecked();
    // The keyboard goes on from the service in use.
    expect(screen.getByRole('radio', { name: 'DeepSeek' })).toHaveFocus();
    expect(screen.queryByRole('button', { name: '换一家' })).not.toBeInTheDocument();
  });

  it('gets its settings back when its service is chosen again', async () => {
    const profile = saved({ name: '团队 DeepSeek', model: 'configured-model', timeoutSeconds: 90 });
    const { user, onSave } = renderLocal([profile]);
    await user.click(screen.getByRole('button', { name: '换一家' }));
    await chooseService(user, 'OpenAI');
    expect(key()).toHaveValue('');
    await chooseService(user, 'DeepSeek');
    expect(key()).toHaveValue('saved-synthetic-key');
    await user.click(advanced());
    await user.click(screen.getByRole('button', { name: '仅保存配置' }));
    expect(onSave).toHaveBeenCalledWith({ profiles: [profile], activeId: profile.id });
  });

  it('moves to another address from 其他兼容服务, which drops its key', async () => {
    const { user } = renderLocal([saved({ model: 'configured-model' })]);
    await user.click(screen.getByRole('button', { name: '换一家' }));
    await chooseService(user, '其他兼容服务');
    const address = screen.getByLabelText('API Base URL');
    expect(address).toHaveValue(DEEPSEEK.baseUrl);
    expect(screen.getByLabelText('模型 ID')).toHaveValue('configured-model');
    expect(key()).toHaveValue('saved-synthetic-key');
    await user.type(address, '/anthropic');
    expect(key()).toHaveValue('');
  });

  it('is one click from the recommended model', async () => {
    const { user } = renderLocal([saved({ model: 'retired-model' })]);
    await user.click(advanced());
    await user.click(screen.getByRole('button', { name: `改用推荐的 ${DEEPSEEK.model}` }));
    expect(screen.getByLabelText('模型 ID')).toHaveValue(DEEPSEEK.model);
    expect(screen.queryByRole('button', { name: /^改用推荐的/ })).not.toBeInTheDocument();
    // Another model on the same service keeps its key.
    expect(key()).toHaveValue('saved-synthetic-key');
  });

  it('stays on the page when a later one connects', async () => {
    answerWith(reply());
    const { user, onSave, onConnected } = renderLocal([saved()]);
    await user.click(screen.getByRole('button', { name: '新增' }));
    expect(screen.getByRole('heading', { name: '你用哪家的模型？' })).toBeInTheDocument();
    await chooseService(user, 'OpenAI');
    await user.type(key(), 'second-synthetic-key');
    await user.click(screen.getByRole('button', { name: '连接并保存' }));
    expect(await screen.findByRole('status')).toHaveTextContent('连接成功，配置已保存');
    expect(onSave.mock.calls[0][0].profiles).toHaveLength(2);
    expect(onConnected).not.toHaveBeenCalled();
  });
});

describe('settings opened to fix something', () => {
  it('starts at the key, and goes back once it works', async () => {
    answerWith(reply());
    const { user, onConnected } = renderLocal([saved({ apiKey: 'old-synthetic-key' })], {
      fix: 'key',
    });
    expect(key()).toHaveFocus();
    expect((key() as HTMLInputElement).selectionEnd).toBe('old-synthetic-key'.length);
    await user.keyboard('new-synthetic-key');
    expect(key()).toHaveValue('new-synthetic-key');
    await user.click(screen.getByRole('button', { name: '连接并返回' }));
    await waitFor(() => expect(onConnected).toHaveBeenCalledOnce());
  });

  it('opens the rest of the settings when the key is not the matter', () => {
    renderLocal([saved()], { fix: 'settings' });
    expect(advanced()).toHaveAttribute('aria-expanded', 'true');
    expect(screen.getByLabelText('模型 ID')).toHaveValue(DEEPSEEK.model);
    expect(screen.getByRole('button', { name: '连接并返回' })).toBeInTheDocument();
  });

  it('asks for a new key at once in the shared edition', async () => {
    const { user, actions, onConnected } = renderShared([sharedProfile()], { fix: 'key' });
    expect(screen.getByLabelText('密钥操作')).toHaveValue('replace');
    expect(screen.getByLabelText('新 API Key')).toHaveFocus();
    await user.keyboard('new-synthetic-key');
    await user.click(screen.getByRole('button', { name: '连接并返回' }));
    await waitFor(() => expect(onConnected).toHaveBeenCalledOnce());
    expect(actions.upsert).toHaveBeenCalledWith(
      expect.objectContaining({
        credential: { action: 'replace', value: 'new-synthetic-key' },
        testConnection: true,
      }),
      expect.any(AbortSignal),
    );
  });
});

const sharedProfile = (profile: Partial<SharedModelProfile> = {}): SharedModelProfile => ({
  kind: 'shared',
  id: 'shared',
  name: 'DeepSeek',
  baseUrl: DEEPSEEK.baseUrl,
  apiFormat: 'openai',
  model: DEEPSEEK.model,
  timeoutSeconds: 60,
  hasKey: true,
  revision: 3,
  ...profile,
});
function renderShared(
  profiles: SharedModelProfile[],
  props: Partial<Parameters<typeof ModelSettings>[0]> = {},
) {
  const user = userEvent.setup();
  const onConnected = vi.fn();
  const state: SharedProfileState = {
    mode: 'shared',
    revision: 3,
    activeId: profiles[0]?.id ?? '',
    storage: 'macos-keychain',
    connection: 'ready',
    legacyAvailable: false,
    profiles,
  };
  const actions: SharedModelActions = {
    upsert: vi.fn(async ({ profile, credential }) => ({
      ...state,
      revision: 4,
      activeId: profile.id,
      profiles: [
        ...profiles.filter(({ id }) => id !== profile.id),
        {
          ...profile,
          kind: 'shared' as const,
          hasKey: credential.action !== 'remove',
          revision: 4,
        },
      ],
    })),
    remove: vi.fn(),
    importProfiles: vi.fn(),
    listLegacyProfiles: vi.fn(),
    migrateLocal: vi.fn(),
    refresh: vi.fn(async () => state),
  };
  const view = render(
    <ModelSettings
      state={state}
      onSave={vi.fn()}
      sharedActions={actions}
      onConnected={onConnected}
      {...props}
    />,
  );
  return { user, actions, onConnected, state, ...view };
}

describe('a new model in the shared edition', () => {
  it('has no key to keep: an empty one means none on this computer, and is asked for elsewhere', async () => {
    const { user, actions, onConnected } = renderShared([]);
    expect(screen.queryByRole('region', { name: '模型' })).not.toBeInTheDocument();
    await chooseService(user, 'DeepSeek');
    expect(screen.queryByLabelText('密钥操作')).not.toBeInTheDocument();
    expect(screen.queryByText('尚未保存密钥')).not.toBeInTheDocument();
    // It is the only model, so there is nothing to choose about using it.
    expect(screen.queryByRole('checkbox')).not.toBeInTheDocument();
    await user.click(screen.getByRole('button', { name: '连接并开始' }));
    expect(screen.getByRole('alert')).toHaveTextContent('请填写所选服务的 API Key。');
    expect(actions.upsert).not.toHaveBeenCalled();
    await chooseService(user, '本机模型');
    await user.type(screen.getByLabelText('模型 ID'), 'qwen3:8b');
    await user.click(screen.getByRole('button', { name: '连接并开始' }));
    await waitFor(() => expect(onConnected).toHaveBeenCalledOnce());
    expect(actions.upsert).toHaveBeenCalledWith(
      expect.objectContaining({
        profile: expect.objectContaining({ name: 'Ollama', baseUrl: 'http://127.0.0.1:11434/v1' }),
        credential: { action: 'remove' },
        activate: true,
        testConnection: true,
      }),
      expect.any(AbortSignal),
    );
  });

  it('sends the key it is given, and shows it to nobody again', async () => {
    const { user, actions } = renderShared([sharedProfile()]);
    await user.click(screen.getByRole('button', { name: '新增' }));
    await chooseService(user, 'OpenAI');
    await user.type(key(), 'second-synthetic-key');
    await user.click(screen.getByRole('button', { name: '连接并保存' }));
    expect(await screen.findByRole('status')).toHaveTextContent(
      '连接成功，配置已在三个应用间共享。',
    );
    expect(actions.upsert).toHaveBeenCalledWith(
      expect.objectContaining({ credential: { action: 'replace', value: 'second-synthetic-key' } }),
      expect.any(AbortSignal),
    );
    expect(document.body.innerHTML).not.toContain('second-synthetic-key');
  });

  it('puts the caret back in a key the service refused', async () => {
    const refused = Object.assign(new Error('API Key 无效或已过期。'), {
      code: 'upstream',
      status: 401,
    });
    const { user, actions } = renderShared([]);
    vi.mocked(actions.upsert).mockRejectedValueOnce(refused);
    await chooseService(user, 'DeepSeek');
    await user.type(key(), 'wrong-synthetic-key');
    await user.click(screen.getByRole('button', { name: '连接并开始' }));
    expect(await screen.findByRole('alert')).toHaveTextContent(
      'API Key 无效或已过期，请核对后重新粘贴。',
    );
    await waitFor(() => expect(key()).toHaveFocus());
  });
});

it('keeps the choice and what went wrong when the language changes', async () => {
  const user = userEvent.setup();
  render(<App />);
  await openPage(user, '模型设置');
  await chooseService(user, '通义千问（北京）');
  await user.click(screen.getByRole('button', { name: '连接并开始' }));
  act(() => setUiLanguage('en'));
  expect(screen.getByRole('heading', { name: 'Whose model do you use?' })).toBeInTheDocument();
  expect(screen.getByRole('radio', { name: 'Qwen (Beijing)' })).toBeChecked();
  expect(screen.getByRole('alert')).toHaveTextContent('Enter the API key for this service.');
  expect(screen.getByRole('button', { name: 'Connect and start' })).toBeInTheDocument();
  expect(
    within(screen.getByRole('radiogroup', { name: 'Model service' }))
      .getAllByRole('radio')
      .map((row) => row.getAttribute('aria-describedby') && row)
      .map((row) => (row as HTMLElement).closest('label')!.textContent),
  ).toEqual([
    'DeepSeekapi.deepseek.com',
    'Qwen (Beijing)dashscope.aliyuncs.com',
    'OpenAIapi.openai.com',
    'Claudeapi.anthropic.com',
    'OpenRouteropenrouter.ai',
    'Local modelOllama, LM Studio…',
    'Another serviceAddress and model ID',
  ]);
});
