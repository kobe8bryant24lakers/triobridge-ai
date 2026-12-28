import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import App from '../src/App';
import { Assistant } from '../src/components/assistant/Assistant';
import { FailureNote } from '../src/components/workbench/FailureNote';
import { modelChanged } from '../src/components/workbench/failure';
import { complete, ModelError } from '../src/core/model-client';
import { emptyProfile, saveProfiles, type ProfileState } from '../src/core/profile-store';
import type { HostBridge, ModelProfile, SharedModelProfile } from '../src/core/types';
import { setUiLanguage, t, type UiLanguage } from '../src/i18n';
import { createDemoBridge } from '../src/office/demo';
import { pickTool } from './helpers/shell';

vi.mock('../src/core/model-client', async (original) => ({
  ...(await original<typeof import('../src/core/model-client')>()),
  complete: vi.fn(),
}));
const reply = vi.mocked(complete);
const real = await vi.importActual<typeof import('../src/core/model-client')>(
  '../src/core/model-client',
);

beforeEach(() => {
  reply.mockReset();
});
afterEach(() => {
  act(() => setUiLanguage('zh-CN'));
  vi.unstubAllGlobals();
});

const profile: ModelProfile = {
  ...emptyProfile(),
  id: 'm',
  name: '测试模型',
  model: 'm',
  baseUrl: 'https://x.test/v1',
  apiKey: 'old-synthetic-key',
  timeoutSeconds: 60,
};
const shared: SharedModelProfile = {
  kind: 'shared',
  id: 'm',
  name: '测试模型',
  baseUrl: 'https://x.test/v1',
  model: 'm',
  timeoutSeconds: 60,
  hasKey: true,
  revision: 3,
};
const withModel: ProfileState = { profiles: [profile], activeId: profile.id };

/** What the model client throws for an answer, so the table below can't drift from it. */
async function thrownFor(answer: Response | Error, model: ModelProfile | SharedModelProfile) {
  const fetcher = vi.fn(async () => {
    if (answer instanceof Error) throw answer;
    return answer;
  });
  if ('kind' in model) window.trioWorkbench = { host: 'word' } as typeof window.trioWorkbench;
  vi.stubGlobal('location', { ...window.location, href: 'triobridge://app/offline.html' });
  try {
    await real.complete(model, [{ role: 'user', content: 'x' }], undefined, fetcher);
  } catch (error) {
    return error;
  } finally {
    delete window.trioWorkbench;
    vi.unstubAllGlobals();
  }
  throw new Error('The request was expected to fail.');
}
const local = (status: number, code: string, message: string) =>
  Response.json({ error: { code, message } }, { status });

type Case = [string, () => Promise<unknown>, [string?, string?], [string?, string?], string[]];
// What happened, how the client reports it, the title and second line, and the buttons in order.
const CASES: Case[] = [
  [
    'a refused key',
    () => thrownFor(new Response('{}', { status: 401 }), profile),
    ['API Key 无效或已过期', 'The API key is invalid or has expired'],
    [
      '更新密钥后回到这里，点“重试”会按原来的要求再发一次。',
      'Update the key, then come back and choose Try again to send the same request.',
    ],
    ['更新密钥', '重试'],
  ],
  [
    'a refused key in the shared edition',
    () => thrownFor(local(401, 'upstream', 'API Key 无效或已过期。'), shared),
    ['API Key 无效或已过期', 'The API key is invalid or has expired'],
    [
      '更新密钥后回到这里，点“重试”会按原来的要求再发一次。',
      'Update the key, then come back and choose Try again to send the same request.',
    ],
    ['更新密钥', '重试'],
  ],
  [
    'a key without access to the model',
    () => thrownFor(new Response('{}', { status: 403 }), profile),
    ['这个密钥不能使用该模型', "This key can't use this model"],
    ['当前 API Key 没有访问权限，请检查模型权限。', undefined],
    ['模型设置', '重试'],
  ],
  [
    'a model or address that is not there',
    () => thrownFor(new Response('{}', { status: 404 }), profile),
    ['模型设置需要检查', 'Check the model settings'],
    ['找不到接口或模型，请检查 Base URL、接口格式和模型 ID。', undefined],
    ['模型设置', '重试'],
  ],
  [
    'a request the service would not take',
    () => thrownFor(new Response('{}', { status: 400 }), profile),
    ['模型设置需要检查', 'Check the model settings'],
    ['服务拒绝了请求，请检查模型 ID 和接口参数。', undefined],
    ['模型设置', '重试'],
  ],
  [
    'no model',
    async () =>
      new ModelError(t('请先添加并选择一个模型配置。', 'Add and select a model first.'), 'config'),
    ['模型设置需要检查', 'Check the model settings'],
    ['请先添加并选择一个模型配置。', 'Add and select a model first.'],
    ['模型设置', '重试'],
  ],
  [
    'too many requests',
    () => thrownFor(new Response('{}', { status: 429 }), profile),
    ['请求太频繁，或额度已用完', 'Too many requests, or no credit left'],
    [
      '稍等片刻再试。如果一直这样，请到模型服务查看额度。',
      'Wait a moment and try again. If it keeps happening, check your credit with the model service.',
    ],
    ['重试'],
  ],
  [
    'no credit left',
    () => thrownFor(new Response('{}', { status: 402 }), profile),
    ['模型服务的余额不足', 'No credit left with the model service'],
    [
      '到模型服务充值后回到这里，点“重试”会按原来的要求再发一次。',
      'Add credit there, then come back and choose Try again to send the same request.',
    ],
    ['重试'],
  ],
  [
    'no credit left, in the shared edition',
    () => thrownFor(local(402, 'upstream', '模型服务的余额不足，请充值后重试。'), shared),
    ['模型服务的余额不足', 'No credit left with the model service'],
    [
      '到模型服务充值后回到这里，点“重试”会按原来的要求再发一次。',
      'Add credit there, then come back and choose Try again to send the same request.',
    ],
    ['重试'],
  ],
  [
    'no answer in time',
    async () => new ModelError('请求超过 60 秒，请重试或增加超时时间。', 'timeout'),
    ['模型没有及时回复', 'The model took too long'],
    ['请求超过 60 秒，请重试或增加超时时间。', undefined],
    ['重试', '模型设置'],
  ],
  [
    'no connection',
    () => thrownFor(new TypeError('Failed to fetch'), profile),
    ['连不上模型服务', "Can't reach the model service"],
    ['无法连接模型服务。请检查地址、网络和 CORS；本地 HTTP 模型可配置本机代理。', undefined],
    ['重试', '模型设置'],
  ],
  [
    'a reply cut short',
    () =>
      thrownFor(
        Response.json({ choices: [{ message: { content: 'x' }, finish_reason: 'length' }] }),
        profile,
      ),
    ['模型的回复不能用', "The reply can't be used"],
    ['模型输出被长度限制截断，请缩短任务或调整服务端输出上限后重试。', undefined],
    ['重试'],
  ],
  [
    "a fault on the service's side",
    () => thrownFor(new Response('{}', { status: 500 }), profile),
    ['模型服务出错了', 'The model service had a problem'],
    ['模型服务返回 HTTP 500，请稍后重试。', undefined],
    ['重试'],
  ],
  [
    'a pane this computer’s service does not know',
    () =>
      thrownFor(
        local(401, 'local_auth', '此加载项尚未连接本机共享服务，请使用本机安装入口重新打开。'),
        shared,
      ),
    ['本机服务没有完成请求', "This computer's model service couldn't do it"],
    ['此加载项尚未连接本机共享服务，请使用本机安装入口重新打开。', undefined],
    ['模型设置', '重试'],
  ],
  [
    'a key gone from the system’s store',
    () =>
      thrownFor(local(503, 'credential', '此模型的系统密钥已缺失，请重新填写 API Key。'), shared),
    ['本机服务没有完成请求', "This computer's model service couldn't do it"],
    ['此模型的系统密钥已缺失，请重新填写 API Key。', undefined],
    ['模型设置', '重试'],
  ],
  [
    'anything else',
    async () => new Error(t('结果为空，请重试。', 'The result is empty. Try again.')),
    [undefined, undefined],
    ['结果为空，请重试。', 'The result is empty. Try again.'],
    ['重试'],
  ],
];
const ENGLISH: Record<string, string> = {
  更新密钥: 'Update the key',
  模型设置: 'Model settings',
  重试: 'Try again',
};

describe.each(['zh-CN', 'en'] as UiLanguage[])('what a stuck card says in %s', (language) => {
  it.each(CASES)('%s', async (_, thrown, title, detail, buttons) => {
    const at = language === 'en' ? 1 : 0;
    setUiLanguage(language);
    const error = await thrown();
    render(
      <FailureNote
        failure={{ error, stopped: false, model: profile }}
        model={profile}
        onRetry={vi.fn()}
        retryDisabled={false}
        onSettings={vi.fn()}
      />,
    );
    const alert = screen.getByRole('alert');
    if (title[at]) expect(screen.getByRole('heading')).toHaveTextContent(title[at]);
    else expect(screen.queryByRole('heading')).not.toBeInTheDocument();
    if (detail[at]) expect(alert).toHaveTextContent(detail[at]);
    if (language === 'en') expect(alert.textContent).not.toMatch(/[\u4e00-\u9fff]/);
    const shown = screen.getAllByRole('button');
    expect(shown.map((button) => button.textContent)).toEqual(
      buttons.map((name) => (language === 'en' ? ENGLISH[name] : name)),
    );
    // One solid button: the one that is the likely cure.
    expect(shown.map((button) => button.classList.contains('ui-button--primary'))).toEqual(
      buttons.map((_name, i) => i === 0),
    );
  });
});

describe('telling a model that has changed', () => {
  it('sees another model, address, format, wait or key, and nothing else', () => {
    expect(modelChanged(profile, { ...profile })).toBe(false);
    expect(modelChanged(undefined, undefined)).toBe(false);
    expect(modelChanged(undefined, profile)).toBe(true);
    for (const change of [
      { id: 'other' },
      { baseUrl: 'https://y.test/v1' },
      { apiFormat: 'anthropic' as const },
      { model: 'n' },
      { apiKey: 'new-synthetic-key' },
      { timeoutSeconds: 90 },
    ])
      expect(modelChanged(profile, { ...profile, ...change }), JSON.stringify(change)).toBe(true);
    // The shared edition never sees the key: a new one comes with a new revision.
    expect(modelChanged(shared, { ...shared })).toBe(false);
    expect(modelChanged(shared, { ...shared, revision: 4 })).toBe(true);
    expect(modelChanged(profile, { ...profile, name: '改了名字' })).toBe(false);
  });
});

function word(): HostBridge {
  return {
    host: 'word',
    mode: 'office',
    capabilities: {
      read: true,
      replace: true,
      insert: true,
      formula: false,
      slides: false,
      document: true,
    },
    readSelection: vi.fn(async () => ({
      text: '原文：项目已完成第一阶段。',
      label: 'Word · 选区',
      replace: vi.fn(),
      dispose: vi.fn(async () => {}),
    })),
    prepareWrite: vi.fn(),
  };
}
function renderAssistant(bridge: HostBridge = word(), profiles = withModel) {
  const onSettings = vi.fn();
  const props = {
    bridge,
    profiles,
    onChooseModel: vi.fn(),
    onSettings,
    onBusyChange: vi.fn(),
  };
  const view = render(<Assistant {...props} />);
  return { ...view, props, onSettings, user: userEvent.setup() };
}
const box = () => screen.getByRole('textbox', { name: '输入要求' });
function say(text: string) {
  fireEvent.change(box(), { target: { value: text } });
  fireEvent.keyDown(box(), { key: 'Enter' });
}
const refused = () => new ModelError('API Key 无效或已过期，请在模型设置中更新。', 'auth', 401);
const card = (name = '结果') => screen.findByRole('region', { name });

describe('a card that is stuck', () => {
  it('is that and nothing else when it has no result', async () => {
    reply.mockRejectedValueOnce(refused());
    const { onSettings, user } = renderAssistant();
    say('更正式一些');
    const stuck = await card();
    await within(stuck).findByRole('alert');
    expect(
      within(stuck)
        .getAllByRole('heading')
        .map((h) => h.textContent),
    ).toEqual(['API Key 无效或已过期']);
    expect(
      within(stuck)
        .getAllByRole('button')
        .map((b) => b.textContent),
    ).toEqual(['更新密钥', '重试']);
    await user.click(within(stuck).getByRole('button', { name: '更新密钥' }));
    expect(onSettings).toHaveBeenLastCalledWith('key');
  });

  it('keeps the earlier result, and one solid button, when a change to it fails', async () => {
    reply
      .mockResolvedValueOnce('项目第一阶段已经完成。')
      .mockRejectedValueOnce(
        new ModelError('找不到接口或模型，请检查 Base URL、接口格式和模型 ID。', 'response', 404),
      );
    const { onSettings, user } = renderAssistant();
    say('更正式一些');
    const draft = await card('草稿');
    say('再短一点');
    const footer = within(draft).getByRole('group', { name: '写入' });
    expect(await within(footer).findByRole('alert')).toHaveTextContent('模型设置需要检查');
    const solid = within(draft)
      .getAllByRole('button')
      .filter((button) => button.classList.contains('ui-button--primary'));
    // The write and its arrow are one split button.
    expect(solid.map((button) => button.title)).toEqual(['替换选区', '更多写入方式']);
    expect(within(footer).getByRole('button', { name: '替换选区' })).toBeEnabled();
    await user.click(within(footer).getByRole('button', { name: '模型设置' }));
    expect(onSettings).toHaveBeenLastCalledWith('settings');
    reply.mockResolvedValueOnce('第一阶段已完成。');
    await user.click(within(footer).getByRole('button', { name: '重试' }));
    await waitFor(() => expect(within(draft).queryByRole('alert')).not.toBeInTheDocument());
    expect(reply.mock.calls[2][1]).toEqual(reply.mock.calls[1][1]);
  });

  it('is one quiet line when it was stopped', async () => {
    reply.mockImplementationOnce(
      (_model, _messages, signal) =>
        new Promise((_, reject) =>
          signal?.addEventListener('abort', () =>
            reject(new ModelError('已取消生成。', 'cancelled')),
          ),
        ),
    );
    const { user } = renderAssistant();
    say('更正式一些');
    await user.click(await screen.findByRole('button', { name: '停止' }));
    const stopped = await card();
    expect(await within(stopped).findByText('已停止。')).toBeInTheDocument();
    expect(within(stopped).queryByRole('alert')).not.toBeInTheDocument();
    expect(within(stopped).getByRole('button', { name: '重试' })).toHaveClass(
      'ui-button--secondary',
    );
  });

  it('stops blaming the model once it has changed, and asks the one in use now', async () => {
    reply.mockRejectedValueOnce(refused()).mockResolvedValueOnce('项目第一阶段已经完成。');
    const { rerender, props, user } = renderAssistant();
    say('更正式一些');
    const stuck = await card();
    await within(stuck).findByText('API Key 无效或已过期');
    const renamed = { ...profile, name: '改了名字' };
    rerender(<Assistant {...props} profiles={{ profiles: [renamed], activeId: 'm' }} />);
    expect(within(stuck).getByText('API Key 无效或已过期')).toBeInTheDocument();
    const updated = { ...profile, apiKey: 'new-synthetic-key' };
    rerender(<Assistant {...props} profiles={{ profiles: [updated], activeId: 'm' }} />);
    expect(within(stuck).queryByText('API Key 无效或已过期')).not.toBeInTheDocument();
    expect(within(stuck).getByRole('status')).toHaveTextContent('模型设置已更新');
    const [again, ...others] = within(stuck).getAllByRole('button');
    expect(others).toEqual([]);
    expect(again).toHaveTextContent('重试');
    expect(again).toHaveClass('ui-button--primary');
    await user.click(again);
    await card('草稿');
    expect(reply.mock.calls[1][0]).toMatchObject({ apiKey: 'new-synthetic-key' });
    expect(reply.mock.calls[1][1]).toEqual(reply.mock.calls[0][1]);
  });

  it('cannot try again without a model, but can still reach its settings', async () => {
    reply.mockRejectedValueOnce(refused());
    const { rerender, props } = renderAssistant();
    say('更正式一些');
    const stuck = await card();
    await within(stuck).findByRole('alert');
    rerender(<Assistant {...props} profiles={{ profiles: [], activeId: '' }} />);
    expect(within(stuck).getByRole('button', { name: '重试' })).toBeDisabled();
    expect(within(stuck).getByRole('button', { name: '更新密钥' })).toBeEnabled();
  });

  it('speaks the interface language as it changes', async () => {
    reply.mockRejectedValueOnce(refused());
    renderAssistant();
    say('更正式一些');
    await within(await card()).findByRole('alert');
    act(() => setUiLanguage('en'));
    const stuck = await card('Result');
    expect(within(stuck).getByRole('heading')).toHaveTextContent(
      'The API key is invalid or has expired',
    );
    expect(within(stuck).getByRole('button', { name: 'Update the key' })).toBeInTheDocument();
  });
});

describe('from a refused key back to the same request', () => {
  it('takes the key, a connection and 重试', async () => {
    saveProfiles({ profiles: [profile], activeId: profile.id });
    reply.mockRejectedValueOnce(refused()).mockResolvedValueOnce('项目第一阶段已经完成。');
    vi.stubGlobal(
      'fetch',
      vi.fn(async () => Response.json({ choices: [{ message: { content: 'OK' } }] })),
    );
    const bridge = word();
    const user = userEvent.setup();
    render(<App officeBridge={bridge} />);
    say('更正式一些');
    await user.click(await screen.findByRole('button', { name: '更新密钥' }));
    const key = screen.getByLabelText('API Key');
    expect(key).toHaveFocus();
    await user.keyboard('new-synthetic-key');
    await user.click(screen.getByRole('button', { name: '连接并返回' }));
    const again = await screen.findByRole('button', { name: '重试' });
    await waitFor(() => expect(again).toHaveFocus());
    expect(screen.getByText('模型设置已更新')).toBeInTheDocument();
    await user.keyboard('{Enter}');
    await card('草稿');
    expect(reply.mock.calls[1][0]).toMatchObject({ apiKey: 'new-synthetic-key' });
    expect(reply.mock.calls[1][1]).toEqual(reply.mock.calls[0][1]);
    expect(bridge.readSelection).toHaveBeenCalledTimes(1);
  });
});

describe('PowerPoint', () => {
  const plan = (count: number) =>
    JSON.stringify({
      title: '季度复盘',
      slides: Array.from({ length: count }, (_, i) => ({
        title: `第 ${i + 1} 页结论`,
        layout: i === 0 ? 'cover' : i === count - 1 ? 'closing' : 'bullets',
        points: ['要点'],
        sources: [],
      })),
    });

  it('shows a plan that failed as a stuck card, and 重试 asks the model in use now', async () => {
    reply.mockRejectedValueOnce(refused()).mockResolvedValueOnce(plan(3));
    const { rerender, props, onSettings, user } = renderAssistant(
      createDemoBridge('powerpoint', vi.fn()),
    );
    pickTool('做一份 PPT');
    say('做一份 3 页的季度汇报');
    const stuck = await card('页面规划');
    await within(stuck).findByRole('alert');
    expect(
      within(stuck)
        .getAllByRole('button')
        .map((b) => b.textContent),
    ).toEqual(['更新密钥', '重试']);
    await user.click(within(stuck).getByRole('button', { name: '更新密钥' }));
    expect(onSettings).toHaveBeenLastCalledWith('key');
    const updated = { ...profile, apiKey: 'new-synthetic-key' };
    rerender(<Assistant {...props} profiles={{ profiles: [updated], activeId: 'm' }} />);
    expect(within(stuck).getByRole('status')).toHaveTextContent('模型设置已更新');
    await user.click(within(stuck).getByRole('button', { name: '重试' }));
    expect(await within(stuck).findByRole('button', { name: '按规划生成 3 页' })).toBeEnabled();
    expect(reply.mock.calls[1][0]).toMatchObject({ apiKey: 'new-synthetic-key' });
    expect(reply.mock.calls[1][1]).toEqual(reply.mock.calls[0][1]);
  });

  it('keeps the plan above a build that failed', async () => {
    reply
      .mockResolvedValueOnce(plan(3))
      .mockRejectedValueOnce(new ModelError('请求超过 60 秒，请重试或增加超时时间。', 'timeout'));
    const { user } = renderAssistant(createDemoBridge('powerpoint', vi.fn()));
    pickTool('做一份 PPT');
    say('做一份 3 页的季度汇报');
    const planned = await card('页面规划');
    await user.click(await within(planned).findByRole('button', { name: '按规划生成 3 页' }));
    const footer = within(planned).getByRole('group', { name: '使用这份规划' });
    expect(await within(footer).findByRole('alert')).toHaveTextContent('模型没有及时回复');
    expect(within(planned).getByRole('button', { name: /^第 1 页 / })).toBeInTheDocument();
    expect(within(footer).getByRole('button', { name: '按规划生成 3 页' })).toBeEnabled();
  });
});

describe('PowerPoint’s other cards', () => {
  it('a slide change that failed is a stuck card', async () => {
    reply.mockRejectedValueOnce(refused());
    renderAssistant(createDemoBridge('powerpoint', vi.fn()));
    pickTool('修改选中的页');
    say('把标题改短一点');
    const stuck = await card('幻灯片修改');
    expect(await within(stuck).findByRole('alert')).toHaveTextContent('API Key 无效或已过期');
    expect(
      within(stuck)
        .getAllByRole('button')
        .map((b) => b.textContent),
    ).toEqual(['更新密钥', '重试']);
  });

  it('a chart keeps its drawing above what failed', async () => {
    reply.mockRejectedValueOnce(refused());
    const { user } = renderAssistant(createDemoBridge('powerpoint', vi.fn()));
    await user.click(screen.getByRole('button', { name: '添加内容' }));
    await user.click(screen.getByRole('menuitem', { name: '粘贴文字' }));
    const area = screen.getByRole('textbox', { name: '参考内容' });
    await waitFor(() => expect(area).toHaveFocus());
    fireEvent.change(area, { target: { value: 'Month,Sales\nJan,120\nFeb,150' } });
    pickTool('数据图表');
    say('画一张图表');
    const chart = await card('图表');
    const footer = within(chart).getByRole('group', { name: '使用这张图表' });
    expect(await within(footer).findByRole('alert')).toHaveTextContent('API Key 无效或已过期');
    expect(within(chart).getByRole('region', { name: '图表预览' })).toBeInTheDocument();
  });
});

describe("Word's report outline", () => {
  const outline = JSON.stringify({
    title: '三季度经营报告',
    sections: [
      { heading: '收入回顾', points: ['九月收入'], sources: [] },
      { heading: '下一步', points: ['继续增长'], sources: [] },
    ],
  });

  it('ends in the footer every card has, and shows there what failed', async () => {
    reply.mockResolvedValueOnce(outline).mockRejectedValueOnce(refused());
    const { user } = renderAssistant();
    await user.click(screen.getByRole('button', { name: '写报告…' }));
    await user.click(screen.getByRole('button', { name: '先列提纲' }));
    say('写三季度经营报告');
    const outlined = await card();
    const footer = await within(outlined).findByRole('group', { name: '报告提纲' });
    expect(footer).toHaveClass('action-footer');
    expect(
      within(footer)
        .getAllByRole('button')
        .map((b) => b.textContent),
    ).toEqual(['按提纲生成报告', '重新列提纲', '放弃']);
    await user.click(within(footer).getByRole('button', { name: '按提纲生成报告' }));
    expect(await within(footer).findByRole('alert')).toHaveTextContent('API Key 无效或已过期');
    expect(within(outlined).getByLabelText('第 1 节标题')).toHaveValue('收入回顾');
    await user.click(within(footer).getByRole('button', { name: '放弃' }));
    expect(screen.queryByRole('region', { name: '结果' })).not.toBeInTheDocument();
  });
});
