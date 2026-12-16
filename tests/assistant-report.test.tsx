import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { Assistant } from '../src/components/assistant/Assistant';
import { complete } from '../src/core/model-client';
import { emptyProfile, type ProfileState } from '../src/core/profile-store';
import type { HostBridge } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';
import { NO_SELECTION } from '../src/office/bridge';
import { createDemoBridge } from '../src/office/demo';
import { stubDialogMethods } from './helpers/dialog';

// Word reports from reference files, with an optional outline first.
vi.mock('../src/core/model-client', async (original) => ({
  ...(await original<typeof import('../src/core/model-client')>()),
  complete: vi.fn(),
}));
const reply = vi.mocked(complete);
stubDialogMethods();

beforeEach(() => {
  act(() => setUiLanguage('zh-CN'));
  reply.mockReset();
});

const profile = { ...emptyProfile(), name: '测试模型', model: 'm', baseUrl: 'https://x.test/v1' };
const withModel: ProfileState = { profiles: [profile], activeId: profile.id };
const demoModel: ProfileState = { profiles: [], activeId: '' };

function renderAssistant(bridge: HostBridge, profiles: ProfileState = demoModel) {
  return render(
    <Assistant
      bridge={bridge}
      profiles={profiles}
      onChooseModel={vi.fn()}
      onSettings={vi.fn()}
      onBusyChange={vi.fn()}
    />,
  );
}

// Word in Office with nothing selected: a report needs no selection.
function word() {
  const commit = vi.fn(async () => {});
  const bridge: HostBridge = {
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
    readSelection: vi.fn(async () => {
      throw new Error(NO_SELECTION);
    }),
    prepareWrite: vi.fn(async () => ({ label: '插入报告', before: '', commit })),
  };
  return { bridge, commit };
}

const box = () => screen.getByRole('textbox', { name: '输入要求' });
function say(text: string) {
  fireEvent.change(box(), { target: { value: text } });
  fireEvent.keyDown(box(), { key: 'Enter' });
}
const findCard = (name: string) => screen.findByRole('region', { name });
const thread = () => screen.getByRole('log', { name: '对话记录' });
const content = (card: HTMLElement) => within(card).getByRole('region', { name: '结果内容' });
const userJson = (call: number) => JSON.parse(String(reply.mock.calls[call][1][1].content));
const notes = () => new File(['九月收入 1840 万。'], 'notes.md', { type: 'text/markdown' });
const outline = (sections: object[]) => JSON.stringify({ title: '三季度经营报告', sections });
const report = (sections: object[]) => JSON.stringify({ title: '模型标题', sections });

async function attach(...files: File[]) {
  await userEvent.click(screen.getByRole('button', { name: '添加内容' }));
  await userEvent.click(screen.getByRole('menuitem', { name: '参考文件…' }));
  await userEvent.upload(screen.getByLabelText('选择素材文件'), files);
  await screen.findByRole('button', { name: `参考文件 · ${files.length}` });
}
async function pinReport() {
  await userEvent.click(screen.getByRole('button', { name: /^操作：/ }));
  await userEvent.click(screen.getByRole('menuitemradio', { name: '结构化报告' }));
}

describe('reports from reference files', () => {
  it('Auto makes a report from attached files, sends them and cites them', async () => {
    reply.mockResolvedValueOnce(
      report([
        { heading: '收入', paragraphs: ['九月收入 1840 万，同比增长 12%。'], sources: ['m1'] },
      ]),
    );
    renderAssistant(word().bridge, withModel);
    await attach(notes());
    say('整理成文档');
    const card = await findCard('报告');
    expect(userJson(0).materials.map((m: { name: string }) => m.name)).toEqual(['notes.md']);
    await waitFor(() => expect(content(card)).toHaveTextContent('来源：notes.md'));
    const message = within(thread()).getAllByRole('article')[0];
    expect(within(message).getByText('结构化报告')).toBeInTheDocument();
    expect(within(message).getByText('参考文件 · 1')).toBeInTheDocument();
    // The figure check counts the files as a source: 1840 is in notes.md, 12% is not.
    const added = within(card).getByText(/^原文中没有：/);
    expect(added).toHaveTextContent('原文中没有：12%');
    expect(added).not.toHaveTextContent('1840');
  });

  it('says the reference files go to the model on Send', async () => {
    renderAssistant(word().bridge, withModel);
    await userEvent.click(screen.getByRole('button', { name: '添加内容' }));
    await userEvent.click(screen.getByRole('menuitem', { name: '参考文件…' }));
    expect(screen.getByText(/点发送时才把勾选的文件交给当前模型/)).toBeInTheDocument();
  });

  it('refuses files over the limit without asking the model', async () => {
    renderAssistant(word().bridge, withModel);
    await attach(
      new File(['长'.repeat(35_000)], 'a.txt', { type: 'text/plain' }),
      new File(['长'.repeat(35_000)], 'b.txt', { type: 'text/plain' }),
    );
    say('整理成文档');
    expect(
      await screen.findByText(/所选文件、要求和参考内容合计超过 60,000 字符/),
    ).toBeInTheDocument();
    expect(reply).not.toHaveBeenCalled();
  });

  it('keeps the files for the next request until they are cleared', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValue(report([{ heading: '收入', paragraphs: ['九月收入 1840 万。'] }]));
    renderAssistant(word().bridge, withModel);
    await attach(notes());
    say('整理成文档');
    await findCard('报告');
    const chip = screen.getByRole('button', { name: '参考文件 · 1' });
    expect(chip).toHaveAttribute('aria-expanded');
    if (chip.getAttribute('aria-expanded') === 'false') await user.click(chip);
    await user.click(screen.getByRole('button', { name: '清空素材' }));
    expect(screen.queryByRole('button', { name: /^参考文件 · / })).not.toBeInTheDocument();
  });

  it('New conversation lets go of the files, so the next request is not a report', async () => {
    const user = userEvent.setup();
    reply
      .mockResolvedValueOnce(report([{ heading: '收入', paragraphs: ['九月收入 1840 万。'] }]))
      .mockResolvedValueOnce('各位同事，大家好。');
    renderAssistant(word().bridge, withModel);
    await attach(notes());
    say('整理成文档');
    await findCard('报告');
    await user.click(screen.getByRole('button', { name: '新对话' }));
    expect(screen.queryByRole('button', { name: /^参考文件/ })).not.toBeInTheDocument();
    say('写一段开场白');
    expect(await findCard('草稿')).toHaveTextContent('各位同事，大家好。');
  });

  it('a report without files shows no sources, refinements included', async () => {
    const claimed = report([
      { heading: '收入', paragraphs: ['九月收入 1840 万。'], sources: ['国家统计局 2025'] },
    ]);
    reply.mockResolvedValueOnce(claimed).mockResolvedValueOnce(claimed);
    renderAssistant(word().bridge, withModel);
    await pinReport();
    say('写三季度经营报告');
    const card = await findCard('报告');
    await waitFor(() => expect(content(card)).toHaveTextContent('九月收入 1840 万。'));
    expect(content(card)).not.toHaveTextContent(/来源|参考资料/);
    expect(within(thread()).queryByText(/^参考文件 · /)).not.toBeInTheDocument();
    say('注明数据来源');
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(2));
    await waitFor(() => expect(content(card)).toHaveTextContent('九月收入 1840 万。'));
    expect(content(card)).not.toHaveTextContent(/来源|参考资料/);
  });
});

describe('Outline first', () => {
  it('outlines, edits and builds the report into the same card, then inserts it in one click', async () => {
    const user = userEvent.setup();
    reply
      .mockResolvedValueOnce(
        outline([
          { heading: '收入回顾', points: ['九月收入'], sources: ['m1'] },
          { heading: '下一步', points: ['待补充'], sources: [] },
        ]),
      )
      .mockResolvedValueOnce(
        report([
          { heading: '其他', paragraphs: ['九月收入 1840 万。'], sources: ['m1'] },
          { heading: '另一个', bullets: ['待补充'] },
        ]),
      );
    const { bridge, commit } = word();
    renderAssistant(bridge, withModel);
    await attach(notes());
    expect(screen.queryByRole('button', { name: '先列提纲' })).not.toBeInTheDocument();
    await pinReport();
    const toggle = screen.getByRole('button', { name: '先列提纲' });
    expect(toggle).toHaveAttribute('aria-pressed', 'false');
    await user.click(toggle);
    expect(toggle).toHaveAttribute('aria-pressed', 'true');
    say('写三季度经营报告');
    expect(await screen.findByRole('heading', { name: '报告提纲' })).toBeInTheDocument();
    expect(userJson(0).request.requirements).toBe('写三季度经营报告');
    fireEvent.change(screen.getByLabelText('第 1 节标题'), { target: { value: '九月收入创新高' } });
    await user.click(screen.getByRole('button', { name: '按提纲生成报告' }));
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(2));
    expect(userJson(1).request.plan.sections[0].heading).toBe('九月收入创新高');
    const card = await findCard('报告');
    await waitFor(() => expect(content(card)).toHaveTextContent('九月收入创新高'));
    expect(content(card)).toHaveTextContent('来源：notes.md');
    // Building adds no message: the one request, then the card (whose preview is an article).
    const messages = within(thread())
      .getAllByRole('article')
      .filter((article) => !card.contains(article));
    expect(messages).toHaveLength(1);
    await user.click(within(card).getByRole('button', { name: '插入报告' }));
    await waitFor(() => expect(commit).toHaveBeenCalled());
    expect(screen.queryByRole('dialog')).not.toBeInTheDocument();
  });

  it('retries a failed outline as an outline, and a failed build from the outline', async () => {
    const user = userEvent.setup();
    const sections = [{ heading: '收入回顾', points: ['九月收入'], sources: ['m1'] }];
    reply
      .mockRejectedValueOnce(new Error('服务暂不可用'))
      .mockResolvedValueOnce(outline(sections))
      .mockRejectedValueOnce(new Error('服务暂不可用'))
      .mockResolvedValueOnce(report([{ heading: '收入', paragraphs: ['九月收入 1840 万。'] }]));
    renderAssistant(word().bridge, withModel);
    await attach(notes());
    await pinReport();
    await user.click(screen.getByRole('button', { name: '先列提纲' }));
    say('写三季度经营报告');
    await user.click(await screen.findByRole('button', { name: '重试' }));
    expect(await screen.findByRole('heading', { name: '报告提纲' })).toBeInTheDocument();
    expect(userJson(1).request.plan).toBeUndefined();
    await user.click(screen.getByRole('button', { name: '按提纲生成报告' }));
    await user.click(await screen.findByRole('button', { name: '重试' }));
    const card = await findCard('报告');
    await waitFor(() => expect(content(card)).toHaveTextContent('收入回顾'));
    expect(userJson(3).request.plan.sections[0].heading).toBe('收入回顾');
  });

  it('outlines again and restores the previous outline', async () => {
    const user = userEvent.setup();
    reply
      .mockResolvedValueOnce(
        outline([{ heading: '第一版', points: ['九月收入'], sources: ['m1'] }]),
      )
      .mockResolvedValueOnce(
        outline([{ heading: '第二版', points: ['九月收入'], sources: ['m1'] }]),
      );
    renderAssistant(word().bridge, withModel);
    await attach(notes());
    await pinReport();
    await user.click(screen.getByRole('button', { name: '先列提纲' }));
    say('写三季度经营报告');
    expect(await screen.findByLabelText('第 1 节标题')).toHaveValue('第一版');
    expect(screen.queryByRole('button', { name: '恢复上一版提纲' })).not.toBeInTheDocument();
    await user.click(screen.getByRole('button', { name: '重新列提纲' }));
    await waitFor(() => expect(screen.getByLabelText('第 1 节标题')).toHaveValue('第二版'));
    await user.click(screen.getByRole('button', { name: '恢复上一版提纲' }));
    expect(screen.getByLabelText('第 1 节标题')).toHaveValue('第一版');
  });

  it('outlines and builds in the demo without a model', async () => {
    const user = userEvent.setup();
    renderAssistant(createDemoBridge('word', vi.fn()));
    await attach(notes());
    await user.click(screen.getByRole('button', { name: '写一份报告…' }));
    await user.click(screen.getByRole('button', { name: '先列提纲' }));
    say('写三季度经营报告');
    expect(await screen.findByLabelText('第 1 节标题')).toHaveValue('核心结论');
    await user.click(screen.getByRole('button', { name: '按提纲生成报告' }));
    const card = await findCard('报告');
    await waitFor(() => expect(content(card)).toHaveTextContent('来源：notes.md'));
    expect(reply).not.toHaveBeenCalled();
  });
});
