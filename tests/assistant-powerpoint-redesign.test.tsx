import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { strFromU8, unzipSync } from 'fflate';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { Assistant } from '../src/components/assistant/Assistant';
import { complete } from '../src/core/model-client';
import { emptyProfile, type ProfileState } from '../src/core/profile-store';
import type { ChatMessage } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';
import { createDemoBridge } from '../src/office/demo';
import type {
  PresentationAccess,
  PresentationSnapshot,
  SlideDetails,
} from '../src/presentation/types';
import { pickTool } from './helpers/shell';

vi.mock('../src/core/model-client', async (original) => ({
  ...(await original<typeof import('../src/core/model-client')>()),
  complete: vi.fn(),
}));
const reply = vi.mocked(complete);

beforeEach(() => {
  act(() => setUiLanguage('zh-CN'));
  reply.mockReset();
});

const profile = { ...emptyProfile(), name: '测试模型', model: 'm', baseUrl: 'https://x.test/v1' };
const withModel: ProfileState = { profiles: [profile], activeId: profile.id };

function renderPpt(profiles = withModel, change: Partial<PresentationAccess> = {}) {
  const onWrite = vi.fn();
  const bridge = createDemoBridge('powerpoint', onWrite);
  const access = Object.assign(bridge.presentation!, change);
  const read = vi.spyOn(access, 'read');
  const insert = vi.spyOn(access, 'insert');
  const apply = vi.spyOn(access, 'apply');
  render(
    <Assistant
      bridge={bridge}
      profiles={profiles}
      onChooseModel={vi.fn()}
      onSettings={vi.fn()}
      onBusyChange={vi.fn()}
    />,
  );
  return { onWrite, read, insert, apply, access };
}
const box = () => screen.getByRole('textbox', { name: '输入要求' });
function say(text: string) {
  fireEvent.change(box(), { target: { value: text } });
  fireEvent.keyDown(box(), { key: 'Enter' });
}
/** A new request with 重做选中的页, chosen in "+". */
function redesign(text = '') {
  pickTool('重做选中的页');
  say(text);
}
async function sentMessages() {
  const log = await screen.findByRole('log', { name: '对话记录' });
  return Array.from(log.querySelectorAll<HTMLElement>('.assistant-message'));
}
/** The card in the thread, once it shows its slides. */
const card = async () => {
  await screen.findByRole('figure', { name: /^第 \d 页预览$/ });
  return screen.getAllByRole('region', { name: '重做的页' })[0];
};
const request = (messages: ChatMessage[]) =>
  JSON.parse(String(messages.filter((message) => message.role === 'user').slice(-1)[0].content));
const slides = (...titles: string[]) =>
  JSON.stringify({
    title: '季度回顾',
    slides: titles.map((title) => ({
      title,
      layout: 'metrics',
      metrics: [
        { label: '客户响应时间', value: '8 小时', detail: '原来 24 小时' },
        { label: '入门指南', value: '已上线', detail: '' },
      ],
      notes: '讲解',
      sources: [],
    })),
  });

describe('slides made again from the PowerPoint box', () => {
  it('reads the selected slide, shows it made again, and puts it after the original', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(slides('响应时间缩短到 8 小时'));
    const { read, insert, apply, onWrite } = renderPpt();
    redesign('重做这一页，用卡片');
    const shown = await card();
    expect(read).toHaveBeenCalledTimes(1);
    expect(read).toHaveBeenCalledWith('selected');
    const [message] = await sentMessages();
    expect(within(message).getByText('重做选中的页')).toBeInTheDocument();
    expect(within(message).getByText('选中的 1 页 · 4 个对象')).toBeInTheDocument();
    const sent = request(reply.mock.calls[0][1]);
    expect(sent.request.instruction).toBe('重做这一页，用卡片');
    expect(sent.request.slides[0].objects).toHaveLength(4);
    expect(reply.mock.calls[0][4]).toBe('presentation-deck');
    // Named by what it is, not by a file title it won't have.
    expect(within(shown).getByRole('heading', { level: 2, name: '重做的页' })).toBeInTheDocument();
    expect(within(shown).getByText('1 页', { selector: '.result-count' })).toBeInTheDocument();
    expect(within(shown).getByText('原文中的 2 个数字都已保留')).toBeInTheDocument();
    await user.click(within(shown).getByRole('button', { name: '插入到第 1 页后' }));
    await waitFor(() => expect(insert).toHaveBeenCalledTimes(1));
    expect(insert.mock.calls[0].slice(1)).toEqual([1, expect.any(Object), 'demo-1']);
    expect(apply).not.toHaveBeenCalled();
    expect(onWrite).toHaveBeenCalledWith(expect.stringContaining('第 1 页后插入 1 页'));
    expect(await within(shown).findByText('已在原第 1 页后插入 1 页')).toBeInTheDocument();
    // The write the card was for: the next Send is a new request.
    await waitFor(() => expect(screen.queryByText('修改上面的结果')).toBeNull());
    // The slide has the original's colours, and no page number of its own.
    const files = unzipSync(Uint8Array.from(atob(insert.mock.calls[0][0]), (c) => c.charCodeAt(0)));
    const xml = strFromU8(files['ppt/slides/slide1.xml']);
    expect(xml).toContain('444444');
    expect(xml).not.toMatch(/1 \/ 1|请核对内容与数据/);
  });

  it('needs no words: the action alone will do', async () => {
    reply.mockResolvedValueOnce(slides('一'));
    renderPpt();
    pickTool('重做选中的页');
    // The chosen tool stands above the words until it is sent or let go.
    expect(screen.getByRole('button', { name: '不用「重做选中的页」' })).toBeInTheDocument();
    await waitFor(() => expect(box()).toHaveFocus());
    expect(box()).toHaveAttribute('placeholder', '例如：做成数据看板，或拆成两页');
    say('');
    await card();
    expect(request(reply.mock.calls[0][1]).request).not.toHaveProperty('instruction');
  });

  it('reads the slide the words name, and goes in after that one', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(slides('一', '二'));
    const { read, insert } = renderPpt();
    redesign('把第 2 页拆成两页');
    const shown = await card();
    expect(read).toHaveBeenCalledWith('all');
    const [message] = await sentMessages();
    expect(within(message).getByText('第 2 页 · 4 个对象')).toBeInTheDocument();
    const sent = request(reply.mock.calls[0][1]);
    expect(sent.request.slides).toHaveLength(1);
    expect(sent.request.slides[0]).toMatchObject({ number: 2, title: '增长与挑战' });
    await user.click(within(shown).getByRole('button', { name: '插入到第 2 页后' }));
    await waitFor(() => expect(insert).toHaveBeenCalledTimes(1));
    expect(insert.mock.calls[0][3]).toBe('demo-2');
  });

  it('takes tables and colours where PowerPoint gives them, and goes on where it fails', async () => {
    const given: SlideDetails = {
      tables: [
        {
          slideId: 'demo-1',
          shapeId: 'x',
          rows: [
            ['季度', '营收'],
            ['Q1', '10 万元'],
            ['Q2', '12 万元'],
          ],
        },
      ],
      colors: { accents: ['#1F5FBF'], light: '#FFFFFF', dark: '#000000' },
    };
    const details = vi.fn().mockResolvedValueOnce(given).mockRejectedValueOnce(new Error('不可用'));
    renderPpt(withModel, { details });
    reply.mockResolvedValueOnce(slides('一')).mockResolvedValueOnce(slides('二'));
    redesign('重做这一页');
    await card();
    expect(details).toHaveBeenCalledWith(expect.objectContaining({ scope: 'selected' }), [
      'demo-1',
    ]);
    const [source] = request(reply.mock.calls[0][1]).materials;
    expect(source.tables[0].rows).toEqual([
      ['Q1', 10],
      ['Q2', 12],
    ]);
    act(() => screen.getByRole('button', { name: '放弃' }).click());
    redesign('重做这一页');
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(2));
    expect(request(reply.mock.calls[1][1]).materials[0].tables).toEqual([]);
  });

  it('says on the message why there is nothing to make again, and asks no model', async () => {
    const user = userEvent.setup();
    const { read } = renderPpt();
    read.mockRejectedValueOnce(new Error('请在左侧缩略图中选中至少一页。'));
    redesign('重做这一页');
    const [message] = await sentMessages();
    expect(within(message).getByText('请在左侧缩略图中选中至少一页。')).toBeInTheDocument();
    expect(screen.queryByRole('region', { name: '重做的页' })).toBeNull();
    expect(reply).not.toHaveBeenCalled();
    // With one selected, 重试 reads it.
    reply.mockResolvedValueOnce(slides('一'));
    await user.click(within(message).getByRole('button', { name: '重试' }));
    await card();
    expect(reply).toHaveBeenCalledTimes(1);
  });

  it.each([
    ['重做第 9 页', '演示稿里没有这一页。请选中要重做的页后再发送。', undefined],
    [
      '重做选中的页',
      '一次最多重做 5 页。请少选几页后再发送。',
      (read: PresentationSnapshot) => ({
        ...read,
        slides: Array.from({ length: 6 }, (_, i) => ({ ...read.slides[0], id: `s${i}`, index: i })),
      }),
    ],
    [
      '重做这一页',
      '选中的页没有可读取的文字，图片和图表里的内容无法读取。请选中有文字的页后再发送。',
      (read: PresentationSnapshot) => ({
        ...read,
        slides: [{ ...read.slides[0], shapes: [] }],
      }),
    ],
  ] as const)('refuses %s, in both languages', async (words, message, change) => {
    const { read, access } = renderPpt();
    if (change) read.mockResolvedValueOnce(change(await access.read('selected')));
    redesign(words);
    expect(await screen.findByText(message)).toBeInTheDocument();
    expect(reply).not.toHaveBeenCalled();
    act(() => setUiLanguage('en'));
    expect(screen.queryByText(message)).toBeNull();
    expect(
      screen.getByText(/^(?:There is no such slide|Redesign up to 5|There is no text)/),
    ).toBeInTheDocument();
  });

  it('sends the files and the pasted text along', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(slides('一'));
    renderPpt();
    await user.click(screen.getByRole('button', { name: '添加内容' }));
    await user.click(screen.getByRole('menuitem', { name: '参考文件…' }));
    await user.upload(
      screen.getByLabelText('选择素材文件'),
      new File(['四季度目标 18 万元'], 'plan.md', { type: 'text/markdown' }),
    );
    await screen.findByRole('button', { name: '参考文件 · 1' });
    await user.click(screen.getByRole('button', { name: '添加内容' }));
    await user.click(screen.getByRole('menuitem', { name: '粘贴文字' }));
    const area = screen.getByRole('textbox', { name: '参考内容' });
    await waitFor(() => expect(area).toHaveFocus());
    fireEvent.change(area, { target: { value: '门店装修推迟' } });
    redesign('重做这一页，加上目标');
    await card();
    const { materials } = request(reply.mock.calls[0][1]);
    expect(materials.map(({ name }: { name: string }) => name)).toEqual([
      '原页',
      'plan.md',
      '粘贴的文字',
    ]);
  });

  it('takes a reply for more slides', async () => {
    reply.mockResolvedValueOnce(slides('一')).mockResolvedValueOnce(slides('甲', '乙'));
    renderPpt();
    redesign('重做这一页');
    const shown = await card();
    expect(await screen.findByText('修改上面的结果')).toBeInTheDocument();
    expect(box()).toHaveAttribute('placeholder', '要怎么改？例如：拆成两页');
    say('拆成两页');
    expect(await within(shown).findByRole('button', { name: '第 2 页：乙' })).toBeInTheDocument();
    expect(within(shown).getByText('2 页', { selector: '.result-count' })).toBeInTheDocument();
  });

  it('leaves the pane’s deck design to the decks', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(slides('一'));
    renderPpt();
    redesign('重做这一页');
    const shown = await card();
    await user.click(within(shown).getByRole('button', { name: '设计' }));
    await user.click(within(shown).getByRole('radio', { name: '醒目' }));
    reply.mockResolvedValueOnce(
      JSON.stringify({
        title: '新的',
        slides: ['cover', 'closing'].map((layout) => ({
          title: layout,
          layout,
          points: [],
          sources: [],
        })),
      }),
    );
    pickTool('做一份 PPT');
    say('做一份 2 页的 PPT');
    const plan = await screen.findByRole('region', { name: '页面规划' });
    await within(plan).findByRole('button', { name: '按规划生成 2 页' });
    await user.click(within(plan).getByRole('button', { name: '设计' }));
    expect(within(plan).getByRole('radio', { name: '经典' })).toBeChecked();
  });

  it('is offered under a slide change, with the same words', async () => {
    const user = userEvent.setup();
    reply
      .mockResolvedValueOnce(
        JSON.stringify({
          summary: '标题更短。无法在此添加卡片。',
          changes: [{ slideId: 'demo-1', shapeId: 'title', text: '回顾' }],
        }),
      )
      .mockResolvedValueOnce(slides('一'));
    const { read } = renderPpt();
    pickTool('修改选中的页');
    say('美化这一页，加上配图说明');
    const changes = await screen.findByRole('region', { name: '幻灯片修改' });
    await within(changes).findByRole('checkbox', { name: '第 1 页 · 标题' });
    const offer = screen.getByRole('button', { name: '用新版式重做' });
    await user.click(offer);
    await card();
    expect(read).toHaveBeenCalledTimes(2);
    expect(request(reply.mock.calls[1][1]).request.instruction).toBe('美化这一页，加上配图说明');
    expect(screen.getByRole('group', { name: '幻灯片修改 · 未使用' })).toBeInTheDocument();
    // Made again, there is nothing left to offer.
    expect(screen.queryByRole('button', { name: '用新版式重做' })).toBeNull();
  });

  it('is offered after a change was applied, but not for a whole deck', async () => {
    const user = userEvent.setup();
    const change = JSON.stringify({
      summary: '标题更短',
      changes: [{ slideId: 'demo-1', shapeId: 'title', text: '回顾' }],
    });
    reply.mockResolvedValueOnce(change).mockResolvedValueOnce(change.replace('"回顾"', '"总结"'));
    renderPpt();
    pickTool('修改选中的页');
    say('标题更短');
    await user.click(await screen.findByRole('button', { name: '应用所选 1 项改动' }));
    await screen.findByText('已应用 1 项改动');
    expect(screen.getByRole('button', { name: '用新版式重做' })).toBeInTheDocument();
    pickTool('修改选中的页');
    say('整份统一字体');
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(2));
    await screen.findByRole('checkbox', { name: '第 1 页 · 标题' });
    expect(screen.queryByRole('button', { name: '用新版式重做' })).toBeNull();
  });

  it('shows the demo what it does', async () => {
    renderPpt({ profiles: [], activeId: '' });
    redesign('重做这一页');
    const shown = await card();
    expect(reply).not.toHaveBeenCalled();
    expect(within(shown).getByRole('heading', { name: '客户响应时间缩短到 8 小时' })).toBeVisible();
    expect(within(shown).getByText('原文中的 2 个数字都已保留')).toBeInTheDocument();
  });
});
