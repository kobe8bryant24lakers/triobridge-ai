// With objects selected on a slide, a slide change is about them and nothing else.
import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { Assistant } from '../src/components/assistant/Assistant';
import { complete } from '../src/core/model-client';
import { emptyProfile, type ProfileState } from '../src/core/profile-store';
import type { ChatMessage } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';
import { createDemoBridge } from '../src/office/demo';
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
function renderPpt() {
  const bridge = createDemoBridge('powerpoint', vi.fn(), 'objects');
  const access = bridge.presentation!;
  const read = vi.spyOn(access, 'read');
  const apply = vi.spyOn(access, 'apply');
  render(
    <Assistant
      bridge={bridge}
      profiles={withModel}
      onChooseModel={vi.fn()}
      onSettings={vi.fn()}
      onBusyChange={vi.fn()}
      demoScenario="objects"
    />,
  );
  return { access, read, apply };
}
function say(text: string) {
  const box = screen.getByRole('textbox', { name: /^(输入要求|Your request)$/ });
  fireEvent.change(box, { target: { value: text } });
  fireEvent.keyDown(box, { key: 'Enter' });
}
/** A new request with 修改选中的页, chosen in "+". */
function ask(text: string) {
  pickTool('(修改选中的页|Change selected slides)');
  say(text);
}
const card = () => screen.findByRole('region', { name: /^(幻灯片修改|Slide changes)$/ });
const change = (shapeId: string, more: object) => ({ slideId: 'demo-1', shapeId, ...more });
const boxes = ['body-1', 'body-2', 'body-3'];
const blue = (...more: object[]) =>
  JSON.stringify({
    summary: '三个框改为蓝底白字',
    changes: [
      ...boxes.map((id) => change(id, { fillColor: '#2447A8', fontColor: '#FFFFFF' })),
      ...more,
    ],
  });
const system = (call: number) => String((reply.mock.calls[call][1] as ChatMessage[])[0].content);
const messages = () => [...document.querySelectorAll<HTMLElement>('.assistant-message')];

describe('a slide change with objects selected', () => {
  it('is about them: said in the message, told to the model, and kept to in the card', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(blue(change('title', { text: '不该改' })));
    const { access, apply } = renderPpt();
    ask('改成蓝色，文字用白色');
    const found = await card();
    expect(within(messages()[0]).getByText('选中的 3 个对象 · 第 1 页')).toBeInTheDocument();
    expect(system(0)).toContain('选中了 3 个对象');
    const button = await within(found).findByRole('button', { name: '应用所选 3 项改动' });
    expect(
      within(found).getByText('只改选中的 3 个对象，没有采用对其他内容的 1 项改动。'),
    ).toBeVisible();
    expect(within(found).queryByRole('checkbox', { name: /标题/ })).toBeNull();
    expect(within(found).getAllByText('填充颜色')).toHaveLength(3);
    await user.click(button);
    expect(await within(found).findByText('已应用 3 项改动')).toBeInTheDocument();
    expect(apply.mock.calls[0][1].changes.map(({ shapeId }) => shapeId)).toEqual(boxes);
    const { slides } = await access.read('selected');
    expect(slides[0].shapes.map(({ fill }) => fill)).toEqual(['none', ...Array(3).fill('#2447A8')]);
  });

  it('says no color and a mixed one in words', async () => {
    reply.mockResolvedValueOnce(
      JSON.stringify({
        summary: '去掉填充，加边框',
        changes: [change('body-1', { fillColor: 'none', lineColor: '#2447A8' })],
      }),
    );
    const { access, read } = renderPpt();
    const real = await access.read('selected');
    real.slides[0].shapes[1].line = null;
    read.mockResolvedValueOnce(real);
    ask('去掉填充，加个蓝色边框');
    const found = await card();
    await within(found).findByRole('button', { name: '应用所选 1 项改动' });
    const value = (label: string) =>
      within(found).getByText(label, { selector: 'dt' }).parentElement!;
    expect(value('填充颜色')).toHaveTextContent('填充颜色#F3F6FC无');
    expect(value('边框颜色')).toHaveTextContent('边框颜色其他样式#2447A8');
  });

  it('can be sent for the whole slide with one click', async () => {
    const user = userEvent.setup();
    reply
      .mockResolvedValueOnce(blue())
      .mockResolvedValueOnce(
        JSON.stringify({ summary: '标题也改了', changes: [change('title', { text: '回顾' })] }),
      );
    renderPpt();
    ask('改得更醒目');
    await within(await card()).findByRole('button', { name: '应用所选 3 项改动' });
    expect(within(await card()).getByText('只改选中的 3 个对象。')).toBeVisible();
    await user.click(screen.getByRole('button', { name: '改整页' }));
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(2));
    const again = messages()[1];
    expect(within(again).getByText('改得更醒目')).toBeInTheDocument();
    expect(within(again).getByText('选中的 1 页 · 4 个对象')).toBeInTheDocument();
    expect(system(1)).not.toContain('只能包含这些对象');
    const second = await card();
    expect(await within(second).findByRole('checkbox', { name: '第 1 页 · 标题' })).toBeChecked();
    expect(within(second).queryByText(/^只改选中的/)).toBeNull();
    // It is about the slide now: there is nothing wider to offer.
    expect(screen.queryByRole('button', { name: '改整页' })).toBeNull();
  });

  it('is about the slide when the words say so', async () => {
    reply.mockResolvedValueOnce(blue());
    renderPpt();
    ask('把这页的背景留白，整页字号统一');
    await within(await card()).findByRole('button', { name: '应用所选 3 项改动' });
    expect(within(messages()[0]).getByText('选中的 1 页 · 4 个对象')).toBeInTheDocument();
    expect(system(0)).not.toContain('只能包含这些对象');
  });

  it('keeps to them in a reply', async () => {
    reply
      .mockResolvedValueOnce(blue())
      .mockResolvedValueOnce(blue(change('title', { bold: false })));
    renderPpt();
    ask('改成蓝色');
    await within(await card()).findByRole('button', { name: '应用所选 3 项改动' });
    say('深一点');
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(2));
    expect(system(1)).toContain('选中了 3 个对象');
    expect(
      await within(await card()).findByText('只改选中的 3 个对象，没有采用对其他内容的 1 项改动。'),
    ).toBeVisible();
  });

  it('asks the model about a background, which is theirs and not the page’s', async () => {
    reply.mockResolvedValueOnce(blue());
    const { read } = renderPpt();
    ask('背景改成蓝色');
    const found = await card();
    await within(found).findByRole('button', { name: '应用所选 3 项改动' });
    expect(reply).toHaveBeenCalledTimes(1);
    expect(read).toHaveBeenCalledTimes(1);
    expect(within(found).queryByText(/页面背景/)).toBeNull();
  });

  it('says when none of it was for them', async () => {
    reply.mockResolvedValueOnce(
      JSON.stringify({
        summary: '标题不在选中的对象里，没有修改。',
        changes: [change('title', { text: '回顾' })],
      }),
    );
    renderPpt();
    ask('标题短一点');
    const found = await card();
    expect(
      await within(found).findByText('只改选中的 3 个对象，没有采用对其他内容的 1 项改动。'),
    ).toBeVisible();
    expect(within(found).queryByRole('button', { name: /^应用所选/ })).toBeNull();
    // The summary is there already: the note under it doesn't say it again.
    expect(within(found).getByText('没有需要应用的改动。')).toBeVisible();
    expect(within(found).getAllByText(/标题不在选中的对象里/)).toHaveLength(1);
    expect(screen.getByRole('button', { name: '改整页' })).toBeEnabled();
  });

  it('says it in English, for one object too', async () => {
    act(() => setUiLanguage('en'));
    reply.mockResolvedValueOnce(blue(change('title', { text: 'No' })));
    const { access, read } = renderPpt();
    const real = await access.read('selected');
    read.mockResolvedValueOnce({ ...real, selectedShapeIds: ['body-2'] });
    ask('Make it blue');
    const found = await card();
    expect(within(messages()[0]).getByText('1 selected object · slide 1')).toBeInTheDocument();
    expect(
      await within(found).findByText(
        'Only the 1 selected object. 3 changes to anything else were left out.',
      ),
    ).toBeVisible();
    expect(within(found).getByRole('button', { name: 'Apply 1 selected change' })).toBeEnabled();
    expect(screen.getByRole('button', { name: 'Change the whole slide' })).toBeEnabled();
  });
});

describe('More tools › slide tools with objects selected', () => {
  it('has a box to keep to them, ticked', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValue(blue(change('title', { text: '回顾' })));
    renderPpt();
    await user.click(screen.getByRole('button', { name: '添加内容' }));
    await user.click(screen.getByRole('menuitem', { name: '更多工具…' }));
    const tools = screen.getByRole('region', { name: '更多工具' });
    await user.click(within(tools).getByRole('button', { name: '读取页面与对象' }));
    const keep = await within(tools).findByRole('checkbox', { name: '只改选中的 3 个对象' });
    expect(keep).toBeChecked();
    fireEvent.change(within(tools).getByLabelText('编辑要求'), {
      target: { value: '这页改成蓝色' },
    });
    const generate = within(tools).getByRole('button', { name: '生成局部修改方案' });
    await user.click(generate);
    // The box rules, not the words.
    expect(await within(tools).findByText('3 个对象')).toBeInTheDocument();
    expect(within(tools).getByText(/没有采用对其他内容的 1 项改动/)).toBeVisible();
    expect(system(0)).toContain('选中了 3 个对象');
    await user.click(keep);
    await user.click(generate);
    expect(await within(tools).findByText('4 个对象')).toBeInTheDocument();
    expect(system(1)).not.toContain('只能包含这些对象');
    // The whole deck has no selected objects to keep to.
    await user.selectOptions(within(tools).getByRole('combobox', { name: '页面范围' }), 'all');
    await user.click(within(tools).getByRole('button', { name: '重新读取页面' }));
    await waitFor(() =>
      expect(within(tools).queryByRole('checkbox', { name: /只改选中的/ })).toBeNull(),
    );
  });
});
