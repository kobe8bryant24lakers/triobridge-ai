// A card's changes can be applied as often as wanted, and there may be any number of them.
import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { Assistant } from '../src/components/assistant/Assistant';
import { complete, ModelError } from '../src/core/model-client';
import { emptyProfile, type ProfileState } from '../src/core/profile-store';
import type { ChatMessage } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';
import { createDemoBridge } from '../src/office/demo';
import type { PresentationSnapshot } from '../src/presentation/types';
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
  const bridge = createDemoBridge('powerpoint', vi.fn());
  const read = vi.spyOn(bridge.presentation!, 'read');
  const apply = vi.spyOn(bridge.presentation!, 'apply');
  render(
    <Assistant
      bridge={bridge}
      profiles={withModel}
      onChooseModel={vi.fn()}
      onSettings={vi.fn()}
      onBusyChange={vi.fn()}
    />,
  );
  return { read, apply };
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
const changesCard = () => screen.findByRole('region', { name: /^(幻灯片修改|Slide changes)$/ });
const change = (shapeId: string, more: object) => ({ slideId: 'demo-1', shapeId, ...more });
const answer = (...changes: object[]) => JSON.stringify({ summary: '改好了', changes });
const three = answer(
  change('title', { text: '回顾' }),
  change('body-1', { fontSize: 24 }),
  change('body-2', { fontSize: 24 }),
);

describe('applying a card’s changes more than once', () => {
  it('keeps the changes left out, and applies them later', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(three);
    const { read, apply } = renderPpt();
    ask('更清楚');
    const card = await changesCard();
    await user.click(await within(card).findByRole('checkbox', { name: '第 1 页 · 要点 2' }));
    await user.click(within(card).getByRole('button', { name: '应用所选 2 项改动' }));
    expect(await within(card).findByText('已应用 2 项改动')).toBeInTheDocument();
    // The list folds under one line, and nothing is ticked: no button that does nothing.
    const rest = within(card).getByText('还有 1 项没有应用');
    expect(rest.closest('details')).not.toHaveAttribute('open');
    expect(within(card).queryByRole('button', { name: /^应用所选/ })).toBeNull();
    await user.click(rest);
    const row = (name: string) => within(card).getByRole('checkbox', { name });
    expect(row('第 1 页 · 标题 已应用')).not.toBeChecked();
    expect(row('第 1 页 · 要点 1 已应用')).not.toBeChecked();
    await user.click(row('第 1 页 · 要点 2'));
    // The button is back in the footer, in place of what the last Apply did.
    expect(within(card).queryByText('已应用 2 项改动')).toBeNull();
    await user.click(within(card).getByRole('button', { name: '应用所选 1 项改动' }));
    expect(await within(card).findByText('已应用 1 项改动')).toBeInTheDocument();
    expect(within(card).getByText('再次应用…')).toBeInTheDocument();
    expect(apply).toHaveBeenCalledTimes(2);
    expect(apply.mock.calls[1][1].changes).toEqual([change('body-2', { fontSize: 24 })]);
    // The same slides as read on Send, and no second question to the model.
    expect(apply.mock.calls[1][0]).toBe(apply.mock.calls[0][0]);
    expect(read).toHaveBeenCalledTimes(1);
    expect(reply).toHaveBeenCalledTimes(1);
  });

  it('applies the same changes again, as after an undo', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(three);
    const { apply } = renderPpt();
    ask('更清楚');
    const card = await changesCard();
    await user.click(await within(card).findByRole('button', { name: '应用所选 3 项改动' }));
    await user.click(await within(card).findByText('再次应用…'));
    await user.click(within(card).getByRole('checkbox', { name: '选择全部对象改动' }));
    await user.click(within(card).getByRole('button', { name: '应用所选 3 项改动' }));
    expect(await within(card).findByText('已应用 3 项改动')).toBeInTheDocument();
    expect(apply.mock.calls[1][1].changes).toEqual(apply.mock.calls[0][1].changes);
  });

  it('compares what is ticked with the slide as the first Apply left it', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(
      answer(change('title', { text: '回顾' }), change('body-1', { top: 300 })),
    );
    renderPpt();
    ask('更清楚');
    const card = await changesCard();
    await user.click(await within(card).findByRole('checkbox', { name: '第 1 页 · 要点 1' }));
    await user.click(within(card).getByRole('button', { name: '应用所选 1 项改动' }));
    await user.click(await within(card).findByText('还有 1 项没有应用'));
    await user.click(within(card).getByRole('checkbox', { name: '第 1 页 · 要点 1' }));
    const [before, after] = [...card.querySelectorAll('.ppt-map-pair figure')];
    expect(before).toHaveTextContent('回顾');
    expect(before).not.toHaveTextContent('季度业务回顾');
    expect(after).toHaveTextContent('回顾');
  });

  it('keeps what PowerPoint didn’t take, to try again', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(three);
    const { apply } = renderPpt();
    apply.mockResolvedValueOnce({
      left: [{ slideId: 'demo-1', shapeId: 'body-1', why: 'refused' }],
      differs: [],
    });
    ask('更清楚');
    const card = await changesCard();
    await user.click(await within(card).findByRole('button', { name: '应用所选 3 项改动' }));
    expect(await within(card).findByText('已应用 2 项改动')).toBeInTheDocument();
    expect(within(card).getByText('没有应用 1 项：要点 1（PowerPoint 没有接受）')).toBeVisible();
    await user.click(within(card).getByText('还有 1 项没有应用'));
    await user.click(within(card).getByRole('checkbox', { name: '第 1 页 · 要点 1' }));
    await user.click(within(card).getByRole('button', { name: '应用所选 1 项改动' }));
    // What was said about the time before goes with it.
    expect(await within(card).findByText('已应用 1 项改动')).toBeInTheDocument();
    expect(within(card).queryByText(/^没有应用/)).toBeNull();
  });

  it('starts the next request afresh, and says the card was written', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(three).mockResolvedValueOnce(three);
    const { read } = renderPpt();
    ask('更清楚');
    await user.click(
      await within(await changesCard()).findByRole('button', { name: '应用所选 3 项改动' }),
    );
    await waitFor(() => expect(screen.queryByText('修改上面的结果')).toBeNull());
    ask('再清楚一点');
    expect(await screen.findByRole('group', { name: '幻灯片修改 · 已写入' })).toBeInTheDocument();
    expect(read).toHaveBeenCalledTimes(2);
  });

  it('says it in English', async () => {
    act(() => setUiLanguage('en'));
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(three);
    renderPpt();
    ask('Clearer');
    const card = await changesCard();
    await user.click(await within(card).findByRole('checkbox', { name: 'Slide 1 · Title' }));
    await user.click(within(card).getByRole('button', { name: 'Apply 2 selected changes' }));
    await user.click(await within(card).findByText('1 change not applied yet'));
    await user.click(within(card).getByRole('checkbox', { name: 'Slide 1 · Title' }));
    await user.click(within(card).getByRole('button', { name: 'Apply 1 selected change' }));
    expect(await within(card).findByText('Apply again…')).toBeInTheDocument();
    await user.click(within(card).getByText('Apply again…'));
    expect(
      within(card).getByRole('checkbox', { name: 'Slide 1 · Title Applied' }),
    ).not.toBeChecked();
  });
});

describe('the list of changes', () => {
  it('puts a short value on one line, in words, and shows a color', async () => {
    reply.mockResolvedValueOnce(
      answer(
        change('title', { text: '回顾', bold: false, alignment: 'Center', fontColor: '#2447a8' }),
      ),
    );
    renderPpt();
    ask('更清楚');
    const card = await changesCard();
    await within(card).findByRole('button', { name: '应用所选 1 项改动' });
    const value = (label: string) =>
      within(card).getByText(label, { selector: 'dt' }).parentElement!;
    expect(value('加粗')).toHaveTextContent('加粗是否');
    expect(value('段落对齐')).toHaveTextContent('段落对齐左对齐居中');
    expect(value('文字颜色')).toHaveTextContent('文字颜色#333333#2447A8');
    expect(value('文字颜色').querySelectorAll('.change-swatch')[1]).toHaveStyle({
      backgroundColor: '#2447A8',
    });
    for (const label of ['加粗', '段落对齐', '文字颜色'])
      expect(value(label)).toHaveClass('change-value');
    expect(value('文字')).not.toHaveClass('change-value');
  });

  it('says how many there are once: in the header and on the button', async () => {
    reply.mockResolvedValueOnce(three);
    renderPpt();
    ask('更清楚');
    const card = await changesCard();
    await within(card).findByRole('button', { name: '应用所选 3 项改动' });
    expect(
      within(card)
        .getAllByText(/3 [个项]/)
        .map((found) => found.textContent),
    ).toEqual(['3 项改动', '应用所选 3 项改动']);
  });
});

describe('a change that can’t be made', () => {
  it('is named, and doesn’t stop the others', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(
      answer(change('title', { text: '回顾' }), change('body-1', { left: 5000 })),
    );
    const { apply } = renderPpt();
    ask('更清楚');
    const card = await changesCard();
    await user.click(await within(card).findByText('有 1 项改动做不到，已略过'));
    expect(
      within(card).getByText('要点 1：改动会使对象超出页面，请调整位置或大小。'),
    ).toBeVisible();
    await user.click(within(card).getByRole('button', { name: '应用所选 1 项改动' }));
    expect(await within(card).findByText('已应用 1 项改动')).toBeInTheDocument();
    expect(apply.mock.calls[0][1].changes).toEqual([change('title', { text: '回顾' })]);
  });
});

describe('a reply longer than the model writes at once', () => {
  const cutAfter = (text: string, last: string) =>
    new ModelError(
      '模型输出被长度限制截断，请缩短任务或调整服务端输出上限后重试。',
      'response',
      undefined,
      false,
      text.slice(0, text.indexOf(last)),
    );

  it('is one list, as if it had come at once', async () => {
    const user = userEvent.setup();
    const { apply } = renderPpt();
    let finish = (_rest: string) => {};
    reply.mockRejectedValueOnce(cutAfter(three, '"body-2"'));
    reply.mockReturnValueOnce(new Promise((resolve) => (finish = resolve)));
    ask('更清楚');
    const card = await changesCard();
    await within(card).findByText('正在生成已有页面的编辑方案，已收到 2 项改动');
    finish(answer(change('body-2', { fontSize: 24 })));
    await user.click(await within(card).findByRole('button', { name: '应用所选 3 项改动' }));
    expect(await within(card).findByText('已应用 3 项改动')).toBeInTheDocument();
    expect(apply.mock.calls[0][1].changes).toEqual(JSON.parse(three).changes);
  });

  it('is shown as far as it came, with a note, when the model gets no further', async () => {
    const user = userEvent.setup();
    reply.mockRejectedValue(cutAfter(three, '"body-2"'));
    renderPpt();
    ask('更清楚');
    const card = await changesCard();
    const button = await within(card).findByRole('button', { name: '应用所选 2 项改动' });
    const note = /^模型没有写完，这里只有已收到的改动。/;
    expect(within(card).getByText(note)).toBeVisible();
    await user.click(button);
    expect(await within(card).findByText('已应用 2 项改动')).toBeInTheDocument();
    expect(within(card).queryByText(note)).toBeNull();
  });
});

/** A deck too large for one request, and a model that changes the first box of every slide. */
function largeDeck(slides = 40): PresentationSnapshot {
  const ids = Array.from({ length: slides }, (_, i) => `s${i + 1}`);
  return {
    scope: 'all',
    slideIds: ids,
    selectedShapeIds: [],
    size: { width: 960, height: 540 },
    skipped: 0,
    slides: ids.map((id, index) => ({
      id,
      index,
      title: `第 ${index + 1} 页`,
      shapes: Array.from({ length: 12 }, (_, n) => ({
        id: `b${n + 1}`,
        name: `文本框 ${n + 1}`,
        type: 'TextBox',
        left: 20,
        top: 20,
        width: 200,
        height: 30,
        text: '字'.repeat(60),
        role: 'body' as const,
        font: { name: 'Arial', size: 18, color: '#333333', bold: false },
        alignment: 'Left',
      })),
    })),
  };
}
const requestOf = (messages: ChatMessage[]) =>
  JSON.parse(String(messages.find((message) => message.role === 'user')!.content)).request;
const firstBoxes = (messages: ChatMessage[], fontSize = 24) =>
  JSON.stringify({
    summary: '统一字号',
    changes: requestOf(messages).presentation.slides.map(({ id }: { id: string }) => ({
      slideId: id,
      shapeId: 'b1',
      fontSize,
    })),
  });

describe('a whole deck', () => {
  it('goes to the model in parts, and is one list with one Apply', async () => {
    const user = userEvent.setup();
    const { read, apply } = renderPpt();
    read.mockResolvedValue(largeDeck());
    apply.mockResolvedValue({ left: [], differs: [] });
    const waits: string[] = [];
    reply.mockImplementation(async (_model, messages) => {
      waits.push(document.querySelector('.waiting__label')?.textContent ?? '');
      return firstBoxes(messages);
    });
    ask('把整份演示稿的正文统一成 24 磅');
    const card = await changesCard();
    const button = await within(card).findByRole('button', { name: '应用所选 40 项改动' });
    const asked = reply.mock.calls.map(([, messages]) => requestOf(messages));
    expect(asked.length).toBeGreaterThan(3);
    expect(asked.flatMap(({ presentation }) => presentation.slideIds)).toEqual(
      largeDeck().slideIds,
    );
    // Later parts know how the first was done, and the wait says where it is.
    expect(asked[0].earlier).toBeUndefined();
    expect(asked[1].earlier.summary).toBe('统一字号');
    expect(waits[1]).toMatch(/^正在处理第 \d+–\d+ 页（共 40 页）$/);
    expect(within(card).getAllByText('统一字号')).toHaveLength(1);
    await user.click(button);
    expect(await within(card).findByText('已应用 40 项改动')).toBeInTheDocument();
    expect(apply).toHaveBeenCalledTimes(1);
  });

  it('goes on from the part that failed', async () => {
    const user = userEvent.setup();
    const { read } = renderPpt();
    read.mockResolvedValue(largeDeck());
    let fails = true;
    reply.mockImplementation(async (_model, messages) => {
      if (fails && requestOf(messages).presentation.slideIds.includes('s20')) {
        fails = false;
        throw new Error('网络中断');
      }
      return firstBoxes(messages);
    });
    ask('把整份演示稿的正文统一成 24 磅');
    const card = await changesCard();
    const failedAt = await waitFor(() => {
      expect(within(card).getByRole('button', { name: '重试' })).toBeEnabled();
      return reply.mock.calls.length;
    });
    expect(within(card).queryByRole('button', { name: /^应用所选/ })).toBeNull();
    await user.click(within(card).getByRole('button', { name: '重试' }));
    await within(card).findByRole('button', { name: '应用所选 40 项改动' });
    // The parts that were done aren't asked for again.
    const again = requestOf(reply.mock.calls[failedAt][1]);
    expect(again.presentation.slideIds).toContain('s20');
    expect(again.presentation.slideIds).not.toContain('s1');
    expect(again.earlier.summary).toBe('统一字号');
  });

  it('takes a reply in parts too, each with its own changes', async () => {
    const { read } = renderPpt();
    read.mockResolvedValue(largeDeck());
    reply.mockImplementation(async (_model, messages) => firstBoxes(messages));
    ask('把整份演示稿的正文统一成 24 磅');
    const card = await changesCard();
    await within(card).findByRole('button', { name: '应用所选 40 项改动' });
    const parts = reply.mock.calls.length;
    reply.mockClear();
    reply.mockImplementation(async (_model, messages) => firstBoxes(messages, 28));
    say('改成 28 磅');
    await waitFor(() => expect(within(card).getAllByText('28 磅').length).toBeGreaterThan(30));
    expect(reply).toHaveBeenCalledTimes(parts);
    const [, messages] = reply.mock.calls[1];
    const draft = JSON.parse(String(messages[messages.length - 2].content));
    const ids = requestOf(messages).presentation.slideIds;
    expect(draft.changes.map(({ slideId }: { slideId: string }) => slideId)).toEqual(ids);
  });
});
