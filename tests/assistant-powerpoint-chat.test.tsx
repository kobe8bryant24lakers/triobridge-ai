import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { Assistant } from '../src/components/assistant/Assistant';
import { complete, ModelError } from '../src/core/model-client';
import { emptyProfile, type ProfileState } from '../src/core/profile-store';
import type { ChatMessage } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';
import type { DemoScenario } from '../src/office/complex-samples';
import { createDemoBridge } from '../src/office/demo';

vi.mock('../src/core/model-client', async (original) => ({
  ...(await original<typeof import('../src/core/model-client')>()),
  complete: vi.fn(),
}));
const reply = vi.mocked(complete);

beforeEach(() => {
  act(() => setUiLanguage('zh-CN'));
  localStorage.clear();
  reply.mockReset();
});

const profile = { ...emptyProfile(), name: '测试模型', model: 'm', baseUrl: 'https://x.test/v1' };
const withModel: ProfileState = { profiles: [profile], activeId: profile.id };

function renderPpt({
  auto = false,
  profiles = withModel,
  sample = 'basic' as DemoScenario,
}: { auto?: boolean; profiles?: ProfileState; sample?: DemoScenario } = {}) {
  if (auto) localStorage.setItem('triobridge.edit-mode.v1', 'auto');
  const onWrite = vi.fn();
  const bridge = createDemoBridge('powerpoint', onWrite, sample);
  const access = bridge.presentation!;
  const apply = vi.spyOn(access, 'apply');
  const insert = vi.spyOn(access, 'insert');
  const onSettings = vi.fn();
  render(
    <Assistant
      bridge={bridge}
      profiles={profiles}
      onChooseModel={vi.fn()}
      onSettings={onSettings}
      onBusyChange={vi.fn()}
    />,
  );
  /** The text of an object of the deck, as it is now. */
  const textOf = async (slide: number, object = 'title') =>
    (await access.read('all')).slides[slide - 1].shapes.find(({ id }) => id === object)!.text;
  return { access, apply, insert, onSettings, textOf, user: userEvent.setup() };
}
const box = () => screen.getByRole('textbox', { name: /^(输入要求|Your request)$/ });
function say(text: string) {
  fireEvent.change(box(), { target: { value: text } });
  fireEvent.keyDown(box(), { key: 'Enter' });
}
const answer = (value: object) => reply.mockResolvedValueOnce(JSON.stringify(value));
const title = (slide: number, text: string) => ({ op: 'set', slide, object: 'title', text });
/** The assistant's answers so far, the latest last. */
const answers = () => screen.getAllByRole('region', { name: /^(回答|Answer)$/ });
const latest = () => answers().slice(-1)[0];
const idle = () => waitFor(() => expect(latest()).toHaveAttribute('aria-busy', 'false'));
const button = (name: string | RegExp) => within(latest()).queryByRole('button', { name });
const asked = (call: number): ChatMessage[] => reply.mock.calls[call][1];

describe('a change in Ask first', () => {
  it('is a list to choose from, and one click applies it', async () => {
    answer({ say: '标题改成了结论。', changes: [title(1, '响应更快'), title(2, '挑战')] });
    const { apply, textOf, user } = renderPpt();
    say('标题短一点');
    expect(await screen.findByText('标题改成了结论。')).toBeInTheDocument();
    const proposal = within(latest()).getByRole('group', { name: '准备这样改' });
    const lines = within(proposal).getAllByRole('checkbox');
    expect(lines.map((line) => line.closest('label')!.textContent)).toEqual([
      '第 1 页：1 个对象的文字',
      '第 2 页：1 个对象的文字',
    ]);
    // What it had and what it gets can be looked at first.
    await user.click(within(proposal).getAllByText('查看改动')[0]);
    expect(within(proposal).getByText('季度业务回顾', { selector: 'del' })).toBeVisible();
    expect(within(proposal).getByText('响应更快', { selector: 'ins' })).toBeVisible();
    expect(apply).not.toHaveBeenCalled();
    await user.click(lines[1]);
    await user.click(button('应用 1 项改动')!);
    await waitFor(() => expect(apply).toHaveBeenCalledTimes(1));
    await idle();
    expect(await textOf(1)).toBe('响应更快');
    expect(await textOf(2)).toBe('增长与挑战');
    expect(within(latest()).queryByRole('group', { name: '准备这样改' })).toBeNull();
    expect(within(latest()).getByText('第 1 页：1 个对象的文字')).toBeInTheDocument();
    expect(button('撤销')).toBeEnabled();
  });

  it('can be turned down', async () => {
    answer({ say: '标题改成了结论。', changes: [title(1, '响应更快')] });
    const { apply, user } = renderPpt();
    say('标题短一点');
    await screen.findByRole('group', { name: '准备这样改' });
    await user.click(button('放弃')!);
    expect(within(latest()).getByText('没有应用这些改动。')).toBeInTheDocument();
    expect(button(/^应用/)).toBeNull();
    expect(apply).not.toHaveBeenCalled();
  });

  it('is applied by a yes in words, as it is ticked', async () => {
    answer({ say: '标题改成了结论。', changes: [title(1, '响应更快'), title(2, '挑战')] });
    const { apply, textOf, user } = renderPpt();
    say('标题短一点');
    const proposal = await screen.findByRole('group', { name: '准备这样改' });
    expect(box()).toHaveAttribute('placeholder', '回复“好”就应用，也可以说要改哪里');
    await user.click(within(proposal).getAllByRole('checkbox')[1]);
    say('好的，就这样改');
    await waitFor(async () => expect(await textOf(1)).toBe('响应更快'));
    await idle();
    expect(await textOf(2)).toBe('增长与挑战');
    expect(apply).toHaveBeenCalledTimes(1);
    // The model isn't asked again, and the answer is the same one, below both messages.
    expect(reply).toHaveBeenCalledTimes(1);
    expect(answers()).toHaveLength(1);
    expect(screen.getByText('好的，就这样改')).toBeInTheDocument();
    expect(box()).toHaveValue('');
    expect(box()).not.toHaveAttribute('placeholder', '回复“好”就应用，也可以说要改哪里');
  });

  it('is let go by a no in words', async () => {
    answer({ say: '标题改成了结论。', changes: [title(1, '响应更快')] });
    const { apply } = renderPpt();
    say('标题短一点');
    await screen.findByRole('group', { name: '准备这样改' });
    say('算了，不改了');
    expect(await within(latest()).findByText('没有应用这些改动。')).toBeInTheDocument();
    expect(screen.getByText('算了，不改了')).toBeInTheDocument();
    expect(reply).toHaveBeenCalledTimes(1);
    expect(apply).not.toHaveBeenCalled();
  });

  it('is known to the model when something is to be different, and gives way to the new one', async () => {
    answer({ say: '标题改成了结论。', changes: [title(1, '响应更快')] });
    answer({ say: '标题以增长开头。', changes: [title(1, '增长更快')] });
    const { textOf, user } = renderPpt();
    say('标题短一点');
    await screen.findByRole('group', { name: '准备这样改' });
    say('好，不过要说增长');
    await screen.findByText('标题以增长开头。');
    await idle();
    const [, , before] = asked(1);
    expect(before.content).toContain('[Proposed, not applied: [{"op":"set","slide":1');
    expect(before.content).toContain('响应更快');
    expect(before.content).not.toContain('No changes were made');
    // Only the new changes wait.
    expect(screen.getAllByRole('group', { name: '准备这样改' })).toHaveLength(1);
    expect(within(answers()[0]).getByText('没有应用这些改动。')).toBeInTheDocument();
    await user.click(button('应用 1 项改动')!);
    await waitFor(async () => expect(await textOf(1)).toBe('增长更快'));
  });

  it('still waits after a question about it', async () => {
    answer({ say: '标题改成了结论。', changes: [title(1, '响应更快')] });
    answer({ say: '因为第 1 页讲的是响应速度。', changes: [] });
    const { textOf, user } = renderPpt();
    say('标题短一点');
    await screen.findByRole('group', { name: '准备这样改' });
    say('为什么这样改？');
    await screen.findByText('因为第 1 页讲的是响应速度。');
    await idle();
    const [first] = answers();
    await user.click(within(first).getByRole('button', { name: '应用 1 项改动' }));
    await waitFor(async () => expect(await textOf(1)).toBe('响应更快'));
  });

  it('can be the last one that asks', async () => {
    answer({ say: '标题改成了结论。', changes: [title(1, '响应更快')] });
    answer({ say: '又短了一点。', changes: [title(1, '更快')] });
    const { textOf, user } = renderPpt();
    say('标题短一点');
    await screen.findByRole('group', { name: '准备这样改' });
    await user.click(button('应用，以后不再问')!);
    await waitFor(async () => expect(await textOf(1)).toBe('响应更快'));
    expect(screen.getByRole('button', { name: '修改方式：自动编辑' })).toBeInTheDocument();
    expect(localStorage.getItem('triobridge.edit-mode.v1')).toBe('auto');
    await idle();
    say('再短一点');
    await waitFor(async () => expect(await textOf(1)).toBe('更快'));
  });
});

describe('the thought process', () => {
  const thoughts = () => within(latest()).getByRole('button', { name: /^思考过程/ });
  const steps = () =>
    within(within(latest()).getByRole('list', { name: '思考过程' }))
      .getAllByRole('listitem')
      .map((step) => step.textContent);

  it('is there while it works, and folds into one line afterwards', async () => {
    let go = (_value: string) => {};
    reply.mockImplementationOnce(() => new Promise((resolve) => (go = resolve)));
    const { user } = renderPpt({ auto: true });
    say('标题短一点');
    await waitFor(() => expect(thoughts()).toHaveAttribute('aria-expanded', 'true'));
    expect(steps()).toEqual(['读了 3 页，选中的是第 1 页']);
    go(
      JSON.stringify({
        think: '第 1 页的标题只是个名称，换成结论更清楚。',
        say: '标题改成了结论。',
        changes: [title(1, '响应更快')],
      }),
    );
    await screen.findByText('标题改成了结论。');
    await idle();
    expect(thoughts()).toHaveAttribute('aria-expanded', 'false');
    expect(thoughts()).toHaveTextContent('思考过程 · 1 秒');
    expect(screen.queryByText(/换成结论更清楚/)).toBeNull();
    await user.click(thoughts());
    expect(steps()).toEqual([
      '读了 3 页，选中的是第 1 页',
      '思考了 1 秒第 1 页的标题只是个名称，换成结论更清楚。',
      '做了 1 项改动，检查结果没有发现问题',
    ]);
  });

  it('stays open or closed as the person left it', async () => {
    let go = (_value: string) => {};
    reply.mockImplementationOnce(() => new Promise((resolve) => (go = resolve)));
    const { user } = renderPpt({ auto: true });
    say('标题短一点');
    await waitFor(() => expect(thoughts()).toHaveAttribute('aria-expanded', 'true'));
    await user.click(thoughts());
    expect(thoughts()).toHaveAttribute('aria-expanded', 'false');
    await user.click(thoughts());
    go(JSON.stringify({ think: '好。', say: '看过了。', changes: [] }));
    await screen.findByText('看过了。');
    await idle();
    expect(thoughts()).toHaveAttribute('aria-expanded', 'true');
  });
});

describe('Auto-edit', () => {
  it('only proposes changes when it was asked a question', async () => {
    answer({ say: '第 1 页的标题太笼统。', changes: [title(1, '响应更快')] });
    const { apply, textOf, user } = renderPpt({ auto: true });
    say('哪一页的标题不清楚？');
    const proposal = await screen.findByRole('group', { name: '要这样改吗？' });
    expect(within(proposal).getByText(/你问的是问题，所以没有直接改/)).toBeInTheDocument();
    expect(apply).not.toHaveBeenCalled();
    // It is on already.
    expect(button('应用，以后不再问')).toBeNull();
    await user.click(button('应用 1 项改动')!);
    await waitFor(async () => expect(await textOf(1)).toBe('响应更快'));
  });

  it('asks first when hardly a slide would stay, though nobody asked for that', async () => {
    const one = { title: '经营回顾', layout: 'statement', subtitle: '一句话说完' };
    const all = { say: '合成了一页。', changes: [{ op: 'rebuild', slides: 'all', as: [one] }] };
    [all, all].forEach(answer);
    const { access, insert, user } = renderPpt({ auto: true });
    await access.insert('', 6, await access.prepareInsert());
    insert.mockClear();
    say('让这份稿子更有说服力');
    const proposal = await screen.findByRole('group', { name: '要这样改吗？' });
    expect(
      within(proposal).getByText(/^这样改后，9 页会只剩 1 页，所以还没有改/),
    ).toBeInTheDocument();
    expect(insert).not.toHaveBeenCalled();
    expect(button('应用，以后不再问')).toBeNull();
    await user.click(button('应用 1 项改动')!);
    await waitFor(async () => expect((await access.read('all')).slides).toHaveLength(1));
    expect(within(latest()).queryByText(/会只剩/)).toBeNull();
  });

  it('asks first when a slide would go that nobody asked to delete', async () => {
    const all = { say: '副标题删掉了。', changes: [{ op: 'delete', slides: [1] }] };
    [all, all].forEach(answer);
    const { access } = renderPpt({ auto: true });
    say('第 1 页的副标题删掉');
    const proposal = await screen.findByRole('group', { name: '要这样改吗？' });
    expect(
      within(proposal).getByText(
        '这样会删掉第 1 页，而你没有这样要求，所以还没有改。确定要删就点“应用”。',
      ),
    ).toBeInTheDocument();
    expect((await access.read('all')).slides).toHaveLength(3);
    say('不用');
    expect(await within(latest()).findByText('没有应用这些改动。')).toBeInTheDocument();
    expect(within(latest()).queryByText(/这样会删掉/)).toBeNull();
  });

  it('copies slides, puts texts on them and takes objects off, all the way to PowerPoint', async () => {
    answer({ say: '复制好了。', changes: [{ op: 'duplicate', slide: 1, after: 'end' }] });
    answer({
      say: '页码加好了。',
      changes: [{ op: 'text', slides: 'all', text: '{page}', place: 'bottom right' }],
    });
    answer({
      say: '删掉了。',
      changes: [{ op: 'remove', slide: 2, objects: ['body-1', 'photo'] }],
    });
    const { access } = renderPpt({ auto: true });
    const slides = async () => (await access.read('all')).slides;
    say('第 1 页复制一份放到最后');
    await waitFor(async () => expect(await slides()).toHaveLength(4));
    await idle();
    say('每页右下角加上页码');
    await waitFor(async () =>
      expect((await slides()).map(({ shapes }) => shapes.slice(-1)[0].text)).toEqual([
        '1',
        '2',
        '3',
        '4',
      ]),
    );
    expect(await within(latest()).findByText(/全部 4 页：加上文字“1”等/)).toBeInTheDocument();
    await idle();
    say('去掉第 2 页的第一个要点');
    await waitFor(async () => expect((await slides())[1].shapes[1].text).toBe(''));
  });

  it('asks first when it still isn’t what was asked for', async () => {
    const two = { say: '合成了一页。', changes: [title(1, '回顾与挑战')] };
    [two, { ...two, say: '已经合成一页。' }].forEach(answer);
    const { textOf, user } = renderPpt({ auto: true });
    say('把第 1 页和第 2 页合成一页');
    const proposal = await screen.findByRole('group', { name: '要这样改吗？' });
    expect(
      within(proposal).getByText(
        '这样改可能不是你要的：这几页还没有合在一起。所以还没有改，合适就点“应用”。',
      ),
    ).toBeInTheDocument();
    expect(await textOf(1)).toBe('季度业务回顾');
    await user.click(button('放弃')!);
    expect(within(latest()).queryByText(/可能不是你要的/)).toBeNull();
  });

  it('answers thanks without the model, and says nothing of slides it didn’t read', async () => {
    renderPpt({ auto: true });
    say('好的，谢谢！');
    expect(await screen.findByText('不客气。还要改什么，接着说就行。')).toBeInTheDocument();
    expect(reply).not.toHaveBeenCalled();
    expect(screen.queryByText(/整份演示稿|3 页/)).toBeNull();
  });

  it('makes the changes without a click, and takes them back with one', async () => {
    answer({ say: '标题改成了结论。', changes: [title(1, '响应更快')] });
    const { textOf, user } = renderPpt({ auto: true });
    say('标题短一点');
    await waitFor(async () => expect(await textOf(1)).toBe('响应更快'));
    await idle();
    expect(screen.queryByRole('group', { name: '准备这样改' })).toBeNull();
    // The message says what was read: the whole deck, and what was selected in it.
    expect(screen.getByText('3 页 · 选中第 1 页')).toBeInTheDocument();
    await user.click(button('撤销')!);
    expect(await within(latest()).findByText('已撤销，页面和之前一样。')).toBeInTheDocument();
    expect(await textOf(1)).toBe('季度业务回顾');
    expect(button('撤销')).toBeNull();
  });

  it('goes on in steps until all is done, and says what each one did', async () => {
    answer({ say: '先改第 1 页。', changes: [title(1, '响应更快')], more: '第 2 页' });
    answer({ say: '第 2 页也改好了。', changes: [title(2, '挑战')] });
    const { textOf, user } = renderPpt({ auto: true });
    say('所有标题都短一点');
    await waitFor(async () => expect(await textOf(2)).toBe('挑战'));
    await idle();
    expect(within(latest()).getByText('先改第 1 页。')).toBeInTheDocument();
    expect(within(latest()).getByText('第 2 页也改好了。')).toBeInTheDocument();
    // One Undo for the request, whatever it took.
    await user.click(button('撤销')!);
    await within(latest()).findByText('已撤销，页面和之前一样。');
    expect([await textOf(1), await textOf(2)]).toEqual(['季度业务回顾', '增长与挑战']);
  });

  it('makes a whole deck by itself, and puts it into the presentation', async () => {
    const pages = ['封面', '营收', '下一步'];
    answer({ say: '做一份 3 页的新演示稿。', changes: [{ op: 'deck', pages: 3, brief: '季度' }] });
    reply
      .mockResolvedValueOnce(
        JSON.stringify({
          title: '季度汇报',
          slides: pages.map((one, i) => ({
            title: one,
            layout: ['cover', 'bullets', 'closing'][i],
            points: i === 1 ? ['要点'] : [],
            sources: [],
          })),
        }),
      )
      .mockResolvedValueOnce(
        JSON.stringify({
          title: '季度汇报',
          slides: pages.map((one, i) => ({
            title: one,
            layout: ['cover', 'bullets', 'closing'][i],
            ...(i === 1 && { bullets: ['要点'] }),
            notes: '',
            sources: [],
          })),
        }),
      );
    const { insert, user } = renderPpt({ auto: true });
    say('做一份 3 页的季度汇报');
    await waitFor(() => expect(insert).toHaveBeenCalledTimes(1), { timeout: 4000 });
    expect(insert.mock.calls[0][1]).toBe(3);
    await idle();
    expect(within(latest()).getByText('第 3 页后新增 3 页')).toBeInTheDocument();
    // Its pages are shown as pictures, and one at a time as large as there is room.
    const second = within(latest()).getByRole('button', { name: '第 2 页：营收' });
    expect(second).toHaveAttribute('aria-expanded', 'false');
    await user.click(second);
    expect(second).toHaveAttribute('aria-expanded', 'true');
    await user.click(within(latest()).getByRole('button', { name: '第 1 页：封面' }));
    expect(second).toHaveAttribute('aria-expanded', 'false');
    expect(screen.queryByRole('region', { name: '页面规划' })).toBeNull();
  });
});

describe('the conversation', () => {
  it('knows what was said and done before, and what was undone', async () => {
    answer({ say: '标题改成了结论。', changes: [title(1, '响应更快')] });
    answer({ say: '因为结论更有用。', changes: [] });
    answer({ say: '好的。', changes: [] });
    const { user } = renderPpt({ auto: true });
    say('标题短一点');
    await waitFor(() => expect(button('撤销')).toBeInTheDocument());
    say('为什么这样改？');
    await screen.findByText('因为结论更有用。');
    // Both answers stay, and the change can still be taken back from where it was made.
    expect(answers()).toHaveLength(2);
    expect(asked(1).slice(1, 3)).toEqual([
      { role: 'user', content: '标题短一点' },
      {
        role: 'assistant',
        content: '标题改成了结论。\n[Changes made: slide 1 #title: text (was “季度业务回顾”)]',
      },
    ]);
    await user.click(within(answers()[0]).getByRole('button', { name: '撤销' }));
    await within(answers()[0]).findByText('已撤销，页面和之前一样。');
    say('那换一种说法');
    await screen.findByText('好的。');
    expect(asked(2).map(({ content }) => String(content))).toContainEqual(
      expect.stringContaining('[Changes made, then taken back: slide 1 #title: text (was'),
    );
  });

  it('takes back what it did when it is told to', async () => {
    answer({ say: '标题改成了结论。', changes: [title(1, '响应更快')] });
    answer({ say: '已经恢复原来的标题。', changes: [{ op: 'undo' }] });
    answer({ say: '标题又短了。', changes: [title(2, '挑战')] });
    const { textOf, user } = renderPpt({ auto: true });
    say('标题短一点');
    await waitFor(async () => expect(await textOf(1)).toBe('响应更快'));
    await idle();
    say('改回去');
    await waitFor(async () => expect(await textOf(1)).toBe('季度业务回顾'));
    await screen.findByText('页面和那之前一样。');
    expect(within(answers()[0]).getByText('已撤销，页面和之前一样。')).toBeInTheDocument();
    expect(within(latest()).getByText('撤销上一次要求的改动')).toBeInTheDocument();
    expect(button('撤销')).toBeNull();
    await idle();
    say('第 2 页标题短一点');
    await waitFor(async () => expect(await textOf(2)).toBe('挑战'));
    await user.click(await within(latest()).findByRole('button', { name: '撤销' }));
    await waitFor(async () => expect(await textOf(2)).toBe('增长与挑战'));
  });

  it('takes back the latest changes first', async () => {
    answer({ say: '一。', changes: [title(1, '甲')] });
    answer({ say: '二。', changes: [title(1, '乙')] });
    const { textOf, user } = renderPpt({ auto: true });
    say('改标题');
    await waitFor(() => expect(button('撤销')).toBeInTheDocument());
    say('再改');
    await screen.findByText('二。');
    await waitFor(() => expect(button('撤销')).toBeInTheDocument());
    expect(within(answers()[0]).queryByRole('button', { name: '撤销' })).toBeNull();
    await user.click(button('撤销')!);
    await waitFor(async () => expect(await textOf(1)).toBe('甲'));
    await user.click(await within(answers()[0]).findByRole('button', { name: '撤销' }));
    await waitFor(async () => expect(await textOf(1)).toBe('季度业务回顾'));
  });

  it('starts afresh with a new conversation, and leaves the deck as it is', async () => {
    answer({ say: '标题改成了结论。', changes: [title(1, '响应更快')] });
    answer({ say: '好的。', changes: [] });
    const { textOf, user } = renderPpt({ auto: true });
    say('标题短一点');
    await waitFor(() => expect(button('撤销')).toBeInTheDocument());
    await user.click(screen.getByRole('button', { name: '新对话' }));
    expect(screen.queryByRole('region', { name: '回答' })).toBeNull();
    expect(await textOf(1)).toBe('响应更快');
    say('这份演示稿讲什么？');
    await screen.findByText('好的。');
    expect(asked(1)).toHaveLength(2);
  });

  it('answers a question, and changes nothing', async () => {
    answer({ say: '讲了 **3 件事**。', changes: [] });
    const { apply } = renderPpt({ auto: true });
    say('这份演示稿讲什么？');
    expect(await screen.findByText('3 件事')).toBeInTheDocument();
    expect(
      within(latest())
        .queryAllByRole('button')
        .map((one) => one.textContent),
    ).toEqual(['思考过程 · 1 秒']);
    expect(apply).not.toHaveBeenCalled();
    expect(box()).toHaveAttribute('placeholder', '继续说要改什么，或提问');
  });

  it('sends pasted text with one request only', async () => {
    answer({ say: '好的。', changes: [] });
    answer({ say: '也好。', changes: [] });
    const { user } = renderPpt();
    await user.click(screen.getByRole('button', { name: '添加内容' }));
    await user.click(screen.getByRole('menuitem', { name: '粘贴文字' }));
    fireEvent.change(screen.getByRole('textbox', { name: '参考内容' }), {
      target: { value: '四季度目标 18 万元' },
    });
    say('按这段改');
    await screen.findByText('好的。');
    expect(JSON.stringify(asked(0))).toContain('四季度目标 18 万元');
    expect(screen.getByRole('button', { name: /^粘贴的文字 · / })).toBeInTheDocument();
    expect(screen.queryByRole('textbox', { name: '参考内容' })).toBeNull();
    say('继续');
    await screen.findByText('也好。');
    expect(JSON.stringify(asked(1).slice(-1))).not.toContain('四季度目标 18 万元');
  });
});

describe('what can go wrong', () => {
  it('can be stopped, and goes on with what is left', async () => {
    answer({ say: '先改第 1 页。', changes: [title(1, '响应更快')], more: '第 2 页' });
    reply.mockImplementationOnce(
      (_model, _messages, signal) =>
        new Promise((_, reject) =>
          signal?.addEventListener('abort', () => reject(new DOMException('', 'AbortError'))),
        ),
    );
    answer({ say: '第 2 页也改好了。', changes: [title(2, '挑战')] });
    const { textOf, user } = renderPpt({ auto: true });
    say('所有标题都短一点');
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(2));
    await user.click(screen.getByRole('button', { name: '停止' }));
    expect(await within(latest()).findByText(/已停止/)).toBeInTheDocument();
    // What is done stays, and can be taken back or gone on with.
    expect(await textOf(1)).toBe('响应更快');
    expect(button('撤销')).toBeEnabled();
    await user.click(button('重试')!);
    await waitFor(async () => expect(await textOf(2)).toBe('挑战'));
    expect(JSON.stringify(asked(2))).toContain('STILL TO DO');
  });

  it('says what a refused key needs, and tries again', async () => {
    reply.mockRejectedValueOnce(new ModelError('鉴权失败', 'auth', 401));
    answer({ say: '好的。', changes: [] });
    const { onSettings, user } = renderPpt();
    say('这份演示稿讲什么？');
    expect(await within(latest()).findByRole('alert')).toHaveTextContent('API Key 无效或已过期');
    await user.click(button('更新密钥')!);
    expect(onSettings).toHaveBeenCalledWith('key');
    await user.click(button('重试')!);
    expect(await screen.findByText('好的。')).toBeInTheDocument();
  });

  it('says so when PowerPoint refuses, and leaves the list to apply again', async () => {
    answer({ say: '标题改成了结论。', changes: [title(1, '响应更快')] });
    const { apply, textOf, user } = renderPpt();
    apply.mockRejectedValueOnce(new Error('PowerPoint 正忙，请稍后再试。'));
    say('标题短一点');
    await screen.findByRole('group', { name: '准备这样改' });
    await user.click(button('应用 1 项改动')!);
    expect(await within(latest()).findByText(/PowerPoint 正忙/)).toBeInTheDocument();
    await user.click(button('应用 1 项改动')!);
    await waitFor(async () => expect(await textOf(1)).toBe('响应更快'));
  });
});

describe('a deck of its own in Ask first', () => {
  const plan = (count: number) =>
    JSON.stringify({
      title: '季度汇报',
      slides: Array.from({ length: count }, (_, i) => ({
        title: `第 ${i + 1} 页标题`,
        layout: i ? 'bullets' : 'cover',
        points: i ? ['要点'] : [],
        sources: [],
      })),
    });

  it('goes on as a plan under the same message, and the next words refine it', async () => {
    answer({
      say: '先看一下规划。',
      changes: [{ op: 'deck', pages: 4, brief: '季度汇报，面向管理层' }],
    });
    reply.mockResolvedValueOnce(plan(4)).mockResolvedValueOnce(plan(5));
    renderPpt();
    say('做一份季度汇报');
    const card = await screen.findByRole('region', { name: '页面规划' });
    await within(card).findByRole('button', { name: '按规划生成 4 页' });
    expect(screen.getByText('先看一下规划。')).toBeInTheDocument();
    // The builder starts from the request, what the assistant took from the conversation, and
    // what the open presentation says: it would make up the rest.
    for (const words of ['做一份季度汇报', '季度汇报，面向管理层', '季度业务回顾'])
      expect(JSON.stringify(asked(1))).toContain(words);
    expect(await screen.findByText('修改上面的结果')).toBeInTheDocument();
    say('加一页风险');
    await within(card).findByRole('button', { name: '按规划生成 5 页' });
    expect(JSON.stringify(asked(2))).toContain('加一页风险');
  });

  it('can be left for a new request', async () => {
    answer({ say: '先看一下规划。', changes: [{ op: 'deck', pages: 4, brief: '季度汇报' }] });
    reply.mockResolvedValueOnce(plan(4));
    answer({ say: '讲了三件事。', changes: [] });
    const { user } = renderPpt();
    say('做一份季度汇报');
    await screen.findByRole('button', { name: '按规划生成 4 页' });
    await user.click(await screen.findByRole('button', { name: '不改它，发新要求' }));
    expect(screen.queryByText('修改上面的结果')).toBeNull();
    say('现在这份讲了什么？');
    expect(await screen.findByText('讲了三件事。')).toBeInTheDocument();
    expect(JSON.stringify(asked(2))).toContain('went to the deck builder');
    expect(screen.getByRole('group', { name: '页面规划 · 未使用' })).toBeInTheDocument();
  });
});

describe('with objects selected', () => {
  it('changes only those, and says what it left out', async () => {
    const both = {
      say: '改成蓝色了。',
      changes: [
        { op: 'set', slide: 1, object: 'body-1', fill: '#2447A8' },
        { op: 'set', slide: 1, object: 'title', color: '#2447A8' },
      ],
    };
    [both, both, both].forEach(answer);
    const { access } = renderPpt({ auto: true, sample: 'objects' });
    say('改成蓝色');
    expect(
      await screen.findByText('只改选中的 3 个对象，没有采用对其他内容的 1 项改动。'),
    ).toBeInTheDocument();
    expect(screen.getByText('3 页 · 选中第 1 页的 3 个对象')).toBeInTheDocument();
    const [{ shapes }] = (await access.read('all')).slides;
    expect(shapes[1].fill).toBe('#2447A8');
    expect(shapes[0].font!.color).toBe('#333333');
  });

  it('shows so in the demo too', async () => {
    const { access } = renderPpt({
      auto: true,
      sample: 'objects',
      profiles: { profiles: [], activeId: '' },
    });
    say('改成蓝色');
    await waitFor(() => expect(button('撤销')).toBeInTheDocument());
    expect(reply).not.toHaveBeenCalled();
    const [{ shapes }] = (await access.read('all')).slides;
    expect(shapes.map(({ fill }) => fill)).toEqual(['none', ...Array(3).fill('#2447A8')]);
    expect(within(latest()).queryByText(/没有采用/)).toBeNull();
  });
});

describe('in English', () => {
  it('has every word of it', async () => {
    act(() => setUiLanguage('en'));
    answer({ say: 'The title says it now.', changes: [title(1, 'Faster'), title(2, 'Risks')] });
    const { user } = renderPpt();
    say('Shorter titles');
    const proposal = await screen.findByRole('group', { name: 'Proposed changes' });
    expect(
      within(proposal).getByRole('checkbox', { name: 'Slide 1: text of 1 object' }),
    ).toBeChecked();
    for (const name of ['Apply 2 changes', 'Apply, and don’t ask again', 'Discard'])
      expect(button(name)).toBeEnabled();
    await user.click(button('Apply 2 changes')!);
    await waitFor(() => expect(button('Undo')).toBeInTheDocument());
    await user.click(button('Undo')!);
    expect(
      await within(latest()).findByText('Undone. The slides are as they were.'),
    ).toBeInTheDocument();
    expect(screen.getByText('3 slides · slide 1 selected')).toBeInTheDocument();
  });
});
