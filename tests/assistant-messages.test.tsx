import { act, fireEvent, render, screen, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { Assistant } from '../src/components/assistant/Assistant';
import type { HostBridge } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';
import { DEMO_SOURCES, createDemoBridge } from '../src/office/demo';

afterEach(() => act(() => setUiLanguage('zh-CN')));

function renderAssistant(bridge: HostBridge) {
  return render(
    <Assistant
      bridge={bridge}
      profiles={{ profiles: [], activeId: '' }}
      onChooseModel={vi.fn()}
      onSettings={vi.fn()}
      onBusyChange={vi.fn()}
    />,
  );
}
function say(text: string) {
  const box = screen.getByRole('textbox', { name: '输入要求' });
  fireEvent.change(box, { target: { value: text } });
  fireEvent.keyDown(box, { key: 'Enter' });
}
const message = async () =>
  within(await screen.findByRole('log')).getAllByRole('article')[0] as HTMLElement;
/** The bubble's words, and the line under it. */
const bubble = (article: HTMLElement) => article.querySelector('.assistant-message-text')!;
const meta = (article: HTMLElement) =>
  article.querySelector<HTMLElement>('.assistant-message-meta')!;

describe('a sent message', () => {
  it('shows the words sent, and the task that ran under them', async () => {
    renderAssistant(createDemoBridge('word', vi.fn()));
    say('更正式一些');
    const article = await message();
    expect(bubble(article)).toHaveTextContent(/^更正式一些$/);
    expect(within(meta(article)).getByText('改写润色')).toBeInTheDocument();
    expect(within(meta(article)).getByRole('button', { name: /^选区 · .+ 字$/ })).toBeVisible();
  });

  it('shows its task once, as the bubble, when it was sent without words', async () => {
    const user = userEvent.setup();
    renderAssistant(createDemoBridge('word', vi.fn()));
    await user.click(screen.getByRole('button', { name: '翻译成英文' }));
    const article = await message();
    expect(bubble(article)).toHaveTextContent(/^翻译 → 英语$/);
    expect(within(article).getAllByText('翻译 → 英语')).toHaveLength(1);
    await screen.findByRole('region', { name: '译文' });
    act(() => setUiLanguage('en'));
    expect(bubble(article)).toHaveTextContent(/^Translate → English$/);
  });

  it('opens what was read under the whole message', async () => {
    const user = userEvent.setup();
    renderAssistant(createDemoBridge('word', vi.fn()));
    say('更正式一些');
    const article = await message();
    await user.click(within(meta(article)).getByRole('button', { name: /^选区 · / }));
    const read = within(article).getByRole('region', { name: '读取的内容' });
    expect(read).toHaveTextContent(DEMO_SOURCES.word.slice(0, 20));
    expect(meta(article)).not.toContainElement(read);
    expect(
      meta(article).compareDocumentPosition(read) & Node.DOCUMENT_POSITION_FOLLOWING,
    ).toBeTruthy();
  });

  it('offers 换成… on a request sent without words', async () => {
    const user = userEvent.setup();
    renderAssistant(createDemoBridge('word', vi.fn()));
    await user.click(screen.getByRole('button', { name: '改写润色' }));
    const article = await message();
    await screen.findByRole('region', { name: '草稿' });
    await user.click(within(meta(article)).getByRole('button', { name: '换成…' }));
    await user.click(screen.getByRole('menuitem', { name: '换成 提炼摘要' }));
    expect(await screen.findByRole('region', { name: '摘要' })).toBeInTheDocument();
    const articles = within(screen.getByRole('log')).getAllByRole('article');
    expect(bubble(articles[articles.length - 1] as HTMLElement)).toHaveTextContent(/^提炼摘要$/);
  });
});
