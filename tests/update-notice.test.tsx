import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { act, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import App from '../src/App';
import type { UpdateState } from '../src/core/updates';
import { APP_VERSION } from '../src/core/version';
import { memoryDocument } from '../src/document/memory';
import { setUiLanguage } from '../src/i18n';
import type { HostBridge } from '../src/core/types';
import { openPage } from './helpers/shell';

const app = vi.hoisted(() => ({
  state: undefined as unknown as UpdateState,
  calls: [] as unknown[][],
  answer: undefined as undefined | ((action: string) => Promise<UpdateState>),
  kind: 'pane' as 'window' | 'pane' | 'windows',
  reload: vi.fn(),
  installed: true,
}));
vi.mock('../src/core/updates', async (original) => ({
  ...(await original<typeof import('../src/core/updates')>()),
  POLL: 5,
  updateKind: () => app.kind,
  reloadPage: () => app.reload(),
  updateClient: () =>
    app.installed
      ? async (action: string, data?: object) => {
          app.calls.push(data ? [action, data] : [action]);
          return app.answer ? app.answer(action) : app.state;
        }
      : undefined,
}));

const NEXT = '9.1.0';
const summary = { en: 'Edits on the whole deck.', zh: '可以改整份演示稿。' };
const available: UpdateState = {
  version: APP_VERSION,
  latest: NEXT,
  available: true,
  summary,
  daily: true,
  checkedAt: Date.now(),
};
const bridge: HostBridge = {
  host: 'word',
  mode: 'office',
  capabilities: { read: true, replace: true, insert: true, formula: false, slides: false },
  readSelection: vi.fn(),
  prepareWrite: vi.fn(),
};
const open = () => render(<App officeBridge={bridge} />);
const button = (name: string | RegExp) => screen.getByRole('button', { name });

beforeEach(() => {
  setUiLanguage('en');
  app.state = available;
  app.answer = undefined;
  app.kind = 'pane';
  app.installed = true;
  app.calls.length = 0;
  app.reload.mockClear();
});
afterEach(() => {
  setUiLanguage('zh-CN');
  localStorage.clear();
});

describe('a newer version', () => {
  it('says what is new and what becomes of this conversation', async () => {
    open();
    const notice = await screen.findByText(`TrioBridge AI ${NEXT} is available.`);
    const bar = notice.closest('.ui-message-bar') as HTMLElement;
    expect(bar).toHaveTextContent(`You have ${APP_VERSION}.`);
    expect(bar).toHaveTextContent('Edits on the whole deck.');
    expect(bar).toHaveTextContent('The pane loads again afterwards. This conversation isn’t kept.');
    act(() => setUiLanguage('zh-CN'));
    expect(bar).toHaveTextContent(`三桥 AI ${NEXT} 已发布`);
    expect(bar).toHaveTextContent('可以改整份演示稿。');
  });

  it('says what becomes of the conversation, where they are kept', async () => {
    const list = { on: true, told: true, conversations: [], requests: [] };
    const kept = { list: async () => list } as unknown as HostBridge['kept'];
    const file = { name: 'Lease.docx', place: '/Users/ann/Lease.docx' };
    const document = memoryDocument(['One.']);
    const beside = { ...bridge, document, kept, file: async () => file };
    const view = render(<App officeBridge={beside} />);
    expect(
      await screen.findByText('The pane loads again afterwards, with this conversation.'),
    ).toBeInTheDocument();
    view.unmount();
    // One that was never saved is another one the next time.
    const unsaved = render(<App officeBridge={{ ...beside, file: async () => undefined }} />);
    const listed = 'This conversation will be under Conversation history.';
    expect(
      await screen.findByText(`The pane loads again afterwards. ${listed}`),
    ).toBeInTheDocument();
    unsaved.unmount();
    const off = { list: async () => ({ ...list, on: false }) } as unknown as HostBridge['kept'];
    render(<App officeBridge={{ ...beside, kept: off }} />);
    expect(
      await screen.findByText('The pane loads again afterwards. This conversation isn’t kept.'),
    ).toBeInTheDocument();
  });

  it.each([
    ['window', 'The window opens again afterwards. This conversation isn’t kept.'],
    [
      'windows',
      'Once it has downloaded, close Word, Excel, PowerPoint and TrioBridge AI, and it installs by itself.',
    ],
  ] as const)('in the %s says what Update does there', async (kind, text) => {
    app.kind = kind;
    open();
    await screen.findByText(`TrioBridge AI ${NEXT} is available.`);
    expect(screen.getByText(text)).toBeInTheDocument();
  });

  it('stays quiet when there is none, when nothing is installed, and when it can’t be asked', async () => {
    app.state = { version: APP_VERSION, available: false, daily: true };
    const first = open();
    await waitFor(() => expect(app.calls).toEqual([['state']]));
    expect(document.querySelector('.app-messages')).toBeNull();
    first.unmount();
    app.answer = () => Promise.reject(new Error('404'));
    const second = open();
    await waitFor(() => expect(app.calls).toHaveLength(2));
    expect(document.querySelector('.app-messages')).toBeNull();
    second.unmount();
    app.installed = false;
    open();
    expect(document.querySelector('.app-messages')).toBeNull();
    expect(app.calls).toHaveLength(2);
  });

  it('Later puts it off, also at the next start, until there is another one', async () => {
    const user = userEvent.setup();
    const first = open();
    await screen.findByText(`TrioBridge AI ${NEXT} is available.`);
    await user.click(button('Later'));
    expect(screen.queryByText(/is available/)).toBeNull();
    first.unmount();
    const second = open();
    await waitFor(() => expect(app.calls.length).toBeGreaterThan(1));
    expect(screen.queryByText(/is available/)).toBeNull();
    // Settings still has it.
    await openPage(user, 'Model settings');
    expect(await screen.findByText(`TrioBridge AI ${NEXT} is available.`)).toBeInTheDocument();
    second.unmount();
    app.state = { ...available, latest: '9.2.0' };
    open();
    expect(await screen.findByText('TrioBridge AI 9.2.0 is available.')).toBeInTheDocument();
  });
});

describe('Update', () => {
  it('shows how far it is, then loads the pane again with the new version', async () => {
    const user = userEvent.setup();
    open();
    await screen.findByText(`TrioBridge AI ${NEXT} is available.`);
    app.state = { ...available, installing: { step: 'downloading', done: 12e6, size: 26e6 } };
    await user.click(button('Update'));
    expect(app.calls).toContainEqual(['install']);
    expect(await screen.findByText(`Downloading ${NEXT}…`)).toBeInTheDocument();
    const bar = await screen.findByRole('progressbar', { name: 'Download' });
    expect(bar).toHaveAttribute('value', '12000000');
    expect(bar).toHaveAttribute('max', '26000000');
    expect(screen.getByText('12 of 26 MB')).toBeInTheDocument();
    app.state = { ...available, installing: { step: 'installing', done: 26e6, size: 26e6 } };
    expect(await screen.findByText(`Installing ${NEXT}…`)).toBeInTheDocument();
    expect(screen.queryByRole('progressbar', { name: 'Download' })).toBeNull();
    // The service is being replaced: for a moment nobody answers.
    app.answer = () => Promise.reject(new Error('refused'));
    await new Promise((resolve) => setTimeout(resolve, 40));
    expect(screen.getByText(`Installing ${NEXT}…`)).toBeInTheDocument();
    expect(app.reload).not.toHaveBeenCalled();
    app.answer = async () => ({ version: NEXT, latest: NEXT, available: false, daily: true });
    await waitFor(() => expect(app.reload).toHaveBeenCalledTimes(1));
  });

  it('on Windows asks to close Office once it is ready', async () => {
    const user = userEvent.setup();
    app.kind = 'windows';
    open();
    await screen.findByText(`TrioBridge AI ${NEXT} is available.`);
    app.state = { ...available, waiting: true };
    await user.click(button('Update'));
    expect(
      await screen.findByText(
        `${NEXT} is ready. Save your documents, then close Word, Excel, PowerPoint and TrioBridge AI. The update installs by itself.`,
      ),
    ).toBeInTheDocument();
    expect(screen.queryByRole('button', { name: 'Update' })).toBeNull();
  });

  it.each([
    ['unreachable', /GitHub couldn’t be reached/],
    ['damaged', /didn’t pass its check/],
    ['untrusted', /didn’t pass its check/],
    ['failed', new RegExp(`couldn’t be installed. You still have ${APP_VERSION}`)],
  ])('says why it didn’t work: %s', async (error, words) => {
    const user = userEvent.setup();
    open();
    await screen.findByText(`TrioBridge AI ${NEXT} is available.`);
    app.state = { ...available, error };
    await user.click(button('Update'));
    expect(await screen.findByRole('alert')).toHaveTextContent(words);
    app.state = { ...available, installing: { step: 'downloading' } };
    await user.click(button('Try again'));
    expect(app.calls.filter(([action]) => action === 'install')).toHaveLength(2);
    expect(await screen.findByText(`Downloading ${NEXT}…`)).toBeInTheDocument();
  });

  it('says so when the version before is back, as after an installer that failed', async () => {
    const user = userEvent.setup();
    open();
    await screen.findByText(`TrioBridge AI ${NEXT} is available.`);
    app.state = { ...available, installing: { step: 'installing' } };
    await user.click(button('Update'));
    await screen.findByText(`Installing ${NEXT}…`);
    app.state = available;
    expect(await screen.findByRole('alert')).toHaveTextContent(/couldn’t be installed/);
    expect(app.reload).not.toHaveBeenCalled();
  });

  it('offers to load a pane again that another window has updated', async () => {
    const user = userEvent.setup();
    app.state = { version: NEXT, latest: NEXT, available: false, daily: true };
    open();
    expect(
      await screen.findByText(`TrioBridge AI was updated to ${NEXT}.`, { exact: false }),
    ).toBeInTheDocument();
    await user.click(button('Load again'));
    expect(app.reload).toHaveBeenCalledTimes(1);
  });

  it('is said once after it worked', async () => {
    localStorage.setItem('triobridge.last-version.v1', '0.0.9');
    app.state = {
      version: APP_VERSION,
      latest: APP_VERSION,
      available: false,
      summary,
      daily: true,
    };
    const first = open();
    expect(
      await screen.findByText(`Updated to ${APP_VERSION}.`, { exact: false }),
    ).toHaveTextContent('Edits on the whole deck.');
    first.unmount();
    open();
    await waitFor(() => expect(app.calls).toHaveLength(2));
    expect(screen.queryByText(/Updated to/)).toBeNull();
  });
});

describe('Settings', () => {
  const about = () => within(screen.getByRole('region', { name: 'About' }));

  it('names the version, looks when asked, and can stop looking by itself', async () => {
    const user = userEvent.setup();
    app.state = { version: APP_VERSION, latest: APP_VERSION, available: false, daily: true };
    open();
    await openPage(user, 'Model settings');
    expect(about().getByText(`TrioBridge AI ${APP_VERSION}`)).toBeInTheDocument();
    const daily = about().getByRole('checkbox', { name: 'Look for a newer version once a day' });
    expect(daily).toBeChecked();
    app.state = { ...app.state, checkedAt: Date.now() };
    await user.click(about().getByRole('button', { name: 'Check for updates' }));
    expect(app.calls).toContainEqual(['check']);
    expect(await about().findByText(/You have the newest version/)).toBeInTheDocument();
    app.state = { ...app.state, daily: false };
    await user.click(daily);
    expect(app.calls).toContainEqual(['daily', { daily: false }]);
    expect(daily).not.toBeChecked();
    app.state = { ...app.state, error: 'unreachable' };
    await user.click(about().getByRole('button', { name: 'Check for updates' }));
    expect(await about().findByRole('alert')).toHaveTextContent(/GitHub couldn’t be reached/);
  });

  it('has only the version where nothing is installed', async () => {
    const user = userEvent.setup();
    app.installed = false;
    open();
    await openPage(user, 'Model settings');
    expect(about().getByText(`TrioBridge AI ${APP_VERSION}`)).toBeInTheDocument();
    expect(about().queryByRole('button')).toBeNull();
    expect(about().queryByRole('checkbox')).toBeNull();
  });
});
