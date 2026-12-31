import { act, cleanup, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import App from '../src/App';
import type { KeptClient } from '../src/core/kept';
import { complete } from '../src/core/model-client';
import type { ChatMessage, HostBridge, HostKind, OpenFile } from '../src/core/types';
import type { MemoryDocument } from '../src/document/memory';
import { setUiLanguage } from '../src/i18n';
import { createDemoBridge } from '../src/office/demo';
import { stubDialogMethods } from './helpers/dialog';
import { textsOf } from './helpers/document';
import { keptOnDisk, type KeptOnDisk } from './helpers/kept';
import { openPage } from './helpers/shell';

/** What the pane has: where conversations are kept, and whether it is a window of its own. */
const kept = vi.hoisted(() => ({ client: undefined as KeptClient | undefined, kind: 'pane' }));
vi.mock('../src/core/updates', async (original) => ({
  ...(await original<typeof import('../src/core/updates')>()),
  updateKind: () => kept.kind,
}));
vi.mock('../src/core/model-client', async (original) => ({
  ...(await original<typeof import('../src/core/model-client')>()),
  complete: vi.fn(),
}));
const reply = vi.mocked(complete);
const DAY = 24 * 60 * 60 * 1000;
const LEASE: OpenFile = { name: 'Lease.docx', place: '/Users/ann/Lease.docx' };
const LETTER: OpenFile = { name: 'Letter.docx', place: '/Users/ann/Letter.docx' };

stubDialogMethods();
let disk: KeptOnDisk;
beforeEach(() => {
  act(() => setUiLanguage('en'));
  localStorage.clear();
  const model = { id: 'm', name: 'Test model', baseUrl: 'https://x.test/v1', model: 'm' };
  localStorage.setItem(
    'triobridge.profiles.v1',
    JSON.stringify({
      ...{ version: 1, activeId: 'm' },
      profiles: [{ ...model, timeoutSeconds: 60, apiFormat: 'openai', temperature: 0.3 }],
    }),
  );
  localStorage.setItem('triobridge.edit-mode.v1', 'auto');
  reply.mockReset();
  disk = keptOnDisk();
  kept.client = disk.client;
  kept.kind = 'pane';
});
afterEach(() => {
  cleanup();
  disk.end();
  act(() => setUiLanguage('zh-CN'));
  localStorage.clear();
});

/** Opens the pane beside a file, as Office does. */
function open(file: OpenFile | undefined = LEASE, host: HostKind = 'word', older = false) {
  const demo = createDemoBridge(host, vi.fn(), 'basic', older);
  const asked = vi.fn(async () => file);
  const bridge: HostBridge = { ...demo, mode: 'office', file: asked, kept: kept.client };
  render(<App officeBridge={bridge} />);
  return { doc: demo.document as MemoryDocument, asked, user: userEvent.setup() };
}
/** Closes it and opens it again: nothing is left of the page. */
function again(...file: Parameters<typeof open>) {
  cleanup();
  return open(...file);
}
const box = () => screen.getByRole('textbox', { name: 'Your request' });
const answer = (value: object) => reply.mockResolvedValueOnce(JSON.stringify(value));
const answers = () => screen.queryAllByRole('region', { name: 'Answer' });
const starters = () => screen.queryByText('What should happen in this document?');
/** Sends a request, and waits until the answer is there and kept. */
async function say(words: string, value: object = { say: `Did “${words}”.`, changes: [] }) {
  const writes = () => disk.asked.filter((action) => action === 'write').length;
  const before = writes();
  answer(value);
  fireEvent.change(box(), { target: { value: words } });
  fireEvent.keyDown(box(), { key: 'Enter' });
  await waitFor(() => expect(writes()).toBeGreaterThan(before));
  await waitFor(() => expect(answers().slice(-1)[0]).toHaveAttribute('aria-busy', 'false'));
}
const sent = (call: number): ChatMessage[] => reply.mock.calls[call][1];
const history = (user: ReturnType<typeof userEvent.setup>) =>
  openPage(user, 'Conversation history');
const row = (title: string) => screen.findByRole('button', { name: new RegExp(`^${title}`) });
const fix = { op: 'edit', p: 5, find: 'is is', with: 'is' };

describe('a conversation that is kept', () => {
  it('is there when its file is opened again, and the model knows it', async () => {
    const { doc } = open();
    const before = textsOf(doc);
    await say('Proofread this', {
      think: 'One word twice.',
      say: 'I took it out.',
      changes: [fix],
    });
    expect(textsOf(doc)).not.toEqual(before);
    expect(screen.getByRole('button', { name: 'Undo' })).toBeInTheDocument();
    const shown = answers()[0].querySelector('.chat-answer__lines')!.textContent;

    again();
    expect(await screen.findByText('I took it out.')).toBeInTheDocument();
    expect(starters()).not.toBeInTheDocument();
    expect(screen.getByText('Proofread this')).toBeInTheDocument();
    expect(screen.getByText(/^The whole document · /)).toBeInTheDocument();
    expect(answers()[0].querySelector('.chat-answer__lines')!.textContent).toContain(
      shown!.replace('Show in Word', ''),
    );
    // What it changed is Office's by now.
    expect(screen.queryByRole('button', { name: 'Undo' })).not.toBeInTheDocument();
    expect(screen.queryByRole('button', { name: 'Show in Word' })).not.toBeInTheDocument();
    expect(screen.getByText(/can’t be undone here any more/)).toBeInTheDocument();

    await say('Shorter');
    const messages = sent(1).map(({ role, content }) => [role, String(content)]);
    expect(messages[1]).toEqual(['user', 'Proofread this']);
    expect(messages[2][1]).toContain('I took it out.');
    expect(messages[2][1]).toContain('[Changes made: ');

    // Both are one conversation.
    const last = again();
    expect(await screen.findByText('Did “Shorter”.')).toBeInTheDocument();
    expect(answers()).toHaveLength(2);

    // What it changed can't be taken back in words, either.
    const texts = textsOf(last.doc);
    fireEvent.change(box(), { target: { value: 'Undo that' } });
    fireEvent.keyDown(box(), { key: 'Enter' });
    expect(await screen.findByText(/^Those changes are from an earlier session/)).toBeVisible();
    expect(reply).toHaveBeenCalledTimes(2);
    expect(textsOf(last.doc)).toEqual(texts);
  });

  it('is gone on with only for its own file, and for a week', async () => {
    open();
    await say('One');
    const other = again(LETTER);
    await waitFor(() => expect(disk.asked.filter((one) => one === 'list')).toHaveLength(3));
    expect(starters()).toBeInTheDocument();
    expect(other.asked).toHaveBeenCalled();
    disk.clock.now += 6 * DAY;
    vi.setSystemTime(disk.clock.now);
    try {
      again();
      expect(await screen.findByText('Did “One”.')).toBeInTheDocument();
      vi.setSystemTime(disk.clock.now + 2 * DAY);
      const { user } = again();
      await waitFor(() => expect(starters()).toBeInTheDocument());
      await history(user);
      expect(await row('One')).toBeInTheDocument();
    } finally {
      vi.useRealTimers();
    }
  });

  it('leaves alone what is said before it is there', async () => {
    open();
    await say('One');
    cleanup();
    let come = () => {};
    const waits = new Promise<void>((resolve) => (come = resolve));
    const { read } = disk.client;
    kept.client = { ...disk.client, read: (id) => waits.then(() => read(id)) };
    open();
    await say('Two');
    await act(async () => come());
    await waitFor(() => expect(answers()).toHaveLength(1));
    expect(screen.queryByText('Did “One”.')).not.toBeInTheDocument();
  });

  it('ends with a new one, and comes back from the list', async () => {
    const { user } = open();
    await say('One');
    await user.click(screen.getByRole('button', { name: 'New conversation' }));
    expect(starters()).toBeInTheDocument();
    await say('Two');
    await say('Three');
    // The later one doesn't know the earlier one.
    expect(sent(2).map(({ content }) => String(content))).not.toContain('One');
    await history(user);
    expect(await row('Two')).toHaveTextContent('2 requests');
    await user.click(await row('One'));
    expect(await screen.findByText('Did “One”.')).toBeInTheDocument();
    expect(screen.queryByText('Did “Three”.')).not.toBeInTheDocument();
    await say('Four');
    expect(sent(3).map(({ content }) => String(content))).toContain('One');
    await history(user);
    expect(await row('One')).toHaveTextContent('2 requests');
  });

  it('from another file says so, and goes on with the one that is open', async () => {
    open();
    await say('One');
    const { user } = again(LETTER);
    await waitFor(() => expect(starters()).toBeInTheDocument());
    await history(user);
    const others = await screen.findByRole('region', { name: 'Other files' });
    expect(within(others).getByRole('button', { name: /^One/ })).toHaveTextContent('Lease.docx');
    await user.click(await row('One'));
    expect(await screen.findByText(/^Earlier · .*Lease\.docx/)).toBeInTheDocument();
    await say('Two');
    again(LETTER);
    expect(await screen.findByText('Did “Two”.')).toBeInTheDocument();
  });

  it('shows the last requests of a long one, and the others when asked', async () => {
    const { user } = open();
    for (const words of ['One', 'Two', 'Three', 'Four', 'Five', 'Six', 'Seven']) await say(words);
    again();
    expect(await screen.findByText('Did “Seven”.')).toBeInTheDocument();
    expect(answers()).toHaveLength(4);
    await user.click(screen.getByRole('button', { name: 'Show 3 earlier requests' }));
    expect(answers()).toHaveLength(7);
  });

  it('tells what became of the changes', async () => {
    const { user, doc } = open();
    const before = textsOf(doc);
    await say('Proofread this', { say: 'Done.', changes: [fix] });
    await user.click(screen.getByRole('button', { name: 'Undo' }));
    expect(await screen.findByText('Undone. The document is as it was.')).toBeInTheDocument();
    expect(textsOf(doc)).toEqual(before);
    await waitFor(() => expect(disk.asked.filter((one) => one === 'write')).toHaveLength(2));
    again();
    expect(await screen.findByText('Undone. The document is as it was.')).toBeInTheDocument();
    expect(screen.queryByText(/can’t be undone here any more/)).not.toBeInTheDocument();
  });

  it('shows what was only proposed, and asks for it again', async () => {
    localStorage.setItem('triobridge.edit-mode.v1', 'ask');
    open();
    await say('Proofread this', { say: 'I would take it out.', changes: [fix] });
    expect(screen.getByRole('button', { name: 'Apply 1 change' })).toBeInTheDocument();
    const { doc } = again();
    expect(await screen.findByText('Proposed, not applied')).toBeInTheDocument();
    expect(screen.queryByRole('button', { name: /^Apply/ })).not.toBeInTheDocument();
    await say('yes', { say: 'Done.', changes: [fix] });
    const last = String(sent(1).slice(-1)[0].content);
    expect(last).toContain('YOU PROPOSED, AND IT WASN’T APPLIED');
    expect(textsOf(doc).join('')).toContain('is is');
  });
});

describe('in Excel and PowerPoint', () => {
  const details = () => answers()[0].querySelector('.chat-answer__values')!.textContent;

  it('cells are shown as they were before and after', async () => {
    const shop = { name: 'Shop.xlsx', place: '/Users/ann/Shop.xlsx' };
    open(shop, 'excel');
    await say('Name the month', {
      say: 'It has its name now.',
      changes: [{ op: 'set', range: 'A2', value: 'January 2026' }],
    });
    const shown = details();
    expect(shown).toContain('January 2026');
    again(shop, 'excel');
    expect(await screen.findByText('It has its name now.')).toBeInTheDocument();
    expect(details()).toBe(shown);
    await say('Bold', { say: 'Bold.', changes: [] });
    expect(String(sent(1)[2].content)).toContain('[Changes made: ');
    expect(String(sent(1).slice(-1)[0].content)).toContain('LAST CHANGED\n');
  });

  it('slides are named, and texts are shown as they were before and after', async () => {
    const plan = { name: 'Plan.pptx', place: '/Users/ann/Plan.pptx' };
    const slide = { title: 'What comes next', layout: 'statement', subtitle: 'One line.' };
    open(plan, 'powerpoint');
    await say('Shorter title, and add a slide with what comes next', {
      say: 'Both are done.',
      changes: [
        { op: 'set', slide: 1, object: 'title', text: 'Faster answers' },
        { op: 'add', after: 1, as: [slide] },
      ],
    });
    const shown = details();
    expect(shown).toContain('Faster answers');
    again(plan, 'powerpoint');
    expect(await screen.findByText('Both are done.')).toBeInTheDocument();
    expect(details()).toBe(shown);
    expect(screen.getByText('What comes next', { selector: 'li' })).toBeInTheDocument();
  });

  it('a tool’s card is kept as its text', async () => {
    const shop = { name: 'Shop.xlsx', place: '/Users/ann/Shop.xlsx' };
    const { user } = open(shop, 'excel');
    await user.click(screen.getByRole('button', { name: 'Add content' }));
    await user.click(screen.getByRole('menuitem', { name: 'Formula…' }));
    reply.mockResolvedValueOnce('=SUM(B2:B5)');
    fireEvent.change(box(), { target: { value: 'Add these up' } });
    fireEvent.keyDown(box(), { key: 'Enter' });
    await waitFor(() => expect(disk.asked).toContain('write'));
    again(shop, 'excel');
    expect(await screen.findByText('Add these up')).toBeInTheDocument();
    const card = screen.getByRole('group', { name: /Not used$/ });
    await userEvent.click(within(card).getByRole('button', { name: 'Show' }));
    expect(within(card).getByText('=SUM(B2:B5)')).toBeInTheDocument();
  });
});

describe('where nothing is kept', () => {
  it('the pane works as before, without a page for it', async () => {
    kept.client = undefined;
    const { user } = open();
    answer({ say: 'Fine.', changes: [] });
    fireEvent.change(box(), { target: { value: 'One' } });
    fireEvent.keyDown(box(), { key: 'Enter' });
    expect(await screen.findByText('Fine.')).toBeInTheDocument();
    await user.click(screen.getByRole('button', { name: 'More options' }));
    expect(screen.queryByRole('menuitem', { name: 'Conversation history' })).toBeNull();
    expect(screen.queryByRole('button', { name: 'Save this request' })).toBeNull();
  });

  it('nor when the service doesn’t know of it', async () => {
    const refuse = () => Promise.reject(new Error('HTTP 404'));
    kept.client = { ...disk.client, list: refuse, write: refuse };
    const { user } = open();
    answer({ say: 'Fine.', changes: [] });
    fireEvent.change(box(), { target: { value: 'One' } });
    fireEvent.keyDown(box(), { key: 'Enter' });
    expect(await screen.findByText('Fine.')).toBeInTheDocument();
    await user.click(screen.getByRole('button', { name: 'More options' }));
    expect(screen.queryByRole('menuitem', { name: 'Conversation history' })).toBeNull();
  });
});

describe('an older Word, which has no conversation', () => {
  it('keeps nothing, and has no page for it', async () => {
    const { user } = open(LEASE, 'word', true);
    await user.click(screen.getByRole('button', { name: 'More options' }));
    await screen.findByRole('menuitem', { name: 'User guide' });
    expect(screen.queryByRole('menuitem', { name: 'Conversation history' })).toBeNull();
    expect(disk.asked).toEqual([]);
  });
});

describe('the separate window on a Mac', () => {
  /** The list has been read, and what follows from it is done. */
  const settled = async () => {
    await waitFor(() => expect(disk.asked.slice(-1)).toEqual(['list']));
    await act(async () => void (await new Promise((resolve) => setTimeout(resolve, 20))));
  };

  it('asks Office for the open file only once a window has done so before', async () => {
    open();
    await say('One');
    kept.kind = 'window';
    const first = again();
    await settled();
    // macOS would ask the person whether it may.
    expect(first.asked).not.toHaveBeenCalled();
    expect(starters()).toBeInTheDocument();
    await say('Two');
    const second = again();
    expect(await screen.findByText('Did “Two”.')).toBeInTheDocument();
    expect(second.asked).toHaveBeenCalled();
  });
});

describe('the page with earlier conversations', () => {
  it('says once that conversations are kept, and where to turn it off', async () => {
    const { user } = open();
    await say('One');
    const news = await screen.findByText(/^Conversations are kept on this computer now/);
    await user.click(screen.getByRole('button', { name: 'See or turn off' }));
    expect(news).not.toBeInTheDocument();
    expect(await row('One')).toBeInTheDocument();
    const keep = screen.getByRole('checkbox', { name: 'Keep conversations on this computer' });
    expect(keep).toBeChecked();
    await user.click(keep);
    await waitFor(() => expect(keep).not.toBeChecked());
    // It is only said once, and nothing more is written.
    const next = again();
    expect(await screen.findByText('Did “One”.')).toBeInTheDocument();
    await say('Two');
    expect(screen.queryByText(/^Conversations are kept/)).not.toBeInTheDocument();
    await history(next.user);
    expect(await row('One')).toHaveTextContent('1 request');
  });

  it('says where to find the conversation about a file that was never saved', async () => {
    const { user } = open({ name: 'Document1', place: 'Document1' });
    await say('One');
    expect(await screen.findByText(/^Conversations are kept/)).toHaveTextContent(
      'Conversations are kept on this computer now. This one will be under Conversation history.',
    );
    await history(user);
    expect(await row('One')).toHaveTextContent('Document1');
  });

  it('deletes the conversation in the pane from there as well', async () => {
    const { user } = open();
    await say('One');
    await history(user);
    await user.click(await screen.findByRole('button', { name: 'Delete “One”' }));
    const dialog = screen.getByRole('dialog', { name: 'Delete this conversation?' });
    await user.click(within(dialog).getByRole('button', { name: 'Keep' }));
    expect(await row('One')).toBeInTheDocument();
    await user.click(screen.getByRole('button', { name: 'Delete “One”' }));
    await user.click(screen.getByRole('button', { name: 'Delete' }));
    expect(await screen.findByText(/^No conversations yet/)).toBeInTheDocument();
    await user.click(screen.getByRole('button', { name: 'Back to workbench' }));
    expect(starters()).toBeInTheDocument();
    // What comes then is a conversation of its own.
    await say('Two');
    expect(sent(1)).toHaveLength(2);
    await history(user);
    expect(await row('Two')).toHaveTextContent('1 request');
  });

  it('deletes all of them, and finds one among many', async () => {
    const { user } = open();
    for (const words of ['Cat', 'Dog', 'Cow', 'Hen', 'Pig', 'Fox', 'Bee', 'Ant']) {
      await say(words);
      await user.click(screen.getByRole('button', { name: 'New conversation' }));
    }
    await history(user);
    expect(await row('Cat')).toBeInTheDocument();
    await user.type(screen.getByRole('searchbox', { name: 'Search conversations' }), 'fo');
    expect(await row('Fox')).toBeInTheDocument();
    expect(screen.queryByRole('button', { name: /^Cat/ })).toBeNull();
    // One fewer isn't many any more. What is searched for stays in its field.
    await user.click(screen.getByRole('button', { name: 'Delete “Fox”' }));
    await user.click(screen.getByRole('button', { name: 'Delete' }));
    expect(await screen.findByText('Nothing found.')).toBeInTheDocument();
    await user.clear(screen.getByRole('searchbox'));
    expect(await row('Cat')).toBeInTheDocument();
    await user.click(screen.getByRole('button', { name: 'Delete all conversations…' }));
    await user.click(screen.getByRole('button', { name: 'Delete' }));
    await waitFor(async () =>
      expect((await disk.client.list('word')).conversations).toHaveLength(0),
    );
  });

  it('says so when something goes wrong, and leaves the list as it was', async () => {
    const { user } = open();
    await say('One');
    kept.client!.remove = () => Promise.reject(new Error('HTTP 503'));
    await history(user);
    await user.click(await screen.findByRole('button', { name: 'Delete “One”' }));
    await user.click(screen.getByRole('button', { name: 'Delete' }));
    expect(await screen.findByText('That didn’t work. Try again.')).toBeInTheDocument();
    expect(await row('One')).toBeInTheDocument();
  });
});

describe('a saved request', () => {
  it('is among the starters, and a click sends it', async () => {
    const { user } = open();
    await say('Make the letter friendlier');
    const star = screen.getByRole('button', { name: 'Save this request' });
    await user.click(star);
    expect(await screen.findByRole('button', { name: 'Saved. Remove it' })).toBeInTheDocument();
    await user.click(screen.getByRole('button', { name: 'New conversation' }));
    const saved = await screen.findByRole('region', { name: 'Saved requests' });
    answer({ say: 'Friendlier now.', changes: [] });
    await user.click(within(saved).getByRole('button', { name: /^Make the letter friendlier/ }));
    expect(await screen.findByText('Friendlier now.')).toBeInTheDocument();
    // The star of the same words is on, and takes it out again.
    await user.click(screen.getByRole('button', { name: 'Saved. Remove it' }));
    await user.click(screen.getByRole('button', { name: 'New conversation' }));
    expect(screen.queryByRole('region', { name: 'Saved requests' })).toBeNull();
  });

  it('can be named and changed, and waits in the box when it has a blank', async () => {
    const { user } = open();
    await say('Sum up the chapter');
    await user.click(screen.getByRole('button', { name: 'Save this request' }));
    await screen.findByRole('button', { name: 'Saved. Remove it' });
    await history(user);
    await user.click(await screen.findByRole('button', { name: 'Change “Sum up the chapter”' }));
    const [name, words] = [screen.getByLabelText('Name'), screen.getByLabelText('Request')];
    fireEvent.change(name, { target: { value: 'Chapter' } });
    fireEvent.change(words, { target: { value: 'Sum up chapter … in three points' } });
    await user.click(screen.getByRole('button', { name: 'Save' }));
    expect(await screen.findByText('Sum up chapter … in three points')).toBeInTheDocument();
    await user.click(screen.getByRole('button', { name: 'Back to workbench' }));
    await user.click(screen.getByRole('button', { name: 'New conversation' }));
    const calls = reply.mock.calls.length;
    await user.click(await screen.findByRole('button', { name: /^Chapter/ }));
    expect(box()).toHaveValue('Sum up chapter … in three points');
    // The blank is selected, to be typed over.
    const { selectionStart, selectionEnd } = box() as HTMLTextAreaElement;
    expect([selectionStart, selectionEnd]).toEqual([15, 16]);
    expect(reply.mock.calls).toHaveLength(calls);
  });

  it('stays as it was when it can’t be changed, and so do the words that were typed', async () => {
    const { user } = open();
    await say('Sum it up');
    await user.click(screen.getByRole('button', { name: 'Save this request' }));
    await screen.findByRole('button', { name: 'Saved. Remove it' });
    await history(user);
    const { save } = kept.client!;
    kept.client!.save = kept.client!.forget = () => Promise.reject(new Error('HTTP 503'));
    const list = await screen.findByRole('region', { name: 'Saved requests' });
    await user.click(within(list).getByRole('button', { name: 'Delete “Sum it up”' }));
    expect(await screen.findByText('That didn’t work. Try again.')).toBeInTheDocument();
    await user.click(screen.getByRole('button', { name: 'Change “Sum it up”' }));
    fireEvent.change(screen.getByLabelText('Name'), { target: { value: 'Summary' } });
    await user.click(screen.getByRole('button', { name: 'Save' }));
    expect(await screen.findByText('That didn’t work. Try again.')).toBeInTheDocument();
    expect(screen.getByLabelText('Name')).toHaveValue('Summary');
    kept.client!.save = save;
    await user.click(screen.getByRole('button', { name: 'Save' }));
    expect(await screen.findByRole('button', { name: 'Change “Summary”' })).toBeInTheDocument();
    expect(screen.queryByText('That didn’t work. Try again.')).toBeNull();
  });

  it('is in “+” during a conversation, and goes into the box from there', async () => {
    await disk.client.save({
      id: crypto.randomUUID(),
      host: 'word',
      name: 'Kinder',
      words: 'Kinder.',
    });
    await disk.client.save({
      id: crypto.randomUUID(),
      host: 'excel',
      name: 'Tidy',
      words: 'Tidy.',
    });
    const { user } = open();
    await say('One');
    await user.click(screen.getByRole('button', { name: 'Add content' }));
    expect(screen.queryByRole('menuitem', { name: 'Tidy' })).toBeNull();
    await user.click(screen.getByRole('menuitem', { name: 'Kinder' }));
    expect(box()).toHaveValue('Kinder.');
    expect(box()).toHaveFocus();
    await user.click(screen.getByRole('button', { name: 'Add content' }));
    await user.click(screen.getByRole('menuitem', { name: 'Kinder' }));
    expect(box()).toHaveValue('Kinder.\nKinder.');
  });
});
