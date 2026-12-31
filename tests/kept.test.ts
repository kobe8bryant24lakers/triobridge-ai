import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { deckShown } from '../src/agent/deck/shown';
import type { TurnState as DeckState } from '../src/agent/deck/turn';
import { docShown } from '../src/agent/doc/shown';
import type { Shown } from '../src/agent/shared/shown';
import { keepAnswer, keptByService, readConversation, type KeptTurn } from '../src/core/kept';
import * as capability from '../src/core/local-capability';
import { setUiLanguage } from '../src/i18n';
import { does, talk } from './helpers/doc-talk';

beforeEach(() => setUiLanguage('en'));
afterEach(() => {
  setUiLanguage('zh-CN');
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});
const plain = <T>(value: T): T => JSON.parse(JSON.stringify(value));
const nothing: Shown = { thoughts: [], say: '', earlier: [], done: [], notes: [] };

describe('what is kept of an answer', () => {
  it('is what it showed, as plain text', async () => {
    const { say } = talk(['# Terms', 'We recieve the goods.', 'We pay on receipt.']);
    const turn = await say('Proofread this', [
      {
        ...does('I corrected a word.', { op: 'edit', p: 2, find: 'recieve', with: 'receive' }),
        think: 'One word is misspelt.',
      },
    ]);
    const kept = keepAnswer(docShown(turn.state));
    expect(plain(kept)).toEqual(kept);
    expect(kept).toMatchObject({ say: 'I corrected a word.', earlier: [], notes: [] });
    expect(kept.done.map(({ text }) => text)).toEqual(['Terms: “recieve” → “receive”']);
    expect(kept.thoughts.map(({ thought }) => thought)).toContain('One word is misspelt.');
    expect(JSON.stringify(kept)).not.toContain('We pay on receipt');
    await turn.undo();
    expect(keepAnswer(docShown(turn.state)).undone).toBe('Undone. The document is as it was.');
  });

  it('has what was proposed, with the old and the new words', async () => {
    const { say } = talk(['We recieve the goods.']);
    const turn = await say(
      'Proofread this',
      [does('I would correct a word.', { op: 'edit', p: 1, find: 'recieve', with: 'receive' })],
      { automatic: false },
    );
    const { proposed, done } = keepAnswer(docShown(turn.state));
    expect(done).toEqual([]);
    expect(proposed).toHaveLength(1);
    expect(JSON.stringify(proposed![0].more)).toContain('"how":"gone"');
  });

  it('has new paragraphs and tables of a document as they were shown', async () => {
    const { say } = talk(['# Terms', 'We pay on receipt.']);
    const text = '# Summary\n\nWe **pay**.\n\n| Who | What |\n| --- | --- |\n| Ann | Pays |';
    const turn = await say('Add a summary', [does('Added.', { op: 'insert', at: 'end', text })]);
    const { done } = keepAnswer(docShown(turn.state));
    const { more } = docShown(turn.state).done[0][0];
    expect(more!.made).toHaveLength(3);
    expect(done[0].more).toEqual(more);
  });

  it('names new slides, and leaves their pictures out', () => {
    const made = { slides: [{ title: 'Costs' }, { title: 'Next steps' }], theme: {}, context: {} };
    const objects = [{ id: '1', object: 'Title', values: [{ key: 'text', from: 'A', to: 'B' }] }];
    const done = [
      [{ ids: ['1'], text: 'Slide 2 made again', more: { made, size: null, objects } }],
    ];
    expect(keepAnswer({ ...nothing, done }).done).toEqual([
      { text: 'Slide 2 made again', more: { slides: ['Costs', 'Next steps'], objects } },
    ]);
    const state: Partial<DeckState> = { steps: [], say: '', earlier: [], rounds: [], issues: [] };
    expect(keepAnswer(deckShown({ ...state, omitted: [], phase: 'done' } as DeckState))).toEqual({
      ...{ thoughts: [], say: '', earlier: [], done: [], notes: [] },
    });
  });

  it('never gets too long to be kept', () => {
    const line = (i: number) => ({
      ...{ ids: [`${i}`], text: `Change ${i}` },
      more: { marked: [[{ text: 'x'.repeat(15_000) }]] },
    });
    const one = { ...line(1), more: { marked: [[{ text: 'x'.repeat(30_000) }]] } };
    expect(keepAnswer({ ...nothing, done: [[one, line(2)]] }).done).toEqual([
      { text: 'Change 1' },
      { text: 'Change 2', more: line(2).more },
    ]);
    const long = keepAnswer({
      ...{ ...nothing, say: 'y'.repeat(90_000), notes: ['Look.'] },
      thoughts: [{ text: 'Thought for 3 s', thought: 'z'.repeat(9000), seconds: 3 }],
      done: [Array.from({ length: 300 }, (_, i) => line(i))],
    });
    expect(JSON.stringify(long).length).toBeLessThan(150_000);
    expect(long.done).toHaveLength(100);
    expect(long.notes).toEqual(['Look.']);
  });
});

describe('what is read again', () => {
  const past = { words: 'Shorter', say: 'Done.', done: ['¶2 changed'], places: ['¶2 “One.”'] };
  const turn: KeptTurn = {
    ...{ id: 'a', at: 5, words: 'Shorter', read: 'The whole document · 3 words', files: 2, past },
    answer: { ...nothing, done: [{ text: 'A change', more: { more: 0 } }], undone: 'Undone.' },
  };
  const card: KeptTurn = {
    ...{ id: 'b', at: 6, words: 'Make a deck' },
    card: { title: 'Slides', outcome: 'written', text: '1. Costs' },
  };

  it('is as it was kept', () => {
    const conversation = { id: 'c', name: 'Lease.docx', turns: [turn, card] };
    expect(readConversation(plain({ ...conversation, host: 'word' }))).toEqual(conversation);
  });

  it('is what can be read, where something else is in its place', () => {
    for (const nobody of [null, undefined, 7, [], {}, { id: 7 }])
      expect(readConversation(nobody)).toBeUndefined();
    const { turns } = readConversation({
      ...{ id: 'c', turns: [null, { id: 'x' }, { ...turn, answer: 7, past: { words: 1 } }] },
    })!;
    expect(turns).toEqual([{ ...{ id: 'a', at: 5, words: 'Shorter' }, read: turn.read, files: 2 }]);
    const answer = { say: 1, done: [{ text: 'x', more: 'y' }, 3], thoughts: [{ seconds: 'z' }] };
    expect(readConversation({ id: 'c', turns: [{ ...card, answer }] })!.turns[0].answer).toEqual({
      ...{ say: '', earlier: [], notes: [], done: [{ text: 'x' }], thoughts: [{ text: '' }] },
    });
  });
});

describe('asking for it', () => {
  it('goes to the service of the pane, with its token', async () => {
    expect(keptByService()).toBeUndefined();
    vi.spyOn(capability, 'getLocalCapability').mockReturnValue('test-token');
    const sent: [string, unknown, unknown][] = [];
    vi.stubGlobal('fetch', async (url: string, { headers, body }: RequestInit) => {
      const token = (headers as Record<string, string>)['X-TrioBridge-Local-Token'];
      sent.push([url, JSON.parse(String(body)), token]);
      return new Response(JSON.stringify({ kept: true }));
    });
    const kept = keptByService()!;
    const file = { name: 'Lease.docx', place: '/Lease.docx' };
    const turn = { id: 'a', at: 5, words: 'Shorter' };
    expect(await kept.write({ id: 'c', host: 'word', file }, turn)).toBe(true);
    await kept.remove({ all: true });
    expect(await kept.read('c')).toBeUndefined();
    expect(sent).toEqual([
      ['/local-kept/write', { id: 'c', host: 'word', file, turn }, 'test-token'],
      ['/local-kept/delete', { all: true }, 'test-token'],
      ['/local-kept/read', { id: 'c' }, 'test-token'],
    ]);
    vi.stubGlobal('fetch', async () => new Response('', { status: 503 }));
    await expect(kept.list('word')).rejects.toThrow('503');
  });
});
