import { afterEach, describe, expect, it, vi } from 'vitest';
import type { ChatMessage } from '../src/core/types';
import { ModelError } from '../src/core/model-client';
import { createDeckEditor } from '../src/agent/deck/apply';
import { DeckTurn, type TurnState } from '../src/agent/deck/turn';
import type { PastTurn } from '../src/agent/shared/conversation';
import { setUiLanguage } from '../src/i18n';
import { FixedSlideError } from '../src/presentation/editing';
import { deckOf, shape, title } from './helpers/deck';
import { fakeDeck, type FakeDeck } from './helpers/deck-access';

vi.mock('../src/presentation/render', async (original) => ({
  ...(await original<typeof import('../src/presentation/render')>()),
  renderDeck: async () => 'base64',
}));

afterEach(() => setUiLanguage('zh-CN'));

const slides = () => [
  [title('One'), shape('3', { text: 'Revenue rose 12%' })],
  [title('Two'), shape('3', { text: 'Costs fell' })],
  [title('Three'), shape('3', { text: 'Open a store' })],
];
type Answer = object | string | Error | ((messages: ChatMessage[]) => object | string);

/** Runs a turn against answers given one after the other. */
async function run(
  words: string,
  answers: Answer[],
  {
    automatic = true,
    deck = fakeDeck(deckOf(slides()), ['s2']),
    turns = [] as PastTurn[],
  }: { automatic?: boolean; deck?: FakeDeck; turns?: PastTurn[] } = {},
) {
  const asked: ChatMessage[][] = [];
  const states: TurnState[] = [];
  const queue = [...answers];
  const turn = new DeckTurn({
    words,
    automatic,
    turns,
    access: deck,
    editor: createDeckEditor(deck),
    context: { materials: [], includeImages: false },
    request: async (messages) => {
      asked.push(structuredClone(messages));
      const next = queue.shift();
      if (!next) throw new Error('The model was asked once too often.');
      if (next instanceof Error) throw next;
      const answer = typeof next === 'function' ? next(messages) : next;
      return typeof answer === 'string' ? answer : JSON.stringify(answer);
    },
    onChange: (state) => states.push(state),
  });
  await turn.run(new AbortController().signal);
  const said = (i: number) => JSON.stringify(asked[i].slice(-1)[0].content);
  return { turn, deck, asked, said, states, state: turn.state, left: queue.length };
}
const set = (slide: number, text: string) => ({ op: 'set', slide, object: '3', text });

describe('a turn', () => {
  it('answers a question from the deck and changes nothing', async () => {
    const { state, asked, said, deck } = await run('What is this deck about?', [
      { say: 'It is about **growth**: revenue rose 12% (slide 1).', changes: [] },
    ]);
    expect(state).toMatchObject({
      phase: 'done',
      say: 'It is about **growth**: revenue rose 12% (slide 1).',
    });
    expect(state.rounds).toEqual([]);
    expect(asked[0][0]).toMatchObject({ role: 'system' });
    expect(said(0)).toContain('What is this deck about?');
    expect(said(0)).toContain('Revenue rose 12%');
    expect(said(0)).toContain('slide 2');
    expect(deck.log).toEqual([]);
  });

  it('in Auto-edit makes the changes at once, and they can be undone', async () => {
    const { turn, state, deck } = await run('Shorter, please', [
      { say: 'I shortened slide 2.', changes: [set(2, 'Costs down')] },
    ]);
    expect(deck.now.slides[1].shapes[1].text).toBe('Costs down');
    expect(state).toMatchObject({ phase: 'done', say: 'I shortened slide 2.' });
    expect(state.rounds).toHaveLength(1);
    expect(state.proposal).toBeUndefined();
    await turn.undo();
    expect(deck.now.slides[1].shapes[1].text).toBe('Costs fell');
    expect(turn.state.undone).toEqual({ left: 0 });
  });

  it('in Ask first waits, applies what is chosen, and only then goes on', async () => {
    const { turn, deck, asked, left } = await run(
      'Shorter, please',
      [
        {
          say: 'I would shorten two slides.',
          changes: [set(1, 'Up 12%'), set(2, 'Costs down')],
          more: 'slide 3',
        },
        { say: 'Slide 3 as well.', changes: [set(3, 'New store')] },
      ],
      { automatic: false },
    );
    expect(turn.state.phase).toBe('waiting');
    expect(turn.state.proposal?.changes).toHaveLength(2);
    expect([deck.log, asked.length, left]).toEqual([[], 1, 1]);
    await turn.apply([turn.state.proposal!.changes[1].id], new AbortController().signal);
    expect(deck.now.slides.map(({ shapes }) => shapes[1].text)).toEqual([
      'Revenue rose 12%',
      'Costs down',
      'Open a store',
    ]);
    // The next part waits again.
    expect(turn.state).toMatchObject({ phase: 'waiting', say: 'Slide 3 as well.' });
    expect(JSON.stringify(asked[1].slice(-1)[0].content)).toContain('left out by the person');
    turn.discard();
    expect(turn.state.phase).toBe('done');
    expect(deck.log).toEqual(['edit 1']);
  });

  it('goes on by itself with a task that takes several answers', async () => {
    const { state, said, deck } = await run('Shorten everything', [
      {
        say: 'First slides 1 and 2.',
        changes: [set(1, 'Up 12%'), set(2, 'Costs down')],
        more: 'slide 3',
      },
      { say: 'All three are shorter now.', changes: [set(3, 'New store')], more: false },
    ]);
    expect(said(1)).toContain('DONE SO FAR');
    expect(said(1)).toContain('STILL TO DO\\nslide 3');
    expect(said(1)).toContain('Costs down');
    expect(state.rounds).toHaveLength(2);
    expect(state.say).toBe('All three are shorter now.');
    expect(state.earlier).toEqual(['First slides 1 and 2.']);
    expect(deck.now.slides[2].shapes[1].text).toBe('New store');
  });

  it('copies a slide, and changes the copy once it is there', async () => {
    const { state, said, deck, turn } = await run('Make a version of slide 1 for Berlin', [
      { say: 'First a copy.', changes: [{ op: 'duplicate', slide: 1 }], more: 'the copy' },
      (messages) => {
        // The copy has a number and objects of its own by now.
        expect(JSON.stringify(messages.slice(-1)[0].content)).toContain('4 slides');
        return { say: 'Slide 2 is the version for Berlin.', changes: [set(2, 'Berlin rose 12%')] };
      },
    ]);
    expect(said(1)).toContain('copied slide 1 after slide 1');
    expect(state.issues).toEqual([]);
    expect(deck.now.slides.map(({ shapes }) => shapes[1].text)).toEqual([
      'Revenue rose 12%',
      'Berlin rose 12%',
      'Costs fell',
      'Open a store',
    ]);
    await turn.undo();
    expect(deck.now.slideIds).toEqual(['s1', 's2', 's3']);
  });

  it('sends back what can’t be made, before anything is applied', async () => {
    const { state, asked, deck } = await run('Bigger', [
      {
        say: 'Done.',
        changes: [{ op: 'set', slide: 7, object: '3', size: 30 }, set(2, 'Costs down')],
      },
      { say: 'Done.', changes: [{ op: 'set', slide: 2, object: '3', size: 30 }] },
    ]);
    expect(asked).toHaveLength(2);
    expect(JSON.stringify(asked[1].slice(-1)[0].content)).toContain('there is no slide 7');
    expect(deck.log).toEqual(['edit 1']);
    expect(deck.now.slides[1].shapes[1]).toMatchObject({ text: 'Costs fell', font: { size: 30 } });
    expect(state.phase).toBe('done');
  });

  it('asks once about figures that would go, and then does as told', async () => {
    const change = { say: 'Without the number.', changes: [set(1, 'Revenue rose')] };
    const { asked, deck } = await run('Drop the percentages', [change, change]);
    expect(JSON.stringify(asked[1].slice(-1)[0].content)).toContain('12%');
    expect(deck.now.slides[0].shapes[1].text).toBe('Revenue rose');
  });

  it('asks about them however often it had to ask before, and names what is gone', async () => {
    const wrong = (object: string) => ({ op: 'set', slide: 1, object, text: 'We grew' });
    const { asked, said, state, deck } = await run('Say it better on slide 1', [
      { say: 'Better.', changes: [wrong('6')] },
      { say: 'Better.', changes: [wrong('5')] },
      { say: 'Better.', changes: [wrong('3')] },
      { say: 'Better now.', changes: [wrong('3')] },
    ]);
    expect(asked).toHaveLength(4);
    expect(said(3)).toContain('These figures would be gone from the deck: 12%');
    expect(deck.now.slides[0].shapes[1].text).toBe('We grew');
    expect(state.omitted.map((note) => note())).toContain(
      '这些数字从演示稿里不见了，请核对：12%。',
    );
  });

  it('looks at the result and puts it right', async () => {
    const deck = fakeDeck(deckOf(slides()), ['s2']);
    // PowerPoint grows the box, which then lies over the one below.
    deck.now.slides[1].shapes.push(shape('4', { text: 'Next steps', top: 180 }));
    deck.adjust = (patch) =>
      patch.shapeId === '3' && patch.text ? { ...patch, height: 120 } : patch;
    const { state, said } = await run(
      'More detail',
      [
        { say: 'I added detail.', changes: [set(2, 'Costs fell in every store')] },
        {
          say: 'I also moved the box below.',
          changes: [{ op: 'set', slide: 2, object: '4', y: 240 }],
        },
      ],
      { deck },
    );
    expect(said(1)).toContain('SEEN AFTER YOUR CHANGES');
    expect(said(1)).toContain('#3 lies over #4');
    expect(state.issues).toEqual([]);
    expect(deck.now.slides[1].shapes[2].top).toBe(240);
  });

  it('points to the op that places objects when they would overlap', async () => {
    const lower = { say: 'More room.', changes: [{ op: 'set', slide: 2, object: '2', y: 100 }] };
    const spaced = {
      say: 'More room.',
      changes: [{ op: 'arrange', slide: 2, objects: ['2', '3'], gap: 40 }],
    };
    const { said, deck, state } = await run('More room between them', [lower, spaced]);
    expect(said(1)).toMatch(/slide 2 #2 lies over #3; the op arrange works out places/);
    expect(deck.now.slides[1].shapes.map(({ top }) => top)).toEqual([20, 120]);
    expect(state.issues).toEqual([]);
  });

  it('takes back what was to put it right and made it worse', async () => {
    const deck = fakeDeck(deckOf(slides()), ['s2']);
    deck.now.slides[1].shapes.push(shape('4', { text: 'Next steps', top: 180 }));
    deck.now.slides[1].shapes.push(shape('5', { text: 'Who does it', top: 300 }));
    deck.adjust = (patch) =>
      patch.shapeId === '3' && patch.text ? { ...patch, height: 120 } : patch;
    const { state, asked } = await run(
      'More detail',
      [
        { say: 'I added detail.', changes: [set(2, 'Costs fell in every store')] },
        {
          say: 'I also moved the box below.',
          changes: [
            { op: 'set', slide: 2, object: '4', y: 290 },
            { op: 'set', slide: 2, object: '3', y: 250, h: 120 },
          ],
        },
      ],
      { deck },
    );
    expect(asked).toHaveLength(2);
    expect(deck.now.slides[1].shapes.map(({ top }) => top)).toEqual([20, 100, 180, 300]);
    expect(state.rounds).toHaveLength(1);
    expect(state.issues).toHaveLength(1);
    expect(state.phase).toBe('done');
  });

  it('names what is still wrong when it can’t be put right', async () => {
    const long = 'Costs fell in every store we have. '.repeat(20);
    const { state } = await run('Much longer', [
      { say: 'Longer.', changes: [set(2, long)] },
      { say: 'Longer.', changes: [set(2, long)] },
      { say: 'Longer.', changes: [set(2, long)] },
      { say: 'That is as much as it takes.', changes: [] },
    ]);
    expect(state.issues.map(({ person }) => person())).toEqual([
      expect.stringMatching(/^第 2 页“Costs fell in every stor…”的文字可能放不下$/),
    ]);
  });

  it('understands an answer that isn’t quite what was asked for', async () => {
    const fenced = await run('Hi', ['Here you go:\n```json\n{"say":"Hello!","changes":[]}\n```']);
    expect(fenced.state.say).toBe('Hello!');
    // Plain words are an answer, not an error.
    const plain = await run('Hi', ['Hello there.']);
    expect(plain.state).toMatchObject({ phase: 'done', say: 'Hello there.' });
    const broken = await run('Hi', ['{"say": "I will', { say: 'Sorry. Hello!' }]);
    expect(broken.asked).toHaveLength(2);
    expect(broken.state.say).toBe('Sorry. Hello!');
  });

  it('asks for less at once after an answer that was cut off', async () => {
    const cut = new ModelError('too long', 'response', undefined, false, '{"say":"');
    const { state, said } = await run('Everything', [cut, { say: 'In parts.', changes: [] }]);
    expect(said(1)).toContain('cut off');
    expect(state.say).toBe('In parts.');
  });

  it('knows the conversation so far', async () => {
    const turns = [
      { words: 'Shorten slide 2', say: 'I shortened it.', done: ['slide 2: text of #3'] },
      {
        words: 'And the title in blue',
        say: 'It is blue.',
        done: ['slide 2: color of #2'],
        undone: true,
      },
    ];
    const { asked } = await run('And now slide 3 too', [{ say: 'OK', changes: [] }], { turns });
    expect(asked[0].slice(1, 5).map(({ role }) => role)).toEqual([
      'user',
      'assistant',
      'user',
      'assistant',
    ]);
    expect(asked[0][2].content).toContain('[Changes made: slide 2: text of #3]');
    expect(asked[0][4].content).toContain('then taken back');
  });

  const cafes = {
    say: 'I will make 2 slides.',
    changes: [{ op: 'deck', pages: 2, brief: 'Our cafés' }],
  };
  it('in Ask first a whole deck goes to the deck builder, with its plan', async () => {
    const { state } = await run('A deck about our cafés', [cafes], { automatic: false });
    expect(state).toMatchObject({ phase: 'done', builder: { pages: 2, brief: 'Our cafés' } });
  });

  it('in Auto-edit plans and writes a whole deck, and corrects what can’t be used', async () => {
    const plan = {
      title: 'Our cafés',
      slides: ['Three cafés pay for themselves', 'A fourth opens in May'].map((title) => ({
        title,
        layout: 'bullets',
        points: ['One', 'Two'],
        sources: [],
      })),
    };
    const written = {
      title: 'Our cafés',
      slides: plan.slides.map(({ title }) => ({
        title,
        layout: 'bullets',
        bullets: ['One', 'Two'],
        notes: '',
        sources: [],
      })),
    };
    const { state, deck, said, states } = await run('A deck about our cafés', [
      cafes,
      plan,
      { ...written, slides: written.slides.slice(1) },
      written,
    ]);
    expect(said(3)).toContain('Answer again with the whole JSON');
    expect(deck.log).toEqual(['insert 2 after s3']);
    expect(state.rounds).toHaveLength(1);
    const phases = states.map(({ phase }) => phase).filter((one, i, all) => one !== all[i - 1]);
    expect(phases).toEqual([
      'reading',
      'thinking',
      'planning',
      'building',
      'changing',
      'checking',
      'done',
    ]);
  });

  it('improves the deck that is there when an answer brings another one, too', async () => {
    const again = {
      op: 'rebuild',
      slides: [1],
      as: [{ title: 'Revenue rose 12%', layout: 'statement' }],
    };
    const both = {
      say: 'Rebuilt for the board.',
      changes: [{ op: 'deck', pages: 3, brief: 'For the board' }, again],
    };
    const { asked, deck, state } = await run('Improve this deck for the board', [both]);
    expect(asked).toHaveLength(1);
    expect(deck.log).toEqual(['insert 1 after s1', 'remove s1']);
    expect(state.omitted).toEqual([]);
  });

  it('is asked once when it makes another deck that the request doesn’t speak of', async () => {
    const other = {
      say: 'Rebuilt for the board.',
      changes: [{ op: 'deck', pages: 3, brief: 'For the board' }],
    };
    const { asked, said, deck, state } = await run('Improve this deck for the board', [
      other,
      { say: 'Slide 2 is clearer.', changes: [set(2, 'Costs down')] },
    ]);
    expect(asked).toHaveLength(2);
    expect(said(1)).toContain('the presentation that is open to be improved');
    expect(deck.log).toEqual(['edit 1']);
    expect(state.steps).toContainEqual({ kind: 'returned', why: ['apart'] });
  });

  it('gives a copy what is meant for it, and asks where it can’t tell', async () => {
    const copy = { op: 'duplicate', slide: 1, after: 1 };
    const berlin = { op: 'set', slide: 2, object: '2', text: 'One, for Berlin' };
    const titles = (deck: FakeDeck) => deck.now.slides.map(({ shapes }) => shapes[0].text);
    const { asked, deck } = await run('Copy slide 1 for Berlin', [
      { say: 'Copied, with a new title.', changes: [copy, berlin] },
    ]);
    expect(asked).toHaveLength(1);
    expect(titles(deck)).toEqual(['One', 'One, for Berlin', 'Two', 'Three']);
    // With changes of other slides beside it, slide 2 may be meant.
    const several = await run('Copy slide 1 for Berlin, and thank everybody', [
      { say: 'Done.', changes: [copy, berlin, set(3, 'Thank you all')] },
      {
        say: 'Done.',
        changes: [{ ...copy, set: [{ ...berlin, slide: undefined }] }, set(3, 'Thank you all')],
      },
    ]);
    expect(several.asked).toHaveLength(2);
    expect(several.said(1)).toContain('slide 2 is “Two”, not the copy of slide 1');
    expect(titles(several.deck)).toEqual(['One', 'One, for Berlin', 'Two', 'Three']);
    expect(several.state.steps).toContainEqual({ kind: 'returned', why: ['other'] });
    // Where the request names the slide, it is that one.
    const named = await run('Copy slide 1 after it, and call slide 2 “One, for Berlin”', [
      { say: 'Done.', changes: [copy, berlin] },
    ]);
    expect(named.asked).toHaveLength(1);
    expect(titles(named.deck)).toEqual(['One', 'One', 'One, for Berlin', 'Three']);
  });

  it('gives a deck of its own what the open one says, and what was asked', async () => {
    const answers = [
      {
        say: 'A version for the staff.',
        changes: [{ op: 'deck', pages: 1, brief: 'As it is, for staff' }],
      },
      {
        title: 'For you',
        slides: [
          {
            title: 'Revenue rose 12%',
            layout: 'chart',
            points: ['12%'],
            tableId: 'none',
            sources: ['?'],
          },
        ],
      },
      {
        title: 'For you',
        slides: [
          {
            title: 'Revenue rose 12%',
            layout: 'bullets',
            bullets: ['12%'],
            notes: '',
            sources: ['?', 'slides'],
          },
        ],
      },
    ];
    const { asked, said, deck, state } = await run('做一份员工版本', answers);
    // A source that isn't one, and a chart without data, are no reason to start again.
    expect(asked).toHaveLength(3);
    for (const i of [1, 2]) {
      expect(said(i)).toContain('Revenue rose 12%');
      expect(said(i)).toContain('做一份员工版本');
    }
    expect(deck.log).toEqual(['insert 1 after s3']);
    const [change] = state.rounds[0].changes;
    expect(change.kind === 'add' && change.made.slides[0]).toMatchObject({
      layout: 'bullets',
      sources: [],
    });
  });

  it('makes a deck of what it is given, also when its form is mixed up', async () => {
    const [plan, written] = [
      {
        title: '员工版',
        notes: 'for staff',
        slides: [
          {
            title: '收入增长 12%',
            layout: 'Chart',
            points: ['增长 12%', '成本下降'],
            tableId: 'text-1',
          },
          { title: '团队风采', layout: 'image', bullets: ['感谢每一位伙伴'] },
          { title: '谢谢大家', layout: 'closing' },
        ],
      },
      {
        title: '员工版',
        slides: [
          // A chart of a table that isn't one, the plan's word for bullets, a picture nobody has.
          {
            title: '收入增长 12%',
            layout: 'chart',
            chart: { type: 'line', tableId: 'slides', category: 0, series: [1] },
          },
          { title: '团队风采', layout: 'image', imageId: 'team_photo', points: ['感谢每一位伙伴'] },
          { title: '谢谢大家！', layout: 'closing', subtitle: '期待下次相聚' },
        ],
      },
    ];
    const { asked, state } = await run('另做一份 3 页的员工版本', [
      { say: '好的。', changes: [{ op: 'deck', pages: 3, brief: '员工版' }] },
      plan,
      written,
    ]);
    expect(asked).toHaveLength(3);
    const [change] = state.rounds[0].changes;
    expect(change.kind === 'add' && change.made.slides).toMatchObject([
      { title: '收入增长 12%', layout: 'bullets', bullets: ['增长 12%', '成本下降'] },
      { title: '团队风采', layout: 'bullets', bullets: ['感谢每一位伙伴'] },
      { title: '谢谢大家！', layout: 'closing', subtitle: '期待下次相聚' },
    ]);
  });

  it('says what a plan is when it gets something else, and that none came in the end', async () => {
    const echo = { request: { brief: 'Our cafés', pages: 2 }, materials: [] };
    const plan = {
      title: 'Cafés',
      slides: [
        { title: 'One', layout: 'statement', points: [], sources: [] },
        { title: 'Two', layout: 'statement', points: [], sources: [] },
      ],
    };
    const written = {
      title: 'Cafés',
      slides: plan.slides.map(({ points: _points, ...one }) => ({ ...one, notes: '' })),
    };
    const { said, state } = await run('A deck about our cafés', [cafes, echo, plan, written]);
    expect(said(2)).toContain('not the request again');
    expect(said(2)).toContain('with 2 slides');
    expect(state.say).toBe(cafes.say);
    const states: TurnState[] = [];
    const queue: object[] = [cafes, echo, echo, echo];
    const deck = fakeDeck(deckOf(slides()), []);
    const turn = new DeckTurn({
      words: 'A deck about our cafés',
      automatic: true,
      turns: [],
      access: deck,
      editor: createDeckEditor(deck),
      context: { materials: [], includeImages: false },
      request: async () => JSON.stringify(queue.shift()),
      onChange: (now) => states.push(now),
    });
    await expect(turn.run(new AbortController().signal)).rejects.toThrow(
      '模型没有给出可用的演示稿。请重试，或换一个模型。',
    );
    // It doesn't say that the deck is there.
    expect(turn.state.say).toBe('');
  });

  it('takes a slide from the plan when it can’t be used after three tries', async () => {
    const plan = {
      title: 'Cafés',
      slides: ['One', 'Two'].map((title) => ({
        title,
        layout: 'bullets',
        points: [`About ${title}`],
        sources: [],
      })),
    };
    const wrong = {
      title: 'Cafés',
      slides: [{ title: 'x'.repeat(80), layout: 'bullets', bullets: ['a'] }],
    };
    const { asked, state } = await run('A deck about our cafés', [
      cafes,
      plan,
      wrong,
      wrong,
      wrong,
    ]);
    expect(asked).toHaveLength(5);
    const [change] = state.rounds[0].changes;
    expect(change.kind === 'add' && change.made.slides).toMatchObject([
      { title: 'One', bullets: ['About One'] },
      { title: 'Two', bullets: ['About Two'] },
    ]);
  });

  it('sends back a deck with figures from nowhere once, and names those that stay', async () => {
    const plan = (point: string) => ({
      title: 'Our cafés',
      slides: [{ title: 'Guests are happy', layout: 'bullets', points: [point], sources: [] }],
    });
    const written = {
      title: 'Our cafés',
      slides: [
        {
          title: 'Guests are happy',
          layout: 'bullets',
          bullets: ['92% are happy'],
          notes: '',
          sources: [],
        },
      ],
    };
    const one = { ...cafes, changes: [{ op: 'deck', pages: 1, brief: 'Our cafés' }] };
    const { said, state } = await run('A deck about our cafés', [
      one,
      plan('92% are happy'),
      plan('They are happy'),
      written,
      written,
    ]);
    expect(said(2)).toContain('92%');
    expect(said(4)).toContain('92%');
    expect(state.omitted.map((note) => note())).toEqual([
      '请核对：92% 在演示稿、资料和对话里都找不到。',
    ]);
  });

  it('a deck takes the place of the empty slide a new presentation starts with', async () => {
    const empty = fakeDeck(deckOf([[shape('2', { type: 'Placeholder', text: '' })]]), ['s1']);
    const { state, deck } = await run(
      'A deck about our cafés',
      [
        { ...cafes, changes: [{ op: 'deck', pages: 1, brief: 'Our cafés' }] },
        { title: 'Cafés', slides: [{ title: 'Cafés', layout: 'cover', points: [], sources: [] }] },
        { title: 'Cafés', slides: [{ title: 'Cafés', layout: 'cover', notes: '', sources: [] }] },
      ],
      { deck: empty },
    );
    expect(state.phase).toBe('done');
    expect(deck.now.slideIds).toEqual(['new-1']);
  });

  it('goes on where it failed when it is run again', async () => {
    const deck = fakeDeck(deckOf(slides()), []);
    const answers: (object | Error)[] = [
      { say: 'First.', changes: [set(1, 'Up 12%')], more: 'slide 2' },
      new Error('The connection broke.'),
      { say: 'All done.', changes: [set(2, 'Costs down')] },
    ];
    const asked: string[] = [];
    const turn = new DeckTurn({
      words: 'Shorten 1 and 2',
      automatic: true,
      turns: [],
      access: deck,
      editor: createDeckEditor(deck),
      context: { materials: [], includeImages: false },
      request: async (messages) => {
        asked.push(JSON.stringify(messages.slice(-1)[0].content));
        const next = answers.shift()!;
        if (next instanceof Error) throw next;
        return JSON.stringify(next);
      },
      onChange: () => {},
    });
    const { signal } = new AbortController();
    await expect(turn.run(signal)).rejects.toThrow('The connection broke.');
    await turn.run(signal);
    expect(asked[2]).toContain('STILL TO DO');
    expect(deck.log).toEqual(['edit 1', 'edit 1']);
    await turn.undo();
    expect(deck.now.slides.map(({ shapes }) => shapes[1].text)).toEqual([
      'Revenue rose 12%',
      'Costs fell',
      'Open a store',
    ]);
  });

  it('keeps what is done when it is stopped, and says what it did for the next turn', async () => {
    const deck = fakeDeck(deckOf(slides()), []);
    const stop = new AbortController();
    const answers = [{ say: 'First.', changes: [set(1, 'Up 12%')], more: 'the rest' }];
    const turn = new DeckTurn({
      words: 'Shorten everything',
      automatic: true,
      turns: [],
      access: deck,
      editor: createDeckEditor(deck),
      context: { materials: [], includeImages: false },
      request: async () => {
        const next = answers.shift();
        if (next) return JSON.stringify(next);
        stop.abort();
        throw new DOMException('Stopped', 'AbortError');
      },
      onChange: () => {},
    });
    await expect(turn.run(stop.signal)).rejects.toThrow();
    expect(turn.state.rounds).toHaveLength(1);
    expect(turn.past()).toEqual({
      words: 'Shorten everything',
      say: 'First.',
      done: ['slide 1 #3: text (was “Revenue rose 12%”)'],
      slides: ['s1'],
      left: 'the rest',
      stopped: true,
    });
    await turn.undo();
    expect(deck.now.slides[0].shapes[1].text).toBe('Revenue rose 12%');
    expect(turn.past().undone).toBe(true);
    expect(turn.past().stopped).toBeUndefined();
  });

  it('tells the next request that the one before came to nothing', async () => {
    const { asked } = await run('No, keep them apart', [{ say: 'They are.', changes: [] }], {
      turns: [{ words: 'Put slides 1 and 2 on one', say: '', done: [], stopped: true }],
    });
    expect(asked[0][2].content).toBe(
      '[No changes were made to the deck.]\n[It was stopped, or failed, before it was done.]',
    );
  });
});

describe('what a later request knows of changes that were only proposed', () => {
  const both = { say: 'Shorter now.', changes: [set(1, 'Up 12%'), set(2, 'Costs down')] };

  it('is all of them, until they are applied', async () => {
    const { turn } = await run('Shorten slides 1 and 2', [both], { automatic: false });
    expect(turn.past()).toEqual({
      words: 'Shorten slides 1 and 2',
      say: 'Shorter now.',
      done: [],
      slides: [],
      proposed: JSON.stringify(both.changes),
    });
    const { changes } = turn.state.proposal!;
    turn.leave([changes[1].id]);
    expect(turn.chosen).toEqual([changes[0].id]);
    await turn.apply(turn.chosen, new AbortController().signal);
    expect(turn.past()).toEqual({
      words: 'Shorten slides 1 and 2',
      say: 'Shorter now.',
      done: [
        'slide 1 #3: text (was “Revenue rose 12%”)',
        'left out by the person: slide 2 #3: text (was “Costs fell”)',
      ],
      slides: ['s1'],
    });
  });

  it('is there after they were turned down, too', async () => {
    const { turn } = await run('Shorten slides 1 and 2', [both], { automatic: false });
    turn.discard();
    expect(turn.past().proposed).toBe(JSON.stringify(both.changes));
  });

  it('is in short when it is long', async () => {
    const long = Array.from({ length: 200 }, () => set(2, 'Costs down'));
    const { turn } = await run('Shorten slide 2', [{ say: 'Shorter.', changes: long }], {
      automatic: false,
    });
    expect(turn.past().proposed).toBe('slide 2 #3: text (was “Costs fell”)');
  });
});

describe('a turn with objects selected', () => {
  const selected = (ids = ['3']) => fakeDeck(deckOf(slides(), { selectedShapeIds: ids }), ['s2']);
  const blue = (slide: number, object: string) => ({ op: 'set', slide, object, color: '#2447A8' });

  it('tells the model that only they may change', async () => {
    const { said } = await run('Make it blue', [{ say: 'Blue now.', changes: [blue(2, '3')] }], {
      deck: selected(),
    });
    expect(said(0)).toContain('slide 2, on it #3. Only these objects may change.');
    expect(said(0)).toContain('\\"beyond\\": true');
  });

  it('sends changes to anything else back, and leaves them out in the end', async () => {
    const answer = { say: 'Blue now.', changes: [blue(2, '3'), blue(2, '2'), blue(1, '3')] };
    const { state, deck, said, left } = await run('Make it blue', [answer, answer], {
      deck: selected(),
    });
    expect(said(1)).toContain('Only the selected objects may change (slide 2: #3)');
    expect(said(1)).toContain('slide 1 #3: fontColor; slide 2 #2: fontColor');
    expect(left).toBe(0);
    expect(deck.log).toEqual(['edit 1']);
    expect(deck.now.slides[1].shapes.map(({ font }) => font!.color)).toEqual([
      '#18202F',
      '#2447A8',
    ]);
    expect(state.omitted.map((note) => note())).toEqual([
      '只改选中的 1 个对象，没有采用对其他内容的 2 项改动。',
    ]);
  });

  it('lets the model go beyond them when the request does', async () => {
    const add = { op: 'add', after: 2, as: [{ title: 'Next steps', layout: 'statement' }] };
    const { state, deck, left } = await run(
      'Add a slide with next steps',
      [
        { say: 'Added.', changes: [add] },
        { say: 'Added.', changes: [add], beyond: true },
      ],
      { deck: selected() },
    );
    expect(left).toBe(0);
    expect(deck.log).toEqual(['insert 1 after s2']);
    expect(state.omitted).toEqual([]);
  });

  it.each([
    ['Make the whole slide blue', 1],
    ['把第 1 页也改成蓝色', 1],
    ['整份演示稿都改成蓝色', 1],
  ])('needs nobody to say so when the words name more: %s', async (words) => {
    const { deck, said, left } = await run(
      words,
      [{ say: 'Blue now.', changes: [blue(1, '3'), blue(2, '2')] }],
      { deck: selected() },
    );
    expect(left).toBe(0);
    expect(said(0)).not.toContain('Only these objects may change');
    expect(deck.log).toEqual(['edit 2']);
  });

  it('is about the slide when the cursor is only in a text', async () => {
    const deck = selected();
    const read = deck.read;
    deck.read = async (scope) => ({
      ...(await read(scope)),
      ...(scope === 'selected' && { typing: true }),
    });
    const { said, left } = await run('Shorter', [{ say: 'Done.', changes: [blue(2, '2')] }], {
      deck,
    });
    expect(said(0)).toContain('slide 2, with the cursor in #3');
    expect(left).toBe(0);
    expect(deck.log).toEqual(['edit 1']);
  });
});

describe('changes that can’t be made', () => {
  it('are left out after two tries, and the person hears of it', async () => {
    const answer = { say: 'Moved it.', changes: [set(2, 'Costs down'), set(9, 'Nothing there')] };
    const { state, deck } = await run('Shorter', [answer, answer, answer]);
    expect(deck.log).toEqual(['edit 1']);
    expect(state.omitted.map((note) => note())).toEqual(['有 1 项改动做不到，已略过。']);
  });
});

// In the window on a Mac each question to PowerPoint takes long. The deck is read quickly, and
// only what is worked on is read in full.
describe('a deck that is slow to read', () => {
  const many = (n = 8) =>
    Array.from({ length: n }, (_, i) => [
      title(`Slide ${i + 1}`),
      shape('3', { text: `Point ${i + 1}` }),
    ]);
  const slow = (selected = ['s2']) => {
    const deck = fakeDeck(deckOf(many()), selected, { slow: true });
    const read = vi.spyOn(deck, 'read');
    return { deck, read };
  };

  it('is told from its selected slides, and the texts of the others', async () => {
    const { deck, read } = slow();
    const { said } = await run('What is it about?', [{ say: 'Points.', changes: [] }], { deck });
    expect(deck.log).toEqual(['overview']);
    expect(read).not.toHaveBeenCalled();
    expect(said(0)).toContain('Slide 2 (selected)');
    expect(said(0)).toContain('#3 text 40,100 400×60 18pt #333333');
    expect(said(0)).toContain('Slide 7 (without fonts and colors)');
    expect(said(0)).toContain('#3 text 40,100 400×60 \\"Point 7');
  });

  it('reads the slides that are changed in full first, and only those again afterwards', async () => {
    const { deck, read } = slow();
    const { state, turn } = await run('Shorter', [{ say: 'Done.', changes: [set(5, 'Five')] }], {
      deck,
    });
    expect(deck.log).toEqual(['overview', 'complete s5', 'edit 1']);
    expect(state.rounds[0].before.slides[4].shapes[1].font?.size).toBe(18);
    await turn.undo();
    expect(deck.log.slice(3)).toEqual(['overview', 'complete s5', 'edit 1']);
    expect(deck.now.slides[4].shapes[1].text).toBe('Point 5');
    expect(read).not.toHaveBeenCalled();
  });

  it.each([
    ['the slides the words name', 'Make slide 6 clearer', [{ say: 'Fine.', changes: [] }], 's6'],
    [
      'the slides the model asks for',
      'Are the sizes the same?',
      [
        { say: '', changes: [], read: [3, 4] },
        { say: 'Yes.', changes: [] },
      ],
      's3 s4',
    ],
    [
      'the slides whose words are replaced',
      'Say item, not point',
      [
        {
          say: 'Done.',
          changes: [{ op: 'replace', slides: 'all', find: 'point 7', with: 'item 7' }],
        },
      ],
      's7',
    ],
    [
      'all slides for a style of all',
      'Titles in blue',
      [
        {
          say: 'Done.',
          changes: [{ op: 'style', slides: 'all', role: 'title', color: '#2447A8' }],
        },
      ],
      's1 s3 s4 s5 s6 s7 s8',
    ],
    [
      'the neighbours of a new slide, whose look it takes',
      'Add next steps after 6',
      [
        {
          say: 'Added.',
          changes: [{ op: 'add', after: 6, as: [{ title: 'Next steps', layout: 'statement' }] }],
        },
      ],
      's5 s6 s7',
    ],
  ])('reads %s', async (_, words, answers, ids) => {
    const { deck, read } = slow();
    await run(words, answers, { deck });
    expect(deck.log.filter((line) => line.startsWith('complete')).join('; ')).toBe(
      `complete ${ids}`,
    );
    expect(read).not.toHaveBeenCalled();
  });

  it('moves slides without reading any of them', async () => {
    const { deck, read } = slow();
    const { turn } = await run(
      'Put 8 first',
      [{ say: 'Done.', changes: [{ op: 'move', slides: [8], after: 0 }] }],
      { deck },
    );
    expect(deck.now.slideIds[0]).toBe('s8');
    await turn.undo();
    expect(deck.now.slideIds).toEqual(deckOf(many()).slideIds);
    expect(deck.log.filter((line) => line.startsWith('complete'))).toEqual([]);
    expect(read).not.toHaveBeenCalled();
  });
});

describe('another presentation in front', () => {
  it('is left alone, and the person hears why', async () => {
    const deck = fakeDeck(deckOf(slides()), []);
    let away = false;
    deck.sameDocument = () => !away;
    const { turn } = await run('Shorter', [{ say: 'Done.', changes: [set(2, 'Costs down')] }], {
      deck,
    });
    away = true;
    await expect(turn.undo()).rejects.toThrow('当前演示稿已切换或另存');
    expect(turn.state.undone).toBeUndefined();
    away = false;
    await turn.undo();
    expect(deck.now.slides[1].shapes[1].text).toBe('Costs fell');
  });

  it('gets no new slides, and none of its own is taken out', async () => {
    const deck = fakeDeck(deckOf(slides()), []);
    let away = false;
    deck.sameDocument = () => !away;
    const add = { op: 'add', after: 2, as: [{ title: 'Next steps', layout: 'statement' }] };
    await expect(
      run(
        'Add next steps',
        [
          () => {
            away = true;
            return { say: 'Added.', changes: [add] };
          },
        ],
        { deck },
      ),
    ).rejects.toThrow('当前演示稿已切换或另存');
    expect(deck.log).toEqual([]);
  });
});

describe('when something goes wrong halfway', () => {
  const next = { title: 'Next steps', layout: 'statement' };
  /** A turn whose answers come one after the other, run and run again by the test. */
  function halfway(deck: FakeDeck, answers: object[], automatic = true) {
    const asked: string[] = [];
    const turn = new DeckTurn({
      words: 'Shorten this and delete the last slide',
      automatic,
      turns: [],
      access: deck,
      editor: createDeckEditor(deck),
      context: { materials: [], includeImages: false },
      request: async (messages) => {
        asked.push(JSON.stringify(messages.slice(-1)[0].content));
        return JSON.stringify(answers.shift());
      },
      onChange: () => {},
    });
    return { turn, asked, signal: new AbortController().signal };
  }

  it('doesn’t say that something was done when nothing could be', async () => {
    const deck = fakeDeck(deckOf(slides()), []);
    deck.apply = async () => {
      throw new Error('PowerPoint is busy.');
    };
    const { turn, signal } = halfway(deck, [
      { say: 'It is shorter now.', changes: [set(1, 'Up 12%')] },
    ]);
    await expect(turn.run(signal)).rejects.toThrow('PowerPoint is busy.');
    expect(turn.state.say).toBe('');
  });

  it('knows what is done when it is tried again, and shows only that', async () => {
    const deck = fakeDeck(deckOf(slides()), []);
    const insert = deck.insert;
    deck.insert = async () => {
      throw new Error('PowerPoint is busy.');
    };
    const { turn, asked, signal } = halfway(deck, [
      {
        say: 'Shorter, and one more.',
        changes: [set(1, 'Up 12%'), { op: 'add', after: 3, as: [next] }],
      },
      { say: 'Added.', changes: [{ op: 'add', after: 3, as: [next] }] },
    ]);
    await expect(turn.run(signal)).rejects.toThrow('PowerPoint is busy.');
    expect(turn.state.rounds[0].changes.map(({ kind }) => kind)).toEqual(['edit']);
    deck.insert = insert;
    await turn.run(signal);
    expect(asked[1]).toContain('DONE SO FAR FOR THIS REQUEST\\nslide 1 #3: text (was');
    expect(deck.log).toEqual(['edit 1', 'insert 1 after s3']);
    await turn.undo();
    expect(deck.now.slideIds).toEqual(['s1', 's2', 's3']);
    expect(deck.now.slides[0].shapes[1].text).toBe('Revenue rose 12%');
  });

  it('takes the rest back when Undo is pressed again', async () => {
    const deck = fakeDeck(deckOf(slides()), []);
    const { turn, signal } = halfway(deck, [
      { say: 'Done.', changes: [set(1, 'Up 12%'), { op: 'delete', slides: [3] }] },
    ]);
    await turn.run(signal);
    const read = deck.read;
    deck.read = async () => {
      throw new Error('PowerPoint is busy.');
    };
    await expect(turn.undo()).rejects.toThrow('PowerPoint is busy.');
    expect(deck.log.filter((line) => line.startsWith('restore'))).toHaveLength(1);
    deck.read = read;
    await turn.undo();
    expect(deck.log.filter((line) => line.startsWith('restore'))).toHaveLength(1);
    expect(deck.now.slides.map(({ shapes }) => shapes[1].text)).toEqual([
      'Revenue rose 12%',
      'Costs fell',
      'Open a store',
    ]);
  });

  it('lets a waiting proposal go when what came before it is taken back', async () => {
    const deck = fakeDeck(deckOf(slides()), []);
    const { turn, signal } = halfway(
      deck,
      [
        { say: 'First.', changes: [set(1, 'Up 12%')], more: 'the rest' },
        { say: 'Then.', changes: [set(2, 'Costs down')] },
      ],
      false,
    );
    await turn.run(signal);
    await turn.apply([turn.state.proposal!.changes[0].id], signal);
    expect(turn.state.proposal).toBeDefined();
    await turn.undo();
    expect(turn.state).toMatchObject({ phase: 'done', undone: { left: 0 } });
    expect(turn.state.proposal).toBeUndefined();
  });

  it('keeps a slide that the person has changed since, beside the new one', async () => {
    const deck = fakeDeck(deckOf(slides()), []);
    const { turn, signal } = halfway(
      deck,
      [
        {
          say: 'Made again.',
          changes: [{ op: 'rebuild', slides: [2], as: [{ ...next, notes: '' }] }],
        },
      ],
      false,
    );
    await turn.run(signal);
    deck.now.slides[1].shapes[1].text = 'Costs fell by 4%, I just heard';
    await turn.apply([turn.state.proposal!.changes[0].id], signal);
    expect(deck.now.slideIds).toEqual(['s1', 's2', 'new-1', 's3']);
    expect(turn.state.omitted.map((note) => note())).toEqual([
      '第 2 页在读取后改过，所以原页保留，新页在它后面。',
    ]);
  });

  it('says which slides had to stay in this window, and what to do about them', async () => {
    const deck = fakeDeck(deckOf(slides()), []);
    deck.remove = async () => {
      throw new FixedSlideError(
        '这个窗口没法原样恢复这一页的背景或母版，所以没有删除或复制它。请用 PowerPoint 里的窗格来做，或直接在 PowerPoint 中操作。',
      );
    };
    const { turn, signal } = halfway(
      deck,
      [
        {
          say: 'Done.',
          changes: [
            { op: 'rebuild', slides: [1], as: [{ ...next, notes: 'Revenue rose 12%' }] },
            { op: 'delete', slide: 3 },
          ],
        },
      ],
      false,
    );
    await turn.run(signal);
    await turn.apply(
      turn.state.proposal!.changes.map(({ id }) => id),
      signal,
    );
    expect(deck.now.slideIds).toEqual(['s1', 'new-1', 's2', 's3']);
    // What wasn't done isn't shown as done.
    expect(turn.state.rounds.map(({ changes }) => changes.map(({ kind }) => kind))).toEqual([
      ['rebuild'],
    ]);
    const notes = () =>
      turn.state.omitted.map((note) => note()).filter((one) => /窗口|window/.test(one));
    expect(notes()).toEqual([
      '第 1 页的原页还在，新页在它后面。这个窗口没法原样恢复这一页的背景或母版，所以没有删除或复制它。请用 PowerPoint 里的窗格来做，或直接在 PowerPoint 中操作。',
      '第 3 页：这个窗口没法原样恢复这一页的背景或母版，所以没有删除或复制它。请用 PowerPoint 里的窗格来做，或直接在 PowerPoint 中操作。',
    ]);
    setUiLanguage('en');
    expect(notes()).toEqual([
      'Slide 1 is still there, before the new one. This window can’t bring this slide’s background or master back as it is, so the slide wasn’t deleted or copied. Use the pane inside PowerPoint, or do it in PowerPoint yourself.',
      'Slide 3: This window can’t bring this slide’s background or master back as it is, so the slide wasn’t deleted or copied. Use the pane inside PowerPoint, or do it in PowerPoint yourself.',
    ]);
  });
});

describe('a translation', () => {
  const zh = (selected: string[] = []) =>
    fakeDeck(
      deckOf([
        [title('季度汇报'), shape('3', { text: '收入增长 12%' })],
        [title('成本'), shape('3', { text: '成本下降了' }), shape('4', { text: 'ACME 2026' })],
      ]),
      selected,
    );
  const put = (slide: number, object: string, text: string) => ({
    op: 'set',
    slide,
    object,
    text,
  });

  it('goes on until every text is translated, whatever the model says', async () => {
    const { deck, asked, said, state } = await run(
      '把整份翻译成英文',
      [
        { say: 'All of it is in English now.', changes: [put(1, '2', 'Quarterly report')] },
        {
          say: 'The rest, too.',
          changes: [
            put(1, '3', 'Revenue grew 12%'),
            put(2, '2', 'Costs'),
            put(2, '3', 'Costs fell'),
          ],
        },
      ],
      { deck: zh() },
    );
    expect(asked).toHaveLength(2);
    expect(said(1)).toContain('not translated yet: slide 1 #3, slide 2 #2, slide 2 #3');
    expect(deck.now.slides.flatMap(({ shapes }) => shapes.map(({ text }) => text))).toEqual([
      'Quarterly report',
      'Revenue grew 12%',
      'Costs',
      'Costs fell',
      'ACME 2026',
    ]);
    expect(state.omitted).toEqual([]);
  });

  it('is about the slides it names, and says what stays as it was', async () => {
    const one = { say: 'Slide 2 is in English.', changes: [put(2, '2', 'Costs')] };
    const none = { say: 'There is nothing left.', changes: [] };
    const { asked, state } = await run('把第 2 页翻译成英文', [one, none, none], { deck: zh() });
    expect(JSON.stringify(asked[1].slice(-1)[0].content)).not.toContain('yet: slide 1');
    expect(asked).toHaveLength(3);
    expect(state.omitted.map((note) => note())).toEqual(['还有 1 处没有翻译。']);
    // With a slide selected and none named, it is that one.
    const here = await run(
      '翻译成英文',
      [{ ...one, changes: [...one.changes, put(2, '3', 'Down')] }],
      {
        deck: zh(['s2']),
      },
    );
    expect(here.asked).toHaveLength(1);
  });

  it('into Chinese works the same way', async () => {
    const { asked, said } = await run('Translate slide 1 into Chinese', [
      { say: '好了。', changes: [set(1, '收入增长 12%')] },
      { say: '标题也译好了。', changes: [put(1, '2', '一')] },
    ]);
    expect(asked).toHaveLength(1);
    expect(said(0)).toContain('Translate slide 1');
    const deck = fakeDeck(
      deckOf([
        [title('Our quarterly report'), shape('3', { text: 'Revenue rose in every store' })],
      ]),
    );
    const both = await run(
      '全部翻译成中文',
      [
        { say: '好了。', changes: [put(1, '2', '季度汇报')] },
        { say: '都好了。', changes: [put(1, '3', '每家门店的收入都增长了')] },
      ],
      { deck },
    );
    expect(both.asked).toHaveLength(2);
  });
});

describe('a model that goes on when it is done', () => {
  const plan = {
    title: 'Three steps',
    layout: 'process',
    steps: [{ title: 'Lease', detail: 'May' }],
  };
  const thanks = { title: 'Thank you', layout: 'closing' };

  it('isn’t followed over what is finished', async () => {
    // A small model took “more” for ideas, and made the same slide again, with an extra one.
    const { state, deck, left } = await run('Make the plan on slide 3 a process', [
      {
        say: 'Slide 3 is a process now.',
        changes: [{ op: 'rebuild', slides: [3], as: [plan] }],
        more: 'improve the other slides, or the style',
      },
      {
        say: 'I made slide 3 a process, with a last slide.',
        changes: [{ op: 'rebuild', slides: [3], as: [plan, thanks] }],
        more: 'improve the style',
      },
      { say: 'Again.', changes: [{ op: 'rebuild', slides: [3], as: [plan] }] },
    ]);
    expect(left).toBe(1);
    expect(deck.now.slideIds).toEqual(['s1', 's2', 'new-1']);
    expect(state.rounds).toHaveLength(1);
    expect(state.say).toBe('Slide 3 is a process now.');
    expect(state.omitted).toEqual([]);
  });

  it('is followed to slides it hasn’t come to, without the rest', async () => {
    const { deck, state } = await run('Rework the deck', [
      {
        say: 'One.',
        changes: [{ op: 'rebuild', slides: [1], as: [{ ...plan, title: 'A' }] }],
        more: '2',
      },
      {
        say: 'Two.',
        changes: [
          { op: 'rebuild', slides: [1], as: [{ ...plan, title: 'A' }] },
          { op: 'rebuild', slides: [2], as: [{ ...plan, title: 'B' }] },
          { op: 'style', slides: 'all', role: 'title', size: 26 },
        ],
      },
    ]);
    expect(state.rounds.map(({ changes }) => changes.map(({ kind }) => kind))).toEqual([
      ['rebuild'],
      // One size for all titles, also for that of the first new slide.
      ['edit', 'edit', 'rebuild'],
    ]);
    expect(deck.now.slideIds).toEqual(['new-1', 'new-2', 's3']);
  });

  it('puts right only what is wrong', async () => {
    const deck = fakeDeck(deckOf(slides()), ['s2']);
    deck.now.slides[1].shapes.push(shape('4', { text: 'Next steps', top: 180 }));
    deck.adjust = (patch) =>
      patch.shapeId === '3' && patch.text ? { ...patch, height: 120 } : patch;
    await run(
      'More detail on slide 2',
      [
        { say: 'I added detail.', changes: [set(2, 'Costs fell in every store')] },
        {
          say: 'I moved the box below, and gave slide 1 more, too.',
          changes: [{ op: 'set', slide: 2, object: '4', y: 240 }, set(1, 'Revenue rose a lot')],
        },
      ],
      { deck },
    );
    expect(deck.now.slides[1].shapes[2].top).toBe(240);
    expect(deck.now.slides[0].shapes[1].text).toBe('Revenue rose 12%');
  });
});

describe('a question', () => {
  const answer = {
    say: 'It says that revenue rose. I would delete slide 3.',
    changes: [{ op: 'delete', slides: [3] }],
    more: 'slide 2',
  };

  it('is answered, and changes nothing by itself, in Auto-edit either', async () => {
    const { state, deck, said, asked, turn } = await run('What is this deck about?', [answer]);
    expect(said(0)).toContain('This is a question');
    expect(asked).toHaveLength(1);
    expect(deck.log).toEqual([]);
    expect(state).toMatchObject({ phase: 'waiting', question: true });
    // It is there to be applied, all the same.
    await turn.apply(
      state.proposal!.changes.map(({ id }) => id),
      new AbortController().signal,
    );
    expect(deck.now.slideIds).toEqual(['s1', 's2']);
    expect(turn.state.phase).toBe('done');
  });

  it('isn’t sent back for changes that can’t be made', async () => {
    const wrong = { say: 'It is about revenue.', changes: [set(9, 'x')] };
    const { state, asked } = await run('这份稿子主要想说什么？', [wrong]);
    expect(asked).toHaveLength(1);
    expect(state).toMatchObject({ phase: 'done', say: 'It is about revenue.' });
    expect(state.omitted).toEqual([]);
  });

  it('isn’t answered with figures from nowhere, or it says so', async () => {
    const made = { say: 'Slide 1 has figures of 2024 and 2025, slide 2 has none.' };
    const right = { say: 'Revenue rose 12% (slide 1). The text is 18 pt.' };
    const once = await run('Is anything unclear?', [made, right]);
    expect(once.asked).toHaveLength(2);
    expect(once.said(1)).toContain('2024, 2025');
    expect(once.state).toMatchObject({ phase: 'done', say: right.say });
    expect(once.state.omitted).toEqual([]);
    const twice = await run('Is anything unclear?', [made, made]);
    expect(twice.asked).toHaveLength(2);
    expect(twice.state.say).toBe(made.say);
    expect(twice.state.omitted.map((note) => note())).toEqual([
      '请核对：2024、2025 在演示稿、资料和对话里都找不到。',
    ]);
  });

  it('keeps the first answer when the second is worse', async () => {
    const first = { say: 'Slide 1 says 12%, slide 2 of 2024 says nothing.' };
    const claims = { say: 'I have changed the year on slide 2.' };
    const { state, asked, deck } = await run('Is anything unclear?', [first, claims]);
    expect(asked).toHaveLength(2);
    expect(deck.log).toEqual([]);
    expect(state.say).toBe(first.say);
    expect(state.omitted.map((note) => note())).toEqual([
      '请核对：2024 在演示稿、资料和对话里都找不到。',
    ]);
    const only = await run('Is anything unclear?', [claims]);
    expect(only.state.omitted.map((note) => note())).toEqual(['这次只是回答，没有改动演示稿。']);
  });

  it('is answered in its own language', async () => {
    const ask = async (words: string) => (await run(words, [{ say: 'Ja.' }])).said(0);
    expect(await ask('这份稿子主要想说什么？')).toContain('Write think and say in Chinese');
    expect(await ask('このスライドは何ですか？')).toContain('Write think and say in Japanese');
    expect(await ask('이 발표는 무엇에 관한 것입니까?')).toContain('Write think and say in Korean');
    expect(await ask('Worum geht es?')).toContain('Write think and say in the language of the');
    expect(await ask('What is slide 4 in German?')).toContain('Write think and say in English');
  });

  it('that asks for something is a request', async () => {
    const { deck, said } = await run('Can you shorten slide 2?', [
      { say: 'Done.', changes: [set(2, 'Costs down')] },
    ]);
    expect(said(0)).not.toContain('This is a question');
    expect(deck.log).toEqual(['edit 1']);
  });
});

describe('a request about looks', () => {
  it('leaves the words alone, whatever an answer does to them', async () => {
    const blue = (slide: number, text?: string) => ({
      op: 'set',
      slide,
      object: '3',
      fill: '#2447A8',
      color: '#FFFFFF',
      ...(text && { text }),
    });
    const { asked, deck, state } = await run('Blue boxes with white text', [
      { say: 'Blue and white.', changes: [blue(1, 'Revenue rose'), blue(2)] },
    ]);
    expect(asked).toHaveLength(1);
    expect(
      deck.now.slides.slice(0, 2).map(({ shapes }) => [shapes[1].text, shapes[1].fill]),
    ).toEqual([
      ['Revenue rose 12%', '#2447A8'],
      ['Costs fell', '#2447A8'],
    ]);
    expect(state.omitted).toEqual([]);
  });
});

describe('a request about a title', () => {
  it('leaves the same words in other texts alone', async () => {
    const deck = () =>
      fakeDeck(
        deckOf([[title('Up 12%'), shape('3', { text: 'Revenue is up 12% in all stores' })]]),
      );
    const back = {
      say: 'The title is as it was.',
      changes: [{ op: 'replace', slides: [1], find: 'Up 12%', with: 'Overview' }],
    };
    const { deck: titled } = await run('Put the old title back', [back], { deck: deck() });
    expect(titled.now.slides[0].shapes.map(({ text }) => text)).toEqual([
      'Overview',
      'Revenue is up 12% in all stores',
    ]);
    // A word that is to change everywhere does, in a title that is nothing else, too.
    const { deck: everywhere } = await run(
      'Say “Overview” instead of “Up 12%” everywhere',
      [back, back],
      { deck: deck() },
    );
    expect(everywhere.now.slides[0].shapes[1].text).toContain('overview');
  });
});

describe('taking back what an earlier request did', () => {
  /** Two requests that changed something, and one more with `answers`. */
  async function after(words: string, answers: object[], automatic = true) {
    const deck = fakeDeck(deckOf(slides()), []);
    const editor = createDeckEditor(deck);
    const turns: DeckTurn[] = [];
    const asked: ChatMessage[][] = [];
    const ask = async (said: string, queue: object[], auto = true) => {
      const before = [...turns];
      const turn = new DeckTurn({
        words: said,
        automatic: auto,
        turns: before.map((one) => one.past()),
        access: deck,
        editor,
        earlier: before,
        context: { materials: [], includeImages: false },
        request: async (messages) => {
          asked.push(structuredClone(messages));
          return JSON.stringify(queue.shift());
        },
        onChange: () => {},
      });
      turns.push(turn);
      await turn.run(new AbortController().signal);
      return turn;
    };
    await ask('Shorter', [{ say: 'Done.', changes: [set(1, 'Up 12%')] }]);
    await ask('Merge the last two', [
      {
        say: 'Merged.',
        changes: [
          { op: 'rebuild', slides: [2, 3], as: [{ title: 'Costs and stores', layout: 'cover' }] },
        ],
      },
    ]);
    asked.length = 0;
    const turn = await ask(words, answers, automatic);
    const texts = () => deck.now.slides.map(({ shapes }) => shapes[1]?.text ?? shapes[0].text);
    return { turn, turns, deck, asked, texts };
  }
  const system = (asked: ChatMessage[][]) => String(asked[0][0].content);

  it('needs no model when that is all that is asked for', async () => {
    const one = await after('撤销', []);
    expect(one.asked).toHaveLength(0);
    expect(one.texts()).toEqual(['Up 12%', 'Costs fell', 'Open a store']);
    expect(one.turn.state).toMatchObject({
      phase: 'done',
      say: '页面和那之前一样。',
    });
    // It is what the button does, so it doesn't ask in Ask first either.
    const all = await after('Undo everything', [], false);
    expect(all.asked).toHaveLength(0);
    expect(all.texts()).toEqual(['Revenue rose 12%', 'Costs fell', 'Open a store']);
    // With nothing to take back the model answers.
    const none = await run('Undo', [{ say: 'There is nothing to undo.', changes: [] }]);
    expect(none.asked).toHaveLength(1);
  });

  it('is about the last request, unless more are named', async () => {
    const both = [{ say: 'All is back.', changes: [{ op: 'undo', requests: 2 }] }];
    const one = await after('Undo that, one slide was too few', [...both]);
    expect(one.texts()).toEqual(['Up 12%', 'Costs fell', 'Open a store']);
    expect(one.turn.state.steps.slice(-1)).toEqual([{ kind: 'undone', requests: 1 }]);
    const all = await after('Undo both', [...both]);
    expect(all.texts()).toEqual(['Revenue rose 12%', 'Costs fell', 'Open a store']);
  });

  it('brings the slides back as they were', async () => {
    const { turn, turns, texts, asked } = await after('No, keep them apart', [
      { say: 'They are two slides again.', changes: [{ op: 'undo' }] },
    ]);
    expect(system(asked)).toContain('{"op":"undo"}');
    expect(texts()).toEqual(['Up 12%', 'Costs fell', 'Open a store']);
    expect(turns[1].state.undone).toEqual({ left: 0 });
    expect(turns[0].state.undone).toBeUndefined();
    // What it brought back is said here: the model hasn't seen it, and gets numbers wrong.
    expect(turn.state).toMatchObject({
      phase: 'done',
      say: '页面和那之前一样。',
    });
    expect(turn.state.rounds[0].changes).toEqual([
      { id: expect.any(String), kind: 'undo', requests: 1 },
    ]);
    expect(turn.state.steps.slice(-1)).toEqual([{ kind: 'undone', requests: 1 }]);
    expect(turn.past().done).toEqual(['took back what the request before changed']);
  });

  it('goes back over several requests, and no further than there are', async () => {
    const { texts, turns } = await after('Undo all of that', [
      { say: 'All as it was.', changes: [{ op: 'undo', requests: 5 }] },
    ]);
    expect(texts()).toEqual(['Revenue rose 12%', 'Costs fell', 'Open a store']);
    expect(turns.map(({ state }) => Boolean(state.undone))).toEqual([true, true, false]);
  });

  it('comes first, and the rest once the deck is as it was', async () => {
    const { texts, asked } = await after('Undo that, and shorten slide 3 instead', [
      { say: 'Undone, and shorter.', changes: [{ op: 'undo' }, set(3, 'New store')] },
      { say: 'Slide 3 is shorter.', changes: [set(3, 'New store')] },
    ]);
    expect(asked).toHaveLength(2);
    expect(JSON.stringify(asked[1].slice(-1)[0].content)).toContain('Open a store');
    expect(texts()).toEqual(['Up 12%', 'Costs fell', 'New store']);
  });

  it('waits for a click in Ask first where it is the model’s reading', async () => {
    const { turn, texts } = await after(
      'No, keep them apart',
      [{ say: 'I would undo it.', changes: [{ op: 'undo' }] }],
      false,
    );
    expect(turn.state.phase).toBe('waiting');
    expect(texts()).toHaveLength(2);
    await turn.apply(
      turn.state.proposal!.changes.map(({ id }) => id),
      new AbortController().signal,
    );
    expect(texts()).toEqual(['Up 12%', 'Costs fell', 'Open a store']);
    expect(turn.state.phase).toBe('done');
  });

  it('isn’t offered when there is nothing to take back', async () => {
    const { asked, state } = await run('Undo that', [
      { say: 'Undone.', changes: [{ op: 'undo' }] },
      { say: 'There is nothing to undo.', changes: [] },
    ]);
    expect(system(asked)).not.toContain('{"op":"undo"}');
    expect(JSON.stringify(asked[1].slice(-1)[0].content)).toContain('nothing is left to take back');
    expect(state.say).toBe('There is nothing to undo.');
  });

  it('says so when what is to be undone is from an earlier session', async () => {
    const done = ['slide 1 #3: text (was “Revenue rose 12%”)'];
    const turns = [{ words: 'Shorter', say: 'Done.', done, before: true }];
    const { asked, state } = await run('Undo that', [], { turns });
    expect(asked).toEqual([]);
    expect(state.say).toMatch(/^那些改动是之前的对话里做的，已经不能在这里撤销。/);
    // The model is told as well: it may be asked for the same in other words.
    const other = await run('Put the old text back', [{ say: 'Which one?', changes: [] }], {
      turns,
    });
    expect(other.asked[0][2].content).toBe(
      'Done.\n[Changes made: slide 1 #3: text (was “Revenue rose 12%”). That was in an earlier session, so undo can’t take it back any more.]',
    );
  });

  it('knows what a text was, to put back a part of it', async () => {
    const { turns } = await after('Why?', [{ say: 'Because.' }]);
    expect(turns[0].past().done).toEqual(['slide 1 #3: text (was “Revenue rose 12%”)']);
    expect(turns[1].past().done).toEqual([
      'slide 2, 3 (“Two”, “Three”) made again as “Costs and stores”',
    ]);
  });
});

describe('what the person is told', () => {
  it('is about the deck, not about how an answer was put right', async () => {
    const { state } = await run('Shorter', [
      { say: 'Slide 2 is shorter now.', changes: [set(2, 'Costs down'), set(9, 'x')] },
      {
        think: 'I misunderstood the ‘replace’ operation: it needs a word to find.',
        say: "I've corrected the approach and use 'set' for the whole text now.",
        changes: [set(2, 'Costs down')],
      },
    ]);
    expect(state.say).toBe('Slide 2 is shorter now.');
    expect(state.steps.flatMap((step) => (step.kind === 'thought' ? [step.text] : []))).toEqual([
      '',
      '',
    ]);
  });

  it('is the truth when nothing could be done', async () => {
    const wrong = { say: 'I made slide 9 shorter.', changes: [set(9, 'x')] };
    const { state, turn } = await run('Shorter', [wrong, { ...wrong, more: ' ' }, wrong]);
    expect(state.say).toBe('这次没有改动演示稿。');
    expect(state.omitted.map((note) => note())).toEqual([
      '模型给出的改动做不到。换个说法再试一次，或者换一个模型。',
    ]);
    expect(turn.past().say).toBe('这次没有改动演示稿。');
  });

  it('is that there was nothing to change', async () => {
    const aligned = [{ op: 'set', slide: 1, object: '3', x: 40 }];
    const { state, deck } = await run('Align them', [
      { say: 'They are in line.', changes: aligned },
    ]);
    expect(deck.log).toEqual([]);
    expect(state.say).toBe('They are in line.');
    expect(state.omitted.map((note) => note())).toEqual(['已经是这样，没有需要改的地方。']);
    // Not that something was done.
    const said = await run('Align them', [{ say: 'I have aligned them.', changes: aligned }]);
    expect(said.state.say).toBe('这次没有改动演示稿。');
    expect(said.state.omitted.map((note) => note())).toEqual(['已经是这样，没有需要改的地方。']);
  });

  it('says a thing once, however many answers it is true of', async () => {
    const [first, second] = [1, 2].map((slide) => ({
      say: `Slide ${slide} is shorter.`,
      changes: [set(slide, slide === 1 ? 'Up 12%' : 'Costs down'), set(9, 'x')],
      more: slide === 1 ? 'slide 2' : undefined,
    }));
    const { state } = await run('Shorter', [first, first, second, second]);
    expect(state.rounds).toHaveLength(2);
    expect(state.omitted.map((note) => note())).toEqual(['有 1 项改动做不到，已略过。']);
  });

  it('comes at once when the model only says the same again', async () => {
    const wrong = { say: 'I made slide 9 shorter.', changes: [set(9, 'x')] };
    const { asked, state } = await run('Shorter', [wrong, wrong]);
    expect(asked).toHaveLength(2);
    expect(state.say).toBe('这次没有改动演示稿。');
  });

  it('is where sizes were held, and where words went', async () => {
    const { state, deck } = await run('Bigger, and slide 2 again', [
      {
        say: 'Done.',
        changes: [
          { op: 'set', slide: 1, object: '2', size: 90 },
          {
            op: 'rebuild',
            slides: [2],
            as: [{ title: 'Costs', layout: 'statement', notes: 'Costs fell' }],
          },
        ],
      },
    ]);
    expect(deck.now.slides[0].shapes[0].font!.size).toBeLessThan(60);
    expect(state.omitted.map((note) => note())).toEqual([
      '有 1 处放不下要求的字号，用了放得下的最大字号。',
    ]);
    const lost = await run('One point on slide 1', [
      { say: 'Done.', changes: [{ op: 'rebuild', slides: [1], as: [{ title: 'We grew' }] }] },
    ]);
    expect(lost.asked).toHaveLength(1);
    expect(lost.state.omitted.map((note) => note())).toEqual([
      '原页上没有放进新页的内容，写在了新页的备注里。',
    ]);
  });
});

describe('an answer that only says it did something', () => {
  const claim = { say: '已在第 2 页后新增一页风险。', changes: [] };
  const risk = {
    say: '已新增一页风险。',
    changes: [{ op: 'add', after: 2, as: [{ title: '风险', layout: 'statement' }] }],
  };

  it('is asked for the change once', async () => {
    const { asked, said, deck, state } = await run('在第 2 页后加一页风险', [claim, risk]);
    expect(asked).toHaveLength(2);
    expect(said(1)).toContain('changes was empty');
    expect(deck.now.slides).toHaveLength(4);
    expect(state.say).toBe('已新增一页风险。');
  });

  it('is put right for the person when it stays so, and for the next request', async () => {
    const { asked, state, turn, deck } = await run('在第 2 页后加一页风险', [claim, claim]);
    expect(asked).toHaveLength(2);
    expect(state.say).toBe('这次没有改动演示稿。');
    // “Delete the slide you just added” would take one of the person's own otherwise.
    const next = await run('把刚加的那页删掉', [{ say: '没有新加的页。', changes: [] }], {
      deck,
      turns: [turn.past()],
    });
    expect(JSON.stringify(next.asked[0])).toContain('No changes were made to the deck');
  });

  it('may be nothing but words', async () => {
    const { asked, state } = await run('Check this deck', [
      { say: 'Slide 2 has no message of its own.', changes: [] },
    ]);
    expect(asked).toHaveLength(1);
    expect(state.say).toBe('Slide 2 has no message of its own.');
  });
});

describe('a correction of a part', () => {
  const plan = {
    op: 'rebuild',
    slides: [3],
    as: [{ title: 'Open a store', layout: 'statement', subtitle: 'In May' }],
  };
  const texts = (deck: FakeDeck) => deck.now.slides.map(({ shapes }) => shapes[1]?.text ?? '');

  it('leaves what was right in the answer before it', async () => {
    const { asked, deck, state } = await run('Improve this deck', [
      { say: 'All better.', changes: [set(1, 'Up 12%'), set(9, 'x'), plan] },
      { say: 'All better.', changes: [set(2, 'Costs down')] },
    ]);
    expect(asked).toHaveLength(2);
    expect(texts(deck).slice(0, 2)).toEqual(['Up 12%', 'Costs down']);
    expect(deck.now.slides[2].id).toBe('new-1');
    expect(state.rounds[0].changes.map(({ kind }) => kind)).toEqual(['edit', 'edit', 'rebuild']);
    expect(new Set(state.rounds[0].changes.map(({ id }) => id)).size).toBe(3);
  });

  it('takes the place of what it is about, also where that couldn’t be read', async () => {
    const over = { op: 'set', slide: 2, object: '3', y: 30 };
    const { deck } = await run('Improve this deck', [
      { say: 'Better.', changes: [set(1, 'Up 12%'), over, plan] },
      {
        say: 'Better.',
        changes: [
          { op: 'set', slide: 2, object: '3', y: 140 },
          { ...plan, as: [{ ...plan.as[0], subtitle: 'In June' }] },
        ],
      },
    ]);
    expect(deck.now.slides[0].shapes[1].text).toBe('Up 12%');
    expect(deck.now.slides[1].shapes[1].top).toBe(140);
    expect(deck.log.filter((line) => line.startsWith('insert'))).toHaveLength(1);
  });

  it('keeps nothing of what was to be left out', async () => {
    const { deck } = await run('Copy slide 1 to the end', [
      {
        say: 'Copied.',
        changes: [
          { op: 'duplicate', slide: 1, after: 'end' },
          { op: 'delete', slides: [1] },
        ],
      },
      { say: 'Copied.', changes: [{ op: 'duplicate', slide: 1, after: 'end' }] },
    ]);
    expect(deck.log).toEqual(['copy s1 after s3']);
  });
});

describe('putting right what is seen afterwards', () => {
  const crowded = () => {
    const deck = fakeDeck(deckOf(slides()), ['s2']);
    deck.now.slides[1].shapes.push(shape('4', { text: 'Next steps', top: 180 }));
    deck.adjust = (patch) =>
      patch.shapeId === '3' && patch.text ? { ...patch, height: 120 } : patch;
    return deck;
  };

  it('takes one answer, and leaves the words to the person as they were', async () => {
    const { asked, state, deck } = await run(
      'More detail',
      [
        { say: 'I added detail to slide 2.', changes: [set(2, 'Costs fell in every store')] },
        {
          say: 'I have reworked the whole deck.',
          changes: [
            { op: 'set', slide: 2, object: '4', y: 240 },
            { op: 'replace', find: 'nowhere', with: 'x' },
            set(1, 'Revenue rose a lot'),
          ],
        },
      ],
      { deck: crowded() },
    );
    expect(asked).toHaveLength(2);
    expect(deck.now.slides[1].shapes[2].top).toBe(240);
    expect(deck.now.slides[0].shapes[1].text).toBe('Revenue rose 12%');
    expect(state).toMatchObject({ say: 'I added detail to slide 2.', earlier: [], omitted: [] });
  });
});

describe('corrections that make it worse', () => {
  it('lose to the answer that was best', async () => {
    // Word for word what a small model did: right but for a figure, and then wrong altogether.
    const good = {
      say: 'Shorter.',
      changes: [set(1, 'Revenue rose'), set(2, 'Costs are down')],
    };
    const worse = {
      say: 'Shorter.',
      changes: [{ op: 'replace', slides: [1], find: 'Revenue went up', with: 'Up 12%' }],
    };
    const { asked, deck, state } = await run('Make both tighter', [good, worse, worse]);
    expect(asked).toHaveLength(2);
    expect(deck.now.slides.map(({ shapes }) => shapes[1].text)).toEqual([
      'Revenue rose',
      'Costs are down',
      'Open a store',
    ]);
    expect(state.omitted.map((note) => note())).toEqual([
      '这些数字从演示稿里不见了，请核对：12%。',
    ]);
  });
});

describe('a deck that would shrink to a few slides', () => {
  const nine = () =>
    fakeDeck(
      deckOf(
        ['Cover', 'Revenue', 'Costs', 'Guests', 'Stores', 'Team', 'Risks', 'Money', 'Next'].map(
          (name) => [title(name), shape('3', { text: `About ${name.toLowerCase()}` })],
        ),
      ),
    );
  const two = {
    say: 'Five clear slides.',
    changes: [
      {
        op: 'rebuild',
        slides: 'all',
        as: [
          { title: 'Our cafés', layout: 'cover' },
          { title: 'Highlights', layout: 'statement' },
        ],
      },
    ],
  };

  it('goes back once, unless that was asked for', async () => {
    const { asked, said } = await run('Improve this deck', [two, { say: 'As it was.' }], {
      deck: nine(),
    });
    expect(asked).toHaveLength(2);
    expect(said(1)).toContain('9 slides would become 2');
    expect(said(1)).toContain('Risks');
    const wanted = await run('Condense this deck to two slides', [two], { deck: nine() });
    expect(wanted.asked).toHaveLength(1);
    expect(wanted.deck.now.slides).toHaveLength(2);
  });

  it('waits for the person when the answer stays so, in Auto-edit too', async () => {
    const { asked, state, deck, turn } = await run('Improve this deck', [two, two], {
      deck: nine(),
    });
    expect(asked).toHaveLength(2);
    expect(deck.log).toEqual([]);
    expect(state).toMatchObject({ phase: 'waiting', fewer: { from: 9, to: 2 } });
    await turn.apply(
      state.proposal!.changes.map(({ id }) => id),
      new AbortController().signal,
    );
    expect(deck.now.slides).toHaveLength(2);
    expect(turn.state).toMatchObject({ phase: 'done', fewer: undefined });
  });

  it('counts slides that are deleted, too', async () => {
    const drop = { say: 'Tidied up.', changes: [{ op: 'delete', slides: [2, 3, 4, 5, 6, 7] }] };
    const { state, deck } = await run('Make this deck more convincing', [drop, drop], {
      deck: nine(),
    });
    expect(deck.log).toEqual([]);
    expect(state).toMatchObject({ phase: 'waiting', fewer: { from: 9, to: 3 } });
  });
});

describe('slides that would go without being asked to', () => {
  const gone = {
    say: 'I copied slide 1 to the end.',
    changes: [
      { op: 'duplicate', slide: 1, after: 'end' },
      { op: 'delete', slides: [1] },
    ],
  };
  const copied = { say: 'I copied slide 1 to the end.', changes: gone.changes.slice(0, 1) };

  it('are asked about once', async () => {
    const { asked, said, deck, state } = await run('把第 1 页复制到最后', [gone, copied]);
    expect(asked).toHaveLength(2);
    expect(said(1)).toContain('Nobody asked to delete slide 1');
    expect(deck.now.slides.map(({ title: name }) => name)).toEqual(['One', 'Two', 'Three', 'One']);
    expect(state.steps).toContainEqual({ kind: 'returned', why: ['fewer'] });
    // One slide that is spoken of is no amount for the deck.
    expect((await run('复制这一页放到最后', [gone, copied])).asked).toHaveLength(2);
    // Where one is to be added it is clear that the others stay.
    for (const words of ['在最后加一页，和第 1 页一样', 'Add one slide like slide 1']) {
      const added = await run(words, [gone]);
      expect(added.deck.now.slides.map(({ title: name }) => name)).toEqual([
        ...['One', 'Two', 'Three', 'One'],
      ]);
    }
    // These are.
    for (const words of ['精简一下这份稿子', '总结成一页', 'Make it one slide shorter'])
      expect((await run(words, [gone])).asked).toHaveLength(1);
  });

  it('stay until the person says so, when only something on them was to go', async () => {
    const whole = { say: 'The subtitle is gone.', changes: [{ op: 'delete', slides: [1] }] };
    const text = {
      say: 'The text is gone.',
      changes: [{ op: 'remove', slide: 1, objects: ['3'] }],
    };
    const right = await run('第 1 页的副标题删掉', [whole, text]);
    expect(right.said(1)).toContain('Nobody asked to delete slide 1');
    expect(right.said(1)).toContain('the op remove');
    expect(right.deck.log).toEqual(['edit 1']);
    expect(right.deck.now.slides[0].shapes[1].text).toBe('');
    // What it said is gone as well, as was asked for.
    expect(right.asked).toHaveLength(2);
    expect(right.state.omitted).toEqual([]);

    const wrong = await run('Delete the text on slide 1', [whole, whole]);
    expect(wrong.deck.log).toEqual([]);
    expect(wrong.state).toMatchObject({ phase: 'waiting', gone: [1] });
    await wrong.turn.apply(wrong.turn.chosen, new AbortController().signal);
    expect(wrong.deck.now.slides).toHaveLength(2);
    expect(wrong.turn.state.gone).toBeUndefined();
  });

  it('aren’t asked about when the request or the talk before it is about that', async () => {
    const drop = { say: 'Slide 3 is gone.', changes: [{ op: 'delete', slides: [3] }] };
    for (const words of [
      '删除最后一页',
      '第 3 页不要了',
      'Drop the last slide',
      '精简一下整份 PPT',
      '减到 2 页',
      '控制在 8 页以内',
      'Cut the deck to 2 slides',
      'No more than 8 slides, please',
    ])
      expect((await run(words, [drop])).asked).toHaveLength(1);
    const turns = [{ words: 'What is weak?', say: 'I would delete slide 3. Shall I?', done: [] }];
    expect((await run('Yes, please', [drop], { turns })).asked).toHaveLength(1);
  });
});

describe('a slide that was deleted', () => {
  const long = set(1, 'Revenue rose 12% and '.repeat(40));
  const drop = (slide: number) => ({ op: 'delete', slides: [slide] });
  const names = (deck: FakeDeck) => deck.now.slides.map(({ title: name }) => name);

  it('takes no other one with it while something is put right', async () => {
    // Asked to put slide 1 right, a small model gave its whole answer once more.
    const first = { say: 'Slide 2 is gone.', changes: [drop(2), long] };
    const { state, deck } = await run('Delete slide 2 and write more on slide 1', [
      first,
      first,
      { say: 'Shorter now.', changes: [drop(1), set(1, 'Revenue rose 12% in a year')] },
    ]);
    expect(state).toMatchObject({ phase: 'done', issues: [], say: 'Slide 2 is gone.' });
    expect(names(deck)).toEqual(['One', 'Three']);
    expect(deck.now.slides[0].shapes[1].text).toBe('Revenue rose 12% in a year');
  });

  it('isn’t followed by the one that has its number now', async () => {
    const again = {
      say: 'Both are done.',
      changes: [{ op: 'delete', slide: 2 }, set(1, 'Up 12%')],
    };
    const { state, deck, said } = await run('Delete slide 2 and shorten the others', [
      { say: 'Slide 2 is gone.', changes: [drop(2)], more: 'the others' },
      again,
      again,
    ]);
    expect(said(2)).toContain('Nobody asked to delete slide 2');
    expect(names(deck)).toEqual(['One', 'Three']);
    expect(deck.now.slides[0].shapes[1].text).toBe('Up 12%');
    expect(state.omitted.map((note) => note())).toEqual(['第 2 页保留了：你没有要求删它。']);
  });

  it('is no reason to ask again when the same answer comes once more', async () => {
    const first = [drop(2), set(3, 'New store')];
    const { state, deck, asked } = await run('Delete slide 2 and shorten the others', [
      { say: 'Two of three.', changes: first, more: 'slide 1' },
      { say: 'All done.', changes: [...first, set(1, 'Up 12%')] },
    ]);
    expect(asked).toHaveLength(2);
    expect(names(deck)).toEqual(['One', 'Three']);
    expect(deck.now.slides.map(({ shapes }) => shapes[1].text)).toEqual(['Up 12%', 'New store']);
    expect(state.omitted).toEqual([]);
  });

  it('leaves the numbers of the request where they were', async () => {
    const { said, deck } = await run('Delete slide 1 and shorten slide 3', [
      { say: 'Slide 1 is gone.', changes: [drop(1)], more: 'slide 3' },
      { say: 'Shorter.', changes: [set(2, 'New store')] },
    ]);
    expect(said(0)).toContain('NAMED\\nslide 1 “One”, slide 3 “Three”');
    expect(said(1)).toContain('NAMED\\nslide 2 “Three”');
    expect(names(deck)).toEqual(['Two', 'Three']);
  });

  it('may be followed by others until there are as few as asked for', async () => {
    const { state, deck } = await run('Cut the deck down to one slide', [
      { say: 'First one.', changes: [drop(3)], more: 'slide 2' },
      { say: 'One is left.', changes: [drop(2)] },
    ]);
    expect(state.phase).toBe('done');
    expect(names(deck)).toEqual(['One']);
  });
});

describe('a request about page numbers', () => {
  const numbered = () => {
    const deck = fakeDeck(deckOf(slides()));
    deck.now.slides.forEach(({ shapes, index }) =>
      shapes.push(
        shape('4', {
          ...{ name: `TrioBridge n${index}`, type: 'TextBox', text: String(index + 1) },
          ...{ left: 880, top: 506, width: 40, height: 22, alignment: 'Right' },
          font: { name: 'Arial', size: 12, color: '#333333', bold: false },
        }),
      ),
    );
    return deck;
  };
  const words = (deck: FakeDeck) =>
    deck.now.slides.map(({ shapes }) => shapes.map(({ text }) => text).join(' | '));
  const off = [1, 2, 3].map((slide) => ({ op: 'remove', slide, objects: ['3', '4'] }));

  it('changes nothing else, whatever comes with it', async () => {
    const deck = numbered();
    const { state } = await run(
      'Take the page numbers off',
      [{ say: 'They are gone.', changes: off }],
      { deck },
    );
    expect(words(deck)).toEqual([
      'One | Revenue rose 12% | ',
      'Two | Costs fell | ',
      'Three | Open a store | ',
    ]);
    expect(state.omitted.map((note) => note())).toEqual([
      '只改页码，没有采用对其他内容的 3 项改动。',
    ]);
  });

  it('goes back when it is about something else altogether', async () => {
    const deck = numbered();
    const { said } = await run(
      '页码字号改成 16',
      [
        { say: '好了。', changes: [{ op: 'style', slides: 'all', role: 'text', size: 16 }] },
        { say: '页码是 16 磅了。', changes: [{ op: 'style', role: 'number', size: 16 }] },
      ],
      { deck },
    );
    expect(said(1)).toContain('about the page numbers');
    expect(deck.now.slides[0].shapes.map(({ font }) => font!.size)).toEqual([28, 18, 16]);
  });

  it('is about all of them, also when an answer names only some', async () => {
    // With slide 1 in front, a small model changed the numbers of slides 1 and 3.
    const sizes = [1, 3].map((slide) => ({ op: 'set', slide, object: '4', size: 16 }));
    const deck = numbered();
    const larger = await run('页码字号改成 16', [{ say: '好了。', changes: sizes }], { deck });
    expect(deck.now.slides.map(({ shapes }) => shapes[2].font!.size)).toEqual([16, 16, 16]);
    expect(larger.state.omitted).toEqual([]);
    const some = off.slice(0, 2).map((one) => ({ ...one, objects: ['4'] }));
    await run('把页码去掉', [{ say: '去掉了。', changes: some }], { deck });
    expect(words(deck).map((one) => one.split(' | ')[2])).toEqual(['', '', '']);
    // Not where the request names some of them.
    for (const about of ['封面不要页码', 'Take the page number off slide 1']) {
      const kept = numbered();
      await run(about, [{ say: '好了。', changes: some.slice(0, 1) }], { deck: kept });
      expect(words(kept).map((one) => one.split(' | ')[2])).toEqual(['', '2', '3']);
    }
  });

  it('may ask for more than that', async () => {
    const both = [
      { op: 'style', role: 'number', size: 16 },
      { op: 'style', role: 'title', size: 30 },
    ];
    for (const about of ['页码字号改成 16，标题统一 30 磅', '标题和页码都放大一点']) {
      const deck = numbered();
      await run(about, [{ say: '好了。', changes: both }], { deck });
      expect(deck.now.slides[0].shapes.map(({ font }) => font!.size)).toEqual([30, 18, 16]);
    }
  });

  it('knows those that the person put there', async () => {
    const deck = numbered();
    for (const { shapes } of deck.now.slides) shapes[2].name = 'TextBox 3';
    const { state } = await run(
      'No page numbers please',
      [{ say: 'They are gone.', changes: off.map((one) => ({ ...one, objects: ['4'] })) }],
      { deck },
    );
    expect(words(deck)[2]).toBe('Three | Open a store | ');
    expect(state.omitted).toEqual([]);
  });
});

describe('a request about slides that come or go', () => {
  const risks = {
    title: 'Risks',
    layout: 'process',
    steps: [{ title: 'Rent', detail: 'May rise' }],
  };
  const names = (deck: FakeDeck) => deck.now.slides.map(({ id }) => id);

  it('adds a slide, and leaves the others as they are', async () => {
    // Asked for one more, a small model rearranged the ones around it, up to slide 12.
    const { state, deck, asked } = await run('在第 2 页后面加一页，讲风险', [
      {
        say: '已在第 2 页后加了一页。',
        changes: [
          { op: 'add', after: 2, as: [risks] },
          { op: 'remove', slide: 3, objects: ['3'] },
          { op: 'move', slides: [3], after: 1 },
          { op: 'set', slide: 12, object: '3', text: '开店' },
        ],
      },
    ]);
    expect(asked).toHaveLength(1);
    expect(state.phase).toBe('done');
    expect(names(deck)).toEqual(['s1', 's2', 'new-1', 's3']);
    expect(deck.now.slides[3].shapes[1].text).toBe('Open a store');
    expect(state.omitted.map((note) => note())).toEqual([
      '只加新页，没有采用对其他页的 2 项改动。',
    ]);
  });

  it('takes a slide out, and does nothing to the others', async () => {
    const { state, deck } = await run('Delete slide 2', [
      {
        say: 'Slide 2 is gone.',
        changes: [
          { op: 'rebuild', slides: [3], as: [{ title: 'Three', layout: 'statement' }] },
          { op: 'delete', slides: [2] },
        ],
      },
    ]);
    expect(names(deck)).toEqual(['s1', 's3']);
    expect(state.omitted.map((note) => note())).toEqual([
      '只删要删的页，没有采用对其他页的 1 项改动。',
    ]);
  });

  it('says nothing of page numbers, which are put right anyway', async () => {
    const number = (page: number) =>
      shape('4', { name: `TrioBridge n${page}`, type: 'TextBox', text: String(page), top: 506 });
    const deck = fakeDeck(deckOf(slides().map((shapes, i) => [...shapes, number(i + 1)])));
    const { state } = await run(
      'Delete slide 2',
      [
        {
          say: 'Slide 2 is gone.',
          changes: [
            { op: 'delete', slides: [2] },
            { op: 'set', slide: 3, object: '4', text: '2' },
            { op: 'text', slides: 'all', text: '{page}', place: 'bottom right' },
          ],
        },
      ],
      { deck },
    );
    expect(deck.now.slides.map(({ shapes }) => shapes[2].text)).toEqual(['1', '2']);
    expect(state.omitted).toEqual([]);
  });

  it('may be about more than that', async () => {
    const { deck } = await run('Add a slide on risks and shorten slide 1', [
      { say: 'Done.', changes: [{ op: 'add', after: 3, as: [risks] }, set(1, 'Up 12%')] },
    ]);
    expect(names(deck)).toEqual(['s1', 's2', 's3', 'new-1']);
    expect(deck.now.slides[0].shapes[1].text).toBe('Up 12%');
  });
});

describe('slides that were put together', () => {
  it('take no other one with them when the same comes once more', async () => {
    const one = { title: 'One and two', layout: 'statement', subtitle: 'Up 12%, and costs fell' };
    const merge = { op: 'rebuild', slides: [1, 2], as: [one] };
    const first = {
      say: 'One and two are one now.',
      changes: [merge, set(3, 'Open a store and '.repeat(80))],
    };
    const { state, deck } = await run('Put slides 1 and 2 together, and say more on slide 3', [
      first,
      first,
      {
        say: 'Shorter.',
        // The third slide is the second one by now.
        changes: [{ ...merge, as: [{ ...one, notes: 'Pause.' }] }, set(2, 'Open a store in May')],
      },
    ]);
    expect(state).toMatchObject({ phase: 'done', issues: [] });
    expect(deck.now.slides.map(({ id }) => id)).toEqual([expect.stringMatching(/^new/), 's3']);
    expect(deck.now.slides[1].shapes[1].text).toBe('Open a store in May');
  });
});

describe('an answer of which only a part can be made', () => {
  const half = (text: string) => ({
    say: 'Slide 2 is two slides now.',
    changes: [
      { op: 'set', slide: 2, object: '3', text },
      { op: 'set', slide: 9, object: '3', text: 'Costs fell' },
    ],
  });

  it('waits for the person where that part takes words away', async () => {
    // One slide was to be two: its text was gone from the first, and there was no second.
    const { state, deck } = await run('Split slide 2 into two', [half(''), half('')]);
    expect(state).toMatchObject({ phase: 'waiting', doubt: 'cannot' });
    expect(deck.log).toEqual([]);
  });

  it('is made where it only changes some, or where something was to go', async () => {
    const text = half('Costs fell a bit');
    const some = await run('Tidy up slide 2', [text, text]);
    expect(some.state.phase).toBe('done');
    expect(some.deck.log).toEqual(['edit 1']);
    const gone = await run('Remove the text on slide 2', [half(''), half('')]);
    expect(gone.deck.log).toEqual(['edit 1']);
  });
});

describe('figures that would become others', () => {
  const wrong = { say: 'Tidied up.', changes: [set(1, 'Revenue rose 37%')] };

  it('wait for the person after a second answer, in Auto-edit too', async () => {
    const { state, deck, asked } = await run('Tidy up slide 1', [wrong, { ...wrong, more: '' }]);
    expect(asked).toHaveLength(2);
    expect(state).toMatchObject({ phase: 'waiting', doubt: 'figures' });
    expect(deck.log).toEqual([]);
  });

  it('are changed at once where that is asked for', async () => {
    const twice = { say: 'Rounded.', changes: [set(1, 'Revenue rose about 10%')] };
    const { state, deck } = await run('Round the figures on slide 1', [
      twice,
      { ...twice, more: '' },
    ]);
    expect(state.phase).toBe('done');
    expect(deck.now.slides[0].shapes[1].text).toBe('Revenue rose about 10%');
  });
});

describe('a slide that is named by its title', () => {
  // “The quarterly figures as a table” had made a table of the problems, two slides further.
  const table = (slide: number, name: string) => ({
    say: 'It is a table now.',
    changes: [
      {
        op: 'rebuild',
        slides: [slide],
        as: [{ title: name, layout: 'table', table: { headers: ['A', 'B'], rows: [['x', 12]] } }],
      },
    ],
  });

  it('is pointed out to the model, and no other one is changed for it', async () => {
    const { asked, said, deck } = await run('Make the “One” slide a table', [
      table(3, 'Three'),
      table(1, 'One'),
    ]);
    expect(said(0)).toContain('NAMED\\nslide 1 “One”');
    expect(asked).toHaveLength(2);
    expect(said(1)).toContain('The request is about slide 1 “One”, and nothing of this is');
    expect(deck.log).toEqual(['insert 1 after s1', 'remove s1']);
  });

  it('waits for the person when it is another one all the same', async () => {
    const { deck, state } = await run('Make the “One” slide a table', [
      table(3, 'Three'),
      { ...table(3, 'Three'), say: 'Now it is a table.' },
    ]);
    expect(state).toMatchObject({ phase: 'waiting', doubt: 'other' });
    expect(deck.log).toEqual([]);
  });

  it('may be the place for another one', async () => {
    const next = { op: 'add', after: 1, as: [{ title: 'New', layout: 'statement' }] };
    for (const words of ['Add a slide after the “One” slide', '第 2 页前面加一页'])
      expect((await run(words, [{ say: 'Added.', changes: [next] }])).asked).toHaveLength(1);
  });
});

describe('a slide that gets something more', () => {
  const beside = {
    say: 'The phone number is on the last slide.',
    changes: [
      { op: 'add', after: 2, as: [{ title: 'Three', layout: 'closing', subtitle: '555' }] },
    ],
  };
  const on = {
    say: 'The phone number is on the last slide.',
    changes: [
      { op: 'rebuild', slides: [3], as: [{ title: 'Three', layout: 'closing', subtitle: '555' }] },
    ],
  };

  it('is changed itself, instead of getting another one beside it', async () => {
    for (const words of ['最后一页加上电话 555', 'Put our number 555 on slide 3']) {
      const { asked, said, deck, state } = await run(words, [beside, on]);
      expect(asked).toHaveLength(2);
      expect(said(1)).toContain('The request is about slide 3 itself');
      expect(deck.now.slides).toHaveLength(3);
      expect(state.steps).toContainEqual({ kind: 'returned', why: ['beside'] });
    }
  });

  it('is made again when it is to be split', async () => {
    const copied = {
      say: 'Slide 3 is two slides now.',
      changes: [
        { op: 'add', after: 3, as: [{ title: 'When', layout: 'statement' }] },
        { op: 'duplicate', slide: 3 },
      ],
    };
    const split = {
      say: 'Slide 3 is two slides now.',
      changes: [
        {
          op: 'rebuild',
          slides: [3],
          as: [
            { title: 'What', layout: 'bullets', bullets: ['Open a store'] },
            { title: 'When', layout: 'statement' },
          ],
        },
      ],
    };
    const { asked, said, deck } = await run('Split the last slide into two', [copied, split]);
    expect(asked).toHaveLength(2);
    expect(said(1)).toContain('“as” may hold two slides');
    expect(deck.log).toEqual(['insert 2 after s3', 'remove s3']);
    // A copy that is asked for is none of that.
    const copy = { say: 'Copied.', changes: [{ op: 'duplicate', slide: 3 }] };
    expect((await run('Duplicate the last slide', [copy])).asked).toHaveLength(1);
    expect((await run('第 3 页复制一份', [copy])).asked).toHaveLength(1);
  });

  it('isn’t meant where a new one is asked for', async () => {
    for (const words of ['第 2 页后面加一页电话 555', 'Add a slide with 555 after slide 2'])
      expect((await run(words, [beside])).asked).toHaveLength(1);
  });
});

describe('a text that is put on slides', () => {
  const numbers = {
    say: 'Every slide has its number now, bottom right. It is plain text.',
    changes: [{ op: 'text', slides: 'all', text: '{page} / {pages}', place: 'bottom right' }],
  };

  it('is there after one answer, and gone after Undo', async () => {
    const { asked, turn, deck, state } = await run('每页右下角加上页码', [numbers]);
    expect(asked).toHaveLength(1);
    expect(String(asked[0][0].content)).toContain('{"op":"text"');
    expect(deck.now.slides.map(({ shapes }) => shapes.slice(-1)[0].text)).toEqual([
      '1 / 3',
      '2 / 3',
      '3 / 3',
    ]);
    // Numbers of slides are no figures without a source.
    expect(state.omitted).toEqual([]);
    expect(turn.past().done).toEqual(['put “{page} / {pages}” on slide 1, 2, 3']);
    await turn.undo();
    expect(deck.now.slides.map(({ shapes }) => shapes.length)).toEqual([2, 2, 2]);
  });

  it('is checked like any other: its figures and what it says', async () => {
    const praise = {
      say: 'Added.',
      changes: [
        { op: 'text', slide: 1, text: 'Nearly everybody recommends our coffee: 97%', under: '3' },
      ],
    };
    const { said, state } = await run('Add a line on slide 1', [praise, praise]);
    expect(said(1)).toContain('97%');
    const notes = state.omitted.map((note) => note()).join(' ');
    expect(notes).toContain('97%');
    expect(notes).toContain('Nearly everybody recommends our coffee');
  });

  it('makes up nobody’s words', async () => {
    const made = {
      say: 'The quote is on slide 1.',
      changes: [{ op: 'text', slide: 1, text: '“We love what we do.” Our CEO', under: '3' }],
    };
    const open = { say: 'What did your CEO say?', changes: [] };
    for (const words of ['Add a quote from our CEO on slide 1', '第 1 页加一句老板的寄语']) {
      const { asked, said, deck, state } = await run(words, [made, open]);
      expect(asked).toHaveLength(2);
      expect(said(1)).toContain('Nobody has said what the words are');
      expect(state.say).toBe(open.say);
      expect(deck.log).toEqual([]);
    }
    // These are given.
    const given = await run('Add this quote on slide 1: “We love what we do.” Our CEO', [made]);
    expect(given.asked).toHaveLength(1);
  });

  it('puts no made-up words in anybody’s mouth without a click', async () => {
    // Without quotation marks, and on a slide of its own beside the one that was named.
    const words = 'Our focus on efficiency has directly improved every customer experience.';
    const made = (more: object) => ({
      say: 'I added a quote.',
      changes: [
        {
          ...{ op: 'add', after: 1, ...more },
          as: [{ title: 'Customers', layout: 'statement', subtitle: words }],
        },
      ],
    });
    const { asked, said, deck, state } = await run('Add a quote from our CEO on slide 1', [
      made({}),
      made({ more: '' }),
    ]);
    expect(asked).toHaveLength(2);
    expect(said(1)).toContain('Nobody has said what the words are');
    expect(said(1)).toContain('The request is about slide 1 itself');
    expect(state.phase).toBe('waiting');
    expect(state.doubt).toBeDefined();
    expect(deck.log).toEqual([]);
    const text = { op: 'text', slide: 1, text: words, under: '3' };
    const again = await run('Add a quote from our CEO on slide 1', [
      { say: 'Added.', changes: [text] },
      { say: 'Added.', changes: [{ ...text, size: 14 }] },
    ]);
    expect(again.state).toMatchObject({ phase: 'waiting', doubt: 'quote' });
  });

  it('takes new words that only sound like the slide for made up, too', async () => {
    const line = 'Revenue rose 12%\n\nCEO: This rise in revenue is great for our stores.';
    const { state, deck } = await run('Add a quote from our CEO on slide 1', [
      { say: 'Added.', changes: [set(1, line)] },
      { say: 'Added.', changes: [{ ...set(1, line), size: 16 }] },
    ]);
    expect(state).toMatchObject({ phase: 'waiting', doubt: 'quote' });
    expect(deck.log).toEqual([]);
    // What another slide says can be quoted, and a place can be kept for the words.
    for (const text of [
      'Revenue rose 12%\n“Costs fell”',
      'Revenue rose 12%\n[Quote to be added]',
    ]) {
      const { state: done } = await run('Add a quote from slide 2 on slide 1', [
        { say: 'Added.', changes: [set(1, text)] },
      ]);
      expect(done.phase).toBe('done');
    }
  });

  it('says so when only a few words were to look different', async () => {
    const marked = { op: 'replace', slides: [1], find: '12%', with: '<b>12%</b>' };
    const { state } = await run('Make the 12% stand out', [
      { say: 'It stands out.', changes: [marked] },
      { say: 'It stands out now.', changes: [{ ...marked, slides: 'all' }] },
      { say: 'It does.', changes: [marked] },
    ]);
    expect(state.omitted.map((note) => note())).toEqual([
      '一段文字里的几个字还不能单独设置格式。可以把整段设成这个样子，或者在 PowerPoint 里选中那几个字来改。',
    ]);
  });

  it('isn’t put there again with a later request', async () => {
    const phone = { op: 'text', slide: 3, text: 'Call 555', place: 'bottom' };
    const deck = fakeDeck(deckOf(slides()), []);
    await run('Put “Call 555” on slide 3', [{ say: 'It is there.', changes: [phone] }], { deck });
    const both = [...numbers.changes, { ...phone, place: 'bottom left' }];
    await run('Number the slides', [{ ...numbers, changes: both }], { deck });
    expect(deck.log).toEqual(['write s3', 'write s1 s2 s3']);
    // When it is asked for once more it is.
    const more = { say: 'There as well.', changes: [{ ...phone, place: 'top right' }] };
    await run('“Call 555” at the top right of slide 3, too', [more], { deck });
    expect(deck.log.slice(-1)).toEqual(['write s3']);
    expect(deck.log).toHaveLength(3);
  });

  it('isn’t put there twice', async () => {
    const { deck } = await run('Number the slides', [
      { ...numbers, more: 'the last slide' },
      numbers,
    ]);
    expect(deck.log).toEqual(['write s1 s2 s3']);
  });
});

describe('a picture that is to go', () => {
  it('goes, and comes back with Undo', async () => {
    const deck = fakeDeck(deckOf(slides()), []);
    deck.now.slides[1].shapes.push(shape('9', { type: 'Image', name: 'Logo' }));
    const { turn, asked } = await run(
      'Take the logo off slide 2',
      [{ say: 'The logo is gone.', changes: [{ op: 'remove', slide: 2, objects: ['9'] }] }],
      { deck },
    );
    expect(asked).toHaveLength(1);
    expect(deck.now.slides.map(({ shapes }) => shapes.length)).toEqual([2, 2, 2]);
    expect(turn.past().done).toEqual(['took #9 off slide 2']);
    await turn.undo();
    expect(deck.now.slides[1].shapes.map(({ name }) => name)).toContain('Logo');
  });

  it('stays where PowerPoint can’t copy slides, and the model says so', async () => {
    const deck = fakeDeck(deckOf(slides()), []);
    deck.now.slides[1].shapes.push(shape('9', { type: 'Image', name: 'Logo' }));
    deck.copy = undefined;
    const { said } = await run(
      'Take the logo off slide 2',
      [
        { say: 'The logo is gone.', changes: [{ op: 'remove', slide: 2, objects: ['9'] }] },
        { say: 'Click the logo and press Delete.', changes: [] },
      ],
      { deck },
    );
    expect(said(1)).toContain('only texts can be taken away here');
  });
});

describe('a background that nobody asked about', () => {
  // For “our logo in the top right corner” every slide was to turn grey.
  const grey = {
    say: 'I added a grey box for the logo.',
    changes: [{ op: 'background', slides: 'all', fill: { kind: 'solid', color: '#808080' } }],
  };
  const no = { say: 'A logo can’t be added here. Use Insert > Pictures.', changes: [] };

  it('stays as it is', async () => {
    const { asked, said, deck, state } = await run('Put our logo in the top right corner', [
      grey,
      no,
    ]);
    expect(asked).toHaveLength(2);
    expect(said(1)).toContain('Nobody asked for another background');
    expect(state.say).toBe(no.say);
    expect(deck.now.slides[0].background).toEqual({ kind: 'master' });
    // Even when the model insists.
    const again = await run('右上角放上我们的 logo', [grey, grey]);
    expect(again.deck.now.slides[0].background).toEqual({ kind: 'master' });
    expect(again.state.say).toBe('这次没有改动演示稿。');
  });

  it('may change with the look of the deck', async () => {
    for (const words of [
      '每页背景改成灰色',
      'Give the slides a grey backdrop',
      '换个深色风格',
      'Make this deck look better',
      '优化整份 PPT',
    ])
      expect((await run(words, [grey])).asked).toHaveLength(1);
  });
});

describe('one slide that would become two', () => {
  const slide = (title: string) => ({ title, layout: 'statement', subtitle: 'Up 12%' });
  const made = (...titles: string[]) => ({
    say: 'Slide 1 has cards now.',
    changes: [{ op: 'rebuild', slides: [1], as: titles.map(slide) }],
  });

  it('is asked about once, unless it is to be split or too full', async () => {
    const { asked, said, deck } = await run('Show the first one as cards', [
      made('Revenue', 'Next steps'),
      made('Revenue'),
    ]);
    expect(asked).toHaveLength(2);
    expect(said(1)).toContain('Slide 1 would become 2 slides');
    expect(deck.now.slides).toHaveLength(3);
    for (const words of [
      'Split slide 1',
      '第 1 页太挤了',
      'This slide is too full',
      '第 1 页拆成两页',
    ])
      expect((await run(words, [made('Revenue', 'Costs')])).asked).toHaveLength(1);
  });
});

describe('a slide that is to go beside another one', () => {
  it('goes there, by number or by title', async () => {
    for (const words of [
      'Move the risks slide before the stores',
      'Put slide 3 in front of slide 2',
      '把第 3 页移到第 2 页前面',
    ]) {
      const deck = fakeDeck(
        deckOf(['Revenue', 'Stores and team', 'Risks'].map((name) => [title(name)])),
      );
      const moved = { say: 'Moved.', changes: [{ op: 'move', slides: [3], after: 2 }] };
      const { asked } = await run(words, [moved], { deck });
      expect(asked).toHaveLength(1);
      expect(deck.log).toEqual(['order s1 s3 s2']);
    }
  });
});

describe('slides that are to change places', () => {
  it('do, whatever the model makes of “after”', async () => {
    const swap = { say: 'Done.', changes: [{ op: 'move', slides: [3], after: 2 }] };
    for (const words of ['把第 2 页和第 3 页换个位置', 'Swap slides 2 and 3', '第 2、3 页对调']) {
      const { asked, deck } = await run(words, [swap]);
      expect(asked).toHaveLength(1);
      expect(deck.now.slides.map(({ title: name }) => name)).toEqual(['One', 'Three', 'Two']);
    }
  });
});

describe('slides beside the ones that are named', () => {
  // Two were to be one. The new one was there, and all three after it were emptied.
  const add = {
    op: 'add',
    after: 1,
    as: [{ title: 'Both', layout: 'statement', subtitle: '12%' }],
  };
  const empty = (slide: number) => ({ op: 'remove', slide, objects: ['2', '3'] });
  const all = { say: 'They are one now.', changes: [add, empty(1), empty(2), empty(3)] };

  it('stay, whatever becomes of those', async () => {
    const { asked, said, deck, state } = await run('把第 1 页和第 2 页合成一页', [all, all]);
    expect(asked).toHaveLength(2);
    expect(said(1)).toContain('Nobody asked to delete slide 3');
    expect(deck.now.slideIds).toEqual(['new-1', 's3']);
    expect(deck.now.slides[1].shapes[1].text).toBe('Open a store');
    expect(state.phase).toBe('done');
    expect(state.omitted.map((note) => note())).toContain('第 3 页保留了：你没有要求删它。');
  });

  it('go when the words name the ones that are to stay', async () => {
    const rest = { say: 'Only slide 1 is left.', changes: [{ op: 'delete', slides: [2, 3] }] };
    for (const words of ['只保留第 1 页，其余删掉', 'Delete everything after slide 1'])
      expect((await run(words, [rest])).asked).toHaveLength(1);
  });
});

describe('a deck that is to have so many slides', () => {
  const nine = () =>
    fakeDeck(deckOf(Array.from({ length: 9 }, (_, i) => [title(`Slide ${i + 1}`)])), []);
  const gone = (...slides: number[]) => ({
    say: 'The deck has five slides now.',
    changes: [{ op: 'delete', slides }],
  });

  it('is counted before it is changed', async () => {
    const { asked, said, deck } = await run(
      'Cut the deck down to five slides',
      [gone(5, 6, 7, 8, 9), gone(6, 7, 8, 9)],
      { deck: nine() },
    );
    expect(asked).toHaveLength(2);
    expect(said(1)).toContain('The deck would have 4 slides, and 5 are asked for');
    expect(deck.now.slides).toHaveLength(5);
    const most = await run('控制在 6 页以内', [gone(5, 6, 7, 8, 9)], { deck: nine() });
    expect(most.asked).toHaveLength(1);
  });
});

describe('an answer that isn’t what was asked for after all', () => {
  const nine = () =>
    fakeDeck(deckOf(Array.from({ length: 9 }, (_, i) => [title(`Slide ${i + 1}`)])), []);
  const seven = { say: 'Five slides now.', changes: [{ op: 'delete', slides: [8, 9] }] };

  it('waits for the person, with what is odd about it', async () => {
    const { asked, deck, state, turn } = await run(
      'Cut the deck down to five slides',
      [seven, { ...seven, say: 'It has five slides now.' }],
      { deck: nine() },
    );
    expect(asked).toHaveLength(2);
    expect(deck.now.slides).toHaveLength(9);
    expect(state).toMatchObject({ phase: 'waiting', doubt: 'number' });
    await turn.apply(turn.chosen, new AbortController().signal);
    expect(deck.now.slides).toHaveLength(7);
    expect(turn.state.doubt).toBeUndefined();
  });
});

describe('an answer that asks the person', () => {
  it('ends the request, without a word on what it claimed before', async () => {
    const { asked, state } = await run('Add what our CEO said to slide 2', [
      { say: 'I have added a place for it.', changes: [], read: [2] },
      {
        say: 'Please provide the exact words, so I can add them.',
        changes: [],
        more: 'the exact words',
      },
    ]);
    expect(asked).toHaveLength(2);
    expect(state).toMatchObject({
      phase: 'done',
      say: 'Please provide the exact words, so I can add them.',
      omitted: [],
    });
  });
});

describe('words that ask for nothing', () => {
  it('are answered here, and change nothing', async () => {
    // To “Thanks, that is all” a small model emptied four slides.
    const { asked, deck, state, turn } = await run('Thanks, that is all', []);
    expect(asked).toHaveLength(0);
    expect(deck.log).toEqual([]);
    expect(state).toMatchObject({ phase: 'done', say: '不客气。还要改什么，接着说就行。' });
    expect(turn.past()).toMatchObject({ done: [] });
  });
});

describe('a picture that is to be added', () => {
  it('can’t be, and the model is told so with the request', async () => {
    const no = { say: 'Use Insert > Pictures.', changes: [] };
    const { said } = await run('Put our logo in the top right corner', [no]);
    expect(said(0)).toContain('No picture can be put on a slide here');
    expect((await run('Make the logo smaller', [no])).said(0)).not.toContain('No picture can be');
  });
});

describe('slides that are to be put together', () => {
  const beside = {
    say: 'Slides 1 and 2 are one now.',
    changes: [
      { op: 'duplicate', slide: 1, after: 1, title: 'One and two' },
      { op: 'delete', slides: [2] },
    ],
  };
  const one = {
    say: 'Slides 1 and 2 are one now.',
    changes: [
      {
        op: 'rebuild',
        slides: [1, 2],
        as: [
          {
            title: 'One and two',
            layout: 'twoColumn',
            columns: [
              { heading: 'One', bullets: ['Revenue rose 12%'] },
              { heading: 'Two', bullets: ['Costs fell'] },
            ],
          },
        ],
      },
    ],
  };

  it('are fewer afterwards, or the model hears of it', async () => {
    const { asked, said, deck } = await run('Put slides 1 and 2 on one slide', [beside, one]);
    expect(asked).toHaveLength(2);
    expect(said(1)).toContain('The deck would still have 3 slides');
    expect(deck.log).toEqual(['insert 1 after s2', 'remove s1 s2']);
    expect((await run('把第 1 页和第 2 页合成一页', [beside, one])).asked).toHaveLength(2);
    // It is only asked once, and not about texts that are put together.
    expect((await run('合并第 1、2 页', [beside, beside])).asked).toHaveLength(2);
    expect(
      (await run('把第 1 页的两句合并成一句', [{ say: 'Done.', changes: [set(1, 'Up 12%')] }]))
        .asked,
    ).toHaveLength(1);
  });
});

describe('figures that come from nowhere', () => {
  const cards = (value: string) => ({
    op: 'rebuild',
    slides: [1],
    as: [
      {
        title: 'Revenue rose 12%',
        layout: 'metrics',
        metrics: [
          { label: 'Growth', value: '12%' },
          { label: 'Guests', value },
        ],
      },
    ],
  });

  it('are asked about once, and named to the person when they stay', async () => {
    const made = { say: 'Done.', changes: [cards('8,640')] };
    const { asked, state, deck } = await run('Make slide 1 a dashboard', [made, made]);
    expect(asked).toHaveLength(2);
    expect(JSON.stringify(asked[1].slice(-1)[0].content)).toContain('8,640');
    expect(state.steps).toContainEqual({ kind: 'returned', why: ['unknown'], figures: ['8,640'] });
    expect(deck.now.slides[0].id).toBe('new-1');
    expect(state.omitted.map((note) => note())).toEqual([
      '请核对：8,640 在演示稿、资料和对话里都找不到。',
    ]);
  });

  it('are values, not the names of rows and columns', async () => {
    const chart = (names: string[]) => ({
      say: 'Slide 1 has a chart now.',
      changes: [
        {
          op: 'rebuild',
          slides: [1],
          as: [
            {
              title: 'Revenue rose 12%',
              layout: 'chart',
              chart: {
                type: 'column',
                categories: names,
                series: [{ name: 'Growth in %', values: [12, 12] }],
              },
            },
          ],
        },
      ],
    });
    const rounds = await run('Slide 1 as a chart', [chart(['Session 4', 'Session 5'])]);
    expect(rounds.asked).toHaveLength(1);
    expect(rounds.state.phase).toBe('done');
    // A year that nobody has spoken of is asked about, but it isn't data that has to wait.
    const years = chart(['2031', '2032']);
    const { asked, state } = await run('Slide 1 as a chart', [years, years]);
    expect(asked).toHaveLength(2);
    expect([state.phase, state.unsure]).toEqual(['done', undefined]);
    expect(state.omitted.map((note) => note())).toEqual([
      '请核对：2031、2032 在演示稿、资料和对话里都找不到。',
    ]);
  });

  it('wait for the person when they are in a chart, in Auto-edit too', async () => {
    const chart = (values: number[]) => ({
      say: 'Slide 1 has a chart now.',
      changes: [
        {
          op: 'rebuild',
          slides: [1],
          as: [
            {
              title: 'Revenue rose 12%',
              layout: 'chart',
              chart: {
                type: 'line',
                categories: ['Q1', 'Q2'],
                series: [{ name: 'Revenue', values }],
              },
            },
          ],
        },
      ],
    });
    const { state, deck, turn } = await run('Slide 1 as a chart', [
      chart([15, 18]),
      chart([15, 19]),
    ]);
    expect(deck.log).toEqual([]);
    expect(state).toMatchObject({ phase: 'waiting', unsure: ['15', '19'] });
    // The list says it already.
    expect(state.omitted).toEqual([]);
    await turn.apply(
      state.proposal!.changes.map(({ id }) => id),
      new AbortController().signal,
    );
    expect(deck.now.slides[0].id).toBe('new-1');
    expect(turn.state).toMatchObject({ phase: 'done', unsure: undefined });
  });

  it('may be in what a slide made before has left out', async () => {
    const [first, second] = [
      {
        op: 'rebuild',
        slides: [1],
        as: [{ title: 'We grew', layout: 'statement' }],
      },
      {
        op: 'rebuild',
        slides: [1],
        as: [
          { title: 'We grew', layout: 'metrics', metrics: [{ label: 'Revenue', value: '12%' }] },
        ],
      },
    ];
    const deck = fakeDeck(deckOf(slides()), ['s1']);
    const editor = createDeckEditor(deck);
    const ask = async (words: string, change: object) => {
      const asked: string[] = [];
      const turn = new DeckTurn({
        words,
        automatic: true,
        turns: [],
        access: deck,
        editor,
        context: { materials: [], includeImages: false },
        request: async (messages) => {
          asked.push(JSON.stringify(messages.slice(-1)[0].content));
          return JSON.stringify({ say: 'Done.', changes: [change] });
        },
        onChange: () => {},
      });
      await turn.run(new AbortController().signal);
      return { asked, state: turn.state };
    };
    await ask('One point on slide 1', first);
    const back = await ask('Bring the growth figure back', second);
    expect(back.asked).toHaveLength(1);
    expect(back.asked[0]).toContain('Revenue rose 12%');
    expect(back.state.omitted.map((note) => note()).join()).not.toContain('请核对');
  });

  it('may be in the request, an earlier one, a file or a chart made before', async () => {
    const made = { say: 'Done.', changes: [cards('8,640')] };
    const typed = await run('Add that we had 8640 guests to slide 1', [made]);
    expect(typed.asked).toHaveLength(1);
    const before = await run('Put it on slide 1', [made], {
      turns: [{ words: 'We had 8,640 guests', say: 'Noted.', done: [] }],
    });
    expect(before.asked).toHaveLength(1);
    expect(before.state.omitted).toEqual([]);
  });
});

describe('statements that come from nowhere', () => {
  it('are named to the person, with the slide as it is', async () => {
    const { state, deck, asked } = await run('One message on slide 2', [
      {
        say: 'Slide 2 has one message.',
        changes: [set(2, 'Costs fell, well below the industry average')],
      },
    ]);
    expect(asked).toHaveLength(1);
    expect(deck.log).toEqual(['edit 1']);
    expect(state.omitted.map((note) => note())).toEqual([
      '这些说法原来没有，请核对：“well below the industry average”。',
    ]);
  });

  it('are named in slides that are to say what the deck says', async () => {
    const add = {
      say: 'Added.',
      changes: [
        {
          op: 'add',
          after: 3,
          as: [
            {
              title: 'In short',
              layout: 'bullets',
              bullets: ['Revenue rose 12%', 'Below the industry average'],
            },
          ],
        },
      ],
    };
    const notes = async (words: string) =>
      (await run(words, [add])).state.omitted.map((note) => note());
    expect(await notes('Add a summary based on this deck')).toEqual([
      '这些说法原来没有，请核对：“Below the industry average”。',
    ]);
    // Where something new is asked for, all of it is.
    expect(await notes('Add a slide on how we compare')).toEqual([]);
  });

  it('aren’t looked for in a language that was asked for', async () => {
    const german = {
      say: 'Auf Deutsch.',
      changes: [set(2, 'Die Ausgaben sind deutlich gesunken')],
    };
    for (const words of ['Translate slide 2 into German', 'Slide 2 in German, please'])
      expect((await run(words, [german])).state.omitted).toEqual([]);
  });

  it('aren’t looked for in new slides, titles and translations', async () => {
    const { state } = await run('Add the risks, and put slide 2 in Chinese', [
      {
        say: 'Done.',
        changes: [
          {
            op: 'add',
            after: 3,
            as: [{ title: 'Risks', layout: 'bullets', bullets: ['Rents may rise everywhere'] }],
          },
          set(2, '成本下降了不少'),
          { op: 'set', slide: 3, object: '2', text: 'Expansion begins with another location' },
        ],
      },
    ]);
    expect(state.omitted).toEqual([]);
  });
});

describe('the thought process', () => {
  it('keeps a second thought to itself that is the first again, or about the form', async () => {
    const wrong = [set(9, 'x')];
    const { state } = await run('Shorter', [
      { think: 'You want slide 2 shorter. It has too many words.', say: 'a', changes: wrong },
      {
        think: 'You want slide 2 shorter. It has too many words for one point.',
        say: 'b',
        changes: wrong,
      },
      {
        think: 'The previous attempt failed because slide 9 isn’t there.',
        say: 'Done.',
        changes: [set(2, 'Costs down')],
      },
    ]);
    const thoughts = state.steps.flatMap((step) => (step.kind === 'thought' ? [step.text] : []));
    expect(thoughts).toEqual(['You want slide 2 shorter. It has too many words.', '', '']);
  });

  it('has each step: what was read, thought, sent back, made and seen', async () => {
    const { state } = await run('Shorter', [
      { think: 'Slide 2 is long.', say: 'Done.', changes: [set(9, 'x')] },
      { think: 'I mean slide 2.', say: 'Done.', changes: [set(2, 'Costs down')] },
    ]);
    expect(state.steps).toEqual([
      { kind: 'read', slides: 3, selected: [2], objects: 0 },
      { kind: 'thought', text: 'Slide 2 is long.', seconds: expect.any(Number) },
      { kind: 'returned', why: ['cannot'] },
      { kind: 'thought', text: 'I mean slide 2.', seconds: expect.any(Number) },
      { kind: 'made', changes: 1, issues: 0 },
    ]);
  });

  it('grows while it works', async () => {
    const { states } = await run('What is it about?', [{ think: 'A question.', say: 'Revenue.' }]);
    const thinking = states.find(({ phase }) => phase === 'thinking')!;
    expect(thinking.steps.map(({ kind }) => kind)).toEqual(['read']);
    expect(states.slice(-1)[0].steps.map(({ kind }) => kind)).toEqual(['read', 'thought']);
  });
});

describe('a follow-up', () => {
  it('knows the slides that the last answer changed, by their numbers now', async () => {
    const deck = fakeDeck(deckOf(slides()), ['s2']);
    const first = await run(
      'Redo this slide',
      [
        {
          say: 'Done.',
          changes: [
            { op: 'add', after: 0, as: [{ title: 'Cover', layout: 'cover' }] },
            { op: 'rebuild', slides: [2], as: [{ title: 'Costs fell', layout: 'statement' }] },
          ],
        },
      ],
      { deck },
    );
    const next = await run('Bigger', [{ say: 'Done.', changes: [] }], {
      deck,
      turns: [first.turn.past()],
    });
    expect(next.said(0)).toContain('LAST CHANGED\\nslides 1, 3');
    await first.turn.undo();
    const undone = await run('Bigger', [{ say: 'Done.', changes: [] }], {
      deck,
      turns: [first.turn.past()],
    });
    expect(undone.said(0)).not.toContain('LAST CHANGED');
  });

  it('finds the new slide selected where the old one was', async () => {
    const deck = fakeDeck(deckOf(slides()), ['s2']);
    const shown: string[] = [];
    deck.focus = async (id) => void shown.push(id);
    await run(
      'Redo this slide',
      [
        {
          say: 'Done.',
          changes: [{ op: 'rebuild', slides: [2], as: [{ title: 'Costs fell' }] }],
        },
      ],
      { deck },
    );
    expect(shown).toEqual(['new-1']);
  });
});

describe('a model that doesn’t get on', () => {
  it('isn’t asked again and again', async () => {
    const promise = { say: 'I will do it now.', changes: [], more: 'everything' };
    const { asked, state } = await run('Shorter', [promise, promise, promise, promise]);
    expect(asked).toHaveLength(3);
    expect(state.phase).toBe('done');
  });

  it('is stopped after twelve steps, and the next request knows what was left', async () => {
    const step = (i: number) => ({
      say: `Step ${i}.`,
      changes: [set(i + 1, `Text ${i}`)],
      more: 'rest',
    });
    const long = Array.from({ length: 14 }, (_, i) => [
      title(`T${i}`),
      shape('3', { text: `B${i}` }),
    ]);
    const { turn, state, left } = await run(
      'Shorter',
      Array.from({ length: 14 }, (_, i) => step(i)),
      { deck: fakeDeck(deckOf(long)) },
    );
    expect(left).toBe(2);
    expect(state.omitted.map((note) => note())).toEqual([
      '这次先做到这里，还没有全部做完。说“继续”就接着做。',
    ]);
    const { said, asked } = await run('Go on', [{ say: 'Fine.', changes: [] }], {
      turns: [turn.past()],
    });
    expect(said(0)).toContain('Go on');
    expect(JSON.stringify(asked[0][2].content)).toContain('Not done yet: rest');
  });
});
