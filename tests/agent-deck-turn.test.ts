import { describe, expect, it, vi } from 'vitest';
import type { ChatMessage } from '../src/core/types';
import { ModelError } from '../src/core/model-client';
import { createDeckEditor } from '../src/agent/deck/apply';
import { DeckTurn, type TurnState } from '../src/agent/deck/turn';
import type { PastTurn } from '../src/agent/deck/prompt';
import { deckOf, shape, title } from './helpers/deck';
import { fakeDeck, type FakeDeck } from './helpers/deck-access';

vi.mock('../src/presentation/render', async (original) => ({
  ...(await original<typeof import('../src/presentation/render')>()),
  renderDeck: async () => 'base64',
}));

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
    expect(said(1)).toContain('WHAT YOU SAID IS LEFT\\nslide 3');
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
    expect(asked[0][4].content).toContain('then undone by the person');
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
    expect(asked[2]).toContain('WHAT YOU SAID IS LEFT');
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
      done: ['slide 1 #3: text'],
      left: 'the rest',
    });
    await turn.undo();
    expect(deck.now.slides[0].shapes[1].text).toBe('Revenue rose 12%');
    expect(turn.past().undone).toBe(true);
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
    const { state, deck, said, left } = await run('Make it blue', [answer, answer, answer], {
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
      words: 'Do it',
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
    expect(asked[1]).toContain('DONE SO FAR FOR THIS REQUEST\\nslide 1 #3: text\\n');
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
      changes: [set(1, `Text ${i}`)],
      more: 'rest',
    });
    const { turn, state, left } = await run(
      'Shorter',
      Array.from({ length: 14 }, (_, i) => step(i)),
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
