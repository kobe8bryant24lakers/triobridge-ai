// Requests people make of an assistant in PowerPoint, eight of them from OpenAI's own pages about
// theirs. Each goes the whole way: what the model is told holds what it needs, an answer in the
// form it is asked for is carried out as it stands, and Undo takes it back. What a model makes of
// a request can't be tested here; a script answers as the rules say.
import { describe, expect, it, vi } from 'vitest';
import { createDeckEditor } from '../src/agent/deck/apply';
import { deckRules } from '../src/agent/deck/prompt';
import { DeckTurn } from '../src/agent/deck/turn';
import type { ChatMessage } from '../src/core/types';
import type { DeckContent, Material, MaterialContext } from '../src/presentation/types';
import { deckOf, shape, title } from './helpers/deck';
import { fakeDeck } from './helpers/deck-access';

const drawn: { deck: DeckContent; context: MaterialContext }[] = [];
vi.mock('../src/presentation/render', async (original) => ({
  ...(await original<typeof import('../src/presentation/render')>()),
  renderDeck: async (deck: DeckContent, context: MaterialContext) => {
    drawn.push({ deck, context });
    return 'base64';
  },
}));

/** A board deck of nine slides, wordy in the middle and in more than one font. */
const pages: [string, string][] = [
  ['Coffee House, third quarter', 'Board update'],
  ['Revenue', 'Revenue was 15 million in Q3 after 12 million in Q2 and 10 million in Q1'],
  ['Costs', 'Costs fell by 4% because milk is bought together now'],
  ['Customers', 'The response time fell from 24 to 8 hours'],
  [
    'Stores',
    'We looked at a large number of places and in the end chose three of them for new stores',
  ],
  ['Team', 'There were 14 new colleagues who joined us over the course of the quarter'],
  ['Risks', 'It is possible that rents could rise by up to 6% over the next year'],
  ['Investment', 'What we would like to ask for is a budget of 2 million for the new stores'],
  ['Next', 'Decide on the budget'],
];
const board = (options: { slow?: boolean } = {}) =>
  fakeDeck(
    deckOf(
      pages.map(([name, text], i) => [
        title(name),
        shape('3', {
          text,
          font: { name: i % 2 ? 'Calibri' : 'Arial', size: 18, color: '#333333', bold: false },
        }),
      ]),
    ),
    [],
    options,
  );
const file = (name: string, more: Partial<Material>): Material => ({
  id: name,
  name: `${name}.xlsx`,
  kind: 'text',
  text: '',
  tables: [],
  ...more,
});
const table = file('m1', {
  kind: 'spreadsheet',
  tables: [
    {
      id: 't1',
      name: 'Sales by city',
      headers: ['City', 'Sales'],
      rows: [
        ['Berlin', 9],
        ['Hamburg', 4],
        ['Munich', 6],
      ],
    },
  ],
});
const notes = file('m2', { text: 'Three cafés pay for themselves. Rents rise by up to 6%.' });
const screenshot = file('m3', {
  kind: 'image',
  image: {
    data: 'data:image/png;base64,AAAA',
    modelData: 'data:image/png;base64,AAAA',
    width: 800,
    height: 450,
  },
});

const texts = (names: Record<number, [object: string, text: string]>) =>
  Object.entries(names).map(([slide, [object, text]]) => ({
    op: 'set',
    slide: Number(slide),
    object,
    text,
  }));
const tightened = texts({
  5: ['3', 'Three places chosen for new stores'],
  6: ['3', '14 new colleagues'],
  7: ['3', 'Rents may rise by up to 6%'],
  8: ['3', 'We ask for 2 million'],
});
const conclusions = texts({
  2: ['2', 'Revenue grew to 15 million'],
  3: ['2', 'Buying milk together cuts costs by 4%'],
  4: ['2', 'Customers hear back in 8 hours'],
});
const next = {
  title: 'Next steps',
  layout: 'process',
  steps: [{ title: 'Budget', detail: 'Decide in October' }],
};

interface Case {
  words: string;
  files?: Material[];
  answer: object;
  /** What the model has to have been shown. */
  shown?: string[];
  /** What was done to the deck. */
  done: string[];
  check?: (deck: ReturnType<typeof board>) => void;
  builder?: { pages: number };
}
const cases: Case[] = [
  {
    words: 'Add a clean chart slide using this table and write the takeaway as the title.',
    files: [table],
    answer: {
      say: 'Added after the last slide.',
      changes: [
        {
          op: 'add',
          after: 9,
          as: [
            {
              title: 'Berlin sells the most',
              layout: 'chart',
              chart: {
                type: 'column',
                categories: ['Berlin', 'Hamburg', 'Munich'],
                series: [{ name: 'Sales', values: [9, 4, 6] }],
              },
            },
          ],
        },
      ],
    },
    shown: ['Sales by city', 'Hamburg'],
    done: ['insert 1 after s9'],
    check: () => {
      const { deck, context } = drawn[0];
      expect(deck.slides[0].title).toBe('Berlin sells the most');
      const shownTable = context.materials
        .flatMap(({ tables }) => tables)
        .find(({ id }) => id === deck.slides[0].chart!.tableId)!;
      expect(shownTable.rows).toEqual([
        ['Berlin', 9],
        ['Hamburg', 4],
        ['Munich', 6],
      ]);
    },
  },
  {
    words: 'Turn this screenshot into an editable PowerPoint slide I can update.',
    files: [screenshot],
    answer: {
      say: 'Added as a table you can edit.',
      changes: [
        {
          op: 'add',
          after: 9,
          as: [
            {
              title: 'Opening hours',
              layout: 'table',
              table: { headers: ['Day', 'Hours'], rows: [['Monday', '8–18']] },
            },
          ],
        },
      ],
    },
    shown: ['data:image/png;base64,AAAA'],
    done: ['insert 1 after s9'],
    check: () => expect(drawn[0].deck.slides[0].tableId).toBeTruthy(),
  },
  {
    words:
      'Create a client-ready recommendation deck from these research notes using this template.',
    files: [notes],
    answer: {
      say: 'Here is a plan.',
      changes: [{ op: 'deck', pages: 8, brief: 'A recommendation for a client.' }],
    },
    shown: ['Three cafés pay for themselves'],
    done: [],
    builder: { pages: 8 },
  },
  {
    words: 'Tighten slides 5–8 for an executive audience.',
    answer: { say: 'Shorter now.', changes: tightened },
    shown: ['Slide 7', pages[7][1]],
    done: ['edit 4'],
    check: ({ now }) => {
      expect(now.slides[6].shapes[1].text).toBe('Rents may rise by up to 6%');
      expect(now.slides[3].shapes[1].text).toBe(pages[3][1]);
    },
  },
  {
    words: 'Rewrite the slide titles so they read like conclusions.',
    answer: { say: 'Done.', changes: conclusions },
    shown: pages.map(([name]) => name),
    done: ['edit 3'],
    check: ({ now }) => expect(now.slides[2].shapes[0].text).toBe(conclusions[1].text),
  },
  {
    words: 'Build a 10-slide board update from these notes and KPIs.',
    files: [notes, table],
    answer: {
      say: 'Here is a plan.',
      changes: [{ op: 'deck', pages: 10, brief: 'For the board.' }],
    },
    shown: ['Three cafés pay for themselves', 'Sales by city'],
    done: [],
    builder: { pages: 10 },
  },
  ...[
    'Before editing, outline which slides you would change and why.',
    'Summarize the story and find where the narrative is weak.',
    '检查整份稿子的逻辑有没有漏洞',
  ].map((words): Case => ({
    words,
    answer: { say: 'Slide 8 asks for a budget before slide 7 explains the risk.', changes: [] },
    shown: pages.map(([, text]) => text),
    done: [],
  })),
  {
    words: '在第 3 页后面加一页，介绍下一步计划',
    answer: { say: '加好了。', changes: [{ op: 'add', after: 3, as: [next] }] },
    done: ['insert 1 after s3'],
    check: ({ now }) => expect(now.slideIds[3]).toBe('new-1'),
  },
  {
    words: '把第 5 到 8 页改得更精炼，给高管看',
    answer: { say: '更短了。', changes: tightened },
    shown: ['Slide 5', pages[4][1]],
    done: ['edit 4'],
  },
  {
    words: '把所有标题改成结论句',
    answer: { say: '改好了。', changes: conclusions },
    done: ['edit 3'],
  },
  {
    words: '统一所有页的字体和颜色',
    answer: {
      say: '统一成 Arial。',
      changes: [
        { op: 'style', slides: 'all', role: 'title', font: 'Arial', color: '#18202F' },
        { op: 'style', slides: 'all', role: 'text', font: 'Arial', color: '#333333', size: 18 },
      ],
    },
    shown: ['Calibri'],
    // What is as it should be already is left alone.
    done: ['edit 4'],
    check: ({ now }) =>
      expect(
        new Set(now.slides.flatMap(({ shapes }) => shapes.map(({ font }) => font!.name))),
      ).toEqual(new Set(['Arial'])),
  },
];

describe.each([
  ['a deck that is read at once', false],
  ['a deck that is slow to read', true],
])('what is asked of an assistant in PowerPoint, on %s', (_, slow) => {
  it.each(cases.map((one) => [one.words, one] as const))('%s', async (words, one) => {
    drawn.length = 0;
    const deck = board({ slow });
    const before = structuredClone(deck.now);
    const asked: ChatMessage[][] = [];
    // The model sees slides without fonts at first, and asks for them when it is about those.
    const first = slow && one.shown?.includes('Calibri');
    const turn = new DeckTurn({
      words,
      automatic: !one.builder,
      turns: [],
      access: deck,
      editor: createDeckEditor(deck),
      context: { materials: one.files ?? [], includeImages: true },
      request: async (messages) => {
        asked.push(messages);
        return JSON.stringify(
          first && asked.length === 1
            ? { say: '', changes: [], read: pages.map((_page, i) => i + 1) }
            : one.answer,
        );
      },
      onChange: () => {},
    });
    const { signal } = new AbortController();
    await turn.run(signal);
    // It takes one answer: nothing goes back to be corrected.
    expect(asked).toHaveLength(first ? 2 : 1);
    const told = JSON.stringify(asked[asked.length - 1]);
    for (const text of [words, ...(one.shown ?? [])])
      expect(told).toContain(JSON.stringify(text).slice(1, -1));
    const quick = /^(overview|complete)/;
    expect(deck.log.filter((line) => !quick.test(line))).toEqual(one.done);
    expect(turn.state.issues.map((issue) => issue.person())).toEqual([]);
    expect(turn.state.omitted).toEqual([]);
    if (one.builder) expect(turn.state.builder).toMatchObject(one.builder);
    one.check?.(deck);
    // Every operation and layout in the answers is one that the model is told about.
    const rules = deckRules({
      insert: true,
      remove: true,
      reorder: true,
      backgrounds: true,
      copy: true,
    });
    for (const change of (one.answer as { changes: { op: string; as?: { layout: string }[] }[] })
      .changes) {
      expect(rules).toContain(`"op":"${change.op}"`);
      for (const { layout } of change.as ?? []) expect(rules).toContain(`- ${layout}:`);
    }
    await turn.undo();
    expect(deck.now.slides).toEqual(before.slides);
  });
});
