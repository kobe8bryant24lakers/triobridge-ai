import { createHash } from 'node:crypto';
import { afterEach, describe, expect, it } from 'vitest';
import { allTables, deckMessages, parseDeck } from '../src/presentation/content';
import {
  applyPlan,
  parsePlan,
  planContext,
  planDeckMessages,
  planMessages,
  planProblems,
} from '../src/presentation/plan';
import { TEXT_DATA, textTablesRule } from '../src/presentation/text-data';
import type { MaterialContext } from '../src/presentation/types';
import { setUiLanguage, type UiLanguage } from '../src/i18n';

afterEach(() => setUiLanguage('zh-CN'));

const BRIEF = '做一份 3 页的咖啡店经营汇报，用柱形图展示前三季度营收：10、12、15 万元';
const none: MaterialContext = { includeImages: false, materials: [] };
const files: MaterialContext = {
  includeImages: false,
  materials: [
    {
      id: 'm1',
      name: '纪要.docx',
      kind: 'document',
      text: '新版入门指南已上线。',
      tables: [
        {
          id: 't1',
          name: '收入',
          headers: ['月份', '收入'],
          rows: [
            ['七月', 1280],
            ['八月', 1560],
          ],
        },
      ],
    },
  ],
};
const revenue = {
  id: 'text-1',
  name: '前三季度营收',
  headers: ['季度', '营收（万元）'],
  rows: [
    ['Q1', 10],
    ['Q2', 12],
    ['Q3', 15],
  ],
};
const planned = (change: object = {}, tables: unknown[] | undefined = [revenue]) =>
  JSON.stringify({
    title: '咖啡店经营汇报',
    slides: [
      { title: '营收连续三季增长', layout: 'cover', points: [], sources: [] },
      {
        title: '第三季度达到 15 万元',
        layout: 'chart',
        points: [],
        tableId: 'text-1',
        sources: [],
        ...change,
      },
      { title: '下季度重点', layout: 'closing', points: [], sources: [] },
    ],
    ...(tables && { tables }),
  });
const built = (chart: object = {}, extra: object = {}) =>
  JSON.stringify({
    title: '咖啡店经营汇报',
    slides: [
      { title: 'a', layout: 'cover', subtitle: 'x', notes: '', sources: [] },
      {
        title: 'b',
        layout: 'chart',
        chart: {
          type: 'column',
          tableId: 'text-1',
          category: 0,
          series: [1],
          unit: '万元',
          ...chart,
        },
        notes: '',
        sources: [],
      },
      { title: 'c', layout: 'closing', subtitle: 'x', notes: '', sources: [] },
    ],
    ...extra,
  });
const system = (messages: { role: string; content: unknown }[]) => String(messages[0].content);
const sent = (messages: { role: string; content: unknown }[]) =>
  JSON.parse(String(messages[1].content));

describe('asking for figures from text', () => {
  // The words of v0.17.4, for every deck whose texts hold no figures.
  it.each<[UiLanguage, string, string]>([
    [
      'zh-CN',
      '60844cbec607e82cabc528d9fdfc018a27c63a352f52bf57d034c3ce081d6ba2',
      'b41086ee314d22f95f2eab56a5a63c1f8761f52268930286d5486fa8c68be5b2',
    ],
    [
      'en',
      '48862fee28c620057ad46137d2cd7d53b9475cb95c1724d612d99387477e98e3',
      '580334759ef35d4371a6d03b2ae96966b7a6a1370429e37579c721dfb1b7d5c3',
    ],
  ])('changes nothing in %s without them', (language, plan, deck) => {
    setUiLanguage(language);
    const hash = (messages: unknown) =>
      createHash('sha256').update(JSON.stringify(messages)).digest('hex');
    expect(hash(planMessages(files, '做一份 5 页的季度复盘', 5))).toBe(plan);
    expect(hash(deckMessages(files, '做一份 5 页的季度复盘', 5))).toBe(deck);
  });

  it('adds the rule for figures in the brief, in a source, or in a reply', () => {
    const asks = (messages: { role: string; content: unknown }[]) =>
      system(messages).includes(textTablesRule());
    expect(asks(planMessages(none, BRIEF, 3))).toBe(true);
    expect(asks(deckMessages(none, BRIEF, 3))).toBe(true);
    const notes: MaterialContext = {
      ...none,
      materials: [
        { id: 'm1', name: 'a.md', kind: 'text', text: '一季度 10 万，二季度 12 万', tables: [] },
      ],
    };
    expect(asks(planMessages(notes, '做一份汇报', 3))).toBe(true);
    expect(asks(planMessages(none, '做一份汇报', 3))).toBe(false);
    expect(asks(planMessages(none, '做一份汇报', 3, '第 2 页用 Q1 10、Q2 12 画图'))).toBe(true);
    expect(asks(deckMessages(none, '做一份汇报', 3, '第 2 页用 Q1 10、Q2 12 画图'))).toBe(true);
  });
});

describe('a plan with figures from text', () => {
  it('charts them, and keeps their table with the plan', () => {
    const plan = parsePlan(planned(), none, 3);
    expect(plan.slides[1]).toMatchObject({ layout: 'chart', tableId: 'text-1' });
    expect(plan.tables).toEqual([revenue]);
    const sources = planContext(plan, none);
    expect(allTables(sources)).toEqual([revenue]);
    expect(planProblems(plan, none)).toEqual([]);
    // The files themselves are as they were.
    expect(none.materials).toEqual([]);
  });

  it('gives a table its own id beside the files’ tables, and the slide with it', () => {
    const plan = parsePlan(planned({ tableId: 't1' }, [{ ...revenue, id: 't1' }]), files, 3);
    // An id the files already use would be ambiguous, so the text's table is what the reply means.
    expect(plan.slides[1].tableId).toBe('text-1');
    expect(plan.tables!.map(({ id }) => id)).toEqual(['text-1']);
  });

  it('keeps only the tables a slide shows, and none on a plan without them', () => {
    const spare = { ...revenue, id: 'text-2', name: '没有用到' };
    expect(parsePlan(planned({}, [revenue, spare]), none, 3).tables).toEqual([revenue]);
    const words = planned({ layout: 'bullets', tableId: undefined });
    expect(parsePlan(words, none, 3)).not.toHaveProperty('tables');
  });

  it('takes a source out of the list when it is only the text itself', () => {
    const plan = parsePlan(planned({ sources: ['text-1', TEXT_DATA, 'm1'] }), files, 3);
    expect(plan.slides[1].sources).toEqual(['m1']);
    expect(() => parsePlan(planned({ sources: ['m9'] }), files, 3)).toThrow(/未知来源/);
  });

  it('still refuses a chart on a table that is not there, or can’t be charted', () => {
    expect(() => parsePlan(planned({ tableId: 'text-9' }), none, 3)).toThrow(/可绘制/);
    const words = { ...revenue, rows: [['Q1', '持平']] };
    expect(() => parsePlan(planned({}, [words]), none, 3)).toThrow(/可绘制/);
  });

  it('keeps its data when a reply leaves it out, and takes a corrected one', () => {
    const plan = parsePlan(planned(), none, 3);
    const later = planContext(plan, none);
    expect(parsePlan(planned({ title: '改了结论' }, undefined), later, 3).tables).toEqual([
      revenue,
    ]);
    const corrected = { ...revenue, rows: [...revenue.rows.slice(0, 2), ['Q3', 16]] };
    expect(parsePlan(planned({}, [corrected]), later, 3).tables).toEqual([corrected]);
    // A new table beside it takes a free id.
    const more = parsePlan(
      planned({ tableId: 't1' }, [{ ...revenue, id: 't1', name: '客流' }]),
      later,
      3,
    );
    expect(more.tables!.map(({ id, name }) => [id, name])).toEqual([['text-2', '客流']]);
  });
});

describe('building from that plan', () => {
  const plan = parsePlan(planned(), none, 3);

  it('sends the confirmed data as a source, once', () => {
    const request = sent(planDeckMessages(none, BRIEF, plan));
    expect(request.request.plan).not.toHaveProperty('tables');
    expect(request.request.plan.slides[1].tableId).toBe('text-1');
    expect(request.materials).toEqual([
      expect.objectContaining({ id: TEXT_DATA, name: '文字中的数据', tables: [revenue] }),
    ]);
  });

  it('draws the confirmed figures, whatever tables the reply brings', () => {
    const changed = { ...revenue, rows: [['Q1', 99]] };
    const deck = parseDeck(built({}, { tables: [changed] }), planContext(plan, none), 3, true);
    expect(deck).not.toHaveProperty('tables');
    expect(applyPlan(deck, plan).slides[1].chart).toMatchObject({
      tableId: 'text-1',
      unit: '万元',
    });
    // The slide doesn't name the text as a source for its audience.
    expect(deck.slides[1].sources).toEqual([]);
  });
});

describe('a deck in one step, or changed by reply', () => {
  it('brings its own tables, which join the sources', () => {
    const deck = parseDeck(built({ tableId: 'q' }, { tables: [{ ...revenue, id: 'q' }] }), none, 3);
    expect(deck.slides[1].chart!.tableId).toBe('text-1');
    expect(deck.tables).toEqual([revenue]);
  });

  it('is what it was without them', () => {
    expect(() => parseDeck(built(), none, 3)).toThrow(/不存在/);
    expect(
      parseDeck(built(), planContext(parsePlan(planned(), none, 3), none), 3),
    ).not.toHaveProperty('tables');
  });

  it('may show a table slide on them', () => {
    const slides = JSON.parse(built()).slides;
    slides[1] = { title: 'b', layout: 'table', tableId: 'text-1', notes: '', sources: [] };
    const deck = parseDeck(JSON.stringify({ title: 't', slides, tables: [revenue] }), none, 3);
    expect(deck.slides[1]).toMatchObject({ layout: 'table', tableId: 'text-1', sources: [] });
  });
});
