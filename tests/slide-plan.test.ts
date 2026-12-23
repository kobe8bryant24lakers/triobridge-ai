import { afterEach, describe, expect, it } from 'vitest';
import { deckMessages, deckSystem, parseDeck } from '../src/presentation/content';
import { setUiLanguage } from '../src/i18n';
import type { ChatMessage } from '../src/core/types';
import {
  applyPlan,
  cleanPlan,
  demoDeckFromPlan,
  layoutSupport,
  parsePlan,
  planDeckMessages,
  planMessages,
  planProblems,
  supportedLayouts,
  type DeckPlan,
} from '../src/presentation/plan';
import type { DeckContent, MaterialContext } from '../src/presentation/types';

const context: MaterialContext = {
  includeImages: false,
  materials: [
    {
      id: 'm1',
      name: '经营数据.xlsx',
      kind: 'spreadsheet',
      text: '',
      tables: [
        {
          id: 't1',
          name: '收入',
          headers: ['月份', '收入'],
          rows: [
            ['七月', 1280],
            ['八月', 1560],
            ['九月', 1840],
          ],
        },
        {
          id: 't2',
          name: '计划',
          headers: ['团队', '里程碑'],
          rows: [
            ['采购组', '备选供应商清单'],
            ['质量组', '根因分析'],
          ],
        },
      ],
    },
    {
      id: 'img',
      name: '产能看板.png',
      kind: 'image',
      text: '',
      tables: [],
      image: { data: 'data:image/png;base64,AAAA', modelData: 'AAAA', width: 4, height: 3 },
    },
  ],
};
const empty: MaterialContext = { includeImages: false, materials: [] };
const slide = (title: string, layout: string, extra: Record<string, unknown> = {}) => ({
  title,
  layout,
  points: ['要点'],
  sources: ['m1'],
  ...extra,
});
const raw = (slides: unknown[], title = '季度复盘') => JSON.stringify({ title, slides });
const threeSlides = [
  slide('三季度营收逐月上升', 'cover'),
  slide('九月营收达到 1,840 万元', 'chart', { tableId: 't1' }),
  slide('下季度先保供应', 'closing'),
];

describe('slide plan model', () => {
  it('finds chartable tables, table-slide tables and images', () => {
    const support = layoutSupport(context);
    expect(support.chart.map((table) => table.id)).toEqual(['t1']);
    expect(support.table.map((table) => table.id)).toEqual(['t1', 't2']);
    expect(support.image.map((material) => material.id)).toEqual(['img']);
    expect(supportedLayouts(support)).toEqual(expect.arrayContaining(['chart', 'table', 'image']));
    expect(supportedLayouts(layoutSupport(empty))).toEqual([
      'cover',
      'agenda',
      'section',
      'statement',
      'bullets',
      'twoColumn',
      'comparison',
      'metrics',
      'process',
      'closing',
    ]);
  });

  it('parses a valid plan, including one in a code fence', () => {
    const plan = parsePlan('```json\n' + raw(threeSlides) + '\n```', context, 3);
    expect(plan.title).toBe('季度复盘');
    expect(plan.slides[1]).toMatchObject({ layout: 'chart', tableId: 't1' });
  });

  it.each([
    ['a wrong slide count', raw(threeSlides.slice(0, 2))],
    ['an unknown layout', raw([threeSlides[0], slide('海报', 'poster'), threeSlides[2]])],
    [
      'a chart on a table without numbers',
      raw([threeSlides[0], slide('计划', 'chart', { tableId: 't2' }), threeSlides[2]]),
    ],
    ['a table slide without a table', raw([threeSlides[0], slide('表', 'table'), threeSlides[2]])],
    [
      'an image slide without an image',
      raw([threeSlides[0], slide('图', 'image'), threeSlides[2]]),
    ],
    ['an overlong title', raw([threeSlides[0], slide('长'.repeat(65), 'bullets'), threeSlides[2]])],
    [
      'more than four points',
      raw([
        threeSlides[0],
        slide('多', 'bullets', { points: ['1', '2', '3', '4', '5'] }),
        threeSlides[2],
      ]),
    ],
    [
      'an unknown source',
      raw([threeSlides[0], slide('源', 'bullets', { sources: ['m9'] }), threeSlides[2]]),
    ],
  ])('rejects %s', (_case, text) => {
    expect(() => parsePlan(text, context, 3)).toThrow();
  });

  it('drops bindings on text-only slides', () => {
    const plan = parsePlan(
      raw([threeSlides[0], slide('要点', 'bullets', { tableId: 't1' }), threeSlides[2]]),
      context,
      3,
    );
    expect(plan.slides[1].tableId).toBeUndefined();
  });

  it('removes blank points without touching titles', () => {
    const plan: DeckPlan = {
      title: '复盘',
      slides: [{ title: ' 结论 ', layout: 'bullets', points: ['a', ' ', ''], sources: [] }],
    };
    expect(cleanPlan(plan).slides[0]).toMatchObject({ title: ' 结论 ', points: ['a'] });
  });
});

describe('build blockers', () => {
  const valid: DeckPlan = {
    title: '复盘',
    slides: [
      { title: '开场', layout: 'cover', points: [], sources: [] },
      { title: '依据', layout: 'image', imageId: 'img', points: [], sources: ['img'] },
      { title: '行动', layout: 'closing', points: [], sources: [] },
    ],
  };
  const edit = (index: number, patch: object): DeckPlan => ({
    ...valid,
    slides: valid.slides.map((s, i) => (i === index ? { ...s, ...patch } : s)),
  });

  it('accepts a valid plan', () => {
    expect(planProblems(valid, context)).toEqual([]);
  });
  it('names a slide without a takeaway', () => {
    expect(planProblems(edit(1, { title: '  ' }), context)).toEqual([
      { index: 1, field: 'title', text: expect.stringContaining('第 2 页') },
    ]);
  });
  it('names a slide with too many points', () => {
    const problems = planProblems(edit(1, { points: ['1', '2', '3', '4', '5'] }), context);
    expect(problems).toEqual([
      { index: 1, field: 'points', text: expect.stringContaining('第 2 页') },
    ]);
  });
  it('names a slide whose image is no longer selected', () => {
    const problems = planProblems(edit(1, { imageId: 'gone' }), context);
    expect(problems).toEqual([
      { index: 1, field: 'data', text: expect.stringContaining('第 2 页') },
    ]);
  });
  it('reports a slide count outside 2–20', () => {
    const problems = planProblems({ ...valid, slides: valid.slides.slice(0, 1) }, context);
    expect(problems).toEqual([{ text: expect.any(String) }]);
  });
});

describe('building from a plan', () => {
  const plan: DeckPlan = {
    title: '我的标题',
    slides: [
      { title: '甲', layout: 'cover', points: [], sources: [] },
      { title: '乙', layout: 'chart', tableId: 't1', points: [], sources: ['m1'] },
      { title: '丙', layout: 'closing', points: [], sources: [] },
    ],
  };
  const deck: DeckContent = {
    title: '模型标题',
    slides: [
      { title: 'A', layout: 'cover', subtitle: '副标题', notes: '', sources: [] },
      {
        title: 'B',
        layout: 'chart',
        chart: { type: 'column', tableId: 't1', category: 0, series: [1] },
        notes: '',
        sources: ['m1'],
      },
      { title: 'C', layout: 'closing', subtitle: '谢谢', notes: '', sources: [] },
    ],
  };

  it("keeps the plan's titles", () => {
    const built = applyPlan(deck, plan);
    expect(built.title).toBe('我的标题');
    expect(built.slides.map((s) => s.title)).toEqual(['甲', '乙', '丙']);
  });

  it('names the slide that broke the plan', () => {
    const wrongLayout = {
      ...deck,
      slides: deck.slides.map((s, i) => (i === 1 ? { ...s, layout: 'bullets' as const } : s)),
    };
    expect(() => applyPlan(wrongLayout, plan)).toThrow(/第 2 页/);
    expect(() => applyPlan({ ...deck, slides: deck.slides.slice(0, 2) }, plan)).toThrow();
    const otherTable = {
      ...deck,
      slides: deck.slides.map((s, i) =>
        i === 1 ? { ...s, chart: { ...s.chart!, tableId: 't2' } } : s,
      ),
    };
    expect(() => applyPlan(otherTable, plan)).toThrow(/第 2 页/);
  });

  it('builds a valid demo deck for every layout', () => {
    const everyLayout: DeckPlan = {
      title: '全部版式',
      slides: [
        { title: '封面', layout: 'cover', points: ['副标题'], sources: [] },
        { title: '要点', layout: 'bullets', points: ['一', '二'], sources: [] },
        { title: '对比', layout: 'twoColumn', points: ['左', '右'], sources: [] },
        { title: '指标', layout: 'metrics', points: ['营收', '订单'], sources: [] },
        { title: '流程', layout: 'process', points: ['准备', '执行'], sources: [] },
        { title: '趋势', layout: 'chart', tableId: 't1', points: [], sources: ['m1'] },
        { title: '看板', layout: 'image', imageId: 'img', points: ['利用率'], sources: [] },
        { title: '计划', layout: 'table', tableId: 't2', points: [], sources: [] },
        // New slide types, with too few points to fill them, and with long ones.
        { title: '目录', layout: 'agenda', points: ['背景'], sources: [] },
        { title: '第一部分', layout: 'section', points: [], sources: [] },
        { title: '一句话结论', layout: 'statement', points: ['出处'], sources: [] },
        {
          title: '选方案二',
          layout: 'comparison',
          points: ['甲'.repeat(100), '乙', '丙', '丁'],
          sources: [],
        },
        { title: '结束', layout: 'closing', points: [], sources: [] },
      ],
    };
    const built = demoDeckFromPlan(everyLayout, context);
    const parsed = parseDeck(JSON.stringify(built), context, 13);
    expect(applyPlan(parsed, everyLayout).slides.map((s) => s.layout)).toEqual(
      everyLayout.slides.map((s) => s.layout),
    );
  });
});

describe('plan prompts', () => {
  afterEach(() => setUiLanguage('zh-CN'));
  const request = (messages: ChatMessage[]) => {
    const user = messages.find((m) => m.role === 'user')!;
    const content = typeof user.content === 'string' ? user.content : '';
    return JSON.parse(content).request;
  };
  const system = (messages: ChatMessage[]) => messages.find((m) => m.role === 'system')!.content;

  it('asks for takeaway titles and lists the supported bindings', () => {
    const messages = planMessages(context, '季度复盘', 3);
    expect(system(messages)).toContain('一句话结论');
    expect(system(messages)).toContain('layoutSupport');
    expect(request(messages)).toMatchObject({
      pages: 3,
      layoutSupport: { chartTables: ['t1'], tableTables: ['t1', 't2'], images: ['img'] },
    });
  });

  it('sends the confirmed plan when building', () => {
    const plan = parsePlan(raw(threeSlides), context, 3);
    const messages = planDeckMessages(context, '季度复盘', plan);
    expect(request(messages).plan.slides[1].tableId).toBe('t1');
    expect(request(messages).pages).toBe(3);
    expect(system(messages)).toContain(deckSystem(3));
    expect(system(messages)).toContain('规划');
  });

  it('leaves the one-step deck prompt unchanged', () => {
    expect(String(system(deckMessages(context, '季度复盘', 3))).startsWith(deckSystem(3))).toBe(
      true,
    );
  });

  it('asks for takeaways in English', () => {
    setUiLanguage('en');
    expect(system(planMessages(context, 'Quarterly review', 3))).toContain('takeaway');
  });
});
