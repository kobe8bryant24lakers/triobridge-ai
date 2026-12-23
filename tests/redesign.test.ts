import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { setUiLanguage } from '../src/i18n';
import { deckSystem } from '../src/presentation/content';
import {
  demoRedesign,
  leftNote,
  parseRedesign,
  redesignCheck,
  redesignMessages,
  redesignOf,
} from '../src/presentation/redesign';
import { DEFAULT_THEME } from '../src/presentation/render';
import { textTablesRule } from '../src/presentation/text-data';
import type {
  MaterialContext,
  PresentationSnapshot,
  ShapeState,
  SlideDetails,
  SlideState,
} from '../src/presentation/types';

beforeEach(() => setUiLanguage('zh-CN'));
afterEach(() => setUiLanguage('zh-CN'));

const shape = (id: string, text: string | undefined, box: number[], change = {}): ShapeState => ({
  id,
  name: `TextBox ${id}`,
  type: 'TextBox',
  left: box[0],
  top: box[1],
  width: box[2],
  height: box[3],
  ...(text !== undefined && {
    text,
    role: 'body' as const,
    font: { name: 'Arial', size: 14.004, color: '#333333', bold: false },
  }),
  ...change,
});
/** A dashboard someone drew by hand: values and labels in boxes of their own, out of order. */
const dense: SlideState = {
  id: 's4',
  index: 3,
  title: '三季度经营看板',
  background: { kind: 'solid', color: '#FFFFFF' },
  shapes: [
    shape('l1', '三季度营收', [40, 150, 200, 20]),
    shape('l2', '客单价', [260, 152, 200, 20]),
    shape('v2', '36 元', [260, 110, 200, 40]),
    shape('v1', '15 万元', [40.123, 112, 200, 40], {
      font: { name: 'Arial', size: 28, color: '#1F4E79', bold: true },
    }),
    shape('t', '三季度经营看板', [40, 30, 800, 50], {
      role: 'title',
      font: { name: 'Arial', size: 30, color: '#1F4E79', bold: true },
    }),
    shape('b', 'Q1 10 万元，Q2 12 万元，Q3 15 万元\n新品占增量的 60%', [40, 300, 400, 90]),
    shape('e', '   ', [0, 0, 10, 10]),
    shape('n', '4 / 12', [860, 510, 60, 16], {
      font: { name: 'Arial', size: 9, color: '#888888' },
    }),
    shape('f', '来源：收银系统', [40, 510, 300, 16], { role: 'footer' }),
    shape('p', undefined, [600, 300, 200, 150], { type: 'Image' }),
    shape('q', undefined, [700, 20, 80, 40], { type: 'shape type picture' }),
    shape('c', undefined, [500, 100, 200, 150], { type: '3' }),
    shape('g', undefined, [500, 100, 200, 150], { type: 'Group' }),
    shape('r', undefined, [0, 0, 960, 540], { type: 'GeometricShape' }),
    shape('tb', undefined, [500, 300, 200, 150], { type: 'Table' }),
  ],
};
const read = (slides: SlideState[] = [dense]): PresentationSnapshot => ({
  scope: 'selected',
  slides,
  slideIds: ['s1', 's2', 's3', 's4', 's5'],
  selectedShapeIds: [],
  size: { width: 960, height: 540 },
  skipped: 5,
});
const details: SlideDetails = {
  tables: [
    {
      slideId: 's4',
      shapeId: 'tb',
      rows: [
        ['季度', '营收', ''],
        ['Q1', '10 万元', '88%'],
        ['Q2', '12 万元', '90%'],
      ],
    },
  ],
};
const of = (words = '', given: SlideDetails | undefined = details, slides?: SlideState[]) =>
  redesignOf(read(slides), words, DEFAULT_THEME, given);
const contextOf = (redesign = of(), ...more: MaterialContext['materials']): MaterialContext => ({
  materials: [redesign.source, ...more],
  includeImages: false,
});
const sent = (messages: { content: unknown }[]) => JSON.parse(String(messages[1].content));
const system = (messages: { content: unknown }[]) => String(messages[0].content);

describe('what a redesign takes from the slides', () => {
  it('has their words in reading order, with where each stands', () => {
    const { slides } = of();
    expect(slides).toHaveLength(1);
    expect(slides[0]).toMatchObject({ number: 4, title: '三季度经营看板' });
    expect(slides[0].objects.map(({ text }) => text)).toEqual([
      '三季度经营看板',
      '15 万元',
      '36 元',
      '三季度营收',
      '客单价',
      'Q1 10 万元，Q2 12 万元，Q3 15 万元\n新品占增量的 60%',
    ]);
    expect(slides[0].objects[1]).toEqual({
      text: '15 万元',
      left: 40,
      top: 112,
      width: 200,
      height: 40,
      size: 28,
      bold: true,
    });
    expect(slides[0].objects[3].size).toBe(14);
  });

  it('has their tables, with a unit in the header and numbers a chart can draw', () => {
    const [table] = of().source.tables;
    expect(table).toEqual({
      id: 'slide-4-table-1',
      name: '第 4 页的表格',
      headers: ['季度', '营收（万元）', '第 3 列（%）'],
      rows: [
        ['Q1', 10, '88%'],
        ['Q2', 12, '90%'],
      ],
    });
  });

  it('knows where the new slides go, how they look, and how many there may be', () => {
    expect(of()).toMatchObject({
      after: { id: 's4', index: 3 },
      numbers: [4],
      most: 3,
      count: undefined,
      size: { width: 960, height: 540 },
      theme: { accent: '#1F4E79', footer: '来源：收银系统', background: '#FFFFFF' },
    });
    expect(of('把这页拆成两页').count).toBe(2);
    expect(of('拆成 30 页').count).toBe(10);
    const other = { ...dense, id: 's2', index: 1 };
    const both = of('', details, [other, dense]);
    expect(both).toMatchObject({ after: { id: 's4' }, numbers: [2, 4], most: 6 });
    // Two slides with footers of their own share none.
    expect(both.theme.footer).toBe('');
  });

  it('names what it leaves behind, whatever each PowerPoint calls it', () => {
    expect(of().left).toEqual({ picture: 2, chart: 1, group: 1 });
    expect(leftNote(of().left)).toBe(
      '原页的 2 张图片、1 个图表和 1 个组合没有带过来，需要时从原页复制。',
    );
    // A table PowerPoint didn't hand over, or one too long to send whole.
    expect(of('', { tables: [] }).left).toMatchObject({ table: 1 });
    const long = [
      { slideId: 's4', shapeId: 'tb', rows: Array.from({ length: 41 }, () => ['a', '1']) },
    ];
    expect(of('', { tables: long }).left).toMatchObject({ table: 1 });
    expect(leftNote({})).toBeUndefined();
    setUiLanguage('en');
    expect(leftNote({ picture: 1 })).toBe(
      'Not carried over: 1 picture. Copy it from the original if you need it.',
    );
    expect(leftNote({ picture: 2, chart: 1, table: 1 })).toBe(
      'Not carried over: 2 pictures, 1 chart and 1 table. Copy them from the original if you need them.',
    );
    const types = (list: string[]) =>
      of('', undefined, [
        {
          ...dense,
          shapes: [
            dense.shapes[4],
            ...list.map((type, i) => shape(`${i}`, undefined, [0, 0, 9, 9], { type })),
          ],
        },
      ]).left;
    expect(types(['19', 'shape type table', 'Table'])).toEqual({ table: 3 });
    expect(types(['3', 'shape type chart', 'Chart'])).toEqual({ chart: 3 });
    expect(types(['24', 'shape type smartart graphic', 'SmartArt'])).toEqual({ smartArt: 3 });
    expect(types(['16', 'shape type media', 'Media'])).toEqual({ media: 3 });
    expect(types(['9', 'shape type line', 'Line', '1', 'GeometricShape'])).toEqual({});
  });

  it('refuses more slides than it can do well, and slides with nothing to read', () => {
    const many = Array.from({ length: 6 }, (_, i) => ({ ...dense, id: `s${i}`, index: i }));
    expect(() => of('', details, many)).toThrow('一次最多重做 5 页');
    const empty = { ...dense, shapes: dense.shapes.slice(9) };
    expect(() => of('', { tables: [] }, [empty])).toThrow('没有可读取的文字');
    expect(() => of('', details, [empty])).not.toThrow();
  });
});

describe('asking for a redesign', () => {
  it('sends the slides once, the words and the other sources', () => {
    const redesign = of();
    const notes = {
      id: 'm1',
      name: 'a.md',
      kind: 'text' as const,
      text: '四季度目标 18 万元',
      tables: [],
    };
    const messages = redesignMessages(contextOf(redesign, notes), '重做这一页，做成看板', redesign);
    const { request, materials } = sent(messages);
    expect(request).toMatchObject({ instruction: '重做这一页，做成看板', slides: redesign.slides });
    expect(materials.map((m: { id: string }) => m.id)).toEqual(['slides', 'm1']);
    expect(materials[0].tables).toEqual(redesign.source.tables);
    expect(String(messages[1].content).match(/新品占增量/g)).toHaveLength(1);
    // It says nothing about what it may not have: the footer and the page number.
    expect(String(messages[1].content)).not.toContain('4 / 12');
    expect(sent(redesignMessages(contextOf(redesign), '', redesign)).request).not.toHaveProperty(
      'instruction',
    );
  });

  it.each(['zh-CN', 'en'] as const)('asks for few slides, each figure kept, in %s', (language) => {
    setUiLanguage(language);
    const redesign = of();
    const prompt = system(redesignMessages(contextOf(redesign), '', redesign));
    expect(prompt).toContain(language === 'en' ? '1 to 3 slides' : '1–3 页');
    for (const word of ['dashboard', 'metrics', 'chart', 'notes', 'slides'])
      expect(prompt).toContain(word);
    expect(prompt).toContain(language === 'en' ? 'language of the originals' : '使用原页的语言');
    // It builds on the deck's own rules, so one parser reads both.
    expect(prompt).toContain(language === 'en' ? 'Character limits' : '页标题≤64字符');
    expect(prompt).toContain(textTablesRule());
    const two = of('拆成两页');
    const exact = system(redesignMessages(contextOf(two), '拆成两页', two));
    expect(exact).toContain(language === 'en' ? 'exactly 2 slides' : '恰好 2 页');
    expect(exact).toContain(deckSystem(2).slice(0, 60));
  });

  it('makes each of several slides again, in order, unless asked to merge them', () => {
    const second = { ...dense, id: 's5', index: 4 };
    const both = (words: string) => {
      const redesign = of(words, details, [dense, second]);
      return { redesign, prompt: system(redesignMessages(contextOf(redesign), words, redesign)) };
    };
    expect(both('').prompt).toContain('2–6 页');
    expect(both('').prompt).toContain('每一页原页分别重做，保持原来的顺序，除非要求合并');
    expect(both('合并成一页').prompt).toContain('恰好 1 页');
    expect(both('每页都拆成两页').redesign.count).toBe(4);
    expect(both('把这两页各拆成 3 页').redesign.count).toBe(6);
    expect(both('拆成 3 页').redesign.count).toBe(3);
    setUiLanguage('en');
    expect(both('split each into two slides').redesign.count).toBe(4);
    expect(both('').prompt).toContain('2 to 6 slides');
    expect(both('').prompt).toContain('Redesign each original on its own');
    // One slide is told nothing of this.
    expect(system(redesignMessages(contextOf(), '', of()))).not.toContain('each original');
  });

  it('asks for charts of figures in words only when there are some', () => {
    const plain = redesignOf(
      read([{ ...dense, shapes: [shape('a', '优化跨团队协作流程', [40, 100, 200, 40])] }]),
      '',
      DEFAULT_THEME,
    );
    expect(system(redesignMessages(contextOf(plain), '', plain))).not.toContain(textTablesRule());
    const reply = { said: 'Q1 10，Q2 12，画成图', pages: 1 };
    expect(system(redesignMessages(contextOf(plain), '', plain, reply))).toContain(
      textTablesRule(),
    );
  });

  it('counts the slides a reply asks for, and otherwise leaves one more than there are', () => {
    const redesign = of();
    const prompt = (said: string, pages = 1) =>
      system(redesignMessages(contextOf(redesign), '', redesign, { said, pages }));
    expect(prompt('拆成两页')).toContain('恰好 2 页');
    expect(prompt('标题再短一点')).toContain('1–3 页');
    expect(prompt('标题再短一点', 4)).toContain('1–5 页');
    expect(prompt('标题再短一点', 10)).toContain('1–10 页');
  });
});

const page = (change: object = {}) => ({
  title: '三季度营收 15 万元，连续两个季度增长',
  layout: 'dashboard',
  metrics: [
    { label: '三季度营收', value: '15 万元', detail: '' },
    { label: '客单价', value: '36 元', detail: '' },
  ],
  chart: { type: 'column', tableId: 'text-1', category: 0, series: [1], unit: '万元' },
  bullets: ['新品占增量的 60%'],
  notes: '',
  sources: ['slides'],
  ...change,
});
const tables = [
  {
    id: 'text-1',
    name: '季度营收',
    headers: ['季度', '营收（万元）'],
    rows: [
      ['Q1', 10],
      ['Q2', 12],
      ['Q3', 15],
    ],
  },
];
const reply = (slides: object[], extra: object = { tables }) =>
  JSON.stringify({ title: '三季度经营', slides, ...extra });

describe('reading a redesign', () => {
  const redesign = () => of('', { tables: [] });
  const parse = (raw: string, said?: string, from = redesign(), pages = 1) =>
    parseRedesign(raw, contextOf(from), from, said ? { said, pages } : undefined);

  it('reads the slides, and never cites the original', () => {
    const deck = parse(reply([page()]));
    expect(deck.slides[0]).toMatchObject({ layout: 'dashboard', sources: [] });
    expect(deck.tables).toHaveLength(1);
    const native = of();
    const chart = {
      type: 'line',
      tableId: 'slide-4-table-1',
      category: 0,
      series: [1],
      unit: '万元',
    };
    expect(parse(reply([page({ chart })], {}), undefined, native).slides[0].sources).toEqual([]);
  });

  it('takes as few or as many slides as it may have, or the number asked for', () => {
    expect(parse(reply([page(), page({ title: '二' })])).slides).toHaveLength(2);
    expect(() => parse(reply(Array.from({ length: 4 }, () => page())))).toThrow('最多 3 页');
    const two = of('拆成两页', { tables: [] });
    expect(() => parse(reply([page()]), undefined, two)).toThrow('需要 2 页');
    // The last word on the number is the reply's.
    expect(() => parse(reply([page()]), '拆成两页')).toThrow('需要 2 页');
    expect(parse(reply([page()]), '合并成一页', two).slides).toHaveLength(1);
    expect(parse(reply([page(), page()]), '标题短一点', two).slides).toHaveLength(2);
    // A reply about something else keeps five slides asked for before.
    const five = Array.from({ length: 5 }, () => page());
    expect(parse(reply(five), '标题短一点', two, 5).slides).toHaveLength(5);
    expect(parse(reply(five), undefined, of('拆成 5 页', { tables: [] })).slides).toHaveLength(5);
  });

  it('turns a cover, a section or a closing slide into a statement, and an agenda into bullets', () => {
    const plain = (layout: string, extra: object) => ({
      title: '一',
      layout,
      notes: '',
      sources: [],
      ...extra,
    });
    const deck = parse(
      reply(
        [
          plain('cover', { subtitle: '副标题' }),
          plain('closing', {}),
          plain('agenda', { bullets: ['甲', '乙'] }),
        ],
        {},
      ),
    );
    expect(deck.slides.map(({ layout }) => layout)).toEqual(['statement', 'statement', 'bullets']);
    expect(deck.slides[0].subtitle).toBe('副标题');
  });

  it('gives the demo something to show, in both languages', () => {
    for (const language of ['zh-CN', 'en'] as const) {
      setUiLanguage(language);
      const deck = parse(demoRedesign());
      expect(deck.slides[0].layout).toBe('dashboard');
    }
  });
});

describe('checking a redesign against its slides', () => {
  const redesign = of('', { tables: [] });
  const check = (slides: object[], said: string[] = [], extra?: object) => {
    const context = contextOf(redesign);
    return redesignCheck(
      parseRedesign(reply(slides, extra), context, redesign),
      context,
      redesign,
      ...said,
    );
  };

  it('finds every figure, in the words, the cards and the chart', () => {
    expect(check([page()])).toEqual({
      sourceCount: 5,
      missing: [],
      added: [],
      inNotes: [],
    });
  });

  it('tells what went to the notes, what is gone and what is new apart', () => {
    const found = check([
      page({
        bullets: ['新品表现最好'],
        notes: '新品占增量的 60%',
        metrics: [{ label: '营收', value: '15 万元', detail: '较上季 +25%' }],
      }),
    ]);
    expect(found).toMatchObject({ inNotes: ['60%'], missing: ['36'], added: ['25%'] });
  });

  it('takes figures of the request and the files as known', () => {
    const slides = [page({ bullets: ['新品占增量的 60%', '四季度目标 18 万元'] })];
    expect(check(slides).added).toEqual(['18']);
    expect(check(slides, ['加上四季度目标 18 万元']).added).toEqual([]);
  });

  it("leaves the original's page number out of it", () => {
    expect(redesign.source.text).not.toContain('4 / 12');
    expect(check([page()]).sourceCount).toBe(5);
  });
});
