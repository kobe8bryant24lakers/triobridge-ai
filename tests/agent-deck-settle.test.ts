// Slides as models write them, and what becomes of them before they are held to a slide's limits.
import { describe, expect, it } from 'vitest';
import { settleSlide } from '../src/agent/deck/settle';

const settled = (written: Record<string, unknown>) => settleSlide({ title: 'T', ...written });
const metric = (label: string, value: unknown = '1', detail?: unknown) => ({
  label,
  value,
  ...(detail !== undefined && { detail }),
});
const chart = { type: 'column', categories: ['Q1'], series: [{ name: 'R', values: [1] }] };

describe('a slide a model wrote', () => {
  it('stays as it is when it holds what its layout shows', () => {
    const slide = { title: 'T', layout: 'metrics', metrics: [metric('A', '1', 'a')], notes: 'n' };
    expect(settleSlide(slide)).toEqual({ slide, left: [] });
    const statement = { title: 'T', layout: 'statement', subtitle: 'S' };
    expect(settleSlide(statement)).toEqual({ slide: statement, left: [] });
  });

  it('gets the layout that shows what it holds', () => {
    const layoutOf = (written: Record<string, unknown>) => settled(written).slide.layout;
    expect(layoutOf({ layout: 'dashboard', metrics: [metric('A')] })).toBe('metrics');
    expect(layoutOf({ layout: 'dashboard', chart })).toBe('chart');
    expect(layoutOf({ layout: 'metrics', metrics: [metric('A')], chart })).toBe('dashboard');
    expect(layoutOf({ layout: 'chart', chart, bullets: ['a'] })).toBe('dashboard');
    expect(layoutOf({ metrics: [metric('A')] })).toBe('metrics');
    expect(layoutOf({ layout: 'timeline', steps: [{ title: 'a', detail: 'b' }] })).toBe('process');
    expect(
      layoutOf({
        layout: 'Two Columns',
        columns: [1, 2].map(() => ({ heading: 'h', bullets: ['b'] })),
      }),
    ).toBe('twoColumn');
    expect(
      layoutOf({
        layout: 'twoColumn',
        columns: [1, 2, 3].map(() => ({ heading: 'h', bullets: ['b'] })),
      }),
    ).toBe('comparison');
    expect(layoutOf({ layout: 'statement', bullets: ['a', 'b'] })).toBe('bullets');
    expect(layoutOf({ layout: 'agenda', bullets: ['a', 'b'] })).toBe('agenda');
    expect(layoutOf({ layout: 'quote' })).toBe('statement');
    expect(layoutOf({ layout: 'cover', subtitle: 's' })).toBe('cover');
    // Nothing is there to show: that is for the model to put right.
    expect(layoutOf({ layout: 'dashboard' })).toBe('dashboard');
    expect(layoutOf({ layout: 'table', table: { headers: ['a'], rows: [['b']] } })).toBe('table');
  });

  it('makes a list of a comparison with one side', () => {
    const { slide, left } = settled({
      layout: 'comparison',
      columns: [{ heading: 'Risk', bullets: ['Rents may rise by 6%'] }],
    });
    expect(slide).toMatchObject({ layout: 'bullets', bullets: ['Rents may rise by 6%'] });
    expect(slide).not.toHaveProperty('columns');
    expect(left).toEqual(['Risk']);
  });

  it('keeps as much as a slide holds, and says what is over', () => {
    const { slide, left } = settled({
      layout: 'metrics',
      metrics: ['A', 'B', 'C', 'D', 'E'].map((label) => metric(label, '5', 'per day')),
    });
    expect(slide.metrics).toHaveLength(4);
    expect(left).toEqual(['E: 5, per day']);
    const list = settled({ layout: 'bullets', bullets: ['1', '2', '3', '4', '5', '6', '7'] });
    expect(list.slide.bullets).toHaveLength(5);
    expect(list.left).toEqual(['6', '7']);
    const steps = settled({
      steps: [1, 2, 3, 4, 5, 6].map((n) => ({ title: `S${n}`, detail: 'd' })),
    });
    expect(steps.slide.steps).toHaveLength(5);
    expect(steps.left).toEqual(['S6: d']);
    const both = settled({ layout: 'metrics', metrics: [metric('A')], bullets: ['Hire two'] });
    expect(both.slide).toMatchObject({ layout: 'metrics' });
    expect(both.slide).not.toHaveProperty('bullets');
    expect(both.left).toEqual(['Hire two']);
  });

  it('shortens where a text has a natural end, and keeps the rest', () => {
    const { slide } = settled({
      layout: 'metrics',
      metrics: [metric('人员', '员工 36 人（兼职 14 人），净增 1 家门店', '规模稳定')],
    });
    expect(slide.metrics).toEqual([
      { label: '人员', value: '员工 36 人', detail: '（兼职 14 人），净增 1 家门店。规模稳定' },
    ]);
    const long = `${'长'.repeat(50)}，${'很长'.repeat(40)}`;
    const detail = settled({ metrics: [metric('A', '1', long)] });
    expect((detail.slide.metrics as { detail: string }[])[0].detail).toBe('长'.repeat(50));
    expect(detail.left).toEqual(['很长'.repeat(40)]);
    const title = settleSlide({
      layout: 'statement',
      title: `${'增长'.repeat(20)}：${'原因'.repeat(20)}`,
    });
    expect(title.slide).toMatchObject({ title: '增长'.repeat(20), subtitle: '原因'.repeat(20) });
    // Nowhere to cut: it is left for the model to put right.
    expect(settleSlide({ layout: 'statement', title: '增'.repeat(70) }).slide.title).toHaveLength(
      70,
    );
  });

  it('reads numbers and texts whichever way they are written', () => {
    const { slide } = settled({
      layout: 'dashboard',
      metrics: [metric('A', 15, null)],
      chart: {
        type: 'clusteredColumn',
        labels: ['Q1', 'Q2'],
        series: [{ name: 'Sales', data: ['10 万', '1,250.5'] }],
      },
    });
    expect(slide.metrics).toEqual([{ label: 'A', value: '15', detail: '' }]);
    expect(slide.chart).toEqual({
      type: 'column',
      categories: ['Q1', 'Q2'],
      series: [{ name: 'Sales', values: [10, 1250.5] }],
    });
    expect(settled({ steps: [{ title: 'Hire' }, 'Train'] }).slide.steps).toEqual([
      { title: 'Hire', detail: '' },
      { title: 'Train', detail: '' },
    ]);
  });

  it('finds a list under other names, with all it says', () => {
    const risks = [
      { text: '出餐慢会流失客人', detail: '平均等候 9 分钟' },
      { title: 'Rents', text: 'may rise' },
      'Weather',
    ];
    const bullets = ['出餐慢会流失客人：平均等候 9 分钟', 'Rents: may rise', 'Weather'];
    for (const name of ['bullets', 'points', 'items', 'content', 'body'])
      expect(settled({ layout: 'bullets', [name]: risks }).slide.bullets).toEqual(bullets);
    // A text in lines is a list as well.
    expect(
      settled({ layout: 'bullets', content: '- One\n• Two\n\n3. Three' }).slide.bullets,
    ).toEqual(['One', 'Two', 'Three']);
  });

  it('finds a chart inside a column, and the words under any name', () => {
    const { slide, left } = settled({
      layout: 'twoColumn',
      columns: [
        {
          heading: '收入与成本',
          bullets: [{ label: '两条线一起上升', detail: '差距在扩大' }],
          chart,
        },
        { heading: '来源', bullets: [{ label: '门店日报', detail: '' }] },
      ],
    });
    expect(slide.layout).toBe('dashboard');
    expect(slide.chart).toEqual(chart);
    // What the columns say goes beside it.
    expect(slide.bullets).toEqual(['两条线一起上升：差距在扩大', '门店日报']);
    expect(left).toEqual(['收入与成本', '来源']);
    const nested = (own: object) =>
      settled({ layout: 'twoColumn', columns: [{ heading: 'A', ...own }, { heading: 'B' }] }).slide;
    expect(nested({ metrics: [metric('Up', '12%')] })).toMatchObject({
      layout: 'metrics',
      metrics: [{ label: 'Up', value: '12%' }],
    });
    expect(nested({ steps: [{ title: 'Hire' }] }).layout).toBe('process');
  });

  it('makes a sentence of a point that is given like a figure', () => {
    const points = [
      { label: 'Revenue', value: '15 million', detail: 'after 12 million' },
      { label: 'Stores', value: 3 },
    ];
    expect(settled({ layout: 'bullets', bullets: points }).slide.bullets).toEqual([
      'Revenue: 15 million, after 12 million',
      'Stores: 3',
    ]);
  });

  it('takes a title for its words, however it is dressed', () => {
    const title = { text: 'We grow', font: 'Arial', size: 28 };
    const { slide } = settleSlide({ title, layout: 'statement', subtitle: { text: 'By 12%' } });
    expect(slide).toEqual({ title: 'We grow', layout: 'statement', subtitle: 'By 12%' });
  });

  it('loses no words, whatever they were called', () => {
    const { slide, left } = settled({
      layout: 'metrics',
      metrics: [{ ...metric('Visits', '55'), comment: 'after 40 last year' }],
      caption: 'Counted at the door',
      callouts: [{ message: 'Ask for more staff' }],
      icon: 'chart',
      color: '#FF0000',
    });
    expect(slide.metrics).toEqual([{ label: 'Visits', value: '55', detail: '' }]);
    expect(left).toEqual(['after 40 last year', 'Counted at the door', 'Ask for more staff']);
  });

  it('drops what no slide has, and keeps words that found no place', () => {
    const { slide, left } = settled({
      layout: 'bullets',
      bullets: ['a'],
      icon: 'star',
      subtitle: 'why',
    });
    expect(slide).toEqual({ title: 'T', layout: 'bullets', bullets: ['a'] });
    expect(left).toEqual(['why']);
  });
});
