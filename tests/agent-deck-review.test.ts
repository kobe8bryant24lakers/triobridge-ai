import { describe, expect, it } from 'vitest';
import {
  afterChanges,
  lostFigures,
  reviewDeck,
  tellIssue,
  unheardOf,
} from '../src/agent/deck/review';
import { partsOf, unknownFigures } from '../src/agent/shared/figures';
import type { ShapeState } from '../src/presentation/types';
import { deckOf, shape, title } from './helpers/deck';

const box = (id: string, more: Partial<ShapeState> = {}) =>
  shape(id, { text: 'Revenue rose', left: 40, top: 100, width: 300, height: 60, ...more });
const review = (before: ShapeState[], after: ShapeState[]) =>
  reviewDeck(deckOf([before]), deckOf([after]), ['s1']).map(({ kind, shapeId }) => [kind, shapeId]);

describe('looking at changed slides', () => {
  it('finds text that no longer fits its box', () => {
    const long = 'Revenue rose by twelve percent in the third quarter, '.repeat(6);
    expect(review([box('3')], [box('3', { text: long })])).toEqual([['overflow', '3']]);
    expect(review([box('3')], [box('3', { text: long, height: 260 })])).toEqual([]);
    // One that was too full before is only a problem when it gets worse.
    expect(review([box('3', { text: long })], [box('3', { text: long, left: 60 })])).toEqual([]);
    // CJK characters are twice as wide.
    const chinese = '第三季度收入增长了百分之十二，成本下降，客户满意度也有提升。'.repeat(3);
    expect(review([box('3')], [box('3', { text: chinese })])).toEqual([['overflow', '3']]);
  });

  it('finds objects that now lie over each other, but not a text on its card', () => {
    const card = shape('9', { left: 30, top: 90, width: 400, height: 200, fill: '#F3F6FC' });
    expect(review([box('3'), box('4', { top: 300 })], [box('3'), box('4', { top: 130 })])).toEqual([
      ['overlap', '4'],
    ]);
    expect(review([box('3', { top: 400 }), card], [box('3'), card])).toEqual([]);
    const picture = shape('5', { type: 'Image', left: 200, top: 120, width: 300, height: 200 });
    const text = 'A sentence that goes on to where the picture is';
    expect(review([box('3', { top: 400, text }), picture], [box('3', { text }), picture])).toEqual([
      ['overlap', '3'],
    ]);
    // Only the empty end of a short one is under it, which nobody sees, unless the box shows.
    expect(review([box('3', { top: 400 }), picture], [box('3'), picture])).toEqual([]);
    const fill = '#F3F6FC';
    expect(review([box('3', { top: 400, fill }), picture], [box('3', { fill }), picture])).toEqual([
      ['overlap', '3'],
    ]);
  });

  it('finds what leaves the slide, words too small, and words that can’t be read', () => {
    expect(review([box('3')], [box('3', { left: 800 })])).toEqual([['outside', '3']]);
    const font = { name: 'Arial', size: 7, color: '#333333', bold: false };
    expect(review([box('3')], [box('3', { font })])).toEqual([['small', '3']]);
    expect(review([box('3')], [box('3', { fill: '#2A2A2A' })])).toEqual([['contrast', '3']]);
    expect(
      review(
        [box('3')],
        [box('3', { fill: '#2A2A2A', font: { ...font, size: 18, color: '#FFFFFF' } })],
      ),
    ).toEqual([]);
  });

  it('looks only at the slides that changed, and names the object to the model and the person', () => {
    const [before, after] = [
      deckOf([[title('A'), box('3')], [box('3')]]),
      deckOf([[title('A'), box('3', { left: 900 })], [box('3', { left: 900 })]]),
    ];
    const [issue, ...rest] = reviewDeck(before, after, ['s1']);
    expect(rest).toEqual([]);
    expect(tellIssue(issue, after).model).toBe('slide 1 #3 reaches beyond the slide');
    expect(tellIssue(issue, after).person()).toBe('第 1 页“Revenue rose”超出了页面');
  });

  it('knows how the slides will look before anything is applied', () => {
    const before = deckOf([[title('A'), box('3')]]);
    const next = afterChanges(before, [
      {
        id: 'c1',
        kind: 'edit',
        patch: {
          slideId: 's1',
          shapeId: '3',
          text: 'New',
          fontSize: 30,
          fillColor: '#101820',
          left: 10,
        },
      },
      { id: 'c2', kind: 'background', slideId: 's1', fill: { kind: 'solid', color: '#FFFFFF' } },
    ]);
    expect(next.slides[0].shapes[1]).toMatchObject({
      text: 'New',
      font: { size: 30, name: 'Arial' },
      fill: '#101820',
      left: 10,
    });
    expect(next.slides[0].background).toEqual({ kind: 'solid', color: '#FFFFFF' });
    expect(before.slides[0].shapes[1].text).toBe('Revenue rose');
  });

  it('names figures that are gone from the deck', () => {
    const before = deckOf([
      [box('3', { text: 'Up 12% to 340 in 2026' })],
      [box('3', { text: '340 cups' })],
    ]);
    const after = deckOf([[box('3', { text: 'Up a lot' })], [box('3', { text: '340 cups' })]]);
    expect(lostFigures(before, after)).toEqual(['12%', '2026']);
    expect(lostFigures(before, before)).toEqual([]);
  });

  it('knows a figure that is written as a word', () => {
    const before = deckOf([
      [box('3', { text: 'There were 14 new colleagues, 3 stores and 40 cups' })],
    ]);
    const after = (text: string) => deckOf([[box('3', { text })]]);
    expect(lostFigures(before, after('Fourteen new colleagues, three stores, forty cups'))).toEqual(
      [],
    );
    expect(lostFigures(before, after('十四位新同事，三家店，四十杯'))).toEqual([]);
    expect(lostFigures(before, after('New colleagues, three stores, forty cups'))).toEqual(['14']);
  });

  it('knows a figure in another unit', () => {
    const before = deckOf([[box('3', { text: '收入 15 万元，成本 9 万元，增长 25%' })]]);
    const after = (text: string) => deckOf([[box('3', { text })]]);
    expect(lostFigures(before, after('Revenue 150,000, costs 90,000, up 25%'))).toEqual([]);
    expect(lostFigures(before, after('Revenue 150,000, up 25%'))).toEqual(['9']);
  });

  it('names figures that come from nowhere, but not those worked out from others', () => {
    // Slide by slide: figures of two slides have nothing to do with each other.
    const known = [
      '收入 15 万元，第二季度 12 万元',
      '36 人，其中兼职 14 人',
      '复购率 21%，成本 8 万元',
    ];
    const said = (text: string) => unknownFigures(text, known);
    // A share, a rate, a sum or a difference of two on one slide, or another unit.
    expect(said('收入 15 万元，增长 25%，多 3 万元')).toEqual([]);
    expect(said('全职 22 人，共 150,000 元')).toEqual([]);
    expect(said('客户满意度 97%，订单 8,640 单')).toEqual(['97%', '8,640']);
    expect(said('利润 23 万元')).toEqual(['23']);
    // Targets nobody set.
    expect(said('破损率降到 1% 以下，复购率从 21% 提升到 35%')).toEqual(['1%', '35%']);
    // Counting points is no figure.
    expect(said('3 个重点，分 5 步做')).toEqual([]);
    expect(unknownFigures('Since 2019', ['Revenue rose'])).toEqual(['2019']);
  });

  it('takes no figure for worked out because a slide has many', () => {
    // 35 of 36 would be 97%, but nothing on the slide puts the two together.
    const slide =
      'Sessions 18, 24, 30\nForms 12, 16, 22\nSeats 36\nMinutes 90, 120\nRooms 11, 14, 35';
    expect(unknownFigures('97% were happy', [slide])).toEqual(['97%']);
    expect(unknownFigures('A third more people than before: 33%, then 25%', [slide])).toEqual([]);
  });

  it('knows which figures of a file belong together', () => {
    const table = {
      id: 't',
      name: '',
      headers: ['City', 'Q1', 'Q2'],
      rows: [
        ['Berlin', 40, 50],
        ['Hamburg', 7, 8],
      ],
    };
    const file = {
      id: 'm',
      name: 'm.txt',
      kind: 'text' as const,
      text: 'Rents rise by 6%.\nWe have 30 staff.',
      tables: [table],
    };
    const parts = partsOf([file]);
    // From one quarter to the next, and one city beside the other.
    expect(unknownFigures('Berlin grew 25%, and has 33 more than Hamburg', parts)).toEqual([]);
    // Staff and rents have nothing to do with each other.
    expect(unknownFigures('That is 36 or 24', parts)).toEqual(['36', '24']);
  });

  it('takes a figure of a chart or a table only as it is given', () => {
    const known = ['第一季度 10 万元，成本 7 万元', '第二季度 12 万元', '第三季度 15 万元'];
    expect(unknownFigures('10\n12\n15', known, 'data')).toEqual([]);
    expect(unknownFigures('100,000\n0.12', known, 'data')).toEqual([]);
    // The fourth quarter, made up: 8 and 10 make 18, too.
    expect(unknownFigures('12\n15\n18', [...known, '成本 8 万元'], 'data')).toEqual(['18']);
    expect(unknownFigures('3', known, 'data')).toEqual(['3']);
  });

  it('finds statements that are new altogether, not other words for the same', () => {
    const zh = [
      '早高峰出餐慢，平均等候 9 分钟\n会员复购率只有 21%',
      '增加早高峰人手；推出会员积分活动',
    ];
    const said = (text: string, sources = zh) => unheardOf([text], sources);
    expect(said('早高峰出餐慢（平均等候 9 分钟）')).toEqual([]);
    expect(said('早高峰人手不足')).toEqual([]);
    expect(said('会员复购率仅 21%，低于行业平均水平')).toEqual(['低于行业平均水平']);
    expect(said('平均等候 9 分钟（影响品牌形象）\n后厨设备老化')).toEqual([
      '影响品牌形象',
      '后厨设备老化',
    ]);
    // Too short to be a statement.
    expect(said('核心, 9 分钟')).toEqual([]);
    const en = ['Costs fell by 4% because milk is bought together now'];
    expect(said('Costs are 4% lower: milk bought together', en)).toEqual([]);
    expect(said('Joint buying of milk', en)).toEqual([]);
    expect(said('Lower costs, strategy focused on high-traffic areas', en)).toEqual([
      'strategy focused on high-traffic areas',
    ]);
    // A translation is new in every word.
    expect(said('成本下降了 4%，因为牛奶统一采购', en)).toEqual([]);
  });

  it('may be worked out from any two of a slide in what is said about it', () => {
    const quarters = 'Q1: 10, costs 7\nQ2: 12, costs 9\nQ3: 15, costs 11';
    const grown = 'It grew by 50% in all, 2024 included';
    expect(unknownFigures(grown, [quarters])).toEqual(['50%', '2024']);
    expect(unknownFigures(grown, [quarters], 'talk')).toEqual(['2024']);
  });
});
