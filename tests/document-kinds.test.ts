import { describe, expect, it } from 'vitest';
import { everyIn, type Every } from '../src/document/kinds';

const found = (text: string, kind: Every) =>
  everyIn(text, kind).map(({ from, to }) => text.slice(from, to));

describe('all of a kind in a text', () => {
  it('are amounts of money, however they are written', () => {
    expect(
      found('收入 86.4 万元，比二月增长 9.2%，成本27.9万元，每月约 6,000 元。', 'amount'),
    ).toEqual([...['86.4 万元', '27.9万元', '6,000 元']]);
    expect(found('共计五百万元整，押金￥1,200，另加 30 美元。', 'amount')).toEqual([
      ...['五百万元', '￥1,200', '30 美元'],
    ]);
    expect(
      found(
        'The rent is 1,450 euros, $1.5 million in all, EUR 20 or 90.50 € for 3 people.',
        'amount',
      ),
    ).toEqual(['1,450 euros', '$1.5 million', 'EUR 20', '90.50 €']);
    expect(found('We have 12 people and 4,200 guests in 2027.', 'amount')).toEqual([]);
  });

  it('are dates', () => {
    expect(found('四月十日前到岗，2027年1月1日起生效，5月3日开会，三月收入增长。', 'date')).toEqual(
      [...['四月十日', '2027年1月1日', '5月3日']],
    );
    expect(
      found(
        'It begins on 1 February 2027, ends on March 3, 2028 or 2028-04-05, and not in May.',
        'date',
      ),
    ).toEqual(['1 February 2027', 'March 3, 2028', '2028-04-05']);
  });

  it('are percentages and numbers', () => {
    expect(found('增长 9.2%，占比 36.5％，占百分之二十。', 'percentage')).toEqual([
      ...['9.2%', '36.5％', '百分之二十'],
    ]);
    expect(found('Up 5 percent, or 7.5%.', 'percentage')).toEqual(['5 percent', '7.5%']);
    expect(found('We have 12 people, 4,200 guests, 9.2% more, in room B6.', 'number')).toEqual([
      ...['12', '4,200', '9.2%'],
    ]);
  });
});
