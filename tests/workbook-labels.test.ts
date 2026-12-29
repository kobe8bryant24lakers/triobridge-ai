import { describe, expect, it } from 'vitest';
import { isSameLabel } from '../src/workbook/labels';

describe('two labels', () => {
  it('are one when only spaces, letters or signs differ, one is short for the other, or it is a slip', () => {
    for (const [one, other] of [
      ['north ', 'North'],
      ['ＮＯＲＴＨ', 'North'],
      ['in-progress', 'In progress'],
      ['Noth', 'North'],
      ['Nroth', 'North'],
      ['S.', 'South'],
      ['N', 'North'],
      ['N. America', 'North America'],
      ['NY', 'New York'],
      ['Acme', 'Acme Ltd'],
      ['the North', 'North'],
      ['上海', '上海市'],
      ['华东', '华东区'],
      ['进行', '进行中'],
      ['完成', '已完成'],
      ['已经完成', '已完成'],
      ['正在进行', '进行中'],
      ['没完成', '未完成'],
      ['没有付款', '未付款'],
      ['中国北京', '北京'],
      ['-', 'North'],
    ])
      expect([one, other, isSameLabel(one, other)]).toEqual([one, other, true]);
  });

  it('are two when they say something else, however alike they look', () => {
    for (const [one, other] of [
      ['North', 'South'],
      ['East', 'West'],
      ['Male', 'Female'],
      ['Paid', 'Unpaid'],
      ['Not started', 'Started'],
      ['Phase 1', 'Phase 2'],
      ['Phase 1', 'Phase 10'],
      ['Phase I', 'Phase II'],
      ['Team A', 'Team B'],
      ['A', 'A+'],
      ['A', 'B'],
      ['华南', '华东'],
      ['未完成', '完成'],
      ['已完成', '未完成'],
      ['上半年', '下半年'],
      ['周一', '周二'],
      ['甲方', '乙方'],
      ['副经理', '经理'],
      ['已付款', '未付款'],
      ['东北', '北'],
    ])
      expect([one, other, isSameLabel(one, other)]).toEqual([one, other, false]);
  });
});
