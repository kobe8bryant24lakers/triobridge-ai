import { afterEach, describe, expect, it } from 'vitest';
import type { DeckChange, NewSlides } from '../src/agent/deck/changes';
import type { NewText } from '../src/presentation/types';
import { changeLines, phaseLabel, stepText, valuesOf } from '../src/agent/deck/wording';
import { setUiLanguage } from '../src/i18n';
import { deckOf, shape, title } from './helpers/deck';

afterEach(() => setUiLanguage('zh-CN'));
const before = deckOf([
  [title('One'), shape('3', { text: 'Revenue rose' })],
  [title('Two'), shape('3', { text: 'Costs fell' })],
  [title('Three')],
]);
const made = {
  slides: [{ title: 'Risks', layout: 'process', notes: '', sources: [] }],
} as unknown as NewSlides;
const edit = (id: string, slideId: string, shapeId: string, more: object): DeckChange => ({
  id,
  kind: 'edit',
  patch: { slideId, shapeId, ...more },
});
const lines = (changes: DeckChange[]) => changeLines(changes, before).map(({ text }) => text);

describe('changes in words', () => {
  it('has one line for each slide that is changed, and one for each slide made or moved', () => {
    const changes: DeckChange[] = [
      edit('1', 's1', '3', { text: 'Up' }),
      edit('2', 's1', '2', { text: 'First', fontSize: 30 }),
      edit('3', 's2', '3', { fontColor: '#2447A8' }),
      { id: '4', kind: 'background', slideId: 's2', fill: { kind: 'solid', color: '#FFFFFF' } },
      { id: '5', kind: 'rebuild', slideIds: ['s3'], keep: false, made },
      { id: '6', kind: 'add', afterId: 's2', made },
      { id: '7', kind: 'add', made },
      { id: '8', kind: 'delete', slideIds: ['s1', 's2'] },
      { id: '9', kind: 'move', slideIds: ['s3'], afterId: 's1' },
      { id: '10', kind: 'copy', slideId: 's1', afterId: 's1' },
      { id: '11', kind: 'copy', slideId: 's1', afterId: 's3' },
      { id: '12', kind: 'copy', slideId: 's3' },
    ];
    // In the order of the slides, whatever is done to them.
    expect(lines(changes)).toEqual([
      '最前面新增 1 页',
      '复制第 3 页到最前面',
      '第 1 页：2 个对象的文字、字号',
      '删除第 1、2 页',
      '复制第 1 页',
      '第 2 页：1 个对象的文字颜色，页面背景',
      '第 2 页后新增 1 页',
      '第 3 页：换成新版式',
      '第 3 页移到第 1 页后',
      '复制第 1 页到第 3 页后',
    ]);
    expect(changeLines(changes, before)[2].ids).toEqual(['1', '2']);
    setUiLanguage('en');
    expect(lines(changes)).toEqual([
      '1 new slide at the front',
      'A copy of slide 3 at the front',
      'Slide 1: text and font size of 2 objects',
      'Slides 1 and 2 deleted',
      'A copy of slide 1 after it',
      'Slide 2: text color of 1 object, and the background',
      '1 new slide after slide 2',
      'Slide 3: a new layout',
      'Slide 3 moved after slide 1',
      'A copy of slide 1 after slide 3',
    ]);
  });

  it('says which text comes and which objects go', () => {
    const box = (slideId: string, text: string) => ({ slideId, box: { text } as NewText });
    const changes: DeckChange[] = [
      { id: '1', kind: 'text', text: '555', boxes: [box('s3', 'Call us:\n555')] },
      {
        id: '2',
        kind: 'text',
        text: '{page} / {pages}',
        boxes: [box('s1', '1 / 3'), box('s2', '2 / 3'), box('s3', '3 / 3')],
      },
      { id: '3', kind: 'erase', slideId: 's2', shapeIds: ['8', '9'] },
      { id: '4', kind: 'erase', slideId: 's3', shapeIds: ['8'] },
    ];
    expect(lines(changes)).toEqual([
      '全部 3 页：加上文字“1 / 3”等',
      '第 2 页：去掉 2 个对象',
      '第 3 页：加上文字“Call us: 555”',
      '第 3 页：去掉 1 个对象',
    ]);
    setUiLanguage('en');
    expect(lines(changes)).toEqual([
      'All 3 slides: “1 / 3” and so on added',
      'Slide 2: 2 objects taken away',
      'Slide 3: “Call us: 555” added',
      'Slide 3: 1 object taken away',
    ]);
  });

  it('says that earlier changes are taken back', () => {
    const changes: DeckChange[] = [
      { id: '1', kind: 'undo', requests: 1 },
      { id: '2', kind: 'undo', requests: 3 },
    ];
    const steps: Parameters<typeof stepText>[0][] = [
      { kind: 'undone', requests: 1 },
      { kind: 'undone', requests: 3 },
    ];
    expect(lines(changes)).toEqual(['撤销上一次要求的改动', '撤销前 3 次要求的改动']);
    expect(steps.map(stepText)).toEqual(['撤销了上一次要求的改动', '撤销了前 3 次要求的改动']);
    expect(phaseLabel({ phase: 'changing', change: changes[0] }, before)).toBe('正在撤销');
    setUiLanguage('en');
    expect(lines(changes)).toEqual([
      'The changes of the last request taken back',
      'The changes of the last 3 requests taken back',
    ]);
    expect(steps.map(stepText)).toEqual([
      'Took back the changes of the last request',
      'Took back the changes of the last 3 requests',
    ]);
  });

  it('says what is changed on a copy, and shows it', () => {
    const patches = [
      { slideId: 's1', shapeId: '2', text: 'Berlin' },
      { slideId: 's1', shapeId: '3', fontSize: 24 },
    ];
    const changes: DeckChange[] = [
      { id: '1', kind: 'copy', slideId: 's1', afterId: 's3', patches },
      { id: '2', kind: 'copy', slideId: 's1', afterId: 's1', patches: patches.slice(0, 1) },
    ];
    expect(lines(changes)).toEqual([
      '复制第 1 页，并改 1 个对象的文字',
      '复制第 1 页到第 3 页后，并改 2 个对象的文字、字号',
    ]);
    const [, line] = changeLines(changes, before);
    expect(valuesOf(line, before).map(({ object, values }) => [object, values])).toEqual([
      ['One', [{ key: 'text', from: 'One', to: 'Berlin' }]],
      ['Revenue rose', [{ key: 'fontSize', from: 18, to: 24 }]],
    ]);
    // It is one change to choose, not three.
    expect(line.ids).toEqual(['1']);
    setUiLanguage('en');
    expect(lines(changes)).toEqual([
      'A copy of slide 1 after it, with text of 1 object changed',
      'A copy of slide 1 after slide 3, with text and font size of 2 objects changed',
    ]);
  });

  it('tells each step of the thought process', () => {
    const steps: Parameters<typeof stepText>[0][] = [
      { kind: 'read', slides: 9, selected: [], objects: 0 },
      { kind: 'read', slides: 9, selected: [2, 3], objects: 0 },
      { kind: 'read', slides: 9, selected: [2], objects: 3 },
      { kind: 'read', slides: 0, selected: [], objects: 0 },
      { kind: 'thought', text: '…', seconds: 75 },
      { kind: 'returned', why: ['cannot', 'looks'] },
      { kind: 'returned', why: ['unknown'], figures: ['97%', '8,640'] },
      { kind: 'returned', why: ['beyond', 'lost', 'empty', 'fewer'] },
      { kind: 'returned', why: ['apart', 'other'] },
      { kind: 'misread' },
      { kind: 'made', changes: 1, issues: 0 },
      { kind: 'made', changes: 3, issues: 2 },
      { kind: 'deck', slides: 8, seconds: 95 },
    ];
    expect(steps.map(stepText)).toEqual([
      '读了 9 页',
      '读了 9 页，选中的是第 2、3 页',
      '读了 9 页，选中的是第 2 页的 3 个对象',
      '演示稿还是空的',
      '思考了 1 分 15 秒',
      '重新考虑：有的改动做不到；有的内容放不下或会重叠',
      '重新考虑：97%、8,640 找不到出处',
      '重新考虑：改到了选中内容以外；会丢掉原有的数字；没有给出改动；会少掉没说要删的页',
      '重新考虑：另做了一份，而不是改这一份；可能改错了页',
      '回答读不出来，请模型重写',
      '做了 1 项改动，检查结果没有发现问题',
      '做了 3 项改动，检查结果发现 2 处要留意',
      '规划并写好了 8 页，用了 1 分 35 秒',
    ]);
    setUiLanguage('en');
    expect(steps.map(stepText)).toEqual([
      'Read 9 slides',
      'Read 9 slides; slides 2 and 3 are selected',
      'Read 9 slides; 3 objects on slide 2 are selected',
      'The deck is still empty',
      'Thought for 1m 15s',
      'Thought again: something can’t be done; something wouldn’t fit or would overlap',
      'Thought again: no source for 97%, 8,640',
      'Thought again: it went beyond the selection; figures would get lost; it gave no changes; slides would go that nobody asked to delete',
      'Thought again: it made another deck instead of improving this one; it may have been the wrong slide',
      'The answer couldn’t be read, so the model wrote it again',
      'Made 1 change and checked the result: nothing wrong',
      'Made 3 changes and checked the result: 2 things to look at',
      'Planned and wrote 8 slides in 1m 35s',
    ]);
  });

  it('shows what each value was and becomes', () => {
    const [line] = changeLines([edit('1', 's1', '3', { text: 'Up', fontSize: 24 })], before);
    expect(valuesOf(line, before)).toEqual([
      {
        id: '1',
        object: 'Revenue rose',
        values: [
          { key: 'text', from: 'Revenue rose', to: 'Up' },
          { key: 'fontSize', from: 18, to: 24 },
        ],
      },
    ]);
  });

  it('says what is happening meanwhile', () => {
    const at = (phase: string, change?: DeckChange) =>
      phaseLabel({ phase, change } as never, before);
    expect(at('reading')).toBe('正在读取演示稿');
    expect(at('thinking')).toBe('正在思考怎么做');
    expect(at('changing')).toBe('正在修改');
    expect(at('changing', { id: '5', kind: 'rebuild', slideIds: ['s3'], keep: false, made })).toBe(
      '正在重做第 3 页',
    );
    setUiLanguage('en');
    expect(at('checking')).toBe('Checking the result');
  });
});
