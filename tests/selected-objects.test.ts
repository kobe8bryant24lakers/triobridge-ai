import { beforeEach, describe, expect, it } from 'vitest';
import { asksForWholeSlide } from '../src/core/intent';
import { setUiLanguage } from '../src/i18n';
import { createDemoPresentation } from '../src/office/presentation-demo';
import { missing, outcome } from '../src/presentation/apply-check';
import { joinReadings, readEdit } from '../src/presentation/edit-reading';
import { editMessages, originalValue, validateEdit } from '../src/presentation/editing';
import { objectsToChange } from '../src/presentation/selected-objects';
import { proposedSnapshot, slideIssues } from '../src/presentation/slide-tools';
import type { MaterialContext, PresentationSnapshot } from '../src/presentation/types';

const NO_FILES: MaterialContext = { materials: [], includeImages: false };
let snapshot: PresentationSnapshot;
beforeEach(async () => {
  setUiLanguage('zh-CN');
  snapshot = await createDemoPresentation(() => {}, 'objects').read('selected');
});
const change = (shapeId: string, more: object) => ({ slideId: 'demo-1', shapeId, ...more });

describe('the words that mean the whole slide', () => {
  it.each([
    '整页字号统一',
    '把整个页面排整齐',
    '把这页翻译成英文',
    '让这一页更简洁',
    '这张幻灯片改得好看一点',
    '本页太空了',
    '页面背景改成白色',
    '幻灯片背景用浅灰',
    'Make the whole slide tidier',
    'Tidy up this slide',
    'translate the slide into English',
    'Change the slide background to white',
    'a lighter background for this slide',
  ])('%s', (words) => expect(asksForWholeSlide(words)).toBe(true));

  it.each([
    '把这三个框改成蓝色',
    '把这页的三个框对齐',
    '这一页上选中的框加边框',
    '全部改成 20 磅',
    '背景改成蓝色',
    '给这张图加边框',
    '调整页脚的颜色',
    '调整一下位置',
    '底色深一点',
    'Make these three boxes blue',
    'Align the boxes on this slide',
    'make the slide title shorter',
    'same color as the title on the current slide',
    'give them a blue background',
    '',
  ])('not: %s', (words) => expect(asksForWholeSlide(words)).toBe(false));
});

describe('what a request is about', () => {
  it('is the selected objects', () => {
    expect(objectsToChange(snapshot, '改成蓝色')).toEqual(['body-1', 'body-2', 'body-3']);
    expect(objectsToChange({ ...snapshot, selectedShapeIds: ['title'] })).toEqual(['title']);
  });

  it('is the whole slide when nothing is, when the words say so, or when someone was typing', () => {
    expect(objectsToChange({ ...snapshot, selectedShapeIds: [] })).toBeUndefined();
    expect(objectsToChange(snapshot, '把这页翻译成英文')).toBeUndefined();
    const typing = { ...snapshot, selectedShapeIds: ['body-1'], typing: true };
    expect(objectsToChange(typing, '字号统一')).toBeUndefined();
  });

  it('is the slides when several were read, or an object that wasn’t', async () => {
    const deck = await createDemoPresentation(() => {}, 'objects').read('all');
    expect(objectsToChange(deck, '改成蓝色')).toBeUndefined();
    expect(objectsToChange({ ...deck, scope: 'selected' }, '改成蓝色')).toBeUndefined();
    // Inside a group, in a PowerPoint that names the part and not the group.
    expect(objectsToChange({ ...snapshot, selectedShapeIds: ['inside'] })).toBeUndefined();
  });
});

describe('a request for the selected objects', () => {
  const system = (only?: string[]) =>
    String(editMessages(NO_FILES, snapshot, '改成蓝色', undefined, only)[0].content);

  it('tells the model which they are, and that the rest is context', () => {
    expect(system(['body-1', 'body-2', 'body-3'])).toMatch(
      /选中了 3 个对象.*selectedShapeIds.*changes 只能包含这些对象/,
    );
    // Without a limit it still learns what the IDs are.
    expect(system()).toContain('selectedShapeIds 是');
    expect(system()).not.toContain('只能包含这些对象');
    setUiLanguage('en');
    expect(system(['body-1'])).toMatch(/selected 1 object\b.*changes may hold only/);
    snapshot = { ...snapshot, selectedShapeIds: [] };
    expect(system()).not.toContain('selectedShapeIds');
  });

  it('gets nothing else into the list, and counts what was left out', () => {
    const raw = JSON.stringify({
      summary: '三个框改为蓝色',
      changes: [
        change('body-1', { fillColor: '#2447a8' }),
        change('body-2', { fillColor: '#2447A8' }),
        change('title', { text: '不该改' }),
        // Not even looked at: it isn't theirs.
        change('title', { left: 9000 }),
        { slideId: 'demo-9', shapeId: 'body-1', bold: true },
      ],
      actions: [{ kind: 'background', slideId: 'demo-1', fill: { kind: 'master' } }],
      slideOrder: ['demo-1'],
    });
    const only = ['body-1', 'body-2', 'body-3'];
    const { proposal, omitted, outside } = readEdit(raw, snapshot, only);
    expect(proposal).toEqual({
      summary: '三个框改为蓝色',
      changes: [
        change('body-1', { fillColor: '#2447A8' }),
        change('body-2', { fillColor: '#2447A8' }),
      ],
    });
    expect(omitted).toEqual([]);
    expect(outside).toBe(5);
    // A reply about something else altogether is an answer too: the summary says why.
    const other = readEdit(
      JSON.stringify({
        summary: '标题不在选中的对象里',
        changes: [change('title', { text: '?' })],
      }),
      snapshot,
      only,
    );
    expect(other).toEqual({
      proposal: { summary: '标题不在选中的对象里', changes: [] },
      omitted: [],
      outside: 1,
    });
    expect(joinReadings([readEdit(raw, snapshot, only), other]).outside).toBe(6);
    // No proposal at all is still an error.
    expect(() => readEdit('{"summary":"x"}', snapshot, only)).toThrow('对象改动');
  });
});

describe('fill and outline colors', () => {
  it('can be changed, taken away and compared with what is there', () => {
    const { changes } = validateEdit(
      {
        summary: '改颜色',
        changes: [
          change('body-1', { fillColor: '#2447a8', lineColor: 'none' }),
          // As it is already.
          change('body-2', { fillColor: '#f3f6fc' }),
          change('body-3', { lineColor: 'None', fillColor: 'NONE' }),
        ],
      },
      snapshot,
    );
    expect(changes).toEqual([
      change('body-1', { fillColor: '#2447A8', lineColor: 'none' }),
      change('body-3', { fillColor: 'none', lineColor: 'none' }),
    ]);
    const shape = snapshot.slides[0].shapes[1];
    expect(originalValue(shape, 'fillColor')).toBe('#F3F6FC');
    expect(originalValue(shape, 'lineColor')).toBe('#C9D5EE');
    const after = proposedSnapshot(snapshot, { summary: '', changes });
    expect(after.slides[0].shapes[1]).toMatchObject({ fill: '#2447A8', line: 'none' });
    expect(missing(changes[0], snapshot.slides[0].shapes[1])).toHaveLength(2);
    expect(missing(changes[0], after.slides[0].shapes[1])).toEqual([]);
    expect(outcome(changes, snapshot, after)).toEqual({ left: [], differs: [] });
    // PowerPoint took it without a word and left it as it was.
    expect(outcome([changes[0]], snapshot, snapshot).left).toEqual([
      { slideId: 'demo-1', shapeId: 'body-1', why: 'refused' },
    ]);
  });

  it('are refused as words, and where an object can’t have them', () => {
    const edit = (more: object, of = snapshot) =>
      validateEdit({ summary: 'x', changes: [change('body-1', more)] }, of);
    expect(() => edit({ fillColor: 'blue' })).toThrow('填充颜色需要 #RRGGBB 或 none。');
    expect(() => edit({ lineColor: '#12' })).toThrow('边框颜色需要 #RRGGBB 或 none。');
    const table = structuredClone(snapshot);
    delete table.slides[0].shapes[1].fill;
    delete table.slides[0].shapes[1].line;
    expect(() => edit({ fillColor: '#2447A8' }, table)).toThrow('不能修改填充颜色');
    expect(() => edit({ lineColor: '#2447A8' }, table)).toThrow('不能修改边框颜色');
    // A gradient or a picture can be replaced by a color.
    table.slides[0].shapes[1].fill = null;
    expect(edit({ fillColor: '#2447A8' }, table).changes).toHaveLength(1);
  });

  it('are what text is read on: white words on a blue box can be read', () => {
    const contrast = (fill: string | null | undefined, color: string) => {
      const page = structuredClone(snapshot);
      const [slide] = page.slides;
      slide.background = { kind: 'solid', color: '#FFFFFF' };
      slide.shapes = [{ ...slide.shapes[1], fill, font: { ...slide.shapes[1].font!, color } }];
      return slideIssues(page).filter(({ type }) => type === 'contrast').length;
    };
    expect(contrast('#2447A8', '#FFFFFF')).toBe(0);
    expect(contrast('#2447A8', '#333333')).toBe(1);
    // On no fill of its own it is read on the page.
    expect(contrast('none', '#FFFFFF')).toBe(1);
    expect(contrast(undefined, '#FFFFFF')).toBe(1);
    // What a gradient or a picture does to it isn't known.
    expect(contrast(null, '#FFFFFF')).toBe(0);
  });

  it('are offered to the model, with the text kept readable', () => {
    const system = () => String(editMessages(NO_FILES, snapshot, '改成蓝色')[0].content);
    expect(system()).toMatch(/fillColor.*lineColor.*none/s);
    expect(system()).toContain('同时调整 fontColor');
    setUiLanguage('en');
    expect(system()).toMatch(/fillColor.*lineColor.*none/s);
    expect(system()).toContain('change fontColor too');
  });
});
