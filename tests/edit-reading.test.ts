import { beforeEach, describe, expect, it } from 'vitest';
import { setUiLanguage } from '../src/i18n';
import { createDemoPresentation } from '../src/office/presentation-demo';
import { editParts, joinReadings, partOf, readEdit } from '../src/presentation/edit-reading';
import { editMessages, validateEdit } from '../src/presentation/editing';
import type { MaterialContext, PresentationSnapshot } from '../src/presentation/types';

const NO_FILES: MaterialContext = { materials: [], includeImages: false };
const reply = (changes: unknown[], more: object = {}) =>
  JSON.stringify({ summary: '按要求修改', changes, ...more });
let snapshot: PresentationSnapshot;
beforeEach(async () => {
  setUiLanguage('zh-CN');
  snapshot = await createDemoPresentation(() => {}).read('all');
});

describe('reading a model’s changes one by one', () => {
  const title = { slideId: 'demo-1', shapeId: 'title', text: '回顾' };

  it('keeps the changes that can be made, and says why another can’t', () => {
    const { proposal, omitted } = readEdit(
      reply([
        title,
        { slideId: 'demo-1', shapeId: 'body-1', left: 5000 },
        { slideId: 'demo-2', shapeId: 'body-2', fontSize: 300 },
        { slideId: 'demo-3', shapeId: 'title', bold: false },
      ]),
      snapshot,
    );
    expect(proposal.changes).toEqual([title, { slideId: 'demo-3', shapeId: 'title', bold: false }]);
    expect(omitted).toEqual([
      {
        slideId: 'demo-1',
        shapeId: 'body-1',
        why: '改动会使对象超出页面，请调整位置或大小。',
      },
      { slideId: 'demo-2', shapeId: 'body-2', why: '字号需要在 8–96 磅之间。' },
    ]);
  });

  it('makes one change of two for the same object', () => {
    const { proposal, omitted } = readEdit(
      reply([title, { slideId: 'demo-1', shapeId: 'title', fontSize: 40 }]),
      snapshot,
    );
    expect(proposal.changes).toEqual([{ ...title, fontSize: 40 }]);
    expect(omitted).toEqual([]);
  });

  it('judges the two together', () => {
    // Each fits on the slide by itself. Both don't.
    const { proposal, omitted } = readEdit(
      reply([
        title,
        { slideId: 'demo-1', shapeId: 'body-1', left: 700 },
        { slideId: 'demo-1', shapeId: 'body-1', width: 700 },
      ]),
      snapshot,
    );
    expect(proposal.changes).toEqual([title]);
    expect(omitted.map(({ shapeId }) => shapeId)).toEqual(['body-1']);
  });

  it('leaves out an unknown object, a wrong page edit and a wrong order', () => {
    const { proposal, omitted } = readEdit(
      reply([title, { slideId: 'demo-9', shapeId: 'title', text: '?' }, 'nonsense'], {
        actions: [
          { kind: 'background', slideId: 'demo-1', fill: { kind: 'solid', color: '#FFFFFF' } },
          { kind: 'background', slideId: 'demo-2', fill: { kind: 'solid', color: 'white' } },
        ],
        slideOrder: ['demo-1', 'demo-1', 'demo-3'],
        notes: 'a field nobody asked for',
      }),
      snapshot,
    );
    expect(proposal.changes).toEqual([title]);
    expect(proposal.actions).toEqual([
      { kind: 'background', slideId: 'demo-1', fill: { kind: 'solid', color: '#FFFFFF' } },
    ]);
    expect(proposal.slideOrder).toBeUndefined();
    expect(omitted).toHaveLength(4);
    expect(omitted[2]).toEqual({
      slideId: 'demo-2',
      why: '请输入六位 HEX 色值，例如 #18324A。',
    });
  });

  it('keeps the first of two slides to insert after the same one, and names the other', () => {
    const insert = (title: string) => ({ kind: 'insert', slideId: 'demo-1', title, body: '' });
    const { proposal, omitted } = readEdit(
      reply([], { actions: [insert('第一张'), insert('第二张')] }),
      snapshot,
    );
    expect(proposal.actions).toEqual([insert('第一张')]);
    expect(omitted).toEqual([{ slideId: 'demo-1', why: '页面改动重复。' }]);
  });

  it('takes null for a value that stays as it is', () => {
    const { proposal, omitted } = readEdit(
      reply([
        { ...title, fontSize: null, fontColor: null, left: null, bold: null },
        { slideId: 'demo-1', shapeId: 'body-1', text: null, fontSize: 24 },
        { slideId: 'demo-1', shapeId: 'body-2', text: null },
      ]),
      snapshot,
    );
    expect(proposal.changes).toEqual([
      title,
      { slideId: 'demo-1', shapeId: 'body-1', fontSize: 24 },
    ]);
    expect(omitted).toEqual([]);
  });

  it('takes a summary that is too long or missing', () => {
    expect(
      readEdit(reply([title], { summary: '长'.repeat(900) }), snapshot).proposal.summary,
    ).toHaveLength(600);
    expect(readEdit(JSON.stringify({ changes: [title] }), snapshot).proposal.summary).toBe(
      '按要求修改。',
    );
  });

  it('refuses a reply with nothing it can use, with the reason', () => {
    expect(() =>
      readEdit(reply([{ slideId: 'demo-1', shapeId: 'body-1', left: 5000 }]), snapshot),
    ).toThrow('改动会使对象超出页面');
    expect(() => readEdit('no JSON', snapshot)).toThrow('有效的 JSON');
    expect(() => readEdit('{"summary":"x"}', snapshot)).toThrow('对象改动');
    // Nothing to change is an answer: the summary says why.
    expect(readEdit(reply([]), snapshot)).toEqual({
      proposal: { summary: '按要求修改', changes: [] },
      omitted: [],
    });
  });
});

/** A deck of slides that each hold `boxes` text boxes of about `length` characters. */
function deckOf(slides: number, boxes: number, length = 60): PresentationSnapshot {
  const ids = Array.from({ length: slides }, (_, i) => `s${i + 1}`);
  return {
    scope: 'all',
    slideIds: ids,
    selectedShapeIds: [],
    size: { width: 960, height: 540 },
    skipped: 0,
    slides: ids.map((id, index) => ({
      id,
      index,
      title: `第 ${index + 1} 页`,
      background: { kind: 'master' },
      shapes: Array.from({ length: boxes }, (_, n) => ({
        id: `b${n + 1}`,
        name: `文本框 ${n + 1}`,
        type: 'TextBox',
        left: 20,
        top: 20,
        width: 200,
        height: 30,
        text: '字'.repeat(length),
        role: 'body' as const,
        font: { name: 'Arial', size: 18, color: '#333333', bold: false },
        alignment: 'Left',
      })),
    })),
  };
}

describe('any number of changes', () => {
  it('takes a change to every object of a large deck', () => {
    const deck = deckOf(60, 20);
    const changes = deck.slides.flatMap((slide) =>
      slide.shapes.map((shape) => ({ slideId: slide.id, shapeId: shape.id, fontSize: 20 })),
    );
    expect(validateEdit({ summary: '统一字号', changes }, deck).changes).toHaveLength(1200);
  });

  it('puts slides in a new order in a deck of more than sixty', () => {
    const deck = deckOf(90, 1);
    const slideOrder = [...deck.slideIds].reverse();
    expect(validateEdit({ summary: '倒序', changes: [], slideOrder }, deck).slideOrder).toEqual(
      slideOrder,
    );
  });

  it('no longer names a number of changes to the model', () => {
    const system = () => String(editMessages(NO_FILES, snapshot, '改短')[0].content);
    expect(system()).not.toMatch(/600\s*个对象/);
    setUiLanguage('en');
    expect(system()).not.toMatch(/600 objects/);
  });
});

describe('a deck that is too much for one request', () => {
  it('goes as it is while it fits', () => {
    const deck = deckOf(12, 10);
    expect(editParts(NO_FILES, deck, '统一字号')).toEqual([deck]);
  });

  it('is cut between slides, in order, and every part fits', () => {
    const deck = deckOf(40, 12);
    const parts = editParts(NO_FILES, deck, '翻译成英文');
    expect(parts.length).toBeGreaterThan(3);
    expect(parts.flatMap((part) => part.slides)).toEqual(deck.slides);
    for (const part of parts) {
      expect(part.slides.flatMap((slide) => slide.shapes).length).toBeLessThanOrEqual(90);
      const [, user] = editMessages(NO_FILES, part, '翻译成英文');
      expect(String(user.content).length).toBeLessThanOrEqual(26_000);
    }
  });

  it('leaves room for the files that go with every part', () => {
    const files: MaterialContext = {
      includeImages: false,
      materials: [
        { id: 'm', name: '术语表.txt', kind: 'text', text: '术'.repeat(45_000), tables: [] },
      ],
    };
    const deck = deckOf(20, 10);
    const parts = editParts(files, deck, '按术语表翻译');
    expect(parts.length).toBeGreaterThan(1);
    // Every one of them can be asked for.
    for (const part of parts) expect(() => editMessages(files, part, '按术语表翻译')).not.toThrow();
  });

  it('keeps a crowded slide whole', () => {
    const deck = deckOf(3, 150);
    expect(editParts(NO_FILES, deck, '改短').map((part) => part.slides.length)).toEqual([1, 1, 1]);
  });

  it('tells each part which slides it has, and how the first ones were done', () => {
    const deck = deckOf(40, 12);
    const parts = editParts(NO_FILES, deck, '翻译成英文');
    const first = {
      summary: '译为英文，标题 24 磅',
      changes: parts[0].slides.flatMap((slide) =>
        slide.shapes.map((shape) => ({
          slideId: slide.id,
          shapeId: shape.id,
          text: 'Words '.repeat(40),
        })),
      ),
    };
    const [system, user] = editMessages(NO_FILES, parts[1], '翻译成英文', partOf(deck, first));
    const { slides } = parts[1];
    const [from, to] = [slides[0].index + 1, slides[slides.length - 1].index + 1];
    expect(system.content).toContain(`第 ${from}–${to} 页`);
    expect(system.content).toContain('共 40 页');
    const { request } = JSON.parse(String(user.content));
    expect(request.earlier.summary).toBe(first.summary);
    expect(request.earlier.changes.length).toBeGreaterThan(3);
    expect(request.earlier.changes.length).toBeLessThan(first.changes.length);
    expect(JSON.stringify(request.earlier).length).toBeLessThanOrEqual(3_200);
    // One request for all of them says nothing about parts.
    const whole = String(editMessages(NO_FILES, snapshot, '改短')[0].content);
    expect(whole).not.toContain('其余页');
  });

  it('makes one proposal of the parts', () => {
    const change = (n: number) => ({ slideId: `s${n}`, shapeId: 'b1', fontSize: 20 });
    const omitted = { slideId: 's2', shapeId: 'b9', why: '?' };
    const joined = joinReadings([
      { proposal: { summary: '统一字号。', changes: [change(1)] }, omitted: [] },
      { proposal: { summary: '统一字号。', changes: [change(2)] }, omitted: [omitted] },
      {
        proposal: {
          summary: '第 3 页有一张图没有改。',
          changes: [change(3)],
          actions: [{ kind: 'background', slideId: 's3', fill: { kind: 'master' } }],
        },
        omitted: [],
      },
    ]);
    expect(joined).toEqual({
      proposal: {
        summary: '统一字号。 第 3 页有一张图没有改。',
        changes: [change(1), change(2), change(3)],
        actions: [{ kind: 'background', slideId: 's3', fill: { kind: 'master' } }],
      },
      omitted: [omitted],
    });
    const long = { proposal: { summary: '长'.repeat(400), changes: [] }, omitted: [] };
    const other = { proposal: { summary: '短'.repeat(400), changes: [] }, omitted: [] };
    expect(joinReadings([long, other]).proposal.summary.length).toBeLessThanOrEqual(600);
  });
});
