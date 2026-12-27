import { describe, expect, it } from 'vitest';
import { resolveChanges, type DeckChange } from '../src/agent/deck/changes';
import type { DeckRead } from '../src/agent/deck/map';
import type { MaterialContext } from '../src/presentation/types';
import { readOf, shape, title } from './helpers/deck';

const NONE: MaterialContext = { materials: [], includeImages: false };
const ALL = { remove: true, reorder: true, insert: true, backgrounds: true, copy: true };
const read = () =>
  readOf([
    [title('Quarter three'), shape('3', { text: 'The client paid. Client visits rose 12%.' })],
    [
      title('Plan'),
      shape('3', { text: 'Open a store' }),
      shape('4', { type: 'Image', name: 'Logo' }),
    ],
    [title('Thanks')],
  ]);
const resolve = (changes: unknown, from: DeckRead = read(), can = ALL) =>
  resolveChanges(changes, from, { context: NONE, can });
const only = <K extends DeckChange['kind']>(kind: K, changes: DeckChange[]) =>
  changes.filter((one): one is Extract<DeckChange, { kind: K }> => one.kind === kind);

describe('changes to what is there', () => {
  it('sets one object, by slide number and object id, in the model’s short names', () => {
    const { changes, refused } = resolve([
      {
        op: 'set',
        slide: 2,
        object: '3',
        text: 'Open a fourth store in May',
        size: 20,
        color: '#2447a8',
        align: 'center',
        x: 60,
        w: 500,
      },
    ]);
    expect(refused).toEqual([]);
    expect(only('edit', changes).map(({ patch }) => patch)).toEqual([
      {
        slideId: 's2',
        shapeId: '3',
        text: 'Open a fourth store in May',
        fontSize: 20,
        fontColor: '#2447A8',
        alignment: 'Center',
        left: 60,
        width: 500,
      },
    ]);
  });

  it('several changes of one object become one, and one that changes nothing is dropped', () => {
    const { changes } = resolve([
      { op: 'style', slides: 'all', role: 'title', size: 30 },
      { op: 'set', slide: 1, object: '2', text: 'Revenue rose', size: 32 },
      { op: 'set', slide: 3, object: '#2', text: 'Thanks' },
    ]);
    expect(only('edit', changes).map(({ patch }) => patch)).toEqual([
      { slideId: 's1', shapeId: '2', fontSize: 32, text: 'Revenue rose' },
      { slideId: 's2', shapeId: '2', fontSize: 30 },
      { slideId: 's3', shapeId: '2', fontSize: 30 },
    ]);
  });

  it('replaces words wherever they are, in the case they are written in', () => {
    const { changes, refused } = resolve([
      { op: 'replace', slides: 'all', find: 'client', with: 'customer' },
    ]);
    expect(refused).toEqual([]);
    expect(only('edit', changes).map(({ patch }) => patch.text)).toEqual([
      'The customer paid. Customer visits rose 12%.',
    ]);
    expect(resolve([{ op: 'replace', find: 'supplier', with: 'vendor' }]).refused[0]).toMatch(
      /“supplier” is on none of these slides/,
    );
  });

  it('keeps what can be made when something else can’t, and says why for each', () => {
    const { changes, refused } = resolve([
      { op: 'set', slide: 9, object: '3', size: 20 },
      { op: 'set', slide: 2, object: '4', text: 'words on a picture' },
      { op: 'set', slide: 2, object: '3', x: 900 },
      { op: 'set', slide: 2, object: '77', size: 20 },
      { op: 'paint', slide: 2 },
      'nonsense',
      { op: 'set', slide: 1, object: '3', size: 20 },
    ]);
    expect(changes).toHaveLength(1);
    expect(refused).toHaveLength(6);
    expect(refused[0]).toMatch(/^1\. set: there is no slide 9; the deck has 3/);
    expect(refused[3]).toMatch(/^4\. set: slide 2 has no object 77/);
    expect(refused[4]).toMatch(/^5\. paint: there is no such op/);
  });

  it('sets backgrounds, where PowerPoint can', () => {
    const fill = { kind: 'solid', color: '#101820' };
    const { changes } = resolve([{ op: 'background', slides: [1, 3], fill }]);
    expect(only('background', changes).map(({ slideId }) => slideId)).toEqual(['s1', 's3']);
    expect(
      resolve([{ op: 'background', slides: 'all', fill }], read(), { ...ALL, backgrounds: false })
        .refused[0],
    ).toMatch(/can’t change backgrounds/);
  });
});

describe('slides', () => {
  const risks = {
    title: 'Three risks to watch',
    layout: 'process',
    steps: [
      { title: 'Rent', detail: 'May rise by 5%' },
      { title: 'Hiring', detail: 'Two baristas are missing' },
    ],
  };
  const growth = {
    title: 'Revenue grew every quarter',
    layout: 'chart',
    chart: {
      type: 'column',
      unit: 'k€',
      categories: ['Q1', 'Q2', 'Q3'],
      series: [{ name: 'Revenue', values: [10, 12, 15] }],
    },
  };

  it('adds slides after a number, with charts from figures given in place', () => {
    const { changes, refused } = resolve([{ op: 'add', after: 2, as: [risks, growth] }]);
    expect(refused).toEqual([]);
    const [added] = only('add', changes);
    expect(added.afterId).toBe('s2');
    expect(added.made.slides.map(({ title }) => title)).toEqual([risks.title, growth.title]);
    const { chart } = added.made.slides[1];
    const table = added.made.context.materials
      .flatMap(({ tables }) => tables)
      .find(({ id }) => id === chart!.tableId);
    expect(table).toMatchObject({
      headers: ['', 'Revenue'],
      rows: [
        ['Q1', 10],
        ['Q2', 12],
        ['Q3', 15],
      ],
    });
    expect(added.made.theme.font).toBe('Arial');
    // At the front, and at the end when it isn't said where.
    expect(only('add', resolve([{ op: 'add', after: 0, as: [risks] }]).changes)[0].afterId).toBe(
      undefined,
    );
    expect(only('add', resolve([{ op: 'add', as: [risks] }]).changes)[0].afterId).toBe('s3');
  });

  it('names a chart of several series by what they are, not by the slide’s title', () => {
    const chart = (...names: string[]) => ({
      ...growth,
      chart: { ...growth.chart, series: names.map((name) => ({ name, values: [10, 12, 15] })) },
    });
    const named = (slide: object) =>
      only('add', resolve([{ op: 'add', as: [slide] }]).changes)[0].made.context.materials.flatMap(
        ({ tables }) => tables,
      )[0].name;
    expect(named(chart('Revenue', 'Costs'))).toBe('Revenue, Costs');
    expect(named(chart('营收', '成本'))).toBe('营收、成本');
  });

  it('says what a new slide lacks or has too much of', () => {
    const { refused, changes } = resolve([
      { op: 'add', after: 1, as: [{ title: 'Empty', layout: 'bullets' }] },
      { op: 'add', after: 1, as: [{ ...risks, title: 'x'.repeat(65) }] },
      { op: 'add', after: 1, as: [] },
    ]);
    expect(changes).toEqual([]);
    expect(refused).toHaveLength(3);
  });

  it('makes a slide again in place of the old one, in its look', () => {
    const { changes, refused } = resolve([
      { op: 'rebuild', slides: [1], as: [{ ...risks, notes: 'Client visits rose 12%.' }] },
      // What is done to a slide that goes is no longer needed.
      { op: 'set', slide: 1, object: '3', size: 30 },
    ]);
    expect(refused).toEqual([]);
    expect(changes).toHaveLength(1);
    expect(only('rebuild', changes)[0]).toMatchObject({ slideIds: ['s1'], keep: false });
  });

  it('never throws away a picture, a chart or a table that the new slide lacks', () => {
    const plan = { op: 'rebuild', slides: [2], as: [risks] };
    const { refused } = resolve([plan]);
    expect(refused[0]).toMatch(/slide 2 has 1 picture/);
    expect(refused[0]).toMatch(/"keep": true/);
    expect(only('rebuild', resolve([{ ...plan, keep: true }]).changes)[0].keep).toBe(true);
    // The same where slides can't be taken out here.
    const kept = resolve([{ ...plan, slides: [1] }], read(), { ...ALL, remove: false });
    expect(only('rebuild', kept.changes)[0].keep).toBe(true);
  });

  it('deletes and moves slides', () => {
    const { changes } = resolve([
      { op: 'delete', slides: [2] },
      { op: 'move', slides: [3], after: 0 },
    ]);
    expect(changes.map(({ id: _id, ...one }) => one)).toEqual([
      { kind: 'delete', slideIds: ['s2'] },
      { kind: 'move', slideIds: ['s3'] },
    ]);
    const { refused } = resolve(
      [
        { op: 'delete', slides: [2] },
        { op: 'move', slides: [3], after: 1 },
      ],
      read(),
      { ...ALL, remove: false, reorder: false },
    );
    expect(refused).toHaveLength(2);
  });

  it('takes each slide out once, whatever is said of it twice', () => {
    const risks = { title: 'Risks', layout: 'process', steps: [{ title: 'Rent', detail: 'Up' }] };
    const { changes, refused } = resolve([
      { op: 'rebuild', slides: [1, 3], as: [risks] },
      { op: 'delete', slides: [3] },
      { op: 'delete', slides: [2, 3] },
      { op: 'delete', slides: [2] },
      { op: 'rebuild', slides: [1], as: [risks] },
    ]);
    expect(changes.map(({ kind }) => kind)).toEqual(['rebuild', 'delete']);
    expect(only('delete', changes)[0].slideIds).toEqual(['s2']);
    expect(refused).toEqual([expect.stringContaining('slide 1 is made again already')]);
  });

  it('copies slides as they are, each after itself unless told otherwise', () => {
    const { changes } = resolve([
      { op: 'duplicate', slide: 2 },
      { op: 'duplicate', slides: [1, 3], after: 3 },
      { op: 'duplicate', slide: 3, after: 0 },
    ]);
    expect(changes.map(({ id: _id, ...one }) => one)).toEqual([
      { kind: 'copy', slideId: 's2', afterId: 's2' },
      { kind: 'copy', slideId: 's1', afterId: 's3' },
      { kind: 'copy', slideId: 's3', afterId: 's3' },
      { kind: 'copy', slideId: 's3' },
    ]);
    expect(resolve([{ op: 'duplicate' }]).refused[0]).toContain('name the slides');
    const { refused } = resolve([{ op: 'duplicate', slide: 2 }], read(), { ...ALL, copy: false });
    expect(refused[0]).toContain('can’t be copied');
  });

  it('hands a whole new deck to the deck builder', () => {
    const { deck, changes } = resolve([
      { op: 'deck', pages: 12, brief: 'Our results for the board' },
    ]);
    expect(deck).toEqual({ pages: 12, brief: 'Our results for the board' });
    expect(changes).toEqual([]);
  });
});
