import { describe, expect, it } from 'vitest';
import { deckListing, readDeck, slideListing, slidesNamed } from '../src/agent/deck/map';
import type { PresentationAccess } from '../src/presentation/types';
import { deckOf as deck, readOf, shape, title } from './helpers/deck';

describe('the deck as the model sees it', () => {
  it('lists every slide with its objects, their places, looks and texts', () => {
    const snapshot = deck([
      [
        title('Quarter three'),
        shape('3', { text: 'Revenue 12\nCost "5"', fill: '#F3F6FC', line: '#C9D5EE' }),
        shape('4', { type: 'Image', name: 'Logo' }),
      ],
      [
        title('Plan'),
        shape('3', {
          text: 'Open a store',
          font: { name: 'Aptos', size: null, color: null, bold: null },
        }),
      ],
    ]);
    const { text } = deckListing({ snapshot, selectedSlides: ['s2'], selectedObjects: ['3'] });
    expect(text).toBe(
      [
        '2 slides, 960×540 pt. Font: Arial.',
        '',
        'Slide 1',
        '#2 title 40,20 880×60 28pt bold #18202F "Quarter three"',
        '#3 text 40,100 400×60 18pt #333333 fill #F3F6FC line #C9D5EE "Revenue 12\\nCost \\"5\\""',
        '#4 Image 40,100 400×60 (Logo)',
        '',
        'Slide 2 (selected)',
        '#2 title 40,20 880×60 28pt bold #18202F "Plan"',
        '#3 text 40,100 400×60 Aptos mixed (selected) "Open a store"',
      ].join('\n'),
    );
  });

  it('gives the cells of tables, a slide’s own background, and leaves footers marked', () => {
    const snapshot = deck([
      [
        title('Stores'),
        shape('5', { type: 'Table', name: 'Table 4' }),
        shape('6', { text: '3', role: 'footer', top: 510 }),
      ],
    ]);
    snapshot.slides[0].background = { kind: 'solid', color: '#101820' };
    const details = {
      tables: [
        {
          slideId: 's1',
          shapeId: '5',
          rows: [
            ['Store', 'Revenue'],
            ['North', '25'],
          ],
        },
      ],
    };
    const { text } = deckListing({ snapshot, details, selectedSlides: [], selectedObjects: [] });
    expect(text).toContain('Slide 1, background #101820');
    expect(text).toContain('#5 Table 40,100 400×60 (Table 4) [["Store","Revenue"],["North","25"]]');
    expect(text).toContain('#6 footer 40,510');
  });

  it('a deck too long for one request is a list, with the slides in question in full', () => {
    const words = 'word '.repeat(200).trim();
    const snapshot = deck(
      Array.from({ length: 60 }, (_, i) => [title(`Title ${i + 1}`), shape('3', { text: words })]),
    );
    const { text, full } = deckListing(
      { snapshot, selectedSlides: ['s7'], selectedObjects: [] },
      { most: 20_000, wanted: [40] },
    );
    expect(text.length).toBeLessThanOrEqual(20_000);
    expect(full.slice(0, 2)).toEqual([7, 40]);
    expect(text).toContain(`#3 text 40,100 400×60 18pt #333333 ${JSON.stringify(words)}`);
    // The others are there by title and first words, and say that there is more to read.
    expect(text).toMatch(/Slide 59 \(in short\) "Title 59" · word word/);
    expect(text).toContain('60 slides');
  });

  it('knows the slides a request names', () => {
    expect(slidesNamed('把第 5 到 8 页改得更精炼', 12)).toEqual([5, 6, 7, 8]);
    expect(slidesNamed('shorten slides 2-4 and slide 9', 12)).toEqual([2, 3, 4, 9]);
    expect(slidesNamed('第3页和第 7 页', 5)).toEqual([3]);
    expect(slidesNamed('add 3 slides about 2026', 12)).toEqual([]);
  });
});

it('shows the figures of a chart that was made in this conversation', () => {
  const read = readOf([[title('Sales'), shape('9', { type: 'Chart', name: 'Chart 9' })]]);
  const rows = [
    ['', 'Sales'],
    ['Q1', 10],
  ];
  const known = new Map([
    ['s1', { layout: 'chart' as const, chart: { type: 'column', unit: 'million', rows } }],
  ]);
  const text = slideListing(read.snapshot.slides[0], { ...read, known });
  expect(text).toContain('Slide 1, made by you with the layout chart');
  expect(text).toContain('(Chart 9) column, in million [["","Sales"],["Q1",10]]');
  expect(slideListing(read.snapshot.slides[0], read)).not.toContain('made by you');
});

it('shows what a slide that was made in this conversation left out', () => {
  const read = readOf([[title('Sales'), shape('3', { text: 'Up 12%' })]]);
  const notes = 'From the original slide:\nCosts fell to 8';
  const known = new Map([['s1', { layout: 'statement' as const, notes }]]);
  const text = slideListing(read.snapshot.slides[0], { ...read, known });
  expect(text).toMatch(/\nnotes: "From the original slide:\\nCosts fell to 8"$/);
  const long = new Map([['s1', { layout: 'statement' as const, notes: 'x'.repeat(4000) }]]);
  expect(slideListing(read.snapshot.slides[0], { ...read, known: long }).length).toBeLessThan(2000);
});

describe('reading the deck', () => {
  const access = (read: PresentationAccess['read'], more = {}) =>
    ({
      capabilities: { read: true, selected: true },
      read,
      prepareInsert: async () => ({ slideIds: [], size: null }),
      ...more,
    }) as unknown as PresentationAccess;

  it('reads all slides, what is selected, and the tables', async () => {
    const all = deck([[title('A')], [title('B'), shape('5', { type: 'Table' })]]);
    const read = await readDeck(
      access(
        async (scope) =>
          scope === 'all'
            ? all
            : { ...all, scope, slides: [all.slides[1]], selectedShapeIds: ['5'] },
        {
          details: async (_: unknown, ids: string[]) => ({
            tables: [{ slideId: ids[0], shapeId: '5', rows: [] }],
          }),
        },
      ),
    );
    expect(read.snapshot).toBe(all);
    expect([read.selectedSlides, read.selectedObjects]).toEqual([['s2'], ['5']]);
    expect(read.details?.tables[0].slideId).toBe('s2');
  });

  it('an empty presentation is a deck without slides, and nothing selected is no error', async () => {
    const nothing = access(async () => {
      throw new Error('请在左侧缩略图中选中至少一页。');
    });
    expect((await readDeck(nothing)).snapshot.slides).toEqual([]);
    const all = deck([[title('A')]]);
    const read = await readDeck(
      access(async (scope) => {
        if (scope === 'selected') throw new Error('请在左侧缩略图中选中至少一页。');
        return all;
      }),
    );
    expect(read.selectedSlides).toEqual([]);
    expect(read.snapshot).toBe(all);
  });
});
