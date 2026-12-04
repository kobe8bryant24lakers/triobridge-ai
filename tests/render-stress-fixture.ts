import type { DeckContent, DeckSlide } from '../src/presentation/types';

// Every field at its parse limit (see parseDeck): the longest text a generated slide can hold.
// The decks use `renderContext` from ./render-fixture for their table and image.
const ZH =
  '客户响应时间从两天缩短到八小时，团队重建了受理流程，并为每个区域发布了新版入门指南，季度满意度提升到百分之八十八，投诉量同比下降三成。';
const EN =
  'Customer response time fell from two days to eight hours after the team rebuilt intake, published a new onboarding guide for every region, and cut complaints by a third. ';

/** Exactly `length` characters of the seed, starting `offset` characters in. */
const sized = (seed: string, length: number, offset = 0) =>
  seed
    .repeat(Math.ceil((length + offset) / seed.length) + 1)
    .slice(offset, offset + length)
    .replace(/^\s|\s$/g, '·');

function stressDeck(seed: string, unit: string): DeckContent {
  const text = (length: number, offset = 0) => sized(seed, length, offset);
  const many = (count: number, length: number) =>
    Array.from({ length: count }, (_, i) => text(length, i * 7));
  const slides: DeckSlide[] = [
    { title: text(64), layout: 'cover', subtitle: text(180, 3), notes: '', sources: [] },
    { title: text(64, 5), layout: 'bullets', bullets: many(5, 130), notes: '', sources: ['m1'] },
    {
      title: text(20, 9),
      layout: 'bullets',
      arrangement: 'bulletsInColumns',
      bullets: many(5, 130),
      notes: '',
      sources: [],
    },
    {
      title: text(30, 2),
      layout: 'twoColumn',
      columns: [
        { heading: text(32, 1), bullets: many(4, 100) },
        { heading: text(32, 4), bullets: many(4, 100) },
      ],
      notes: '',
      sources: [],
    },
    {
      title: text(30, 6),
      layout: 'metrics',
      metrics: Array.from({ length: 4 }, (_, i) => ({
        label: text(24, i * 5),
        value: sized('1,234,567.89+12.5%', 16, i),
        detail: text(80, i * 9),
      })),
      notes: '',
      sources: [],
    },
    {
      title: text(24, 8),
      layout: 'metrics',
      metrics: Array.from({ length: 4 }, (_, i) => ({
        label: text(24, i * 3),
        value: `${(i + 1) * 23}%`,
        detail: '',
      })),
      notes: '',
      sources: [],
    },
    {
      title: text(30, 11),
      layout: 'process',
      steps: Array.from({ length: 5 }, (_, i) => ({
        title: text(24, i * 4),
        detail: text(80, i * 6),
      })),
      notes: '',
      sources: [],
    },
    {
      title: text(30, 13),
      layout: 'process',
      arrangement: 'stackSteps',
      steps: Array.from({ length: 5 }, (_, i) => ({
        title: text(24, i * 2),
        detail: text(80, i * 5),
      })),
      notes: '',
      sources: [],
    },
    {
      title: text(40, 15),
      layout: 'image',
      imageId: 'img',
      arrangement: 'imageRight',
      bullets: many(5, 130),
      notes: '',
      sources: ['img'],
    },
    {
      title: text(40, 17),
      layout: 'image',
      imageId: 'img',
      bullets: many(5, 130),
      notes: '',
      sources: ['img'],
    },
    {
      title: text(64, 19),
      layout: 'chart',
      chart: { type: 'column', tableId: 'm1-t1', category: 0, series: [1, 2], unit },
      notes: '',
      sources: ['m1'],
    },
    { title: text(64, 21), layout: 'table', tableId: 'm1-t2', notes: '', sources: ['m1', 'img'] },
    { title: text(64, 23), layout: 'closing', subtitle: text(180, 25), notes: '', sources: [] },
  ];
  return { title: text(100), slides };
}

export const stressDecks = { zh: stressDeck(ZH, '万元'), en: stressDeck(EN, 'USD thousand') };

/**
 * The new slide types (statement, agenda, section, comparison) at their parse limits, kept apart
 * from `stressDecks` because the frozen pre-3a layout cannot draw them.
 */
function stressNewTypeDeck(seed: string): DeckContent {
  const text = (length: number, offset = 0) => sized(seed, length, offset);
  // Agenda items and comparison text are limited by width (see fieldLimits): `units` Chinese
  // characters, or the Latin letters of the same width, less room for a '·' at either end.
  const wide = (units: number, offset = 0) =>
    text(seed === ZH ? units : Math.floor((units - 2) / 0.56) + 2, offset);
  const option = (i: number) => ({
    heading: wide(20, i * 5),
    bullets: Array.from({ length: 3 }, (_, j) => wide(30, i * 11 + j * 7)),
  });
  const slides: DeckSlide[] = [
    { title: text(64), layout: 'statement', subtitle: text(180, 3), notes: '', sources: [] },
    {
      title: text(64, 2),
      layout: 'agenda',
      bullets: Array.from({ length: 6 }, (_, i) => wide(30, i * 9)),
      notes: '',
      sources: [],
    },
    { title: text(64, 5), layout: 'section', subtitle: text(180, 7), notes: '', sources: [] },
    {
      title: text(64, 9),
      layout: 'comparison',
      columns: [0, 1, 2].map(option),
      recommended: 1,
      notes: '',
      sources: [],
    },
    {
      title: text(64, 4),
      layout: 'comparison',
      columns: [3, 4].map(option),
      notes: '',
      sources: [],
    },
  ];
  return { title: text(100), slides };
}

export const stressNewTypes = { zh: stressNewTypeDeck(ZH), en: stressNewTypeDeck(EN) };
