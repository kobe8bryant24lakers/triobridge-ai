import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { deckSystem, fieldLimits, LAYOUT_LABELS, parseDeck } from '../src/presentation/content';
import { setUiLanguage } from '../src/i18n';
import { renderContext } from './render-fixture';

// Statement, agenda, section and comparison slides (piece 3c-1).
const parse = (slide: Record<string, unknown>) =>
  parseDeck(
    JSON.stringify({ title: '复盘', slides: [{ notes: '', sources: [], ...slide }] }),
    renderContext,
  ).slides[0];
const options = (count: number, points = 2, length = 10) =>
  Array.from({ length: count }, (_, i) => ({
    heading: `方案${i + 1}`,
    bullets: Array.from({ length: points }, (_, j) => `要点${i}${j}`.padEnd(length, '点')),
  }));

beforeEach(() => setUiLanguage('zh-CN'));
afterEach(() => setUiLanguage('zh-CN'));

describe('new slide types: parsing', () => {
  it('reads statement, agenda, section and comparison slides', () => {
    expect(
      parse({ title: '客户最在意响应速度', layout: 'statement', subtitle: '——客户访谈' }),
    ).toEqual({
      title: '客户最在意响应速度',
      layout: 'statement',
      subtitle: '——客户访谈',
      notes: '',
      sources: [],
    });
    expect(parse({ title: '一句话结论', layout: 'statement' }).subtitle).toBeUndefined();
    expect(
      parse({ title: '今天的内容', layout: 'agenda', bullets: ['背景', '方案'] }).bullets,
    ).toEqual(['背景', '方案']);
    expect(parse({ title: '市场机会', layout: 'section' }).layout).toBe('section');
    expect(parse({ title: '市场机会', layout: 'section', subtitle: '三个增长点' }).subtitle).toBe(
      '三个增长点',
    );
    const comparison = parse({
      title: '选方案二',
      layout: 'comparison',
      columns: options(3),
      recommended: 1,
    });
    expect(comparison.columns).toHaveLength(3);
    expect(comparison.recommended).toBe(1);
  });

  it('holds agenda and comparison slides to their limits', () => {
    const agenda = (bullets: string[]) => () => parse({ title: '内容', layout: 'agenda', bullets });
    expect(agenda(['只有一项'])).toThrow();
    expect(agenda(Array.from({ length: 7 }, (_, i) => `第${i}部分`))).toThrow();
    // Short enough for six rows at a readable size under a two-line title.
    expect(agenda(['背景', '甲'.repeat(31)])).toThrow();
    expect(agenda(Array.from({ length: 6 }, () => '甲'.repeat(30)))).not.toThrow();
    const compare =
      (columns: unknown, extra: Record<string, unknown> = {}) =>
      () =>
        parse({ title: '比较', layout: 'comparison', columns, ...extra });
    expect(compare(options(1))).toThrow();
    expect(compare(options(4))).toThrow();
    expect(compare(options(2, 4))).toThrow();
    // Short enough for three cards of three points each.
    expect(compare(options(2, 1, 31))).toThrow();
    expect(compare([{ heading: '甲'.repeat(21), bullets: ['一'] }, ...options(1)])).toThrow();
    expect(compare(options(3, 3, 30))).not.toThrow();
    for (const recommended of [2, -1, 0.5, '1'])
      expect(compare(options(2), { recommended }), String(recommended)).toThrow();
  });

  it('allows a recommendation only on comparison slides, and only their own fields', () => {
    expect(() =>
      parse({ title: '要点', layout: 'bullets', bullets: ['一'], recommended: 0 }),
    ).toThrow();
    expect(() => parse({ title: '观点', layout: 'statement', bullets: ['一'] })).toThrow();
    expect(() => parse({ title: '章节', layout: 'section', columns: options(2) })).toThrow();
  });

  it('gives each new layout its limits for editing and refinement', () => {
    expect(fieldLimits('agenda')).toMatchObject({ bullet: 30, bullets: 6 });
    expect(fieldLimits('comparison')).toMatchObject({
      heading: 20,
      columnBullet: 30,
      columnBullets: 3,
      columns: 3,
    });
    expect(fieldLimits('bullets')).toEqual({
      bullet: 130,
      bullets: 5,
      heading: 32,
      columnBullet: 100,
      columnBullets: 4,
      columns: 2,
    });
  });

  it('names the new layouts in both languages and describes them to the model', () => {
    expect([LAYOUT_LABELS.statement, LAYOUT_LABELS.agenda, LAYOUT_LABELS.section]).toEqual([
      '观点',
      '目录',
      '章节页',
    ]);
    expect(LAYOUT_LABELS.comparison).toBe('方案对比');
    setUiLanguage('en');
    expect([LAYOUT_LABELS.statement, LAYOUT_LABELS.section, LAYOUT_LABELS.comparison]).toEqual([
      'Statement',
      'Section divider',
      'Comparison',
    ]);
    for (const language of ['en', 'zh-CN'] as const) {
      setUiLanguage(language);
      const prompt = deckSystem(8);
      for (const word of ['statement', 'agenda', 'section', 'comparison', 'recommended'])
        expect(prompt, `${language} ${word}`).toContain(word);
    }
  });
});
