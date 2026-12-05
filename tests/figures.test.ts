import { describe, expect, it } from 'vitest';
import { checkFigures, extractFigures } from '../src/core/figures';

describe('figures', () => {
  it('extracts and normalises figures', () => {
    const figures = extractFigures('共 18 人，收入 1,234.50 万，占 41.7%；２０２５年');
    expect(figures.map((figure) => figure.key)).toEqual(['18', '1234.5', '41.7', '2025']);
    expect(figures.map((figure) => figure.shown)).toEqual(['18', '1,234.50', '41.7%', '２０２５']);
  });

  it('skips digits attached to letters', () => {
    expect(extractFigures('单元格 B6 和 A1:C4，5G 网络')).toEqual([]);
  });

  it('splits a Chinese comma list', () => {
    expect(extractFigures('18，24，30').map((figure) => figure.key)).toEqual(['18', '24', '30']);
  });

  it('reports kept figures for a rewrite', () => {
    expect(
      checkFigures({
        source: 'Ran 18, 24 and 30 sessions',
        result: '18, 24 and 30 sessions ran',
        reference: '',
        keep: true,
      }),
    ).toEqual({ sourceCount: 3, missing: [], added: [] });
  });

  it('reports missing and added figures', () => {
    expect(
      checkFigures({ source: '18 人', result: '20 人，增长 41.7%', reference: '', keep: true }),
    ).toEqual({ sourceCount: 1, missing: ['18'], added: ['20', '41.7%'] });
  });

  it('counts the instructions and files as source', () => {
    expect(
      checkFigures({
        source: '18 人',
        result: '18 人，增长 41.7%',
        reference: '目标 41.7%',
        keep: true,
      }),
    ).toEqual({ sourceCount: 1, missing: [], added: [] });
  });

  it('checks 30,000 characters quickly', () => {
    const text = '收入 1,234.5 万，增长 41.7%，共 18 人。'.repeat(1000).slice(0, 30_000);
    const start = performance.now();
    checkFigures({ source: text, result: text, reference: '', keep: true });
    expect(performance.now() - start).toBeLessThan(200);
  });
});
