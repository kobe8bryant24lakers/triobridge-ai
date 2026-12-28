import { describe, expect, it } from 'vitest';
import { checkFigures, extractFigures, figuresInWords } from '../src/core/figures';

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

  it('skips the numbers that open list items', () => {
    const list = '1. 增加练习\n  2) Send 12 forms\n3、复习 30 分钟\n1.5 小时\n2025. 年度';
    expect(extractFigures(list).map((figure) => figure.key)).toEqual(['12', '30', '1.5', '2025']);
  });

  it('keeps the first figure of an enumeration that opens a line', () => {
    expect(extractFigures('18、24 和 30 人次参与。').map((figure) => figure.key)).toEqual([
      '18',
      '24',
      '30',
    ]);
    expect(
      checkFigures({
        source: '三场活动的参与人数依次为 18、24 和 30 人次。',
        result: '18、24 和 30 人次参与了三场活动。',
        reference: '',
        keep: true,
      }),
    ).toEqual({ sourceCount: 3, missing: [], added: [] });
  });

  it('does not flag list numbers that only the result has', () => {
    expect(
      checkFigures({
        source: 'Allow 30 minutes for practice and send 12 forms.',
        result: '1. Allow 30 minutes for practice.\n2. Send 12 forms.',
        reference: '',
        keep: true,
      }),
    ).toEqual({ sourceCount: 2, missing: [], added: [] });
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

describe('figures written as words', () => {
  it.each([
    ['Fourteen new colleagues in twenty-four cities', ['14', '24']],
    ['ninety seconds, zero waste', ['90', '0']],
    ['someone, often, nineteenth', []],
    ['新开两家，共十四人，三百零五单', ['2', '14', '305']],
    ['十五万元，二十页', ['15', '20']],
  ])('%s', (text, keys) => expect(figuresInWords(text).sort()).toEqual([...keys].sort()));
});
