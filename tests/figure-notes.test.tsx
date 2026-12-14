import { act, render, screen } from '@testing-library/react';
import { afterEach, describe, expect, it } from 'vitest';
import { figureNotes } from '../src/components/workbench/figure-notes';
import { setUiLanguage } from '../src/i18n';

afterEach(() => act(() => setUiLanguage('zh-CN')));

const ten = ['1', '2', '3', '4', '5', '6', '7', '8', '9', '10'];

describe('figure notes', () => {
  it('names the total when it lists only the first figures', () => {
    act(() => setUiLanguage('zh-CN'));
    render(<>{figureNotes({ sourceCount: 0, missing: [], added: ten }, false)}</>);
    // In Chinese, "A、B 等 N 个" gives the total, not how many are left out.
    expect(screen.getByText('原文中没有：1、2、3、4、5、6、7、8 等 10 个')).toBeInTheDocument();
  });

  it('says how many are left out in English', () => {
    act(() => setUiLanguage('en'));
    render(<>{figureNotes({ sourceCount: 0, missing: [], added: ten }, false)}</>);
    expect(
      screen.getByText('Not in your source: 1, 2, 3, 4, 5, 6, 7, 8 and 2 more'),
    ).toBeInTheDocument();
  });
});
