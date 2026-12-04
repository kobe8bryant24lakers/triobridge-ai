import { afterAll, describe, expect, it } from 'vitest';
import { deckFindings } from '../src/components/DeckReview';
import { setUiLanguage } from '../src/i18n';
import type { DeckSlide } from '../src/presentation/types';

const zh = (length: number) => '客户响应提速是本季度最大的进展'.repeat(8).slice(0, length);
const reasons = (title: string) => {
  const slide: DeckSlide = {
    title,
    layout: 'bullets',
    bullets: ['响应时间缩短到 8 小时'],
    notes: '开场',
    sources: ['m1'],
  };
  return deckFindings({ title: '复盘', slides: [slide] }).flatMap((finding) => finding.reasons);
};

afterAll(() => setUiLanguage('zh-CN'));

describe('deck review', () => {
  it('flags only titles that run past two lines', () => {
    setUiLanguage('zh-CN');
    expect(reasons(zh(76))).toEqual(['标题超过两行，可提炼成一句结论']);
    expect(reasons(zh(64))).toEqual([]);
    expect(reasons(zh(43))).toEqual([]);
  });

  it('explains the long title in English', () => {
    setUiLanguage('en');
    const long =
      'Customer response time fell from two days to eight hours after the team rebuilt intake and published a new onboarding guide for every region';
    expect(reasons(long)).toEqual(['The title runs past two lines; condense it into one claim']);
  });

  it('asks for sources on claims, not on agenda or section slides', () => {
    setUiLanguage('zh-CN');
    const slide = (title: string, layout: DeckSlide['layout']): DeckSlide => ({
      title,
      layout,
      ...(layout === 'agenda' && { bullets: ['市场机会', '执行计划'] }),
      notes: '讲稿',
      sources: [],
    });
    const findings = deckFindings({
      title: '复盘',
      slides: [
        slide('今天的内容', 'agenda'),
        slide('市场机会', 'section'),
        slide('客户要快', 'statement'),
      ],
    });
    expect(findings.map((f) => [f.index, f.reasons])).toEqual([[2, ['补上依据或核实来源']]]);
  });
});
