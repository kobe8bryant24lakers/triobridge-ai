import { afterEach, describe, expect, it } from 'vitest';
import { aboutApp, asksAboutApp } from '../src/agent/shared/about';
import { setUiLanguage } from '../src/i18n';
import { talk } from './helpers/doc-talk';

afterEach(() => setUiLanguage('zh-CN'));

describe('a question about the add-in itself', () => {
  it.each([
    '我上周说过的话在哪里能找到？',
    '昨天我们聊到哪了？',
    '上次改了什么？',
    '以前的对话还在吗？',
    '怎么把常用的要求存下来？',
    '怎么换一个模型？',
    '模型在哪里设置？',
    '自动编辑是什么意思？',
    '这个插件能做什么？',
    '对话会保存吗？',
    '我说的话会发到哪里？',
    'Where can I find what we talked about last week?',
    'What did we change yesterday?',
    'Where are our earlier conversations?',
    'Can I save a request to use it again?',
    'Do you keep what I say?',
    'How do I switch to another model?',
    'What does Auto-edit do?',
    'What can this add-in do?',
    'Is my conversation stored anywhere?',
    'Where does my data go?',
  ])('is told from one about the file: %s', (words) => {
    expect(asksAboutApp(words)).toBe(true);
  });

  it.each([
    '上个月卖了多少？',
    '这份合同对甲方有什么风险？',
    '第三条和第五条有没有矛盾？',
    '合同总金额是多少？',
    '哪个模型的误差最小？',
    '客户提了什么要求？',
    'What did we sell last month?',
    'Which model has the lowest error?',
    'What does the customer request?',
    'Who said that?',
    'When are the goods delivered?',
    'How do sales compare with last year?',
    '数据来自哪里？',
    'Where does the data in table 2 come from?',
  ])('is not taken for one: %s', (words) => {
    expect(asksAboutApp(words)).toBe(false);
  });

  it('has its answer beside it, where a small model doesn’t overlook it', async () => {
    setUiLanguage('en');
    const { say, asked, sent } = talk(['# Terms']);
    await say('Where can I find what we talked about last week?', [
      { think: 'x', say: 'Under Conversation history.', changes: [] },
    ]);
    const title = 'ABOUT THIS ADD-IN, IF THE REQUEST IS ABOUT IT AND NOT ABOUT THE DOCUMENT';
    expect(asked[0]).toContain(`${title}\n${aboutApp('document')}`);
    expect(String(sent[0][0].content)).toContain(aboutApp('document'));
    await say('When are the goods delivered?', [
      { think: 'x', say: 'It isn’t said.', changes: [] },
    ]);
    expect(asked[1]).not.toContain('ABOUT THIS ADD-IN');
    // Something is to be done, and not to be known.
    await say('Say that we talked about it last week', [{ think: 'x', say: 'Done.', changes: [] }]);
    expect(asked[2]).not.toContain('ABOUT THIS ADD-IN');
  });

  it('names what is on the screen as it is written there', () => {
    expect(aboutApp('deck')).toContain('“历史对话”');
    setUiLanguage('en');
    expect(aboutApp('deck')).toContain('“Conversation history”');
    expect(aboutApp('deck')).not.toContain('Accept changes');
    expect(aboutApp('document')).toContain('“Accept changes”');
    expect(aboutApp('workbook')).toContain('selected cells');
  });
});
