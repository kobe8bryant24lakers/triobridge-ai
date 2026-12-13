import { describe, expect, it } from 'vitest';
import { chooseTask, isQuestion, targetLanguage } from '../src/core/intent';
import { assistantTasks, wordAskTask } from '../src/core/tasks';
import { DEMO_SOURCES, demoComplete } from '../src/office/demo';

describe('chooseTask picks a task from the request and what was read', () => {
  it.each([
    // host, text, selection, files, task, language
    ['word', '更正式一些', true, false, 'rewrite', undefined],
    ['word', 'Make it more formal', true, false, 'rewrite', undefined],
    ['word', '写一封项目进度邮件', false, false, 'generate', undefined],
    ['word', '翻译成日文', true, false, 'translate', '日语'],
    ['word', 'Translate into English', true, false, 'translate', '英语'],
    ['word', '译为法语', true, false, 'translate', '法语'],
    ['word', '总结一下', true, false, 'summarize', undefined],
    ['word', 'Summarize the key points', true, false, 'summarize', undefined],
    ['word', '把这段英文翻译成中文', true, false, 'translate', '简体中文'],
    ['word', 'Can you make it shorter?', true, false, 'rewrite', undefined],
    ['word', '能不能再短一点？', true, false, 'rewrite', undefined],
    ['word', '这段在说什么？', true, false, 'ask', undefined],
    // A polite opening asks for a change, unless what follows asks for an answer.
    ['word', '请问这段在说什么？', true, false, 'ask', undefined],
    ['word', 'Can you tell me what changed?', true, false, 'ask', undefined],
    ['word', '能不能解释一下这段？', true, false, 'ask', undefined],
    ['word', 'Please, what is the main point', true, false, 'ask', undefined],
    ['word', '请更正式一些', true, false, 'rewrite', undefined],
    ['word', 'What does this mean', true, false, 'ask', undefined],
    ['word', '为什么响应时间缩短了', false, false, 'ask', undefined],
    ['word', '写一份项目验收报告', false, false, 'report', undefined],
    ['word', 'Write a project report', false, false, 'report', undefined],
    ['word', '整理成文档', false, true, 'report', undefined],
    ['excel', '这个公式是什么意思', true, false, 'explain', undefined],
    ['excel', 'Explain this formula', true, false, 'explain', undefined],
    ['excel', '用公式算毛利率', false, false, 'formula', undefined],
    ['excel', '做一个项目进度表', false, false, 'table', undefined],
    ['excel', 'Create a tracker for tasks', false, false, 'table', undefined],
    ['excel', '分析一下趋势', true, false, 'analyze', undefined],
    ['excel', 'Any anomalies in this data?', true, false, 'analyze', undefined],
    ['excel', '哪个区域合计最高？', true, false, 'ask', undefined],
    ['excel', '请问哪个区域合计最高？', true, false, 'ask', undefined],
    ['excel', '计算每个区域的合计', false, false, 'formula', undefined],
    ['excel', 'Calculate the margin for each row', false, false, 'formula', undefined],
    ['excel', 'Which region grew fastest', true, false, 'ask', undefined],
    ['excel', '看看', true, false, 'ask', undefined],
  ] as const)('%s: %s → %s', (host, text, selection, files, task, language) => {
    const choice = chooseTask(host, text, { selection, files, source: '本季度团队' });
    expect(choice.taskId).toBe(task);
    expect(choice.language).toBe(language);
    expect(choice.reason).toBeTruthy();
  });
});

describe('targetLanguage', () => {
  it('reads the language the request names', () => {
    expect(targetLanguage('翻译成英文', '')).toBe('英语');
    expect(targetLanguage('译成繁体', 'x')).toBe('繁体中文');
    expect(targetLanguage('translate to Korean', 'x')).toBe('韩语');
    expect(targetLanguage('翻成德语', 'x')).toBe('德语');
    expect(targetLanguage('into Spanish please', 'x')).toBe('西班牙语');
    expect(targetLanguage('translate to Chinese', 'This quarter')).toBe('简体中文');
  });

  it('without a named language, turns Chinese into English and anything else into Chinese', () => {
    expect(targetLanguage('翻译一下', '本季度团队')).toBe('英语');
    expect(targetLanguage('translate', 'This quarter')).toBe('简体中文');
  });
});

describe('isQuestion', () => {
  it.each([
    ['哪个区域最高？', true],
    ['Which one is highest?', true],
    ['what changed', true],
    ['如何改进', true],
    ['更正式一些', false],
    ['Make it shorter', false],
    ['请问这是什么意思', true],
    ['Could you explain this?', true],
    ['Can you make it shorter?', false],
    ['能不能再短一点？', false],
  ])('%s → %s', (text, expected) => expect(isQuestion(text)).toBe(expected));
});

describe('the assistant task lists', () => {
  it('adds Ask to Word and keeps Excel as it is', () => {
    expect(assistantTasks('word').map((task) => task.id)).toEqual([
      'rewrite',
      'summarize',
      'translate',
      'generate',
      'report',
      'ask',
    ]);
    expect(assistantTasks('excel').map((task) => task.id)).toEqual([
      'formula',
      'explain',
      'ask',
      'analyze',
      'table',
    ]);
  });

  it('Word Ask needs a question but no selection, and answers in text', () => {
    const ask = wordAskTask();
    expect(ask).toMatchObject({
      id: 'ask',
      label: '提问',
      needsSource: false,
      needsInstruction: true,
      output: 'text',
    });
    expect(ask.instruction).toContain('不要声称读取了文档');
  });

  it('the demo answers a Word question about its sample, not with Excel figures', async () => {
    const answer = await demoComplete(
      wordAskTask(),
      DEMO_SOURCES.word,
      '重点是什么？',
      new AbortController().signal,
      'basic',
      'word',
    );
    expect(answer).toContain('24');
    expect(answer).toContain('8');
    expect(answer).not.toContain('华东');
  });
});
