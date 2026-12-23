import { describe, expect, it } from 'vitest';
import {
  chooseTask,
  isQuestion,
  redesignCount,
  slideCount,
  slideScope,
  slidesToRedesign,
  targetLanguage,
} from '../src/core/intent';
import { askTask, assistantTasks, chatTask, isAnswer } from '../src/core/tasks';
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

describe('PowerPoint', () => {
  const route = (text: string, files = false) =>
    chooseTask('powerpoint', text, { selection: false, files });

  it.each([
    '做一份季度经营汇报 PPT，10 页',
    '帮我做一套产品发布会演示',
    '生成 8 页幻灯片介绍新产品',
    '制作一个培训课件',
    'make a 10-slide deck about Q3 results',
    'Create a presentation for the board',
    'build slides about our roadmap',
    'make me a deck on hiring',
    'make a deck with an agenda slide',
    '做一份带图表的 5 页 PPT',
    '做一份 5 页的汇报，把营收 10、12、15 做成表格',
  ])('routes deck requests to deck: %s', (text) => {
    expect(route(text)).toMatchObject({ taskId: 'deck', reason: 'deck' });
  });

  it.each([
    'make all slides shorter',
    'make the slides consistent',
    '这页幻灯片做得更紧凑',
    '把所有幻灯片的字体统一',
    'make slide 3 shorter',
    '更简洁',
    '背景换成深蓝',
    '把标题改成“今年的目标是什么？”',
    '请把标题改短一点？',
    '把标题改成“增长了多少”',
    '润色第 2 页的文字',
    '把表格的字放大',
    'make the table text bigger',
    '把图片换成浅色背景',
    '把图标做得小一点',
  ])('routes slide edits that mention slides to slides: %s', (text) => {
    expect(route(text)).toMatchObject({ taskId: 'slides', reason: 'default' });
  });

  it.each([
    ['用柱状图展示各区域销售额', 'chart'],
    // 柱形图 is what the chart builder and Office call a column chart.
    ['把这些数据做成柱形图', 'chart'],
    ['Plot revenue by month', 'chart'],
    ['把 Q1 10、Q2 12、Q3 15 画成图', 'chart'],
    ['给这组数字画个图', 'chart'],
    ['把这一页的数字可视化', 'chart'],
    ['Visualize these numbers', 'chart'],
    // A table slide comes from the same card.
    ['把三个方案的价格和周期做成表格', 'chart'],
    ['整理成一张表格', 'chart'],
    ['Make a table of the three plans', 'chart'],
    ['Put these numbers in a table', 'chart'],
    ['生成一份项目复盘的演示大纲', 'outline'],
    ['写一个提纲', 'outline'],
    ['Outline a talk on onboarding', 'outline'],
    ['write an agenda for Monday', 'outline'],
    ['整理成要点', 'organize'],
    ['Turn this into bullet points', 'organize'],
    ['润色这段文案', 'rewrite'],
    ['Polish this paragraph', 'rewrite'],
  ])('routes charts, outlines, key points and text rewrites: %s → %s', (text, task) => {
    expect(route(text).taskId).toBe(task);
  });

  it('routes to deck when files are attached', () => {
    expect(route('季度经营汇报', true)).toEqual({ taskId: 'deck', reason: 'files' });
  });

  it.each([
    '重做这一页',
    '把这页重做一下',
    '重做第 4 页',
    '重做第 3、5 页，用图表说话',
    '重新设计选中的页',
    '重新设计选中的两页',
    '这页帮我重新排版',
    '重做这张幻灯片',
    '重做幻灯片',
    '重新设计一下',
    '把这页拆成两页',
    '这一页分成 3 页',
    '这页换个版式',
    '换一种布局试试',
    '把这页做成数据看板',
    '改成仪表盘',
    '做一个销售看板',
    '这一页太挤了',
    '这页内容有点满，帮我理一下',
    '重做这页，能更好看吗？',
    'redesign this slide',
    'Redo slide 4',
    'rebuild the selected slides',
    'redesign this',
    'Please redesign slides 2–3 with charts',
    'split this slide into two',
    'break this slide up into 3 slides',
    'turn this slide into a dashboard',
    'make this slide a sales dashboard',
    'try a different layout for this slide',
    'this slide is too crowded',
    '帮我重做一下这个页面',
    '把这页的内容重新排版',
    '把这一页的内容拆到两页',
    '把内容分两页',
    '让这页不那么挤',
    '给这页加上卡片和柱形图',
    '把数字做成卡片',
    '把关键数字放到卡片上',
    '用三张卡片展示这些数字',
    'redesign it with cards and a column chart',
    'add cards and a column chart to this slide',
    'make this slide less crowded',
    '用新版式重做',
    '用另一种版式',
    '试试别的布局',
    '页面重新设计一下',
    '重新设计页面',
    '重新生成这一页',
    'Redesign with new layouts',
    'new layout please',
    'Regenerate this slide',
    'remake this as a timeline',
    'redo this one with a chart',
    'put the figures into cards',
    'add a row of KPI cards on top',
  ])('routes a slide to be made again to redesign: %s', (text) => {
    expect(route(text)).toEqual({ taskId: 'redesign', reason: 'redesign' });
    // Files attached are its sources, not a deck to make.
    expect(route(text, true).taskId).toBe('redesign');
  });

  it.each([
    // A new deck.
    ['重做一份 PPT', 'deck'],
    ['重做一份 8 页的季度汇报', 'deck'],
    ['重新做 10 页幻灯片介绍新产品', 'deck'],
    ['做一份 PPT，分成 5 页', 'deck'],
    ['make a deck about our sales dashboard', 'deck'],
    // A chart of what is on the slide.
    ['重做图表', 'chart'],
    ['重做这页的图表', 'chart'],
    ['把这页重新做成柱形图', 'chart'],
    ['redo the chart on this slide', 'chart'],
    // A change to a part of it.
    ['重做这页的标题', 'slides'],
    ['把这页标题重新设计一下', 'slides'],
    ['把看板的标题改短', 'slides'],
    ['把正文拆成两栏', 'slides'],
    ['调整版式，左右对齐', 'slides'],
    ['美化这一页', 'slides'],
    ['标题太挤，字距调大', 'slides'],
    ['redo the title of this slide', 'slides'],
    ['redo the slide title', 'slides'],
    ['make the dashboard title shorter', 'slides'],
    ['split the body into two columns', 'slides'],
    ['把第一部分 3 页的标题改短', 'slides'],
    ['把卡片的颜色改成蓝色', 'slides'],
    ['改一下卡片的颜色', 'slides'],
    ['放大卡片', 'slides'],
    ['加大卡片间距', 'slides'],
    ['加粗卡片标题', 'slides'],
    ['把这组数据分成三张图', 'slides'],
    ['优化这一页的布局', 'slides'],
    ['redo this column chart', 'chart'],
    ['remake this as a column chart', 'chart'],
    ['重做这张图表', 'chart'],
    ['重做这页图表', 'chart'],
    ['重做页面标题', 'slides'],
    ['重做页面的标题', 'slides'],
    ['重做第 3 页标题', 'slides'],
    ['重新设计页面配色', 'slides'],
    ['重做页脚', 'slides'],
    ['重新设计页眉', 'slides'],
    ['重做页码', 'slides'],
    ['redesign the page numbers', 'slides'],
    ['redo this paragraph', 'slides'],
    ['rework this sentence', 'slides'],
    ['rebuild this list', 'slides'],
    // The order of the slides.
    ['重排页面顺序', 'slides'],
    ['重排幻灯片顺序', 'slides'],
    // Every slide there is, not the selected ones.
    ['重新设计整个演示稿', 'slides'],
    ['重做所有页', 'slides'],
    ['Redesign all slides', 'slides'],
    ['redesign every slide', 'slides'],
    ['Rebuild this deck in blue', 'slides'],
    ['redesign this presentation', 'slides'],
    // Cards of another kind.
    ['Add a slide about credit cards', 'slides'],
    ['Add a business card at the bottom', 'slides'],
    ['add a thank-you card slide', 'slides'],
    ['加一页介绍会员卡片', 'slides'],
    // Advice.
    ['为什么这页看起来太挤？', 'ask'],
    ['怎么重新设计这一页？', 'ask'],
    ['how would you redesign this slide?', 'ask'],
    ['怎么拆分预算？', 'ask'],
  ])('leaves other work where it was: %s → %s', (text, task) => {
    expect(route(text).taskId).toBe(task);
  });

  it.each([
    ['重做第 4 页', [4]],
    ['把第四页重做一下', [4]],
    ['重做第 3、5 页', [3, 5]],
    ['重做第 2–4 页', [2, 3, 4]],
    ['重做第二到第四页', [2, 3, 4]],
    ['重做第二页到第四页', [2, 3, 4]],
    ['第 12 页', [12]],
    ['第 5 页重新设计成看板', [5]],
    ['第三页太挤了', [3]],
    ['把第 2 页和第 4 页重做', [2, 4]],
    ['Redo slide 4', [4]],
    ['redesign slides 2-4 and 6', [2, 3, 4, 6]],
    ['split slide 3 into two', [3]],
    ['重做这一页', []],
    ['把这页拆成 3 页', []],
    ['split this slide into 3 slides', []],
    // These name the new slides, not one to read.
    ['把这页拆成两页，第 2 页放图表', []],
    ['第一页放指标，第二页放图表', []],
    ['把第 4 页拆成两页，第 2 页放图表', [4]],
  ])('reads which slides to make again: %s → %j', (text, slides) => {
    expect(slidesToRedesign(text)).toEqual(slides);
  });

  it.each([
    ['把这页拆成两页', 2],
    ['这一页分成 3 页', 3],
    ['重做成一页', 1],
    ['压缩到一页', 1],
    ['重做这一页，还是一页', 1],
    ['split this slide into two', 2],
    ['split this slide into three slides', 3],
    ['redo it as one slide', 1],
    ['keep it on a single slide', 1],
    ['重做这一页', undefined],
    ['重做第 4 页', undefined],
    ['这页拆成几页', undefined],
    ['拆成两三页', undefined],
    ['把正文拆成两栏', undefined],
    ['split the body into two columns', undefined],
    ['redesign this slide', undefined],
  ])('reads how many slides to make of it: %s → %s', (text, count) => {
    expect(redesignCount(text)).toBe(count);
  });

  it.each([
    '这页讲清楚了吗？',
    '当前页的标题是什么？共有多少人次报名、多少人次到场？请只回答原文标题和两个人数。',
    '当前页的标题是什么',
    '这页的报名人数是多少。只回答数字。',
    'Attendance on this slide? Answer with a number.',
    '这份 PPT 还缺什么？',
    '怎样让这页更有说服力？',
    '为什么这页看起来很乱？',
    'how can I improve this slide?',
    "what's missing from this deck?",
    'Is the story clear?',
  ])('answers questions: %s', (text) => {
    expect(route(text)).toEqual({ taskId: 'ask', reason: 'question' });
  });

  it.each([
    ['能帮我做一份季度汇报 PPT 吗？', 'deck'],
    ['这页的要点是什么？', 'organize'],
    ['能帮我把这段改写得更正式吗？', 'rewrite'],
  ])('job words win over a question: %s → %s', (text, task) => {
    expect(route(text).taskId).toBe(task);
  });

  it('a question with files attached still makes a deck', () => {
    expect(route('这些资料讲了什么？', true)).toEqual({ taskId: 'deck', reason: 'files' });
  });

  it("requests that aren't questions still change the selected slides", () => {
    expect(route('标题改短一点')).toEqual({ taskId: 'slides', reason: 'default' });
  });

  it.each([
    ['做 10 页', 10],
    ['十二页', 12],
    ['两页', 2],
    ['二十页', 20],
    ['10 张幻灯片', 10],
    ['a 10-slide deck', 10],
    ['five slides', 5],
    ['a 6-page deck', 6],
    ['第 3 页改短一点', 8],
    ['make slides 2–4 shorter', 8],
    ['做一份 PPT，每一页都要有图表', 8],
    ['加三张图', 8],
    ['30 页', 20],
    ['1 页', 2],
    ['季度经营汇报', 8],
  ])('reads the page count: %s → %d', (text, count) => {
    expect(slideCount(text)).toBe(count);
  });

  it.each([
    ['整份统一字体', 'all'],
    ['Use one font on every slide', 'all'],
    ['第 3 页改短一点', 'all'],
    ['make slides 2–4 shorter', 'all'],
    ['the whole deck', 'all'],
    ['重新设计整个 PPT', 'all'],
    ['整个文稿换成蓝色', 'all'],
    ['更简洁', 'selected'],
    ['make this slide shorter', 'selected'],
  ])('reads the scope: %s → %s', (text, scope) => {
    expect(slideScope(text)).toBe(scope);
  });
});

// Chat's three suggestions, as typed into the box with nothing selected. Auto doesn't take
// them all as questions, which is why they live behind the 对话… starter (phase 3).
describe("Chat's suggestions, typed into the box", () => {
  it.each([
    // text, Word, Excel, PowerPoint
    ['这个插件怎么用？请介绍主要功能和操作步骤。', 'generate', 'ask', 'slides'],
    ['How do I use this add-in? Explain its main features and steps.', 'ask', 'explain', 'ask'],
    ['帮我梳理一份 PPT 的思路，先问我主题、听众和希望达到的目标。', 'generate', 'ask', 'slides'],
    [
      'Help me plan a presentation. Start by asking about the topic, audience, and goal.',
      'generate',
      'ask',
      'slides',
    ],
    ['怎样把一个复杂的问题拆解成可执行的步骤？', 'ask', 'ask', 'ask'],
    ['How can I break a complex problem into actionable steps?', 'ask', 'ask', 'ask'],
  ] as const)('%s → Word %s, Excel %s, PowerPoint %s', (text, word, excel, powerpoint) => {
    const context = { selection: false, files: false };
    expect(chooseTask('word', text, context).taskId).toBe(word);
    expect(chooseTask('excel', text, context).taskId).toBe(excel);
    expect(chooseTask('powerpoint', text, context).taskId).toBe(powerpoint);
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
  it("adds Ask to Word and PowerPoint, and Excel's Ask takes any question", () => {
    expect(assistantTasks('word').map((task) => task.id)).toEqual([
      'rewrite',
      'summarize',
      'translate',
      'generate',
      'report',
      'ask',
      'chat',
    ]);
    expect(assistantTasks('excel').map((task) => task.id)).toEqual([
      'formula',
      'explain',
      'ask',
      'analyze',
      'table',
      'chat',
    ]);
    expect(assistantTasks('powerpoint').map((task) => task.id)).toEqual([
      'outline',
      'rewrite',
      'organize',
      'ask',
      'chat',
    ]);
    const excelAsk = assistantTasks('excel').find((task) => task.id === 'ask')!;
    expect(excelAsk).toMatchObject({ label: '提问', needsSource: false, output: 'text' });
    // Only the label and description change: the table prompt stays as tuned.
    expect(excelAsk.instruction).toContain('只根据给定表格回答');
    expect(excelAsk.description).toBe('针对选中的数据提问，或问任何问题。');
  });

  it('Chat answers like Ask, under its own name, and ends every list', () => {
    expect(chatTask()).toEqual({
      ...askTask(),
      id: 'chat',
      label: '对话',
      description: '不读取文档，直接回答',
    });
    for (const host of ['word', 'excel', 'powerpoint'] as const)
      expect(assistantTasks(host).slice(-1)).toEqual([chatTask()]);
  });

  it('an answer is an Ask or a Chat result', () => {
    expect(isAnswer({ id: 'ask' })).toBe(true);
    expect(isAnswer({ id: 'chat' })).toBe(true);
    expect(isAnswer({ id: 'rewrite' })).toBe(false);
    expect(isAnswer({ id: 'explain' })).toBe(false);
  });

  it('Ask needs a question but no selection, and answers in text', () => {
    const ask = askTask();
    expect(ask).toMatchObject({
      id: 'ask',
      label: '提问',
      needsSource: false,
      needsInstruction: true,
      output: 'text',
    });
    expect(ask.instruction).toContain('不要声称读取了文档');
  });

  it('the demo answers PowerPoint questions about its slides, and general questions with a sample', async () => {
    const signal = new AbortController().signal;
    const slides = await demoComplete(
      askTask(),
      DEMO_SOURCES.powerpoint,
      '这页讲清楚了吗？',
      signal,
      'basic',
      'powerpoint',
    );
    expect(slides).not.toContain('华东');
    expect(slides).toContain('未调用 AI');
    const general = await demoComplete(askTask(), '', '这个插件怎么用？', signal, 'basic', 'word');
    expect(general).toContain('这是演示模型的固定回答，未调用 AI');
    expect(general).not.toContain('24 小时');
  });

  it('the demo answers a Word question about its sample, not with Excel figures', async () => {
    const answer = await demoComplete(
      askTask(),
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
