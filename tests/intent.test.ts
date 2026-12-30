import { describe, expect, it } from 'vitest';
import {
  agreement,
  chooseTask,
  asksForDeck,
  asksForLooks,
  asksForPicture,
  asksNothing,
  asksOfBook,
  asksOfText,
  asksOnly,
  asksToDropSlides,
  isQuestion,
  mayGoBack,
  movesBeside,
  redesignCount,
  slideCount,
  slidesAlone,
  slideScope,
  slidesNamed,
  slidesTitled,
  slidesToRedesign,
  slidesWanted,
  speaksOfNumbers,
  targetLanguage,
  undoAsked,
  undoesMore,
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

describe('the words of a PowerPoint request', () => {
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
    // text, Word, Excel
    ['这个插件怎么用？请介绍主要功能和操作步骤。', 'generate', 'ask'],
    ['How do I use this add-in? Explain its main features and steps.', 'ask', 'explain'],
    ['帮我梳理一份 PPT 的思路，先问我主题、听众和希望达到的目标。', 'generate', 'ask'],
    [
      'Help me plan a presentation. Start by asking about the topic, audience, and goal.',
      'generate',
      'ask',
    ],
    ['怎样把一个复杂的问题拆解成可执行的步骤？', 'ask', 'ask'],
    ['How can I break a complex problem into actionable steps?', 'ask', 'ask'],
  ] as const)('%s → Word %s, Excel %s', (text, word, excel) => {
    const context = { selection: false, files: false };
    expect(chooseTask('word', text, context).taskId).toBe(word);
    expect(chooseTask('excel', text, context).taskId).toBe(excel);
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

describe('slidesTitled', () => {
  const zh = ['第三季度经营汇报', '季度数据', '存在的问题', '下一步计划', '谢谢'];
  const en = [
    'Coffee House',
    'Revenue grew from 10 to 15 million',
    'Costs',
    'Stores and Team',
    'Next',
  ];
  it.each([
    ['季度数据那页做成表格', zh, [2]],
    ['把存在的问题这一页拆成两页', zh, [3]],
    ['“下一步计划”那页太空', zh, [4]],
    ['标题为“谢谢”的页删掉', zh, [5]],
    ['Make the revenue slide more visual', en, [2]],
    ['Move the team slide to the end', en, [4]],
    ['Put the slide about costs first', en, [3]],
    ['The "Stores and Team" slide is too full', en, [4]],
    // Not a slide of the deck, or more than one could be meant.
    ['问题那页', ['问题一', '问题二'], []],
    ['Show the next steps', en, []],
    ['The last slide is empty', en, []],
    ['加一页存在的问题', zh, []],
    ['这一页太挤了', zh, []],
  ])('%s', (text, titles, expected) => expect(slidesTitled(text, titles)).toEqual(expected));
});

describe('slidesNamed', () => {
  it('knows them by number', () => {
    expect(slidesNamed('把第 5 到 8 页改得更精炼', 12)).toEqual([5, 6, 7, 8]);
    expect(slidesNamed('shorten slides 2-4 and slide 9', 12)).toEqual([2, 3, 4, 9]);
    expect(slidesNamed('第3页和第 7 页', 5)).toEqual([3]);
    expect(slidesNamed('add 3 slides about 2026', 12)).toEqual([]);
    expect(slidesNamed('第 2、3、5 页字大一点', 12)).toEqual([2, 3, 5]);
    expect(slidesNamed('第 3 页第 2 段', 12)).toEqual([3]);
  });

  it('and in words', () => {
    expect(slidesNamed('把第二页和第三页换个位置', 12)).toEqual([2, 3]);
    expect(slidesNamed('第二到五页，还有第十二页', 12)).toEqual([2, 3, 4, 5, 12]);
    expect(slidesNamed('最后一页加上电话', 9)).toEqual([9]);
    expect(slidesNamed('倒数第二页太空', 9)).toEqual([8]);
    expect(slidesNamed('the second slide and the last slide', 9)).toEqual([2, 9]);
    expect(slidesNamed('在最后加一页', 9)).toEqual([]);
    expect(slidesNamed('第一点和第二点合并', 9)).toEqual([]);
  });
});

describe('asksOnly', () => {
  it.each([
    ['这份稿子主要想说什么？', true],
    ['哪几页没有讲清楚', true],
    ['第 3 页的数字对吗？', true],
    ['What is this deck about?', true],
    ['Should the title be shorter?', true],
    ['Do slides 3 and 4 say the same?', true],
    // Wishes put as questions, and orders that begin like one.
    ['标题能短一点吗？', false],
    ['第 2 页可以换成图表吗？', false],
    ['能不能把第 3 页拆成两页？', false],
    ['Can the title be shorter?', false],
    ['Could slide 2 have a chart?', false],
    ['Can you make it shorter?', false],
    ['Do the same on slide 3', false],
    ['Do it', false],
    ['把标题改成“为什么现在开店？”', false],
    ['Improve this deck', false],
    // To check something is to say what is found.
    ['检查这份演示稿，有没有前后矛盾或没讲清楚的地方', true],
    ['帮我检查一下成本数字', true],
    ['看看第 3 页有没有错别字，先不要改', true],
    ['总结一下这份稿子', true],
    ['Check the numbers on slide 3', true],
    ['Please review this deck', true],
    ['Summarize this deck', true],
    ['检查错别字并改正', false],
    ['看看第 3 页，太挤了', false],
    ['看看第 3 页能不能换成图表', false],
    ['总结第 2 到 5 页，加一页放在最后', false],
    ['Review slide 3 and fix the typos', false],
    ['Summarize this deck on one slide', false],
    // To want to know something is to ask it.
    ['我想知道哪几页讲的是同一件事', true],
    ['I just want to know which slide has the costs', true],
    ['I want to know which slides are too full, and fix them', false],
  ])('%s → %s', (text, expected) => expect(asksOnly(text)).toBe(expected));
});

describe('asksOfBook', () => {
  it.each([
    ['Compare trends across the three tabs.', true],
    ['对比三个月的销售', true],
    ['比较一下各门店的成本', true],
    ['分析一下这张表', true],
    ['Analyze this data', true],
    ['哪个区域卖得最好？', true],
    ['总结一下这张表说明了什么', true],
    // What is to be made or put somewhere is a change.
    ['Compare the three tabs on a new sheet', false],
    ['Compare plan and actual in a chart', false],
    ['对比三个月的销售，画张图', false],
    ['把三个月的对比做成表', false],
    ['Summarize sales by region', false],
    ['Summarize this by department and month', false],
    ['按部门总结一下费用', false],
    ['按部门汇总', false],
    ['Calculate the margin for each row', false],
    ['加一列毛利率', false],
    ['不要条件格式，我只想看哪个月亏了', true],
    ['我想看每个部门花了多少', true],
    ['No colors, I just want to see which month lost money', true],
    ['我想看每个部门花了多少，放到新工作表', false],
    ['I want to see how much each region sold in a chart', false],
    ['I want to see which orders are late, highlight them', false],
    ['我想看哪些订单还没付款，标成红色', false],
    // Something is to be done with the answer.
    ['How many orders were placed in March? Put that below it', false],
    ['Why is B145 an error? Fix it.', false],
    ['Which orders are late, highlight them', false],
    ['What is the total? Could you write it in H1?', false],
    ['3 月有多少单？写在表格下面', false],
    ['哪些订单还没付款？把它们标成红色', false],
    ['哪些订单还没付款，标成红色', false],
    ['这里为什么报错？修好它。', false],
    // Or it is another question, or nothing is to change.
    ['Why is B145 an error? Don’t change anything yet.', true],
    ['What does C2 do? Is it right?', true],
    ['哪个区域卖得最好，做得怎么样？', true],
    ['哪里算错了？改了会怎么样？', true],
    ['这一格为什么报错？先别改', true],
    ['标红的是哪些？', true],
    // A wish with a question at its end.
    ['加一列毛利率，可以吗？', false],
    ['Add a margin column, ok?', false],
  ])('%s → %s', (text, expected) => expect(asksOfBook(text)).toBe(expected));
});

describe('agreement', () => {
  it.each([
    ['好', 'yes'],
    ['好的', 'yes'],
    ['好的，就这样改吧。', 'yes'],
    ['可以', 'yes'],
    ['嗯，改吧', 'yes'],
    ['应用', 'yes'],
    ['全部应用', 'yes'],
    ['请应用这些改动，谢谢！', 'yes'],
    ['没问题，按这个来', 'yes'],
    ['确定要改', 'yes'],
    ['改', 'yes'],
    ['继续', 'yes'],
    ['Yes', 'yes'],
    ['yes, please!', 'yes'],
    ['OK, go ahead', 'yes'],
    ['Apply them all', 'yes'],
    ['Looks good, do it', 'yes'],
    ['不用了', 'no'],
    ['算了，不改了', 'no'],
    ['先不改', 'no'],
    ['取消', 'no'],
    ['No', 'no'],
    ['no, thanks', 'no'],
    ['Never mind', 'no'],
    ['Leave it as it is', 'no'],
    // More is wanted, or something else.
    ['好的，标题再改成蓝色', undefined],
    ['可以换成图表吗？', undefined],
    ['好看一点', undefined],
    ['谢谢', undefined],
    ['行距大一点', undefined],
    ['应用第一项', undefined],
    ['只应用第 2 页', undefined],
    ['不要蓝色', undefined],
    ['不对，还是分开吧', undefined],
    ['Yes, but in blue', undefined],
    ['Apply the first one', undefined],
    ['No, make it red', undefined],
    ['OK?', undefined],
    ['', undefined],
  ])('%s → %s', (text, expected) => expect(agreement(text)).toBe(expected));
});

describe('asksNothing', () => {
  it.each([
    ['谢谢', true],
    ['好的，谢谢！', true],
    ['很好，辛苦了', true],
    ['就这些，没有别的了', true],
    ['太棒了', true],
    ['Thanks, that is all', true],
    ['Great, thank you!', true],
    ['Perfect. That’s it for today.', true],
    // It may agree to something, or there is more.
    ['好的', false],
    ['OK', false],
    ['谢谢，第 3 页也这样改', false],
    ['Great, now slide 4', false],
    ['加一页谢谢', false],
    ['Add a thank you slide', false],
  ])('%s → %s', (text, expected) => expect(asksNothing(text)).toBe(expected));
});

describe('asksForPicture', () => {
  it.each([
    ['右上角放上我们的 logo', true],
    ['第 3 页加一张图片', true],
    ['给每一步配个图标', true],
    ['Put our logo in the top right corner', true],
    ['Add a photo of the café to slide 2', true],
    ['去掉第 2 页的图片', false],
    ['第 3 页加一张柱状图', false],
    ['把图片放大', false],
    ['Make the logo smaller', false],
    ['Add a slide about our new logo', false],
  ])('%s → %s', (text, expected) => expect(asksForPicture(text)).toBe(expected));
});

describe('speaksOfNumbers', () => {
  it.each([
    ['每页右下角加上页码', true],
    ['封面不要页码', true],
    ['给每页编号', true],
    ['Number the slides at the bottom right', true],
    ['No page number on the cover', true],
    ['Make the slide numbers bigger', true],
    ['Number all the slides', true],
    ['给这三点编号', false],
    ['Number the steps on slide 4', false],
    ['在第 4 页后面加一页，讲外卖包装怎么换', false],
    ['把数字突出出来', false],
    ['Add a slide on opening hours after slide 5', false],
    ['Write them as “2 of 10”', false],
  ])('%s → %s', (text, expected) => expect(speaksOfNumbers(text)).toBe(expected));
});

describe('asksToDropSlides', () => {
  it.each([
    ['删掉第 3 页', true],
    ['把最后一页删掉', true],
    ['把第 2 页和第 5 页都删了吧', true],
    ['第 3 页太空了，删掉吧', true],
    ['不要第 4 页', true],
    ['删掉刚加的那页', true],
    ['把没有内容的页去掉', true],
    ['去掉多余的幻灯片', true],
    ['用一页新的替换第 3 页', true],
    ['把它删掉', true],
    ['Delete slide 4', true],
    ['Drop slides 2-4', true],
    ['Remove the last slide', true],
    ['Delete the slide you just added', true],
    ['Get rid of the empty slides', true],
    ['Delete it', true],
    ['Replace slide 3 with a chart', true],
    ['Delete everything after slide 5', true],
    ['Drop the rest', true],
    ['第 1 到 3 页留下，其余删掉', true],
    // It is about something on a slide.
    ['第 1 页的副标题删掉', false],
    ['删掉第 2 页的图片', false],
    ['删除第 3 页最后一句话', false],
    ['去掉标题里的句号', false],
    ['把 logo 去掉', false],
    ['第 3 页不要蓝色', false],
    ['删掉重复的内容', false],
    ['Delete the subtitle on slide 1', false],
    ['Remove the picture from this slide', false],
    ['Drop the last sentence on slide 3', false],
    ['Delete the slide titles', false],
    ['Delete everything on slide 3', false],
    ['Remove the slide’s background', false],
    ['Replace the title on slide 3', false],
    // Nothing is to go.
    ['优化第 3 页', false],
    ['Improve this deck', false],
  ])('%s → %s', (text, expected) => expect(asksToDropSlides(text)).toBe(expected));
});

describe('movesBeside', () => {
  it.each([
    ['Move the risks slide before the stores', ['the risks slide', 'the stores', true]],
    ['Put slide 6 right after slide 2.', ['slide 6', 'slide 2', false]],
    ['Bring the team slide in front of the cover', ['the team slide', 'the cover', true]],
    ['把风险那页移到门店前面', ['风险那页', '门店', true]],
    ['把第 6 页放到第 2 页后面', ['第 6 页', '第 2 页', false]],
    ['第 5 页挪到第 3 页之前', ['第 5 页', '第 3 页', true]],
    ['Move slide 6 to the end', undefined],
    ['在第 2 页后面加一页', undefined],
    ['Put a page number after the title', ['a page number', 'the title', false]],
    ['Shorten slide 3 before the meeting', undefined],
  ])('%s → %s', (text, expected) => {
    const found = movesBeside(text);
    expect(found && [found.what, found.to, found.before]).toEqual(expected);
  });
});

describe('slidesAlone', () => {
  it.each([
    ['在第 4 页后面加一页，讲外卖包装怎么换', 'new'],
    ['最后加一页总结', 'new'],
    ['再加两页，分别讲成本和风险', 'new'],
    ['在封面后面插入目录页', 'new'],
    ['前面加个封面', 'new'],
    ['加一张幻灯片讲团队', 'new'],
    ['Add a slide on opening hours after the stores slide', 'new'],
    ['Add two more slides about costs', 'new'],
    ['Insert an agenda after the cover', 'new'],
    ['Please add another short slide with the next steps', 'new'],
    ['第 5 页删掉', 'gone'],
    ['删掉最后两页', 'gone'],
    ['Delete the slide on opening hours', 'gone'],
    ['Remove slides 3 and 5', 'gone'],
    // Something else is asked for, too, or only on a slide that is there.
    ['加一页讲风险，并把第 3 页缩短', undefined],
    ['把第 5 页拆成两页', undefined],
    ['加一页总结，其他页统一字号', undefined],
    ['第 5 页删掉，内容合并到第 4 页', undefined],
    ['用一页新的替换第 3 页', undefined],
    ['加上页码', undefined],
    ['每页右下角加上页码', undefined],
    ['第 2 页加一张图', undefined],
    ['在第 3 页加一行小字', undefined],
    ['给每一页加标题', undefined],
    ['Add a slide on risks and shorten slide 3', undefined],
    ['Add a note to the last slide', undefined],
    ['Add a chart to slide 3', undefined],
    ['Add a line to every slide', undefined],
    ['Delete slide 2 and shorten the others', undefined],
    ['Replace slide 3 with a chart', undefined],
    ['Delete the subtitle on slide 1', undefined],
  ])('%s → %s', (text, expected) => expect(slidesAlone(text)).toBe(expected));
});

describe('slidesWanted', () => {
  it.each([
    ['减到 5 页', { most: 5, least: 5 }],
    ['把整份压缩成六页', { most: 6, least: 6 }],
    ['控制在 8 页以内', { most: 8 }],
    ['不超过十页', { most: 10 }],
    ['Cut the deck down to five slides', { most: 5, least: 5 }],
    ['Shorten it to 7 slides', { most: 7, least: 7 }],
    ['No more than 8 slides, please', { most: 8 }],
    // It is about some of the slides, a new one, or none in particular.
    ['把第 4 页拆成两页', undefined],
    ['Put slides 5 to 8 on two slides', undefined],
    ['总结成一页', undefined],
    ['加两页', undefined],
    ['精简一下', undefined],
  ])('%s → %j', (text, expected) => expect(slidesWanted(text)).toEqual(expected));
});

describe('undoAsked', () => {
  it.each([
    ['撤销', 1],
    ['撤销刚才的改动', 1],
    ['改回去吧', 1],
    ['还原', 1],
    ['Undo', 1],
    ['Undo that.', 1],
    ['undo the last change', 1],
    ['Put it back', 1],
    ['撤销前两次', 2],
    ['撤销前 3 次的改动', 3],
    ['Undo the last two changes', 2],
    ['全部撤销', Infinity],
    ['Undo everything', Infinity],
    // There is more to it, or it is about something else.
    ['撤销，标题再改短一点', undefined],
    ['标题改回原来的', undefined],
    ['Undo the title only', undefined],
    ['Undo that, five was too few', undefined],
    ['不对，还是分开吧', undefined],
    ['怎么撤销？', undefined],
  ])('%s → %s', (text, expected) => expect(undoAsked(text)).toBe(expected));
});

describe('undoesMore', () => {
  it.each([
    ['撤销', false],
    ['改回去', false],
    ['Undo that, five was too few', false],
    ['No, put it back', false],
    ['撤销前两次', true],
    ['全部撤销', true],
    ['恢复到最开始的样子', true],
    ['Undo the last two changes', true],
    ['Undo everything', true],
    ['Put both back', true],
  ])('%s → %s', (text, expected) => expect(undoesMore(text)).toBe(expected));
});

describe('asksForLooks', () => {
  it.each([
    ['把这三个框改成蓝底白字', true],
    ['字再大一点', true],
    ['统一全部字体，用微软雅黑', true],
    ['对齐，间距一样', true],
    ['每页背景改成浅蓝色，标题 32 磅加粗', true],
    ['Make these three boxes blue with white text', true],
    ['Bigger, please', true],
    ['Make the font the same everywhere', true],
    // The words are to change as well, or it isn't said that they aren't.
    ['标题改成蓝色，并写成结论', false],
    ['字大一点，删掉最后一句', false],
    ['把标题改成“增长 25%”，用红色', false],
    ['第 4 页能不能做得更好看一点？', false],
    ['这一页太挤了，讲清楚一个重点', false],
    ['Translate the blue box into German', false],
    ['Shorter text in a bigger font', false],
    ['Improve this deck', false],
  ])('%s → %s', (text, expected) => expect(asksForLooks(text)).toBe(expected));
});

describe('asksForDeck', () => {
  it.each([
    ['做一份 10 页的季度汇报', true],
    ['另做一份 3 页的员工版本', true],
    ['帮我做个关于咖啡店的 PPT', true],
    ['生成新员工培训幻灯片', true],
    ['把它整理成一份 5 页的汇报', true],
    ['根据附件写一份产品介绍的演示稿', true],
    ['再来一份英文版', true],
    ['A deck about our cafés', true],
    ['Make a presentation about the new stores', true],
    ['Create a 10-slide deck for Monday', true],
    ['Turn this into a five-slide version for customers', true],
    ['Another presentation for investors', true],
    ['Build a 10-slide board update from these notes and KPIs.', true],
    ['Write 12 slides on our history', true],
    ['做 10 页员工培训', true],
    // Changes to the one that is open.
    ['优化整份 PPT，给老板看', false],
    ['让这份演示稿更有说服力', false],
    ['把这份 PPT 做得更好看', false],
    ['在第 4 页后面加一页风险', false],
    ['第 5 页的计划改成流程', false],
    ['Improve this deck for the board', false],
    ['Make this deck shorter', false],
    ['Make the presentation more convincing', false],
    ['Prepare my deck for the board', false],
    ['Add a slide about risks', false],
    ['Write 2 slides on risks after slide 4', false],
  ])('%s → %s', (text, expected) => expect(asksForDeck(text)).toBe(expected));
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

describe('a request about a document', () => {
  it('is only answered when nothing is to be done to the text', () => {
    for (const text of [
      'Compare the renewal and termination clauses and list questions for legal',
      'Summarize this document',
      'List all deadlines',
      'What does clause 4 mean?',
      'Explain clause 4 in simple words',
      'Suggest three titles',
      'Give me two alternatives for the first sentence',
      'Check whether the dates add up, but don’t change anything',
      '对比续约条款和终止条款，列出需要法务确认的问题',
      '总结一下这份文档的要点',
      '分析这份合同的风险',
      '解释一下第四条',
      '给我三个标题建议',
      '有没有错别字？',
      '先不要改，看看哪里不通顺',
      'Give me two other ways to say it',
      'Show me three better titles',
      '给我两个别的说法',
      '换几种说法给我选',
      '想几个备选标题',
    ])
      expect([text, asksOfText(text)]).toEqual([text, true]);
  });

  it('speaks of going back, or doesn’t', () => {
    for (const text of [
      ...['Undo that', 'Back to English', 'Put it back', 'No, that is wrong', 'Not like that'],
      ...['I liked the first version more', 'Do it another way', 'Use bullets instead'],
      ...['撤销', '还是用原来的中文吧', '改回去', '不对，重新来', '第一版更好', '不要这一段'],
    ])
      expect([text, mayGoBack(text)]).toEqual([text, true]);
    for (const text of [
      ...['Shorter', 'Make it friendlier', 'Add a table with the dates', 'As three bullet points'],
      ...['语气活泼一点', '预算做成表格', '翻译成英文', '再短一点'],
    ])
      expect([text, mayGoBack(text)]).toEqual([text, false]);
  });

  it('is a task where something is to be written, or put right', () => {
    for (const text of [
      'Compare both clauses in a table at the end',
      'Summarize this document at the top',
      'Write an executive summary at the top.',
      'Is there a deadline? If not, add one.',
      'Organize this operating plan into goals, owners and milestones.',
      'Explain the abbreviations in brackets',
      'Could you make the second paragraph shorter?',
      'Add a comment where something is unclear',
      '把对比结果写到文末',
      '列出所有截止日期，放在附录',
      '在开头加一段摘要',
      '把所有“客户”改成“用户”，并统一标题格式',
      '总结全文，写在标题下面',
      '第二段能不能短一点？',
      'Give the first section another title',
      'Give it a title',
      '换个更活泼的说法',
      '题目换一个更吸引人的',
    ])
      expect([text, asksOfText(text)]).toEqual([text, false]);
  });
});
