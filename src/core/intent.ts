/**
 * Chooses which task a typed request runs, without asking the model: the request's words and
 * what was read on Send decide. The sent message shows the choice, and Redo as changes it.
 */

/** Translation targets: the Chinese name is the id the translate prompt receives. */
export const TRANSLATION_LANGUAGES = [
  ['英语', 'English'],
  ['简体中文', 'Simplified Chinese'],
  ['繁体中文', 'Traditional Chinese'],
  ['日语', 'Japanese'],
  ['韩语', 'Korean'],
  ['法语', 'French'],
  ['德语', 'German'],
  ['西班牙语', 'Spanish'],
] as const;

// Traditional Chinese first: 繁体中文 also contains 中文.
const LANGUAGE_NAMES: [string, RegExp][] = [
  ['繁体中文', /繁体|繁體|traditional chinese/gi],
  ['英语', /英文|英语|english/gi],
  ['日语', /日文|日语|japanese/gi],
  ['韩语', /韩文|韩语|korean/gi],
  ['法语', /法文|法语|french/gi],
  ['德语', /德文|德语|german/gi],
  ['西班牙语', /西班牙|spanish/gi],
  ['简体中文', /简体|中文|汉语|chinese/gi],
];

/**
 * The language a translation should produce: the last one the request names ("把这段英文翻译成
 * 中文" names English first and Chinese as the target). Without one, Chinese text becomes English
 * and anything else becomes Simplified Chinese.
 */
export function targetLanguage(text: string, source: string): string {
  let found: { id: string; at: number } | undefined;
  for (const [id, pattern] of LANGUAGE_NAMES) {
    for (const match of text.matchAll(pattern)) {
      const at = match.index ?? 0;
      // A later match wins; at the same place, the earlier entry (繁体 before 中文) does.
      if (!found || at > found.at) found = { id, at };
    }
  }
  if (found) return found.id;
  return /[㐀-鿿]/.test(source) ? '英语' : '简体中文';
}

// A polite opening ("能不能再短一点？", "Can you make it shorter?") asks for a change, unless what
// follows asks for an answer ("请问…", "Can you tell me…", "能不能解释一下…").
const REQUEST =
  /^(请|帮我|帮忙|麻烦|能不能|能否|可不可以|可以)|^(please|can you|could you|would you|will you|help me)\b/i;
const QUESTION_START =
  /^(什么|为什么|为何|怎么|怎样|如何|是否|是不是|有没有|哪|谁|多少|几)|^(what|why|how|which|who|whom|whose|when|where|does|do|did|is|are|was|were|can|could|should|would|will)\b/i;
const ANSWER_REQUEST = /^(问|告诉我|解释|说明|讲讲|介绍)|^(tell me|explain|describe)\b/i;

// Chinese questions can put the interrogative after the subject. Look for a
// complete first question, ignoring quoted titles supplied as replacement text.
const FACT_QUESTION = /(?:是什么|是多少|有多少|是谁|在哪里|有几(?:个|人|次|页|项))\s*(?:[?？。]|$)/;
const ANSWER_FORMAT =
  /[?？]\s*(?:请)?(?:只需|仅需|只|仅)?(?:回答|答复|回复|给出|返回|输出|answer\b|reply\b|respond\b)/i;

/** A question to answer, as opposed to a change to make. */
export function isQuestion(text: string): boolean {
  const request = text.trim();
  const polite = REQUEST.exec(request);
  if (polite) {
    const rest = request.slice(polite[0].length).replace(/^[\s,，、]+/, '');
    return QUESTION_START.test(rest) || ANSWER_REQUEST.test(rest);
  }
  if (/[?？]$/.test(request) || QUESTION_START.test(request)) return true;
  const unquoted = request.replace(/“[^”]*”|‘[^’]*’|"[^"]*"|「[^」]*」/g, '…');
  return FACT_QUESTION.test(unquoted) || ANSWER_FORMAT.test(unquoted);
}

export interface TaskChoice {
  taskId: string;
  /** For a translation: the target, one of TRANSLATION_LANGUAGES' ids. */
  language?: string;
  /** Which rule chose the task, for tests and debugging. */
  reason: string;
}

export interface ReadContext {
  /** Something was read on Send: a selection, or pasted text. */
  selection: boolean;
  /** Reference files are attached. */
  files: boolean;
  /** The text that was read, for a translation's default direction. */
  source?: string;
}

const TRANSLATE = /翻译|译成|译为|翻成|translat/i;
const SUMMARIZE = /摘要|总结|概括|提炼|要点|summar|key points|tl;?dr/i;
const REPORT = /报告|report/i;
const EXPLAIN = /解释|什么意思|含义|explain/i;
const FORMULA = /公式|函数|formula|function/i;
const MAKE_TABLE =
  /(创建|新建|生成|做|建|制作|create|make|build|generate)[\s\S]{0,12}(表|清单|台账|table|tracker|sheet)/i;
const ANALYZE = /分析|趋势|异常|洞察|analy|trend|insight|anomal/i;
const CALCULATE = /计算|求和|合计|平均|占比|calculate|\bsum\b|total|average|percent/i;

/** The task a request runs. Rules apply in order; the first match wins. */
export function chooseTask(
  host: 'word' | 'excel' | 'powerpoint',
  text: string,
  context: ReadContext,
): TaskChoice {
  const request = text.trim();
  if (host === 'powerpoint') return choosePowerPointTask(request, context);
  if (host === 'word') {
    if (context.files) return { taskId: 'report', reason: 'files' };
    if (TRANSLATE.test(request))
      return {
        taskId: 'translate',
        language: targetLanguage(request, context.source ?? ''),
        reason: 'translate',
      };
    if (SUMMARIZE.test(request)) return { taskId: 'summarize', reason: 'summarize' };
    if (REPORT.test(request)) return { taskId: 'report', reason: 'report' };
    if (isQuestion(request)) return { taskId: 'ask', reason: 'question' };
    if (context.selection) return { taskId: 'rewrite', reason: 'selection' };
    return { taskId: 'generate', reason: 'draft' };
  }
  if (EXPLAIN.test(request)) return { taskId: 'explain', reason: 'explain' };
  if (FORMULA.test(request)) return { taskId: 'formula', reason: 'formula' };
  if (MAKE_TABLE.test(request)) return { taskId: 'table', reason: 'table' };
  if (ANALYZE.test(request)) return { taskId: 'analyze', reason: 'analyze' };
  if (isQuestion(request)) return { taskId: 'ask', reason: 'question' };
  if (CALCULATE.test(request)) return { taskId: 'formula', reason: 'calculate' };
  return { taskId: 'ask', reason: 'default' };
}

// PowerPoint. Outline nouns come first: the outline action is called 演示大纲, which also
// names a presentation.
const OUTLINE = /大纲|提纲|\boutline/i;
// A new deck: a verb that makes something, then a measure or the noun at once (做一份…汇报,
// 生成 8 页幻灯片, 做个 PPT), so "这页幻灯片做得更紧凑" stays an edit. In English, an article
// or a number between the verb and the noun ("make a deck", not "make the slides shorter").
const DECK_NOUN = '(?:PPT|演示|幻灯片|汇报|课件)';
const DECK_ZH = new RegExp(
  `(?:做|生成|制作|创建|新建|准备)\\s*(?:(?:一份|一套|一个|一版|个|份|套|[0-9一二两三四五六七八九十]+\\s*页)[\\s\\S]{0,20}?${DECK_NOUN}|${DECK_NOUN})`,
  'i',
);
const DECK_EN =
  /\b(?:make|create|build|generate|draft|prepare)\s+(?:(?:me|us)\s+)?(?:a|an|one|another|\d+|\d+-(?:slide|page)|[a-z]+-(?:slide|page))\b[\s\S]{0,40}?\b(?:deck|presentation|slides|slideshow|ppt)\b|\b(?:create|build|generate|draft|prepare)\s+(?:(?:me|us)\s+)?(?:slides|a deck|a presentation)\s+(?:about|for|on|from)\b/i;
const CHART =
  /图表|柱形图|柱状图|条形图|折线图|饼图|圆环图|可视化|(?:画|绘|做|生)(?:制|成|出)?(?:一?[个张幅])?图(?![片标像形案层])|\bchart|\bgraph|\bplot|\bvisuali[sz]/i;
// A table slide comes from the same card: a verb that makes one, so a change to a table that is
// already there ("把表格的字放大") stays an edit.
const TABLE_SLIDE =
  /(?:做|生成|制作|创建|新建|整理|列|转|变)(?:成[^\s，。,、]{0,8}|(?:为|出)?(?:一?[个张份][^\s，。,、]{0,8})?)表格|\b(?:make|create|build|draw)\s+(?:me\s+)?an?\s+(?:[\w-]+\s+){0,3}table\b|\b(?:in|into|as)\s+an?\s+(?:[\w-]+\s+){0,2}table\b/i;
const AGENDA = /议程|\bagenda/i;
const ORGANIZE = /整理成要点|归纳|要点|bullet points|\borgani[sz]e/i;
const REWRITE_TEXT = /改写|润色|文案|\brewrite|\bpolish/i;
const SLIDE_WORDS = /页|幻灯片|\bslides?\b|\bdeck\b/i;

// A slide made again: the slide itself is what is done again. 重做图表 stays a chart, 重做这页的
// 标题 and 重做页脚 a change, and 重做一份 PPT a new deck, each by what follows the verb.
const AGAIN = '(?:重做|重新(?:做|设计|排版|布局|制作|生成)|重排)';
const NUMBER_ZH = '(?:\\d{1,3}|[一二两三四五六七八九十]{1,3})';
const NUMBERS_ZH = `第\\s*(${NUMBER_ZH}(?:\\s*[页张]?\\s*(?:[、，,和与及]|到|至|[-–—~～])\\s*第?\\s*${NUMBER_ZH})*)\\s*[页张]`;
// After a slide: a part of it, their order, or the deck they are counted for.
const NOT_PART_ZH =
  '(?!面?(?:的|顺序|次序|标题|背景|配色|颜色|字体|动画|切换|备注|大小|尺寸|比例|图|表|照片|海报|卡片)|[脚眉码数]|\\s*(?:PPT|演示|幻灯片|汇报|课件))';
const SLIDE_ZH = `(?:页面?|张(?:幻灯片|PPT)?|幻灯片)${NOT_PART_ZH}`;
// Words that may stand between a slide and the verb: 把这页[帮我]重新排版, not 这页[标题]重新设计.
const BETWEEN = '(?:的?内容|整体|全部|都|再|请|帮我|给我|也|直接|想|要|可以|能不能|[，,\\s])*';
const REDESIGN_ZH = new RegExp(
  [
    `${AGAIN}(?:一下|一遍)?\\s*(?:[这那该此]个?|选中的?|所选的?|当前的?)?\\s*(?:${NUMBERS_ZH}${NOT_PART_ZH}|(?:[\\d一二两三四五六七八九十几]+\\s*)?${SLIDE_ZH})`,
    `(?:页面?|幻灯片)${BETWEEN}${AGAIN}(?!\\S{0,3}(?:图|表|标题))`,
    `^\\s*(?:请|帮我)?\\s*${AGAIN}(?:一下|一遍)?\\s*[。！!]?\\s*$`,
  ].join('|'),
  'i',
);
const THIS_EN = '(?:(?:this|these|that|those|the|my|our|selected|current|crowded)\\s+){0,3}';
const AGAIN_EN = '(?:redesign|rebuild|redo|remake|rework|regenerate)';
const REDESIGN_EN = new RegExp(
  [
    // Not all of them: that is the whole deck.
    `\\b${AGAIN_EN}\\s+${THIS_EN}(?:(?!all\\b|every\\b|each\\b)\\w+\\s+)?(?:slides?|pages?)\\b(?!['’]s|\\s+(?:titles?|charts?|tables?|text|headings?|background|colou?rs?|fonts?|notes|order|numbers?|headers?|footers?)\\b)`,
    // This, and nothing that says it is a paragraph, a list or the deck.
    `\\b${AGAIN_EN}\\s+(?:this|it|these|those|them)(?:\\s+ones?)?(?=\\s*(?:$|[.,;:!?()–—-])|\\s+(?:as|with|without|into|in|on|onto|using|so|to|for|and|but|please|again|from|keeping|like|better|now)\\b)(?!\\s+(?:as|into|to)\\s+(?:\\w+\\s+){0,3}(?:charts?|graphs?|tables?)\\b)`,
  ].join('|'),
  'i',
);
// Split over several slides, a new layout, cards or a dashboard. A new deck may ask for these too,
// so they come after its rule.
const SPLIT = new RegExp(
  `(?:^|[^部])[拆分](?:成|为|到|开成)?\\s*(?:${NUMBER_ZH}|几|多)\\s*[页张](?!图)|\\b(?:split|break|divide)\\b[^.,;]{0,40}?\\b(?:into|across|over)\\s+(?:two|three|four|five|several|\\d+)\\b(?!\\s+(?:columns?|bullets?|points?|parts?|lines?|rows?|boxes)\\b)`,
  'i',
);
const NEW_LAYOUT =
  /(?:换成?(?:一?[个种套])?(?:新的?|别的|其他|其它|不同的|另外?一?[个种套])?|(?:用|试试?|试一?下)(?:一?[个种套])?(?:新的?|别的|其他|其它|不同的|另外?一?[个种套]))(?:版式|布局|排版|版面)|(?:^|\b(?:use|try|give|with|need|want)\b[^.,;]{0,30}?\b)(?:an?\s+)?(?:new|different|another)\s+layouts?\b/i;
const DASHBOARD =
  /(?:做成|改成|变成|换成|转成|改为|变为|做一?[个张])[^，。,；;]{0,8}(?:看板|仪表[盘板]|dashboard)|\b(?:make|build|create|turn|convert)\b[^.,;]{0,40}?\ban?\s+(?:[\w-]+\s+){0,2}dashboard\b/i;
// Not a page about cards, nor a card of another kind.
const CARDS =
  /(?:加(?!\s*\S{0,3}\s*页)|做|用|换成|改成|改为|变成)[^，。,；;]{0,6}卡片(?!的|[上里内间]|标题|文字|颜色|大小)|放(?:到|进|在|入)[^，。,；;]{0,4}卡片|\b(?:add|use|with|into)\b(?:(?!\b(?:about|slides?|business|credit|debit|gift|greeting|membership|thank[- ]you)\b)[^.,;]){0,24}?\bcards?\b/i;
const CROWDED =
  /(?:页|幻灯片|内容|版面|排版)[^，。,；;]{0,4}(?:太|过于|有点|比较|这么|那么)(?:拥挤|挤|密集|密|满|乱)|\bless\s+(?:crowded|dense|busy|cluttered)\b|\bslides?\s+(?:is|are|looks?|feels?)\s+(?:too|very|so|a bit)\s+(?:crowded|dense|busy|cluttered|full|messy)\b/i;

const NEW_FORM = [SPLIT, NEW_LAYOUT, CARDS, DASHBOARD];
const ADVICE = /^(?:怎么|怎样|如何|为什么|为何)|^(?:how|why|should|what|which)\b/i;

function choosePowerPointTask(request: string, context: ReadContext): TaskChoice {
  const redesign = { taskId: 'redesign', reason: 'redesign' };
  if (OUTLINE.test(request)) return { taskId: 'outline', reason: 'outline' };
  // Before the deck: 重做幻灯片 holds 做幻灯片. A question about how to do it wants advice.
  const wantsAdvice = ADVICE.test(request);
  if (!wantsAdvice && (REDESIGN_ZH.test(request) || REDESIGN_EN.test(request))) return redesign;
  if (DECK_ZH.test(request) || DECK_EN.test(request)) return { taskId: 'deck', reason: 'deck' };
  if (!wantsAdvice && NEW_FORM.some((pattern) => pattern.test(request))) return redesign;
  if (CHART.test(request) || TABLE_SLIDE.test(request)) return { taskId: 'chart', reason: 'chart' };
  if (AGENDA.test(request)) return { taskId: 'outline', reason: 'outline' };
  if (ORGANIZE.test(request)) return { taskId: 'organize', reason: 'organize' };
  if (REWRITE_TEXT.test(request) && !SLIDE_WORDS.test(request))
    return { taskId: 'rewrite', reason: 'rewrite' };
  if (CROWDED.test(request) && !isQuestion(request)) return redesign;
  if (context.files) return { taskId: 'deck', reason: 'files' };
  // A question takes only what would otherwise change the selected slides: every job word
  // above wins, so "能帮我做一份 PPT 吗？" still plans a deck.
  if (isQuestion(request)) return { taskId: 'ask', reason: 'question' };
  return { taskId: 'slides', reason: 'default' };
}

const DEFAULT_SLIDES = 8;
const MIN_SLIDES = 2;
const MAX_SLIDES = 20;
const CHINESE_DIGITS: Record<string, number> = {
  一: 1,
  二: 2,
  两: 2,
  三: 3,
  四: 4,
  五: 5,
  六: 6,
  七: 7,
  八: 8,
  九: 9,
};
const ENGLISH_NUMBERS = [
  'zero',
  'one',
  'two',
  'three',
  'four',
  'five',
  'six',
  'seven',
  'eight',
  'nine',
  'ten',
  'eleven',
  'twelve',
  'thirteen',
  'fourteen',
  'fifteen',
  'sixteen',
  'seventeen',
  'eighteen',
  'nineteen',
  'twenty',
];

/** 十二 → 12, 二十 → 20, 两 → 2; digits as they are. */
function numberFrom(word: string): number {
  if (/^\d+$/.test(word)) return Number(word);
  const english = ENGLISH_NUMBERS.indexOf(word.toLowerCase());
  if (english >= 0) return english;
  const [tens, ones] = word.split('十');
  if (ones === undefined) return CHINESE_DIGITS[word] ?? NaN;
  return (
    (tens ? (CHINESE_DIGITS[tens] ?? NaN) : 1) * 10 + (ones ? (CHINESE_DIGITS[ones] ?? NaN) : 0)
  );
}

// A count comes before 页, 张 (of slides) or slides; a number after 第, 每 or "slide" names
// slides to change, so it is scope (第 3 页, 每一页, slides 2–4). A bare 一 is never a count.
const COUNT_ZH =
  /(第|每)?\s*(\d{1,3}|[一二两三四五六七八九十]{1,3})\s*(?:页|张\s*(?:幻灯片|PPT|ppt))/g;
const COUNT_EN = new RegExp(
  `\\b(\\d{1,3}|${ENGLISH_NUMBERS.join('|')})[\\s-]+(?:slides?|pages?)\\b`,
  'gi',
);

/** The page count a deck request asks for: 8 unless it names one, and always 2–20. */
export function slideCount(text: string): number {
  const counts: { at: number; value: number }[] = [];
  for (const match of text.matchAll(COUNT_ZH)) {
    if (match[1] || match[2] === '一') continue;
    counts.push({ at: match.index ?? 0, value: numberFrom(match[2]) });
  }
  for (const match of text.matchAll(COUNT_EN))
    counts.push({ at: match.index ?? 0, value: numberFrom(match[1]) });
  const first = counts
    .filter((count) => Number.isFinite(count.value))
    .sort((a, b) => a.at - b.at)[0];
  if (!first) return DEFAULT_SLIDES;
  return Math.min(MAX_SLIDES, Math.max(MIN_SLIDES, first.value));
}

const WHOLE_DECK =
  /整份|整套|全部|所有页|所有幻灯片|每一页|每页|整个\s*(?:演示|PPT|文稿)|第\s*[\d一二两三四五六七八九十]+\s*页|\bwhole (?:deck|presentation)|\bentire (?:deck|presentation)|\ball (?:the )?slides|\bevery slide|\bslides?\s+\d/i;

/** Which slides a slide change reads: the selected ones, unless the words name others. */
export function slideScope(text: string): 'selected' | 'all' {
  return WHOLE_DECK.test(text) ? 'all' : 'selected';
}

// With objects selected, words that mean the slide itself: 整页, 把这页翻译成英文, 页面背景. 这页的
// 三个框, 这张图, 调整页脚 and "the boxes on this slide" still mean what is on it.
const WHOLE_SLIDE =
  /(?:^|[^调])整(?:个|张|份|套)?\s*(?:页面?|幻灯片|演示|PPT|稿)|全页|(?:这|本|该|此|当前)一?(?:页面?|张?(?:幻灯片|PPT))(?!\s*(?:面?(?:的|上|中|里|内)|选中))|(?:页面?|幻灯片)背景|\b(?:whole|entire|full)\s+(?:slide|page)\b|\b(?:slide|page)(?:['’]s)?\s+background\b/i;
const THIS_SLIDE =
  /\b(?:(on|in|of|from|at)\s+)?(?:this|the|my)\s+(?:current\s+)?(?:slide|page)\b(?!['’]s|\s+(?:titles?|headings?|headers?|footers?|text|numbers?|notes?|box(?:es)?|charts?|tables?|pictures?|images?)\b)/gi;

/** Whether a request made with objects selected is about the whole slide all the same. */
export function asksForWholeSlide(text: string): boolean {
  if (WHOLE_SLIDE.test(text)) return true;
  for (const [, place] of text.matchAll(THIS_SLIDE)) if (!place) return true;
  return false;
}

// The slides a redesign names stand next to its verb: 重做第 4 页, 把第 4 页拆成两页, split slide 3,
// or are the whole request. Others name the new slides: 拆成两页，第 2 页放图表.
const NUMBERS_EN = '(\\d{1,3}(?:\\s*(?:,|&|and|to|through|[-–—~])\\s*(?:and\\s+)?\\d{1,3})*)';
const NAMED_SLIDES = [
  new RegExp(`(?:${AGAIN}(?:一下|一遍)?|拆分?|把|将)\\s*${NUMBERS_ZH}`, 'gi'),
  new RegExp(`${NUMBERS_ZH}${BETWEEN}(?:${AGAIN}|[拆分]|做成|改成|换|太|过于|有点|比较)`, 'gi'),
  new RegExp(`^\\s*${NUMBERS_ZH}\\s*[。.]?\\s*$`, 'gi'),
  new RegExp(
    `\\b(?:${AGAIN_EN}|split|break|divide|turn|make|convert)\\s+(?:up\\s+)?(?:slides?|pages?)\\s+${NUMBERS_EN}`,
    'gi',
  ),
  new RegExp(`^\\s*(?:slides?|pages?)\\s+${NUMBERS_EN}\\s*\\.?\\s*$`, 'gi'),
];
const NUMBER_OR_RANGE = new RegExp(`${NUMBER_ZH}|到|至|to|through|[-–—~～]`, 'gi');

/** The slides a redesign names, in order; none when it is about the selected ones. */
export function slidesToRedesign(text: string): number[] {
  const slides = new Set<number>();
  for (const pattern of NAMED_SLIDES)
    for (const [, numbers] of text.matchAll(pattern)) {
      let from: number | undefined;
      let range = false;
      for (const [part] of numbers.matchAll(NUMBER_OR_RANGE)) {
        const number = numberFrom(part);
        if (Number.isNaN(number)) {
          range = true;
          continue;
        }
        if (range && from !== undefined) for (let n = from + 1; n < number; n++) slides.add(n);
        slides.add(number);
        from = number;
        range = false;
      }
    }
  return [...slides].filter((number) => number > 0).sort((a, b) => a - b);
}

const COUNT_WORDS_EN = `(a\\s+single|${ENGLISH_NUMBERS.slice(1, 11).join('|')}|\\d{1,2})`;
const REDESIGN_COUNT = [
  new RegExp(`[拆分做改变并缩计排理]\\s*(?:成|为|到|开成)\\s*(${NUMBER_ZH})\\s*[页张]`, 'i'),
  /(?:只|仅|还是|仍然|保持|控制在|放在|放进)\s*[要用做留]?\s*(一|1)\s*页/,
  new RegExp(
    `\\b(?:into|as|to|on|onto|across|over)\\s+(?:just\\s+|only\\s+)?${COUNT_WORDS_EN}\\s+(?:slides?|pages?)\\b`,
    'i',
  ),
  new RegExp(
    `\\b(?:split|break|divide)\\b[^.,;]{0,40}?\\binto\\s+${COUNT_WORDS_EN}\\b(?!\\s+\\w)`,
    'i',
  ),
];

/** How many slides to make of the ones read, when the words say: 拆成两页, as one slide. */
export function redesignCount(text: string): number | undefined {
  for (const pattern of REDESIGN_COUNT) {
    const word = pattern.exec(text)?.[1];
    const count = word && (/single/i.test(word) ? 1 : numberFrom(word));
    if (count) return count;
  }
}
