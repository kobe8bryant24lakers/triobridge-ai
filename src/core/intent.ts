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
  /^(什么|为什么|为何|怎么|怎样|如何|是否|是不是|有没有|哪|谁|多少|几)|^(what|why|how|which|who|whom|whose|when|where|does|do (?:i|you|we|they)|did|is|are|was|were|can|could|should|would|will)\b/i;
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

// “标题能短一点吗？”, “Could slide 2 have a chart?”: a wish, however politely it is put.
const WISH =
  /(?:能不能|可不可以|能否|可否|要不要|能|可以)[^？?。]{0,30}(?:一点|一些|更|改|换|加|删|调|移|放|缩|拆|合并|精简|翻译|统一|突出|重做|美化|优化|撤|恢复|还原)|^(?:can|could)\b[^?]*\b(?:be|get|have|use|become)\b/i;
// “检查一下有没有错别字”, “Review this deck”: what is found is to be told, and changed on request.
const CHECK =
  /^\s*(?:请|帮我|帮忙|麻烦|你)*\s*(?:(?:检查|核对|审阅|审核|评估|评价|点评|分析|总结|概括|列出|指出)|(?:看看|看一?下|看一看|找找?|找出)[^。！!]*(?:有没有|有无|是否|是不是|对不对|哪|什么|怎么样|几|吗))|^\s*(?:please\s+)?(?:check|review|assess|evaluate|critique|analy[sz]e|proofread|summari[sz]e|point out|list|look (?:over|through))\b/i;
const CHANGE =
  /改|修|调|优化|统一|更正|替换|换|删|去掉|加|添|放|移|插入|做成|写成|译|拆|合并|重排|重做|美化|突出|缩|精简|\b(?:fix|correct|improve|change|rewrite|adjust|replace|shorten|delete|remove|add(?! up\b)|make|turn|put|apply|edit|update|move|insert|new)\b|\b(?:on|in|into) (?:a|an|one|two|the (?:first|last))\b.{0,12}\bslides?\b/i;
const NOT_YET =
  /(?:先)?(?:不要|不用|不必|别(?!字))(?:先)?[^，。]{0,3}[改动]|(?:don['’]t|do not|without) chang\w+/gi;
// “我只想看哪个月亏了”, “I just want to know which month lost money”.
const WANTS_TO_KNOW =
  /想(?:看看?|知道|了解|弄清楚?|搞清楚?|问)[^，。；,;]{0,12}(?:哪|什么|怎么|怎样|多少|几|谁|是否|是不是|有没有)|\b(?:want|like|need|love) to (?:know|see|find out|understand|learn) (?:which|what|how|who|whose|why|when|where|whether|if)\b/i;
/** A question about what there is, which changes nothing: not a wish that is put as one. */
export function asksOnly(text: string): boolean {
  const said = text.replace(/“[^”]*”|"[^"]*"|「[^」]*」/g, '…');
  if (WISH.test(said)) return false;
  if (isQuestion(text)) return true;
  return (
    [CHECK, WANTS_TO_KNOW].some((words) => words.test(said)) &&
    !CHANGE.test(said.replace(NOT_YET, ''))
  );
}

// “Compare the three tabs”, “分析一下”: in a workbook that asks what there is to see, unless
// something is to be made of it. “Summarize sales by region” is a table.
const LOOK_INTO =
  /^\s*(?:请|帮我|帮忙|麻烦|你)*\s*(?:对比|比较|比一?比|分析|解读|看看|评估)|^\s*(?:please\s+)?(?:compare|contrast|analy[sz]e|interpret|examine|look into)\b/i;
const MADE_OF_IT =
  /新建|新的?(?:一?[张个])?(?:工作)?表|工作表|图|画|做[成张个一]|列成|放[到在]|汇总|\b(?:a|an|one|new|another)\s+(?:[\w-]+\s+){0,2}(?:chart|graph|plot|sheet|table|tab|column|row|summary)\b/i;
/** What is to be done with the cells that somebody wants to see. */
const SHOWN_IN_IT =
  /标[成为上出记红黄绿蓝]|高亮|涂|染|排序|筛选|\b(?:highlight|mark|colou?r(?! )|shade|flag|sort|filter)\b/i;
const IN_GROUPS =
  /按[^，。,]{1,12}(?:总结|概括|统计|汇总)|\bsummari[sz]e\b[^.!?]*\b(?:by|per|for each)\b/i;
/** Something to be done with cells, at the beginning: “and put that below it”, “把它标成红色”. */
const DO_IT = new RegExp(
  `^\\s*(?:(?:${[
    'and|then|also|please|now|just|(?:can|could|would) you',
    '然后|接着|再|并且?|顺便|同时|请|帮我|帮忙|麻烦你?|你|能不能|可以|能',
  ].join('|')})[\\s,，]*)*(?:(?:${[
    'put|write|enter|place|fill|add|insert|mark|highlight|colou?r|shade|flag|sort|filter|fix',
    'correct|change|update|delete|remove|move|copy|make|create|build|turn|set|save|format|round',
  ].join('|')})\\b|(?:[把将][^，。？?！!]{1,16})?(?:${[
    '写|填|放|记|标|加|添|插|改|修|删|去掉|移|排|做|画|建|存|高亮',
  ].join('|')})(?![得了的过]))`,
  'i',
);
const ASKING = /[哪谁几]|什么|多少|怎么|怎样|如何|\b(?:what|which|who|whose|why|how|when|where)\b/i;
/** Whether something is to be done besides the answer: “How many are open? Put that in H1.” */
function asksToAct(said: string): boolean {
  if (DO_IT.test(said) && !ASKING.test(said)) return true;
  const parts = said.split(/[?？]\s*$/.test(said) ? /[?？]/ : /[?？,，;；。.!！\n]/);
  return parts.slice(1).some((part) => DO_IT.test(part));
}
/** Whether a request about a workbook is only to be answered, and changes nothing. */
export function asksOfBook(text: string): boolean {
  const said = text.replace(/“[^”]*”|"[^"]*"|「[^」]*」/g, '…');
  if (IN_GROUPS.test(said) || asksToAct(said.replace(NOT_YET, '…'))) return false;
  // “Why is it an error? Don’t change it yet.” is what its first sentence is.
  const [first] = /^[^?？]*[?？]/.exec(text) ?? [];
  if (first && first !== text) return asksOnly(first);
  if (WANTS_TO_KNOW.test(said) && [MADE_OF_IT, SHOWN_IN_IT].some((words) => words.test(said)))
    return false;
  if (asksOnly(text)) return true;
  return (
    LOOK_INTO.test(said) &&
    !MADE_OF_IT.test(said) &&
    !CHANGE.test(said.replace(NOT_YET, '')) &&
    !WISH.test(said)
  );
}

// “Compare both clauses and list questions for legal”, “解释一下第四条”: something to be told.
const TELL =
  /^\s*(?:请|帮我|帮忙|麻烦|你)*\s*(?:对比|比较|比一?比|分析|解读|解释|说明|说说|讲讲|看看|评估|归纳|梳理|(?:给|想|提|列)(?:我|出)?(?:出|几|一些|[一两三四五\d]+)[^，。]{0,8}(?:建议|想法|选择|方案|标题|例子|问题|说法|写法|表达|版本|备选))|^\s*(?:please\s+)?(?:compare|contrast|analy[sz]e|interpret|examine|look into|explain|suggest|propose|tell me|identify|find|(?:give|show) me (?:some |a few |two |three |four |five |\d+ )?(?:(?:other|more|better|different|alternative|possible|new) )?(?:ways|wordings|versions|variants|names|ideas|options|suggestions|alternatives|examples|titles|headlines|reasons|questions))\b/i;
/** Several are wanted to choose from. */
const TO_CHOOSE =
  /(?:给|供|让)我(?:来)?(?:选|挑)|备选|\b(?:to choose from|to pick from|so (?:that )?I can (?:choose|pick))\b/i;
/** Where in a document it is to be, or as what: then it is no answer in words. */
const IN_TEXT =
  /(?:加|写|插|放|添|补)[^，。]{0,6}?[到在入进上]|[在到](?:开头|结尾|末尾|文末|文首|最后|附录|正文|文中|文档里|标题下)|(?:一|新)[节段章]|批注|\b(?:at|to|on|under|below|above|before|after) (?:the )?(?:very )?(?:top|end|beginning|start|bottom|title|heading)\b|\b(?:in|into|to) (?:the|this|my|an?) (?:document|text|doc|file|appendix|section|table|list)\b|\b(?:in|with) (?:brackets|parentheses|footnotes|comments?)\b|\bwrite\b|\badd\b(?! up\b)/i;
/** Whether a request about a document is only to be answered, and changes nothing in it. */
export function asksOfText(text: string): boolean {
  const said = text
    .replace(/“[^”]*”|"[^"]*"|「[^」]*」/g, '…')
    .replace(NOT_YET, '…')
    .replace(/^[\s…，,、。；;]+/, '');
  if (WISH.test(said)) return false;
  if (TO_CHOOSE.test(said) && !IN_TEXT.test(said)) return true;
  // “Is there a deadline? If not, add one.”
  const [first] = /^[^?？]*[?？]/.exec(said) ?? [];
  const rest = first ? said.slice(first.length) : '';
  if (/\S/.test(rest) && (CHANGE.test(rest) || IN_TEXT.test(rest))) return false;
  if (first ? asksOnly(first) : asksOnly(said)) return isQuestion(said) || !IN_TEXT.test(said);
  return TELL.test(said) && !IN_TEXT.test(said) && !CHANGE.test(said);
}

// An answer to “Change it like this?”, without its spaces, signs and courtesies.
const COURTESY =
  /谢谢你?|多谢|麻烦你?|请|\b(?:please|thanks?(?: you)?|then|just|and)\b|[\s,，、。.!！~～]|[吧啊哦呀啦嘛]/gi;
const AGREES = new RegExp(
  `^(?:${[
    '[是对好行]的?|嗯|要|可以的?|没问题|同意|确[定认]|继续|这样',
    '(?:就|都|全部|要|按|照|这个|这样|你说的|那)*(?:改|做|来|应用|执行|采用)(?:了|它们?|这些|全部|改动)*',
    'yes|yep|yeah|sure|okay|ok|fine|great|good|perfect|goahead|goon|continue|do(?:it|that|them|so)',
    'apply(?:it|that|them|these|all|everything|the|changes)*|make(?:the|these|those)changes|changeit',
    "(?:looks?|sounds?|that[’']?s)(?:good|great|fine|right|okay|ok)",
  ].join('|')})+$`,
  'i',
);
const DECLINES = new RegExp(
  `^(?:${[
    '先?[不别](?:用|要|行|必|需要|改|动|应用|同意)*了?|算了|取消|放弃|(?:保持|维持|还是)原样',
    'nope|nah|notnow|nevermind|no|forgetit|(?:cancel|skip|discard)(?:it|that|them|all|the|changes)*',
    "don[’']?t(?:do|apply|change)?(?:it|that|them|anything)?",
    '(?:leave|keep)(?:it|that|them)(?:asitis|astheyare|alone)?',
  ].join('|')})+$`,
  'i',
);
/** Whether words only agree to what was proposed, or only turn it down. Both say nothing else. */
export function agreement(text: string): 'yes' | 'no' | undefined {
  if (text.length > 40) return undefined;
  const said = text.replace(COURTESY, '');
  return AGREES.test(said) ? 'yes' : DECLINES.test(said) ? 'no' : undefined;
}

const CLOSING =
  /谢谢|多谢|感谢|辛苦|就这些|没有?别的|没了|太[好棒]了|完美|\bthank|\bthat(?:[’']s| is) (?:all|it)\b|\bperfect\b|\bwell done\b/i;
const TALK =
  /谢谢[你您]?们?|多谢|感谢|辛苦了?|就这些了?|没有?(?:别的|其他的?)?了?|太[好棒]了|完美|很好|不错|好的?|可以了?|今天|先|这样|\b(?:thank you|thanks?|that[’']s|that is|all|it|perfect|great|good|nice|wonderful|well done|good job|ok(?:ay)?|for (?:now|today)|so much|a lot|very much|and)\b|[\s,，、。.!！~～]|[了吧啊哦呀啦嘛]/gi;
/** Whether words only thank or say that it is done. A plain “OK” may agree to something. */
export const asksNothing = (text: string): boolean =>
  text.length <= 60 && CLOSING.test(text) && !text.replace(TALK, '');
const PICTURE_ZH =
  /(?:加上?|插入|配上?|贴上?|添加?|放上|放一[张个]|换上)[^，。]{0,12}(?:logo|图片|照片|配图|插图|图标|徽标)/i;
const PICTURE_EN =
  /\b(?:put|add|insert|place|include)\b(?:(?!\bslides?\b)[^.]){0,30}\b(?:logo|picture|photo|image|icon|illustration)s?\b/i;
/** Whether a request wants a picture put on a slide. */
export const asksForPicture = (text: string): boolean =>
  PICTURE_ZH.test(text) || PICTURE_EN.test(text);
/** Whether a request says that things stand beside or below each other. */
export const asksForDirection = (text: string): boolean =>
  /横|竖|纵|并[排列]|左右|上下|[一同][行列]|\b(?:side by side|beside|next to|rows?|columns?|horizontal\w*|vertical\w*|below|stack\w*)\b/i.test(
    text,
  );

// “做一份季度汇报”, “A deck about our cafés”, but not “Make this deck shorter”.
const OWN_DECK = new RegExp(
  [
    '(?:做|写|生成|制作|创建|准备|来|出|弄|整理|改|变|转)(?:出|成)?\\s*(?:一|1)?\\s*(?:份|个|套)(?!稿|PPT|演示|幻灯片)[^，。]{0,20}(?:PPT|演示|幻灯片|版本|版|汇报|报告|讲稿|deck)',
    '(?:做|写|生成|制作|创建)(?!成|得)[^，。这那]{0,20}(?:PPT|演示稿|演示文稿|幻灯片)',
    '\\b(?:make|create|write|build|generate|prepare|draft)\\b(?:(?!\\b(?:this|the|that|my|our|your|these|it)\\b).){0,40}\\b(?:deck|presentation|version)\\b',
    '\\b(?:turn|make|convert|change)\\b.{0,30}\\binto\\s+an?\\b.{0,30}\\b(?:deck|presentation|version)\\b',
    '^\\s*(?:an?|another|(?:a )?new)\\b.{0,30}\\b(?:deck|presentation)\\b',
    // A few slides may be meant for this one; “10-slide” and ten slides are a deck.
    '(?:做|写|生成|制作|创建)(?:一份)?\\s*(?:[7-9]|[1-9]\\d)\\s*页',
    '\\b(?:make|create|write|build|generate|prepare|draft)\\b.{0,20}\\b(?:\\d{1,2}-slide|(?:[7-9]|[1-9]\\d) slides)\\b',
  ].join('|'),
  'i',
);
/** Whether a request is for a presentation of its own, not for changes to the one that is open. */
export function asksForDeck(text: string): boolean {
  return OWN_DECK.test(text);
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

/** The language a request wants something translated into; none when it isn't about that. */
export const translationInto = (text: string, source: string): string | undefined =>
  TRANSLATE.test(text) ? targetLanguage(text, source) : undefined;

/** Whether a request may bring in another language, by its name or by asking to translate. */
export const namesLanguage = (text: string): boolean =>
  TRANSLATE.test(text) || LANGUAGE_NAMES.some(([, name]) => text.search(name) >= 0);
const LOOKS =
  /颜色|[红橙黄绿青蓝紫黑白灰]色|[红橙黄绿青蓝紫黑白灰][底字框]|变色|字号|字体|磅|加粗|斜体|对齐|居中|左对|右对|间距|排齐|大一?[点些]|小一?[点些]|再大|再小|放大|缩小|边框|填充|背景|底色|\b(?:colou?rs?|fonts?|size|\d+ ?pt|bold|italic|align\w*|cent(?:er|re)d?|spac(?:e|ing)|bigger|larger|smaller|backgrounds?|fill|outline|borders?|red|orange|yellow|green|blue|purple|black|white|gr[ae]y)\b/i;
const WORDS =
  /写|文案|措辞|语气|内容|结论|精简|缩短|简短|短一|长一|删|去掉|加上|加一|补充|总结|概括|改成[“"「]|替换|改名|叫|译|清楚|重点|重做|重新|优化|改进|好看|美|图表|表格|流程|\b(?:writ\w+|rewrit\w+|word\w*|short\w*|tight\w*|long\w*|translat\w*|content|summar\w*|conclusion|say\w*|delete|remove|add|replace|rename|call|clear\w*|point|improve|better|redesign|chart|table|process|into)\b/i;
/** Whether a request is about looks and nothing else: the words are to stay as they are. */
export const asksForLooks = (text: string): boolean => LOOKS.test(text) && !WORDS.test(text);
// What is to go stands after the verb, or before it: 删掉第 3 页, 把第 3 页删掉. Its last word says
// what it is: 第 3 页的图片 is a picture. In English that is the first one: the title on slide 3.
const DROP_ZH =
  /删除?掉?|去掉|去除|移除|拿掉|撤掉|砍掉|不要|不需要|清除|清理掉?|剔除|替换掉?|代替|换掉/;
const DROP_EN =
  /\b(?:delete|remove|drop|discard|get rid of|leave out|cut(?: out)?|take out|replace)\b\s*(.*)|\btake\s+(.+?)\s+(?:out|away)\b/i;
const SLIDE_EN = new RegExp(
  '^(?:(?:the|this|that|these|those|all|any|both|my|our|every|last|first|second|third|next|' +
    'previous|empty|blank|extra|duplicated?|redundant|unnecessary|old|new|other|two|three|four|' +
    "five|\\d+|of)\\s+)*(?:slides?|pages?)\\b(?!['’]s|\\s+(?:titles?|numbers?|notes?|footers?|" +
    'headers?|backgrounds?|texts?|layouts?)\\b)',
  'i',
);
/** Whether a request wants slides gone, and not only something that is on one. */
export function asksToDropSlides(text: string): boolean {
  const said = text.replace(/“[^”]*”|"[^"]*"|「[^」]*」/g, '…');
  return said.split(/[，。；！？,;.!?\n]+/).some((clause) => {
    const zh = DROP_ZH.exec(clause);
    if (zh) {
      const after = clause.slice(zh.index + zh[0].length).replace(/[\s吧了掉呀啊]+$/, '');
      const before = clause
        .slice(0, zh.index)
        .replace(/(?:都|全部?|也|再|给|请|直接|先|一起|\s)+$/, '');
      const what = (after || before).replace(/^\s*(?:请|帮我|把|将|\s)+/, '');
      return /^$|(?:页面?|幻灯片|PPT)$|(?:它们?|这个|那个|这些|那些|重复|多余|没用|其[余他它]|别的|剩下)的?$/i.test(
        what,
      );
    }
    const en = DROP_EN.exec(clause);
    if (!en) return false;
    const what = (en[1] ?? en[2]).trim();
    return (
      SLIDE_EN.test(what) ||
      /^(?:it|them|this|that|these|those|(?:the )?(?:duplicates?|rest|others?)|(?:everything|all)(?: (?:after|before|else|but|except)\b.*)?)?$/i.test(
        what,
      )
    );
  });
}
/** Words for a new slide, and not for something that goes onto one. */
const NEW_SLIDES =
  /(?:加|增|添|插入?|补充?|再来)[上入个加]?\s*(?:一个|[一二两三四五六七八九十几\d]+\s*)?(?:页(?![码脚眉面边])|张\s*(?:幻灯片|PPT)|幻灯片|封面|目录|议程)|\b(?:add|insert|create|append)\s+(?:me\s+)?(?:an?|one|another|two|three|four|five|some|\d)\b(?:\s+(?!(?:to|on|of|in|into|from|at|the|this|each|every|for)\b)[\w-]+){0,4}\s+slides?\b(?!\s*\d)|\b(?:add|insert)\s+an?\s+(?:agenda|cover|title page|table of contents)\b/i;
/** Words that ask for something to be done to slides that are there. */
const ALSO =
  /并(?!列)|同时|顺便|另外|其[他它余]|然后|统一|[挪拆]|移[到动至]|合并|精简|缩短|翻译|改[成为一]|调整|替换|代替|换[成掉]|\b(?:and|also|then|but)\s+(?:\w+\s+){0,2}(?:add|align|bold|center|change|check|color|combine|correct|cut|delete|enlarge|expand|fix|give|highlight|improve|insert|keep|leave|let|make|merge|move|number|polish|put|redesign|remove|rename|reorder|replace|rewrite|say|set|shorten|show|simplify|split|swap|tell|translate|turn|update|use|write)\b|\b(?:replace|merge|combine|instead)\b/i;
/** Whether a request is only about slides that are to come, or that are to go. */
export function slidesAlone(text: string): 'new' | 'gone' | undefined {
  const said = text.replace(/“[^”]*”|"[^"]*"|「[^」]*」/g, '…');
  if (ALSO.test(said)) return undefined;
  if (asksToDropSlides(said)) return /其余|剩|\brest\b/i.test(said) ? undefined : 'gone';
  return NEW_SLIDES.test(said) && !/[把将删]|去掉/.test(said) ? 'new' : undefined;
}
/** Whether a request speaks of titles. */
export const asksForTitle = (text: string): boolean =>
  /标题|题目|\b(?:titles?|headings?|headlines?)\b/i.test(text);

/** The task a request runs. Rules apply in order; the first match wins. */
export function chooseTask(host: 'word' | 'excel', text: string, context: ReadContext): TaskChoice {
  const request = text.trim();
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

// PowerPoint's tools: what a request to redesign slides says about which slides and how many.
const AGAIN = '(?:重做|重新(?:做|设计|排版|布局|制作|生成)|重排)';
const NUMBER_ZH = '(?:\\d{1,3}|[一二两三四五六七八九十]{1,3})';
const NUMBERS_ZH = `第\\s*(${NUMBER_ZH}(?:\\s*[页张]?\\s*(?:[、，,和与及]|到|至|[-–—~～])\\s*第?\\s*${NUMBER_ZH})*)\\s*[页张]`;
// Words that may stand between a slide and the verb: 把这页[帮我]重新排版, not 这页[标题]重新设计.
const BETWEEN = '(?:的?内容|整体|全部|都|再|请|帮我|给我|也|直接|想|要|可以|能不能|[，,\\s])*';
const AGAIN_EN = '(?:redesign|rebuild|redo|remake|rework|regenerate)';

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

/** The numbers that patterns find in a text, their first group being a list such as 2、4 到 6. */
function numbersFound(text: string, patterns: RegExp[]): number[] {
  const slides = new Set<number>();
  for (const pattern of patterns)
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
/** The slides a redesign names, in order; none when it is about the selected ones. */
export const slidesToRedesign = (text: string): number[] => numbersFound(text, NAMED_SLIDES);

const ORDINALS = 'first|second|third|fourth|fifth|sixth|seventh|eighth|ninth|tenth'.split('|');
const FROM_END = new RegExp(`倒数第\\s*(${NUMBER_ZH})\\s*[页张]`, 'g');
const ORDINAL_SLIDE = new RegExp(`\\b(${ORDINALS.join('|')}) (?:slide|page)\\b`, 'gi');
/** The slides of a deck that a text names, wherever it does: 第 2、3 页, 最后一页, slides 4-6. */
export function slidesNamed(text: string, count: number): number[] {
  const back = numbersFound(text, [FROM_END]).map((number) => count + 1 - number);
  const said = text.replace(FROM_END, '');
  const found = new Set([
    ...back,
    ...numbersFound(said, [
      new RegExp(NUMBERS_ZH, 'gi'),
      new RegExp(`\\b(?:slides?|pages?)\\s+${NUMBERS_EN}`, 'gi'),
    ]),
    ...[...said.matchAll(ORDINAL_SLIDE)].map(([, one]) => ORDINALS.indexOf(one.toLowerCase()) + 1),
    ...(/最后(?:一|1)\s*[页张]|末页|\blast (?:slide|page)\b/i.test(said) ? [count] : []),
  ]);
  return [...found].filter((n) => n >= 1 && n <= count).sort((a, b) => a - b);
}
// “季度数据”那页, 季度数据那一页, the revenue slide, the slide about costs.
const TITLED = [
  /[“"「《]([^”"」》]{2,40})[”"」》]\s*[那这的]?\s*一?\s*(?:[页张]|slide|page)/gi,
  /([\u3400-\u9fff\w]{2,16}?)[那这]一?[页张]/g,
  /\bthe ([\w’'& -]{3,40}?) (?:slide|page)\b/gi,
  /\b(?:slide|page) (?:about|on|called|titled|named) (?:the )?([\w’'& -]{3,40}?)(?=$|[,.;]| (?:first|last|to|at|after|before|into|more|is|needs|should|and)\b)/gi,
];
/** Words before “slide” that say which one in another way. */
const NO_TITLE =
  /^(?:last|first|second|third|fourth|fifth|new|old|next|previous|whole|entire|same|other|current|selected|title|cover|final|empty|blank|full|only|one|two|three)$/i;
/** The slides that a text names by their title, or a part of it that only one of them has. */
export function slidesTitled(text: string, titles: string[]): number[] {
  const plain = (value: string) =>
    value
      .toLowerCase()
      .replace(/[\s“”"「」《》]+/g, ' ')
      .trim();
  const wordsOf = (value: string) =>
    (plain(value).match(/[a-z0-9à-öø-ÿ’']+/g) ?? []).map((word) => word.replace(/s$/, ''));
  const found = new Set<number>();
  TITLED.forEach((pattern, i) => {
    for (const [, given] of text.matchAll(pattern)) {
      const name = plain(given);
      if (i && NO_TITLE.test(name)) continue;
      const words = wordsOf(name);
      const chinese = /[\u3400-\u9fff]/.test(name);
      const same = titles.flatMap((title, at) => {
        const own = plain(title);
        if (own.length < 2) return [];
        // 把季度数据那页: what comes before the title belongs to the sentence.
        const fits = chinese
          ? own.includes(name) || (/[\u3400-\u9fff]/.test(own) && name.endsWith(own))
          : words.length > 0 && words.every((word) => wordsOf(title).includes(word));
        return fits ? [at + 1] : [];
      });
      const exact = same.filter((at) => plain(titles[at - 1]) === name);
      if (exact.length === 1) found.add(exact[0]);
      else if (same.length === 1) found.add(same[0]);
    }
  });
  return [...found].sort((a, b) => a - b);
}
const CUT_DOWN = new RegExp(
  `(?:减少?[到至成]|[压缩浓](?:缩|减|短)?[到至成为]|精简[到至成为]|删[到至]|只保?留|(控制[在到]|不超过|不多于|最多))\\s*(${NUMBER_ZH})\\s*[页张](以内|之内|以下)?` +
    `|(?:\\b(?:cut|reduce|shorten|trim|condense|shrink|bring|get)\\b[^.]{0,40}?\\bto|\\b(no more than|at most|up to))\\s+(?:just\\s+|only\\s+)?(\\d{1,2}|${ENGLISH_NUMBERS.join('|')})\\s+(?:slides?|pages?)\\b`,
  'i',
);
/** How many slides the deck is to be cut down to: so many, or at most that. */
export function slidesWanted(text: string): { most: number; least?: number } | undefined {
  const found = CUT_DOWN.exec(text);
  if (!found || /第\s*[\d一二两三四五六七八九十]|\b(?:slides?|pages?)\s+\d/i.test(text))
    return undefined;
  const [, limit, zh, within, atMost, en] = found;
  const most = numberFrom(zh ?? en);
  return limit || within || atMost ? { most } : { most, least: most };
}
const UNDO_ALL =
  /^(?:请|帮我)*(?:(?:全部|都)撤[销消回]|撤[销消回](?:全部|所有)(?:的)?(?:改动|修改)?)$|^undo (?:everything|all(?: of (?:it|that|them))?|all (?:the )?changes)$/i;
const UNDO_SOME = new RegExp(
  `^(?:请|帮我)*撤[销消回](?:前|最近|最后)?\\s*(${NUMBER_ZH})\\s*次的?(?:改动|修改|要求|操作)?$` +
    `|^undo (?:the )?last (${ENGLISH_NUMBERS.join('|')}|\\d) (?:changes|requests|steps|edits)$`,
  'i',
);
const UNDO =
  /^(?:请|帮我|还是|先|那)*(?:撤[销消回]|改回[去来]|还原|恢复原样|退回去)(?:刚[才刚]|上一?次|这次|最后一次)?的?(?:改动|修改|操作)?$|^(?:please )?(?:undo|revert)(?: (?:that|it|this|(?:the|my|your) last (?:change|one|edit|request)))?$|^put it back$/i;
/** How many requests to take back, when that is all that is asked for. */
export function undoAsked(text: string): number | undefined {
  const said = text
    .trim()
    .replace(/[\s。.!！]+$/, '')
    .replace(/[吧了]$/, '');
  if (UNDO.test(said)) return 1;
  if (UNDO_ALL.test(said)) return Infinity;
  const some = UNDO_SOME.exec(said);
  return some ? numberFrom(some[1] ?? some[2]) : undefined;
}
/** Whether a request speaks of the numbers of slides, and not of those of steps or points. */
export const speaksOfNumbers = (text: string): boolean =>
  /页码|页号|第几页|[每各][一]?[页张][^，。]{0,4}(?:编号|标号|编上号)|\b(?:page|slide)\s*numbers?\b|\bnumber\s+(?:(?:all|the|every|each|these|my|of)\s+)*(?:slides?|pages?)\b/i.test(
    text,
  );
/** Whether a request may mean to take something back, or to have something else in its place. */
export const mayGoBack = (text: string): boolean =>
  /撤|恢复|还原|复原|[改换变]回|回到|回去|退回|原来|原样|原先|之前的?(?:版本|样子)|刚才|上一?版|第一版|上个?版本|[旧老]版|重新(?!编号|排)|重来|重做|另[一外]|不要|不对|不行|不好|不满意|算了|取消|^\s*no\b|\b(?:undo|revert\w*|restore|back|original(?:ly)?|(?:as|like|was) (?:it was )?before|(?:first|last|previous|earlier|old) (?:version|one|text)|redo|instead|(?:an)?other way|differently|rather|wrong|not (?:like|what)|never ?mind|cancel|forget)\b/i.test(
    text,
  );
/** Whether a request to take something back means more than the last change. */
export const undoesMore = (text: string): boolean =>
  /[两二三四五六七八九十2-9]\s*[次步个]|都|全部|所有|一切|最(?:开始|初|早)|一开始|原来的?(?:样子|那样)|\b(?:last|previous) (?:two|three|four|five|[2-9])\b|\b(?:two|three|four|five|[2-9]) (?:changes|requests|steps|edits|times)\b|\b(?:both|all|everything|twice|original(?:ly)?|beginning|start)\b/i.test(
    text,
  );
/** How something is to be, and not what: “shorter”, “more formal”, “as three bullet points”. */
const HOW_EN = [
  '(?:much |a (?:bit|little) |even |still |slightly |somewhat )*(?:short|long|brief|simpl|clear|friendl|warm|polit|strong|soft|formal|casual|crisp|concise|bigg|small|larg|plain|bold|tight|punch|live)\\w*',
  '(?:much |a (?:bit|little) |even |still |slightly )*(?:more|less) \\w+(?: (?:and|but|or) (?:more |less )?\\w+)?',
  'as (?:an? |one |two |three |four |five |six |\\d+ )?[a-z -]{3,24}',
  'in (?:one|two|three|four|five|\\d+) \\w+',
  'in (?:plain |simple |proper )?[A-Z][a-z]+',
].join('|');
const GOES_ON_EN = new RegExp(
  `^\\W*(?:(?:please|now|and|ok(?:ay)?|good|great|nice|fine|perfect|thanks?|yes|but|then|make (?:it|that|this|them)|keep (?:it|that)|turn (?:it|that|them) into|rewrite (?:it|that)|(?:can|could) you make (?:it|that)|put (?:it|that|them)|i want (?:it|that)|say (?:it|that))\\W+)*(?:${HOW_EN})(?:\\W+(?:please|now|again|too|though))*\\W*$`,
  'i',
);
const GOES_ON_ZH =
  /^[\s，,。.!！]*(?:(?:请|麻烦|那就?|好的?|不错|但是?|不过|再|更|还要|还是|稍微?|有点|一点|把它|它|改|改成|改得|改为|写得|写成|弄|变成|做成|换成|翻译?成|译成|要|太|能不能|可以|用)[\s，,]*)*(?:短|长|简|精[简炼]|口语|正式|客气|礼貌|委婉|强硬|通俗|易懂|清楚|友好|亲切|有力|具体|详细|活泼|生动|轻松|严肃|[英中日韩德法]文|列表|要点|表格|一句话|[一二两三四五六七八九十\d]+[句条段点个行])[^，。,；;]{0,6}[\s。.!！]*$/;
/** Whether a request only says how something is to be: it goes on with what was done last. */
export const goesOn = (text: string): boolean => GOES_ON_EN.test(text) || GOES_ON_ZH.test(text);
/** Whether a request wants two things to change places. */
export const asksToSwap = (text: string): boolean =>
  /互换|对调|交换|调换|换个?(?:位置|顺序)|\b(?:swap|switch|exchange)\b/i.test(text);

const BESIDE_ZH =
  /^\s*(?:请|帮我)?\s*[把将]?\s*(.{1,30}?)\s*(?:移动?|挪|放|调|搬)\s*[到在至]\s*(.{1,30}?)\s*的?\s*(前|后|之前|之后)[面边]?[去来]?[\s。.!！]*$/;
const BESIDE_EN =
  /\b(?:move|put|place|bring)\s+(.{2,60}?)\s+(?:right |directly |immediately |just )?(before|after|behind|in front of)\s+(.{2,60}?)[\s.!]*$/i;
/** What a request moves, and before or after what, as they are named there. */
export function movesBeside(
  text: string,
): { what: string; to: string; before: boolean } | undefined {
  const zh = BESIDE_ZH.exec(text);
  if (zh) return { what: zh[1], to: zh[2], before: zh[3].endsWith('前') };
  const en = BESIDE_EN.exec(text);
  return en ? { what: en[1], to: en[3], before: /before|front/i.test(en[2]) } : undefined;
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
