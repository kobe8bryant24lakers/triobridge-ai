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

/** A question to answer, as opposed to a change to make. */
export function isQuestion(text: string): boolean {
  const request = text.trim();
  const polite = REQUEST.exec(request);
  if (polite) {
    const rest = request.slice(polite[0].length).replace(/^[\s,，、]+/, '');
    return QUESTION_START.test(rest) || ANSWER_REQUEST.test(rest);
  }
  return /[?？]\s*$/.test(request) || QUESTION_START.test(request);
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
