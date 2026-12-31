import { BROKEN, readGiven, type GivenAnswer } from '../shared/answer';

export { readObject } from '../shared/answer';

export interface Answer extends Omit<GivenAnswer, 'read'> {
  /** Slides, by number, that the model wants to see in full. */
  read: number[];
}

/**
 * Slides that stand among the operations, because their list was closed too early, back in the one
 * before them. Where that one is broken, nobody knows whose they are.
 */
function gathered(changes: unknown[]): unknown[] {
  const kept: unknown[] = [];
  let last: unknown;
  for (const one of changes) {
    const { op, layout } = (one ?? {}) as Record<string, unknown>;
    const loose = one !== BROKEN && op === undefined && layout !== undefined;
    const before = (last ?? {}) as Record<string, unknown>;
    if (loose && before.as !== undefined) before.as = [before.as, one].flat();
    else if (!loose || last !== BROKEN) kept.push(one);
    if (!loose) last = one;
  }
  return kept;
}

const OPERATION = `['"‘“]?(?:set|style|replace|arrange|remove|text|rebuild|add|duplicate|delete|move|background|deck|undo)['"’”]?`;
/** “使用 set 操作”, “using the style operation”: the ways to name an operation, to be left out. */
const NAMES = [
  `(?:使用|通过|利用|采用|用)\\s*${OPERATION}\\s*(?:操作|指令|命令|工具|功能)(?:来|，)?\\s*`,
  '(?:使用|用)占位符\\s*\\{pages?\\}\\s*(?:来)?',
  `\\s*\\b(?:using|with|via|through) (?:the |an? )?${OPERATION}(?: and (?:the )?${OPERATION})? operations?\\b`,
  `\\b(?:use )?the ${OPERATION} operations? to `,
].map((name) => new RegExp(name, 'gi'));
/** The layouts as the person would call them. */
const LAYOUTS: Record<string, [zh: string, en: string]> = {
  twocolumn: ['两栏', 'two-column'],
  comparison: ['对比', 'comparison'],
  dashboard: ['看板', 'dashboard'],
  metrics: ['数字卡片', 'cards'],
  bullets: ['要点', 'bullet'],
  process: ['流程', 'process'],
  statement: ['一句话', 'statement'],
  chart: ['图表', 'chart'],
  table: ['表格', 'table'],
  closing: ['结束页', 'closing'],
  cover: ['封面', 'cover'],
  section: ['章节页', 'section'],
  agenda: ['目录', 'agenda'],
};
const QUOTED = `['"‘“](${Object.keys(LAYOUTS).join('|')})['"’”]`;
/** ‘comparison’（对比）布局, 布局是‘comparison’（对比）, the 'twoColumn' layout. */
const LAYOUT_ZH = new RegExp(
  `(布局(?:是|为|用)?\\s*)?${QUOTED}(?:\\s*[（(][^（()）]{1,8}[)）])?(\\s*布局)?`,
  'gi',
);
const LAYOUT_EN = new RegExp(`${QUOTED}(?= layout)`, 'gi');
/** What the person reads, without the names that only the model and we have for things. */
function plainly(text: string): string {
  const said = NAMES.reduce((words, name) => words.replace(name, ''), text).replace(/将将/g, '将');
  const own = (name: string, at: 0 | 1) => LAYOUTS[name.toLowerCase()][at];
  return said
    .replace(LAYOUT_EN, (_all, name: string) => own(name, 1))
    .replace(LAYOUT_ZH, (all: string, before = '', name: string, after = '') =>
      before || after ? `${before}${own(name, 0)}${after.trim()}` : all,
    );
}

/** Reads the model's answer about a deck. */
export function readAnswer(raw: string): Answer | undefined {
  const answer = readGiven(raw, { plainly, marks: ['op', 'layout'], gathered });
  return answer && { ...answer, read: answer.read.map(Number).filter(Number.isInteger) };
}
