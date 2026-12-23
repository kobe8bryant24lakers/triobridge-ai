import { t } from '../../i18n';
import { outlineToText } from '../../core/output';
import { parseReport, parseTable, reportToText, tableToText } from '../../core/structured-output';
import { isAnswer, MAX_SOURCE_LENGTH } from '../../core/tasks';
import type {
  FormulaTarget,
  HostBridge,
  HostKind,
  OutputKind,
  ReportContent,
  SelectionSnapshot,
  SlideContent,
  TableContent,
  TaskSpec,
  WriteKind,
} from '../../core/types';
import type { CardKind } from './powerpoint/actions';

/** A formula's context: the table around its target, plus any selection that was read. */
export function formulaSource(target: FormulaTarget, source: string) {
  if (!source.trim()) return target.context;
  const context = JSON.parse(target.context) as Record<string, unknown>;
  // A read Excel selection is JSON: embed it as data, so its quotes are not escaped again.
  let selection: unknown = source;
  try {
    const parsed: unknown = JSON.parse(source);
    if (parsed && typeof parsed === 'object') selection = parsed;
  } catch {
    // Pasted text stays text.
  }
  const full = JSON.stringify({ ...context, selection });
  if (full.length <= MAX_SOURCE_LENGTH) return full;
  // Too long together: keep where the formula goes, and the selection the user chose.
  const brief = JSON.stringify({
    ...context,
    values: undefined,
    displayValues: undefined,
    selection,
  });
  // Still too long: send the selection as it is, as before targets; the write still goes there.
  return brief.length <= MAX_SOURCE_LENGTH ? brief : source;
}

/** The cell of a target's full address, such as E2 for Sheet1!E2. */
export function targetCell(address: string): string {
  return address.slice(address.lastIndexOf('!') + 1);
}

export async function copyText(text: string) {
  if (navigator.clipboard) {
    await navigator.clipboard.writeText(text);
    return;
  }
  const input = document.createElement('textarea');
  input.value = text;
  input.style.position = 'fixed';
  input.style.opacity = '0';
  document.body.append(input);
  input.select();
  try {
    if (!document.execCommand('copy'))
      throw new Error(
        t(
          '复制失败，请选中结果手动复制。',
          "Couldn't copy the result. Select the text and copy it manually.",
        ),
      );
  } finally {
    input.remove();
  }
}

/** A result as plain text, for Copy and earlier runs: reports and tables read as text. */
export function resultText(output: OutputKind, result: string): string {
  try {
    if (output === 'document') return reportToText(parseReport(result));
    if (output === 'table') return tableToText(parseTable(result));
    if (output === 'outline') return outlineToText(result);
  } catch {
    // A result that doesn't parse is shown and copied as the model wrote it.
  }
  return result;
}

/** The heading over a result. */
export function resultTitle(task: TaskSpec, host: HostKind): string {
  if (task.output === 'formula') return t('公式', 'Formula');
  if (task.output === 'document') return t('报告', 'Report');
  if (task.output === 'table') return t('新工作表', 'New sheet');
  if (task.output === 'outline') return t('大纲', 'Outline');
  if (host === 'excel' || isAnswer(task)) return t('回答', 'Answer');
  if (task.id === 'summarize') return t('摘要', 'Summary');
  if (task.id === 'translate') return t('译文', 'Translation');
  return t('草稿', 'Draft');
}

export function characters(count: number): string {
  return `${count.toLocaleString()}${t(' 字符', count === 1 ? ' character' : ' characters')}`;
}

const plural = (count: number, one: string, many: string) => (count === 1 ? one : many);

/** How to undo a write: in the app, or for a new sheet, by deleting it. */
export function undoHint(demo: boolean, kind?: WriteKind): string {
  if (demo) return t('演示文档，真实文件未动', 'Demo only; no file changed');
  if (kind === 'table') return t('删除该工作表即可撤销', 'Delete the sheet to undo');
  return t('可用 Office 撤销', 'Undo in Office');
}

/** A write that was made: what kind, and what the app said about it. */
export interface Write {
  kind: WriteKind;
  /** Where it went, when the app says so, such as the range a formula filled. */
  done?: () => string;
}

/** What a write did, for the card that made it. */
export function writtenText(
  { kind, done }: Write,
  { target, slides }: { target?: FormulaTarget; slides?: SlideContent[] },
): string {
  // A sentence of its own elsewhere; here it stands beside the way to undo it.
  if (done) return done().replace(/[。.]$/, '');
  switch (kind) {
    case 'replace':
      return t('已替换选区', 'Selection replaced');
    case 'insert':
      return t('已插入到光标处', 'Inserted at the cursor');
    case 'document':
      return t('已插入报告', 'Report inserted');
    case 'table':
      return t('已新建工作表', 'Sheet created');
    case 'formula':
      return target
        ? t(`已写入 ${target.address}`, `Written to ${target.address}`)
        : t('已写入公式', 'Formula written');
    case 'slides': {
      const count = slides?.length ?? 0;
      return t(
        `已在末尾添加 ${count} 页`,
        `${count} ${plural(count, 'slide', 'slides')} added at the end`,
      );
    }
  }
}

/** What a text request is doing while it waits: its first result, a change to it, or a report's
    outline. */
export function waitingLabel(task: TaskSpec, stage: 'result' | 'refine' | 'outline'): string {
  if (stage === 'outline') return t('正在列提纲', 'Outlining the report');
  if (stage === 'refine') return t('正在修改', 'Revising');
  if (isAnswer(task)) return t('正在回答', 'Answering');
  switch (task.id) {
    case 'rewrite':
      return t('正在改写', 'Rewriting');
    case 'summarize':
      return t('正在提炼摘要', 'Summarizing');
    case 'translate':
      return t('正在翻译', 'Translating');
    case 'report':
      return t('正在写报告', 'Writing the report');
    case 'formula':
      return t('正在写公式', 'Writing the formula');
    case 'explain':
      return t('正在解释公式', 'Explaining the formula');
    case 'analyze':
      return t('正在分析数据', 'Analyzing the data');
    case 'table':
      return t('正在制作表格', 'Making the table');
    case 'outline':
      return t('正在写大纲', 'Writing the outline');
    case 'organize':
      return t('正在整理要点', 'Organizing the points');
    default:
      return t('正在起草', 'Drafting');
  }
}

/** What a result holds, beside its title: slides, sections, rows, or characters. */
export function resultCount(
  task: TaskSpec,
  parsed: { slides?: SlideContent[]; report?: ReportContent; table?: TableContent },
  text: string,
): string | undefined {
  const { slides, report, table } = parsed;
  if (slides) {
    const bullets = slides.reduce((count, slide) => count + slide.bullets.length, 0);
    return t(
      `${slides.length} 页 · ${bullets} 条要点`,
      `${slides.length} ${plural(slides.length, 'slide', 'slides')} · ${bullets} ${plural(bullets, 'bullet', 'bullets')}`,
    );
  }
  if (report) {
    const tables = report.sections.filter((section) => section.table).length;
    return t(
      `${report.sections.length} 节 · ${tables} 张表`,
      `${report.sections.length} ${plural(report.sections.length, 'section', 'sections')} · ${tables} ${plural(tables, 'table', 'tables')}`,
    );
  }
  if (table) {
    const formulas = table.rows.flat().filter((cell) => cell && typeof cell === 'object').length;
    return t(
      `${table.rows.length} 行 · ${table.headers.length} 列 · ${formulas} 个公式`,
      `${table.rows.length} ${plural(table.rows.length, 'row', 'rows')} · ${table.headers.length} ${plural(table.headers.length, 'column', 'columns')} · ${formulas} ${plural(formulas, 'formula', 'formulas')}`,
    );
  }
  return task.output === 'formula' ? undefined : characters(text.length);
}

export interface WriteOptions {
  /** The main write; none when the main action is Copy. */
  primary?: { kind: WriteKind; label: string };
  /** Insert at cursor is offered beside a main action that is not itself an insert. */
  insert: boolean;
  /** A formula can be filled down its column (Office.js with a captured target). */
  fill: boolean;
  /** Copy is the main action: answers, and results the host cannot write. */
  copyPrimary: boolean;
}

/** How a result can be used: the main write and its alternatives. */
export function writeOptions(
  task: TaskSpec,
  bridge: HostBridge,
  snapshot: SelectionSnapshot | undefined,
  formulaTarget?: FormulaTarget,
): WriteOptions {
  const { capabilities } = bridge;
  // An answer is about the selection, not a replacement for it, in every app.
  const answer = isAnswer(task);
  const canReplace =
    capabilities.replace && Boolean(snapshot?.replace) && task.output === 'text' && !answer;
  const canInsert = capabilities.insert && task.output === 'text';
  const primary: WriteOptions['primary'] = answer
    ? undefined
    : canReplace
      ? { kind: 'replace', label: t('替换选区', 'Replace selection') }
      : canInsert
        ? { kind: 'insert', label: t('插入到光标处', 'Insert at cursor') }
        : capabilities.document && task.output === 'document'
          ? { kind: 'document', label: t('插入报告', 'Insert report') }
          : capabilities.table && task.output === 'table'
            ? { kind: 'table', label: t('创建新工作表', 'Create sheet') }
            : capabilities.formula && task.output === 'formula'
              ? {
                  kind: 'formula',
                  label: formulaTarget
                    ? t(`写入 ${formulaTarget.address}`, `Write to ${formulaTarget.address}`)
                    : t('写入选中单元格', 'Write to selected cell'),
                }
              : capabilities.slides && task.output === 'outline'
                ? { kind: 'slides', label: t('创建幻灯片', 'Create slides') }
                : undefined;
  return {
    primary,
    insert: canInsert && primary?.kind !== 'insert',
    fill: task.output === 'formula' && Boolean(bridge.formulaTarget),
    copyPrimary: !primary,
  };
}

/** An example of a change to ask for, of what a card shows: its result, or PowerPoint's own. */
export function refineExample(kind: CardKind | TaskSpec['output'] = 'text'): string {
  switch (kind) {
    case 'formula':
      return t('要怎么改？例如：改成求平均', 'e.g. average them instead');
    case 'table':
      return t('要怎么改？例如：加一列负责人', 'e.g. add an owner column');
    case 'document':
      return t('要怎么改？例如：加一节风险', 'e.g. add a section on risks');
    case 'outline':
      return t('要怎么改？例如：加一页下一步', 'e.g. add a slide on next steps');
    case 'deck':
      return t('要怎么改？例如：第 3 页换成对比', 'e.g. make slide 3 a comparison');
    case 'slides':
      return t('要怎么改？例如：标题再短一点', 'e.g. make the title shorter');
    case 'redesign':
      return t('要怎么改？例如：拆成两页', 'e.g. split it into two slides');
    case 'chart':
      return t('要怎么改？例如：换成折线图', 'e.g. make it a line chart');
    default:
      return t('要怎么改？例如：再短一点', 'e.g. make it shorter');
  }
}

/** The empty box after a write: on to the next thing. */
export function nextPlaceholder(host: HostKind): string {
  switch (host) {
    case 'word':
      return t('选中下一段，继续输入要求', 'Select the next passage, then type');
    case 'excel':
      return t('选中下一处数据，继续输入要求', 'Select the next cells, then type');
    case 'powerpoint':
      return t('继续输入要求，或选中要改的页', 'Type, or select slides to change');
  }
}

/** The example shown in an empty request box for a task, or for Auto. */
export function taskPlaceholder(taskId: string, host: HostKind): string {
  switch (taskId) {
    case 'auto':
      return host === 'excel'
        ? t('例如：哪个区域增长最快？', 'e.g. which region leads?')
        : host === 'powerpoint'
          ? t('例如：季度经营汇报，10 页', 'e.g. a 10-slide review')
          : t('例如：更正式一些', 'e.g. make it more formal');
    case 'deck':
      return t(
        '例如：季度经营汇报，10 页，面向管理层',
        'Example: a quarterly business review, 10 slides, for management',
      );
    case 'slides':
      return t(
        '例如：标题改短，先写结论',
        'Example: Shorten the titles and lead with the conclusion.',
      );
    case 'redesign':
      return t(
        '例如：做成数据看板，或拆成两页',
        'Example: Make it a dashboard, or split it into two slides.',
      );
    case 'chart':
      return t('例如：按月份比较各区域销售额', 'Example: Compare sales by region and month.');
    case 'formula':
      return t(
        '例如：计算每个区域的毛利率（毛利 ÷ 销售额）',
        "Example: Calculate each region's margin (profit ÷ revenue).",
      );
    case 'outline':
      return t(
        '例如：为季度工作回顾生成 5 页演示大纲，面向团队成员',
        "Example: Create a five-slide outline for the team's quarterly review.",
      );
    case 'ask':
      return host === 'word'
        ? t('例如：这段内容的重点是什么？', 'Example: What is the main point here?')
        : host === 'powerpoint'
          ? t('例如：这页讲清楚了吗？', 'Example: Is this slide clear?')
          : t(
              '例如：哪个区域的季度合计最高？',
              'Example: Which region has the highest quarterly total?',
            );
    case 'chat':
      return host === 'powerpoint'
        ? t('例如：帮我梳理一份 PPT 的思路', 'Example: Help me plan a presentation')
        : t('例如：这个插件怎么用？', 'Example: How do I use this add-in?');
    case 'generate':
      return t(
        '例如：写一封项目进度邮件，包含已完成事项和下周计划',
        "Example: Draft a project update email with completed tasks and next week's plan.",
      );
    case 'report':
      return t(
        '例如：生成项目验收报告，包含指标对比表、风险与行动计划',
        'Example: Create an acceptance report with a metrics table, risks, and an action plan.',
      );
    case 'table':
      return t(
        '例如：创建项目进度表，包含负责人、计划工时、实际工时和差异公式',
        'Example: Create a project tracker with an owner, planned hours, actual hours, and a variance formula.',
      );
    default:
      return t(
        '例如：语气更简洁，保留所有数字与专业术语',
        'Example: Use a concise tone and keep all numbers and technical terms.',
      );
  }
}
