import { t } from '../../i18n';
import { MAX_SOURCE_LENGTH } from '../../core/tasks';
import type {
  FormulaTarget,
  HostBridge,
  HostKind,
  ReportContent,
  SelectionSnapshot,
  SlideContent,
  TableContent,
  TaskSpec,
  WriteKind,
} from '../../core/types';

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

/** The heading over a result. */
export function resultTitle(task: TaskSpec, host: HostKind): string {
  if (task.output === 'formula') return t('公式', 'Formula');
  if (task.output === 'document') return t('报告', 'Report');
  if (task.output === 'table') return t('新工作表', 'New sheet');
  if (task.output === 'outline') return t('大纲', 'Outline');
  if (host === 'excel' || task.id === 'ask') return t('回答', 'Answer');
  if (task.id === 'summarize') return t('摘要', 'Summary');
  if (task.id === 'translate') return t('译文', 'Translation');
  return t('草稿', 'Draft');
}

export function characters(count: number): string {
  return `${count.toLocaleString()}${t(' 字符', count === 1 ? ' character' : ' characters')}`;
}

const plural = (count: number, one: string, many: string) => (count === 1 ? one : many);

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
  // An answer is about the selection, not a replacement for it.
  const answer = bridge.host === 'word' && task.id === 'ask';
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
