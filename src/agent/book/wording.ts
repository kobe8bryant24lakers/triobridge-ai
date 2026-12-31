import { duration, t } from '../../i18n';
import { shownAs } from '../../workbook/numbers';
import {
  addressOf,
  columnName,
  columnsOf,
  isColumns,
  rowsOf,
  type Area,
} from '../../workbook/refs';
import type { ChartType, Look, Rule } from '../../workbook/types';
import type { BookChange } from './changes';
import type { Preview } from './preview';
import type { Broken } from './review';
import type { Why } from './checks';
import type { Step, TurnState } from './turn';

/** 1、2 和 3, or 1, 2 and 3. */
function listed(words: (string | number)[]): string {
  const all = words.map(String);
  const last = all.pop() ?? '';
  return all.length ? all.join(t('、', ', ')) + t('、', ' and ') + last : last;
}
const some = (n: number, noun: string) => `${n} ${noun}${n === 1 ? '' : 's'}`;
/** “…”, or 「…」 in Chinese texts that have quotes already. */
const named = (name: string) => `“${name}”`;
const colon = () => t('：', ': ');

const CHARTS: Record<ChartType, () => string> = {
  column: () => t('柱形图', 'column chart'),
  bar: () => t('条形图', 'bar chart'),
  line: () => t('折线图', 'line chart'),
  area: () => t('面积图', 'area chart'),
  pie: () => t('饼图', 'pie chart'),
  doughnut: () => t('圆环图', 'doughnut chart'),
  scatter: () => t('散点图', 'scatter chart'),
  'stacked column': () => t('堆积柱形图', 'stacked column chart'),
  'stacked bar': () => t('堆积条形图', 'stacked bar chart'),
};
const capital = (text: string) => text.charAt(0).toUpperCase() + text.slice(1);

/** Rows or columns by their numbers or letters: 4, 7–9. */
function lines(areas: Area[], columns: boolean): string {
  const shown = areas.slice(0, 6).map(({ top, bottom, left, right }) => {
    const [from, to] = columns ? [columnName(left), columnName(right)] : [top, bottom];
    return from === to ? String(from) : `${from}–${to}`;
  });
  return shown.join(t('、', ', ')) + (areas.length > 6 ? t(' 等', ' and more') : '');
}

/** What is set on cells, in words. */
function looks({ look, width, like }: Extract<BookChange, { kind: 'format' }>): string {
  if (like) return t(`和 ${addressOf(like)} 一样的格式`, `the looks of ${addressOf(like)}`);
  const LOOKS: [keyof Look, () => string][] = [
    ['number', () => t(`数字格式 ${look.number}`, `number format ${look.number}`)],
    ['bold', () => (look.bold ? t('加粗', 'bold') : t('不加粗', 'not bold'))],
    ['italic', () => (look.italic ? t('斜体', 'italic') : t('不斜体', 'not italic'))],
    [
      'underline',
      () => (look.underline ? t('下划线', 'underlined') : t('无下划线', 'not underlined')),
    ],
    ['size', () => t(`字号 ${look.size}`, `${look.size} pt`)],
    ['font', () => t(`字体 ${look.font}`, look.font!)],
    ['color', () => t('文字颜色', 'text color')],
    ['fill', () => (look.fill === 'none' ? t('去掉填充', 'no fill') : t('填充颜色', 'fill'))],
    [
      'align',
      () =>
        ({
          left: t('左对齐', 'left'),
          center: t('居中', 'centered'),
          right: t('右对齐', 'right'),
          general: t('默认对齐', 'default alignment'),
        })[look.align!],
    ],
    ['wrap', () => (look.wrap ? t('自动换行', 'wrapped') : t('不换行', 'not wrapped'))],
    ['lines', () => t('边框', 'borders')],
  ];
  const all = LOOKS.flatMap(([key, say]) => (look[key] === undefined ? [] : [say()]));
  if (width !== undefined)
    all.push(
      width === 'fit' ? t('列宽适应内容', 'width to fit') : t(`列宽 ${width}`, `width ${width}`),
    );
  return all.join(t('、', ', '));
}

/** When a rule colors cells, with its limits as the cells show them. */
function condition({ when }: Rule, code = ''): string {
  const shown = (value: number | string) => {
    if (typeof value !== 'number' || !code) return String(value);
    return code.includes('%')
      ? `${Number((value * 100).toPrecision(10))}%`
      : (shownAs(value, code) ?? String(value));
  };
  switch (when.is) {
    case 'below':
      return t(`小于 ${shown(when.value)} `, `below ${shown(when.value)}`);
    case 'above':
      return t(`大于 ${shown(when.value)} `, `above ${shown(when.value)}`);
    case 'at least':
      return t(`不小于 ${shown(when.value)} `, `at least ${shown(when.value)}`);
    case 'at most':
      return t(`不大于 ${shown(when.value)} `, `at most ${shown(when.value)}`);
    case 'equal':
      return t(`等于 ${shown(when.value)} `, `equal to ${shown(when.value)}`);
    case 'between': {
      const [from, to] = [shown(when.from), shown(when.to)];
      return t(`${from} 到 ${to} 之间`, `between ${from} and ${to}`);
    }
    case 'containing':
      return t(`包含“${when.text}”`, `with “${when.text}”`);
    case 'duplicate':
      return t('重复', 'that repeat');
    case 'empty':
      return t('为空', 'that are empty');
    case 'error':
      return t('有错误', 'with errors');
    case 'largest':
      return t(`最大的 ${when.count} 个`, `with the ${when.count} largest values`);
    case 'smallest':
      return t(`最小的 ${when.count} 个`, `with the ${when.count} smallest values`);
    case 'formula':
      return t(`满足 ${when.formula} `, `where ${when.formula}`);
  }
}

/** One change in a line, for the person. */
export function changeText(change: BookChange): string {
  const at = change.at && addressOf(change.at);
  switch (change.kind) {
    case 'set': {
      if (change.formula) return `${at}${colon()}${t('公式', 'formula')} ${change.formula}`;
      const entries = change.entries.flat().filter((entry) => entry !== null);
      const n = entries.length;
      if (entries.every((entry) => entry === ''))
        return `${at}${colon()}${t(`清空 ${n} 格`, `${some(n, 'cell')} emptied`)}`;
      return `${at}${colon()}${t(`写入 ${n} 格`, `${some(n, 'cell')} written`)}`;
    }
    case 'column':
      return `${at}${colon()}${t(`新增一列“${change.name}”`, `new column “${change.name}”`)}${change.formula ? `${t('，', ', ')}${change.formula}` : ''}`;
    case 'rows':
      return `${at}${colon()}${t(`新增 ${rowsOf(change.area)} 行`, some(rowsOf(change.area), 'new row'))}`;
    case 'total':
      return `${at}${colon()}${t(`合计行（${listed(change.of)}）`, `a total row for ${listed(change.of)}`)}`;
    case 'clean': {
      const n = change.cells.length;
      return `${at}${colon()}${n ? t(`整理 ${n} 格`, `${some(n, 'cell')} tidied`) : t('统一格式', 'one format for each column')}`;
    }
    case 'replace': {
      const n = change.cells.length;
      return t(
        `把“${change.find}”换成“${change.with}”，共 ${n} 格`,
        `“${change.find}” replaced by “${change.with}” in ${some(n, 'cell')}`,
      );
    }
    case 'compute': {
      const { times, plus, round, formula } = change.what;
      const what = [
        formula && t(`按 ${formula} 逐格换算`, `each worked out as ${formula}`),
        times !== undefined && times !== 1 && `× ${times}`,
        plus && (plus > 0 ? `+ ${plus}` : `− ${-plus}`),
        round !== undefined && t(`保留 ${round} 位小数`, `rounded to ${some(round, 'decimal')}`),
      ].filter(Boolean);
      const n = change.cells.length;
      return `${at}${colon()}${what.join(t('，', ', '))}${t(`，共 ${n} 格`, `, ${some(n, 'cell')}`)}`;
    }
    case 'sort':
      return `${at}${colon()}${t('按', 'sorted by ')}${listed(
        change.by.map(({ name, down }) =>
          down ? t(`“${name}”从大到小`, `${name}, largest first`) : t(`“${name}”`, name),
        ),
      )}${t('排序', '')}`;
    case 'delete': {
      const { areas, what } = change;
      const where = `${change.sheet}${colon()}`;
      if (what === 'columns') {
        const n = areas.reduce((sum, area) => sum + columnsOf(area), 0);
        return `${where}${t(`删除 ${n} 列（${lines(areas, true)}）`, `${some(n, 'column')} deleted (${lines(areas, true)})`)}`;
      }
      const n = areas.reduce((sum, area) => sum + rowsOf(area), 0);
      const kind =
        what === 'repeated'
          ? [`${n} 个重复行`, some(n, 'repeated row')]
          : what === 'empty'
            ? [`${n} 个空行`, some(n, 'empty row')]
            : [`${n} 行`, some(n, 'row')];
      return `${where}${t(`删除 ${kind[0]}（第 ${lines(areas, false)} 行）`, `${kind[1]} deleted (${lines(areas, false)})`)}`;
    }
    case 'insert': {
      const { area } = change;
      const columns = isColumns(area);
      const n = columns ? columnsOf(area) : rowsOf(area);
      return `${at}${colon()}${columns ? t(`插入 ${n} 列`, `${some(n, 'column')} inserted`) : t(`插入 ${n} 行`, `${some(n, 'row')} inserted`)}`;
    }
    case 'format':
      return `${change.areas
        .slice(0, 3)
        .map((area) => addressOf(area))
        .join(t('、', ', '))}${change.areas.length > 3 ? '…' : ''}${colon()}${looks(change)}`;
    case 'highlight':
      return `${at}${colon()}${t(`${condition(change.rule, change.code)}的单元格变色`, `cells ${condition(change.rule, change.code)} get a color`)}`;
    case 'options':
      return `${at}${colon()}${t('下拉选项 ', 'a dropdown with ')}${change.list.slice(0, 6).join(t('、', ', '))}${change.list.length > 6 ? '…' : ''}`;
    case 'table':
      return `${at}${colon()}${t(`设为表格${change.name ? named(change.name) : ''}`, `an Excel table${change.name ? ` ${named(change.name)}` : ''}`)}`;
    case 'view': {
      const { frozen, filter, rows } = change;
      const parts = [
        frozen &&
          (frozen.rows || frozen.columns
            ? t('冻结表头', 'the header stays in sight')
            : t('取消冻结', 'nothing is frozen any more')),
        filter === null
          ? t('取消筛选', 'the filter is off')
          : rows !== undefined
            ? t(`筛选后显示 ${rows} 行`, `a filter that shows ${some(rows, 'row')}`)
            : filter && t('加上筛选按钮', 'filter buttons'),
      ].filter(Boolean);
      return `${change.sheet}${colon()}${parts.join(t('，', ', '))}`;
    }
    case 'summary': {
      const what = t(
        `按${listed(change.by)}汇总${listed(change.show)}，共 ${change.groups} 组`,
        `${listed(change.show)} by ${listed(change.by)}, ${some(change.groups, 'group')}`,
      );
      return change.onNew
        ? t(`新工作表“${change.onNew}”：${what}`, `New sheet “${change.onNew}”: ${what}`)
        : `${at}${colon()}${what}`;
    }
    case 'chart': {
      const { type, title } = change.chart;
      return `${change.sheet}${colon()}${t(`${CHARTS[type]()}“${title}”`, `${CHARTS[type]()} “${title}”`)}`;
    }
    case 'rechart': {
      const { called: name, type, title } = change;
      return t(
        `图表“${name}”${type ? `改成${CHARTS[type]()}` : ''}${title !== undefined ? `${type ? '，' : ''}标题“${title}”` : ''}`,
        `Chart “${name}”: ${[type && `now a ${CHARTS[type]()}`, title !== undefined && `title “${title}”`].filter(Boolean).join(', ')}`,
      );
    }
    case 'unchart':
      return t(`删除图表“${change.called}”`, `Chart “${change.called}” deleted`);
    case 'sheet':
      return t(
        `新工作表“${change.name}”：${rowsOf(change.area)} 行 ${columnsOf(change.area)} 列`,
        `New sheet “${change.name}”: ${some(rowsOf(change.area), 'row')}, ${some(columnsOf(change.area), 'column')}`,
      );
    case 'rename':
      return t(
        `工作表“${change.from}”改名为“${change.to}”`,
        `Sheet “${change.from}” is now “${change.to}”`,
      );
    case 'drop':
      return t(`删除工作表“${change.name}”`, `Sheet “${change.name}” deleted`);
    case 'undo':
      if (change.bare)
        return t(
          change.requests > 1
            ? `换掉前 ${change.requests} 次要求做的内容`
            : '换掉上一次要求做的内容',
          `What the last ${change.requests > 1 ? `${change.requests} requests` : 'request'} made is replaced`,
        );
      return t(
        change.requests > 1 ? `撤销前 ${change.requests} 次要求的改动` : '撤销上一次要求的改动',
        `The changes of the last ${change.requests > 1 ? `${change.requests} requests` : 'request'} taken back`,
      );
  }
}

/** A change as it is listed. */
export interface ChangeLine {
  /** The changes it stands for. */
  ids: string[];
  text: string;
  /** The cells to go to. */
  at?: Area;
  preview?: Preview;
}
export function changeLines(changes: BookChange[]): ChangeLine[] {
  // The room that a total row needs is a part of it: one without the other makes no sense.
  const isRoom = (change: BookChange | undefined, next: BookChange | undefined) =>
    change?.kind === 'insert' && next?.kind === 'total' && change.op === next.op;
  return changes.flatMap((change, i) => {
    if (isRoom(change, changes[i + 1])) return [];
    return [
      {
        ids: [...(isRoom(changes[i - 1], change) ? [changes[i - 1].id] : []), change.id],
        text: capital(changeText(change)),
        // What is about the whole sheet has no cells of its own.
        ...(change.at && change.kind !== 'delete' && { at: change.at }),
        ...(change.preview && { preview: change.preview }),
      },
    ];
  });
}

/** An error that changes have brought about, for the person. */
export const issueText = ({ at, error }: Broken): string =>
  error === '='
    ? t(
        `${addressOf(at)} 显示的是公式本身，不是结果`,
        `${addressOf(at)} ${rowsOf(at) > 1 ? 'show' : 'shows'} the formula itself, not what it gives`,
      )
    : t(
        `${addressOf(at)} 现在显示 ${error}`,
        `${addressOf(at)} ${rowsOf(at) > 1 ? 'show' : 'shows'} ${error} now`,
      );

/** Why changes went back to the model. */
export function reason(why: Why, some: string[] = []): string {
  const figures = some.slice(0, 5).join(t('、', ', '));
  const reasons: Record<Why, string> = {
    cannot: t('有的改动做不到', 'something can’t be done'),
    beyond: t('改到了选中的单元格以外', 'it went beyond the selected cells'),
    errors: t('公式会出错', 'a formula would give an error'),
    idle: t('公式没有结果', 'a formula would give nothing'),
    question: t('没有回答问题', 'it didn’t answer the question'),
    needless: t('没有需要改的地方', 'there is nothing to change'),
    chart: t('缺少图表', 'the chart is missing'),
    column: t('没有加上要的那一列', 'the new column is missing'),
    over: t('会盖住已有的内容', 'it would write over what is there'),
    other: t('弄错了列', 'it was about another column'),
    selection: t('改的不是选中的单元格', 'it was about other cells than the selected ones'),
    labels: t('会把不同的内容并成一个', 'it would turn one label into another'),
    sheet: t('没有建要的新工作表', 'the new sheet is missing'),
    single: t('一个数不用写满整列', 'one figure doesn’t need a whole column'),
    copied: t('把别的表里的数字抄了一遍', 'it wrote out the numbers of other sheets'),
    narrow: t('只取了一部分数据', 'it only took a part of the data'),
    claim: t('说的结果和算出来的不一样', 'it said something else than comes out'),
    total: t('缺少合计', 'the total is missing'),
    filled: t('会填上没说要填的空格', 'it would fill cells that nobody asked to fill'),
    sign: t('没有货币符号', 'the currency sign is missing'),
    values: t('会把公式换成固定数值', 'formulas would become plain values'),
    unknown: t(`${figures} 找不到出处`, `no source for ${figures}`),
    empty: t('没有给出改动', 'it gave no changes'),
    gone: t('会删掉没说要删的内容', 'it would delete what nobody asked to delete'),
    left: t('重复行或空行还在', 'repeated or empty rows would still be there'),
  };
  return reasons[why];
}

/** A step of the thought process in a line. What the model thought goes under it. */
export function stepText(step: Step): string {
  switch (step.kind) {
    case 'read': {
      const { sheets, cells, selected, only } = step;
      if (only) return t(`只读了选中的 ${selected}`, `Read only the selected ${selected}`);
      const read = t(
        `读了 ${sheets} 个工作表，${cells.toLocaleString('en-US')} 格`,
        `Read ${some(sheets, 'sheet')}, ${cells.toLocaleString('en-US')} cells`,
      );
      return selected ? `${read}${t(`，选中的是 ${selected}`, `; ${selected} is selected`)}` : read;
    }
    case 'looked':
      return t(`查了 ${step.count} 项数据`, `Looked ${some(step.count, 'thing')} up`);
    case 'thought':
      return t(`思考了 ${duration(step.seconds)}`, `Thought for ${duration(step.seconds)}`);
    case 'returned': {
      const why = step.why.map((one) => reason(one, step.figures)).join(t('；', '; '));
      return t(`重新考虑：${why}`, `Thought again: ${why}`);
    }
    case 'misread':
      return t(
        '回答读不出来，请模型重写',
        'The answer couldn’t be read, so the model wrote it again',
      );
    case 'undone':
      return t(
        step.requests > 1 ? `撤销了前 ${step.requests} 次要求的改动` : '撤销了上一次要求的改动',
        `Took back the changes of the last ${step.requests > 1 ? `${step.requests} requests` : 'request'}`,
      );
    case 'made':
      return `${t(
        `做了 ${step.changes} 项改动，检查结果`,
        `Made ${some(step.changes, 'change')} and checked the result: `,
      )}${
        step.issues
          ? t(`：有 ${step.issues} 处公式出错`, `${some(step.issues, 'new error')}`)
          : t('：没有新的错误', 'no new errors')
      }`;
  }
}

/** What a turn is doing right now. */
export function phaseLabel({ phase, progress }: Pick<TurnState, 'phase' | 'progress'>): string {
  switch (phase) {
    case 'reading':
      return t('正在读取工作簿', 'Reading the workbook');
    case 'looking':
      return t('正在查数据', 'Looking things up');
    case 'checking':
      return t('正在检查结果', 'Checking the result');
    case 'changing':
      return progress && progress.all > 1
        ? t(
            `正在修改 ${Math.min(progress.done + 1, progress.all)}/${progress.all}`,
            `Making change ${Math.min(progress.done + 1, progress.all)} of ${progress.all}`,
          )
        : t('正在修改', 'Making the change');
    default:
      return t('正在思考', 'Thinking');
  }
}
