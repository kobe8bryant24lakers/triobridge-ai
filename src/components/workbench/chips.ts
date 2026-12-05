import type { HostKind } from '../../core/types';
import { t } from '../../i18n';

export interface InstructionChip {
  label: string;
  /** What the chip adds to the instructions. */
  text: string;
}

/** Quick requests for a task; empty for tasks without common phrasings. */
export function chipsFor(taskId: string, host: HostKind): InstructionChip[] {
  if (taskId === 'rewrite')
    return [
      { label: t('更简短', 'Shorter'), text: t('更简短', 'Make it shorter') },
      { label: t('更正式', 'More formal'), text: t('更正式', 'Make it more formal') },
      { label: t('通俗易懂', 'Plain language'), text: t('用通俗的说法', 'Use plain language') },
      { label: t('保留术语', 'Keep my terms'), text: t('保留我的术语', 'Keep my terms') },
    ];
  if (taskId === 'summarize')
    return [
      { label: t('一句话', 'One sentence'), text: t('一句话概括', 'Summarize in one sentence') },
      { label: t('要点列表', 'Bullets'), text: t('用要点列出', 'Use bullet points') },
      { label: t('只列行动项', 'Actions only'), text: t('只列行动项', 'List actions only') },
    ];
  if (taskId === 'generate' && host === 'word')
    return [
      { label: t('通知', 'Notice'), text: t('写一份通知', 'Write a notice') },
      { label: t('邮件', 'Email'), text: t('写一封邮件', 'Write an email') },
      { label: t('计划', 'Plan'), text: t('写一份计划', 'Write a plan') },
    ];
  if (taskId === 'formula')
    return [
      { label: t('求和', 'Sum'), text: t('求和', 'Sum') },
      { label: t('平均值', 'Average'), text: t('平均值', 'Average') },
      {
        label: t('占总计百分比', 'Percentage of total'),
        text: t('占总计的百分比', 'Percentage of the total'),
      },
    ];
  return [];
}

/** The instructions with a chip's text added: set when empty, otherwise appended. */
export function withChip(instruction: string, text: string): string {
  const current = instruction.replace(/\s+$/, '');
  return current ? current + t('；', '; ') + text : text;
}
