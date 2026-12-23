import { t } from '../../../i18n';
import { assistantTasks } from '../../../core/tasks';
import type { TaskSpec } from '../../../core/types';
import type { Material } from '../../../presentation/types';

/** PowerPoint's actions whose result is a card of its own, not a text result. */
export type CardKind = 'deck' | 'slides' | 'chart';

const CARD_KINDS: readonly string[] = ['deck', 'slides', 'chart'];

export function isCardKind(id: string): id is CardKind {
  return CARD_KINDS.includes(id);
}

/**
 * A card action as a task: its label and description, for the pill, the starters and the
 * tag on a sent message. It never builds a prompt: each card asks the model in its own way.
 */
export function cardTask(kind: CardKind): TaskSpec {
  const base = { instruction: '', needsSource: false, output: 'text' as const };
  if (kind === 'deck')
    return {
      ...base,
      id: 'deck',
      label: t('做一份 PPT', 'Make a deck'),
      description: t('先看规划，再生成整套', 'A plan first, then the deck'),
      needsInstruction: true,
    };
  if (kind === 'slides')
    return {
      ...base,
      id: 'slides',
      label: t('修改选中的页', 'Change selected slides'),
      description: t('改文字、版式、背景或顺序', 'Text, layout, background, order'),
      needsInstruction: true,
    };
  return {
    ...base,
    id: 'chart',
    label: t('数据图表', 'Chart'),
    description: t('用文字或表格里的数字做图表', 'A chart from figures in text or a table'),
  };
}

/**
 * The pill's PowerPoint actions, in order: deck, slides, outline, rewrite, organize, ask, chat,
 * chart.
 */
export function pptActions(): TaskSpec[] {
  return [cardTask('deck'), cardTask('slides'), ...assistantTasks('powerpoint'), cardTask('chart')];
}

/** Text pasted above the box, sent with a deck as one more source, like a file. */
export function pastedSource(text: string): Material {
  return {
    id: 'pasted-text',
    name: t('粘贴的文字', 'Pasted text'),
    kind: 'text',
    text,
    tables: [],
  };
}
