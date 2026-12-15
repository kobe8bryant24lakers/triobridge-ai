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
      label: t('做一份 PPT', 'Make a Deck'),
      description: t('从想法和资料生成整套演示', 'Build a whole deck from an idea and your files'),
      needsInstruction: true,
    };
  if (kind === 'slides')
    return {
      ...base,
      id: 'slides',
      label: t('修改选中的页', 'Change Selected Slides'),
      description: t('改文字、版式、背景或顺序', 'Change text, layout, background or order'),
      needsInstruction: true,
    };
  return {
    ...base,
    id: 'chart',
    label: t('数据图表', 'Chart'),
    description: t('用表格数据生成可编辑的图表', 'Make an editable chart from table data'),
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
