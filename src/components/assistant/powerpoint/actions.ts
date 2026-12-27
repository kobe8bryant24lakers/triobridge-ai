import { t } from '../../../i18n';
import type { TaskSpec } from '../../../core/types';
import type { Material } from '../../../presentation/types';

/**
 * PowerPoint's actions whose result is a card of its own, not a text result. `assist` is the
 * conversation, which decides what to do by itself; the others are tools for one purpose.
 */
export type CardKind = 'assist' | 'deck' | 'slides' | 'redesign' | 'chart';

const CARD_KINDS: readonly string[] = ['deck', 'slides', 'redesign', 'chart'];

export function isCardKind(id: string): id is CardKind {
  return CARD_KINDS.includes(id);
}

/**
 * A card action as a task: its label and description, for the pill, the starters and the
 * tag on a sent message. It never builds a prompt: each card asks the model in its own way.
 */
export function cardTask(kind: CardKind): TaskSpec {
  const base = { instruction: '', needsSource: false, output: 'text' as const };
  if (kind === 'assist')
    return {
      ...base,
      id: 'assist',
      label: t('助手', 'Assistant'),
      description: '',
      needsInstruction: true,
    };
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
      description: t('改整页，或只改选中的对象', 'The slide, or the objects you select'),
      needsInstruction: true,
    };
  if (kind === 'redesign')
    return {
      ...base,
      id: 'redesign',
      label: t('重做选中的页', 'Redesign selected slides'),
      description: t('换成新版式，原页保留', 'New layouts; the original stays'),
    };
  return {
    ...base,
    id: 'chart',
    label: t('数据图表', 'Chart'),
    description: t('用文字或表格里的数字做图表', 'A chart from figures in text or a table'),
  };
}

/** The tools in PowerPoint's "+", for those who know which one they want. */
export function pptActions(): TaskSpec[] {
  return [cardTask('deck'), cardTask('slides'), cardTask('redesign'), cardTask('chart')];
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
