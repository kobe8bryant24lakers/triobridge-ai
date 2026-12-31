import { t } from '../../i18n';
import type { PresentationSnapshot } from '../../presentation/types';
import type { Shown, ShownLine } from '../shared/shown';
import type { NewSlides } from './changes';
import type { TurnState } from './turn';
import { changeLines, reason, stepText, valuesOf, type ChangeLine } from './wording';

/** New slides, to be shown as pictures, and what each object had and gets. */
export interface DeckMore {
  made?: NewSlides;
  size?: PresentationSnapshot['size'];
  objects?: ReturnType<typeof valuesOf>;
}
/** A line goes to its slide. */
export type DeckShown = Shown<DeckMore, string>;

/** Why it asks before it changes anything, where it otherwise wouldn't. */
function whyAsked({ question, fewer, gone, doubt, unsure }: TurnState): string | undefined {
  const figures = unsure?.slice(0, 5).join(t('、', ', '));
  if (question)
    return t(
      '你问的是问题，所以没有直接改。要改就点“应用”。',
      'You asked a question, so nothing was changed. Apply this if you want it.',
    );
  if (fewer)
    return t(
      `这样改后，${fewer.from} 页会只剩 ${fewer.to} 页，所以还没有改。确定要改就点“应用”。`,
      `This would leave ${fewer.to} of ${fewer.from} slides, so nothing was changed yet. Apply it if you want that.`,
    );
  if (gone)
    return t(
      `这样会删掉第 ${gone.join('、')} 页，而你没有这样要求，所以还没有改。确定要删就点“应用”。`,
      `This would delete slide${gone.length > 1 ? 's' : ''} ${gone.join(', ')}, which you didn’t ask for, so nothing was changed yet. Apply it if you want that.`,
    );
  if (doubt)
    return t(
      `这样改可能不是你要的：${reason(doubt)}。所以还没有改，合适就点“应用”。`,
      `This may not be what you asked for: ${reason(doubt)}. Nothing was changed yet; apply it if it is right.`,
    );
  return (
    figures &&
    t(
      `图表或表格里的 ${figures} 在演示稿、资料和对话里都找不到，所以还没有改。核对后再点“应用”。`,
      `${figures} in the chart or table ${unsure!.length > 1 ? 'are' : 'is'} in none of the slides, files and messages, so nothing was changed yet. Check before you apply it.`,
    )
  );
}

/** What an answer about the deck shows. */
export function deckShown(state: TurnState): DeckShown {
  const { say, earlier, rounds, proposal, issues, omitted, undone, discarded } = state;
  const lineOf =
    (before: PresentationSnapshot, proposed: boolean) =>
    (line: ChangeLine): ShownLine<DeckMore, string> => ({
      ids: line.ids,
      text: line.text,
      ...(line.slideId && !proposed && { place: line.slideId }),
      ...((line.made || line.edits.length > 0) && {
        more: {
          ...(line.made && { made: line.made, size: before.size }),
          ...(line.edits.length > 0 && { objects: valuesOf(line, before) }),
        },
      }),
    });
  return {
    ...{ say, earlier, discarded },
    thoughts: state.steps.map((step) => ({
      text: stepText(step),
      ...(step.kind === 'thought' && { thought: step.text }),
      ...('seconds' in step && { seconds: step.seconds }),
    })),
    done: rounds.map(({ changes, before }) =>
      changeLines(changes, before).map(lineOf(before, false)),
    ),
    notes: [...omitted, ...issues.slice(0, 5).map(({ person }) => person)].map((note) => note()),
    proposal: proposal && {
      lines: changeLines(proposal.changes, proposal.before).map(lineOf(proposal.before, true)),
      left: proposal.left ?? [],
      why: whyAsked(state),
    },
    undone:
      undone &&
      (undone.left
        ? t(
            `已撤销。有 ${undone.left} 处后来改过或无法还原，保持原样。`,
            `Undone. ${undone.left === 1 ? '1 value was' : `${undone.left} values were`} changed since or can’t be restored, and stay.`,
          )
        : t('已撤销，页面和之前一样。', 'Undone. The slides are as they were.')),
  };
}
