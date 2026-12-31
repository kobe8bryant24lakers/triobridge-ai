import { t } from '../../i18n';
import type { Shown, ShownLine } from '../shared/shown';
import type { Preview } from './preview';
import type { TurnState } from './turn';
import { changeLines, issueText, stepText, whatStays, whyAsked, type ChangeLine } from './wording';

/** A line is shown in Word by its change, wherever that is by now. */
export type DocShown = Shown<Preview, true>;

/** What an answer about the document shows. */
export function docShown(state: TurnState): DocShown {
  const { say, earlier, rounds, proposal, asks, issues, omitted, undone, discarded } = state;
  const lineOf =
    (proposed: boolean) =>
    ({ ids, text, preview, told, goes }: ChangeLine): ShownLine<Preview, true> => ({
      ...{ ids, text },
      ...(goes && !proposed && { place: true }),
      // Once it is done the line says it, and the document shows what is around it.
      ...(preview && (proposed || !told) && { more: preview }),
    });
  return {
    ...{ say, earlier, discarded },
    thoughts: state.steps.map((step) => ({
      text: stepText(step),
      ...((step.kind === 'thought' || step.kind === 'noted') && { thought: step.text }),
      ...(step.kind === 'thought' && { seconds: step.seconds }),
    })),
    done: rounds.map(({ changes }) => changeLines(changes).map(lineOf(false))),
    notes: [...omitted.map((note) => note()), ...issues.slice(0, 5).map(issueText)],
    proposal: proposal && {
      lines: changeLines(proposal.changes).map(lineOf(true)),
      left: proposal.left ?? [],
      why: asks && whyAsked(asks),
    },
    accepted: state.accepted && !undone ? t('已接受这些修订。', 'Accepted.') : undefined,
    undone:
      undone &&
      (undone.left || undone.stays.length
        ? `${t('已撤销。', 'Undone. ')}${whatStays(undone)}`
        : t('已撤销，文档和之前一样。', 'Undone. The document is as it was.')),
  };
}
