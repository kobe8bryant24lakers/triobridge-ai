import { useId, useState, type ReactNode, type Ref } from 'react';
import type { Thought } from '../../../agent/shared/shown';
import { t } from '../../../i18n';
import { Button } from '../../../ui/Button';
import { AlertCircle, Check, Undo2 } from '../../../ui/icons';
import { FailureNote, type FailureNoteProps } from '../../workbench/FailureNote';
import { Waiting, type WaitingInfo } from '../../workbench/Waiting';
import { Thoughts } from './Thoughts';

/** One line of what a turn does or did. */
export interface ChatLine {
  /** The changes it stands for. */
  ids: string[];
  text: string;
  /** What is to be seen of it, under the line. */
  more?: ReactNode;
  /** Shows the place in the file. */
  onGo?: () => void;
}
export interface ChatProposal {
  lines: ChatLine[];
  /** The changes that aren't ticked. */
  left: string[];
  /** Why it asks, where it otherwise wouldn't. */
  why?: string;
}
/** What can be done with an answer. */
export interface ChatActions {
  /** Says which of the proposed changes aren't ticked, and applies the others. */
  onLeave: (ids: string[]) => void;
  onApply: () => void;
  onDiscard: () => void;
  /** Switches to Auto-edit for the changes to come. */
  onAlways: () => void;
  /** The changes of this turn can be taken back. */
  onUndo?: () => void;
  /** Its tracked changes can be taken over. */
  onAccept?: () => void;
}
/** What the pane says of the turn: whether it goes on, or is stuck. */
export interface ChatRunning {
  panelRef?: Ref<HTMLElement>;
  /** Something runs in the pane: nothing can be pressed. */
  busy: boolean;
  /** This turn is under way. */
  waiting?: WaitingInfo;
  failure?: FailureNoteProps;
}

function Line({ line, go, lead }: { line: ChatLine; go: string; lead: ReactNode }) {
  return (
    <li>
      {lead}
      {line.onGo && (
        <button type="button" className="chat-answer__go" onClick={line.onGo}>
          {go}
        </button>
      )}
      {line.more}
    </li>
  );
}

/** As many of the changes that were made are listed. Proofreading can make a hundred. */
const MOST_LISTED = 8;
/** What was done, the first of it where that is a lot. */
function DoneList({ lines, go, undone }: { lines: ChatLine[]; go: string; undone: boolean }) {
  const [all, setAll] = useState(false);
  const more = lines.length - MOST_LISTED;
  const folds = more > 2 && !all;
  return (
    <>
      <ul className="chat-answer__lines">
        {(folds ? lines.slice(0, MOST_LISTED) : lines).map((line) => (
          <Line
            key={line.ids[0]}
            line={undone ? { ...line, onGo: undefined } : line}
            go={go}
            lead={
              <span className="chat-answer__made">
                <Check size={16} />
                {line.text}
              </span>
            }
          />
        ))}
      </ul>
      {folds && (
        <button
          type="button"
          className="chat-answer__go chat-answer__all"
          onClick={() => setAll(true)}
        >
          {t(`显示其余 ${more} 项改动`, `Show the other ${more} changes`)}
        </button>
      )}
    </>
  );
}

/** Changes that wait for the person: tick what to apply. */
function ProposalList({
  proposal: { lines, left, why },
  busy,
  go,
  onLeave,
  onApply,
  onDiscard,
  onAlways,
}: { proposal: ChatProposal; busy: boolean; go: string } & ChatActions) {
  const id = useId();
  const ticked = ({ ids }: ChatLine) => !left.includes(ids[0]);
  const chosen = lines.filter(ticked);
  const toggle = (line: ChatLine) =>
    onLeave(
      ticked(line) ? [...left, ...line.ids] : left.filter((change) => !line.ids.includes(change)),
    );
  return (
    <div role="group" aria-labelledby={`${id}-title`} className="chat-answer__proposal">
      <h3 id={`${id}-title`}>
        {why ? t('要这样改吗？', 'Change it like this?') : t('准备这样改', 'Proposed changes')}
      </h3>
      {why && <p className="field-help">{why}</p>}
      <ul className="chat-answer__lines">
        {lines.map((line) => (
          <Line
            key={line.ids[0]}
            line={line}
            go={go}
            lead={
              <label className="checkbox-label">
                <input
                  type="checkbox"
                  checked={ticked(line)}
                  disabled={busy}
                  onChange={() => toggle(line)}
                />
                {line.text}
              </label>
            }
          />
        ))}
      </ul>
      <div className="chat-answer__actions">
        <Button variant="primary" disabled={busy || !chosen.length} onClick={onApply}>
          {t(
            `应用 ${chosen.length} 项改动`,
            chosen.length === 1 ? 'Apply 1 change' : `Apply ${chosen.length} changes`,
          )}
        </Button>
        {!why && (
          <Button
            disabled={busy || !chosen.length}
            onClick={() => {
              onAlways();
              onApply();
            }}
          >
            {t('应用，以后不再问', 'Apply, and don’t ask again')}
          </Button>
        )}
        <Button variant="subtle" disabled={busy} onClick={onDiscard}>
          {t('放弃', 'Discard')}
        </Button>
      </div>
    </div>
  );
}

export interface ChatAnswerProps extends ChatRunning, ChatActions {
  thoughts: Thought[];
  /** Its words, and those of the parts before it. */
  say?: ReactNode;
  earlier?: ReactNode;
  /** What was done, part by part, each with what is to be known of it. */
  done: { lines: ChatLine[]; after?: ReactNode }[];
  /** What isn't as it was asked for, or doesn't look right. */
  notes: string[];
  proposal?: ChatProposal;
  /** Changes of an earlier conversation that weren't applied: they have to be asked for again. */
  proposed?: ChatLine[];
  /** The person turned the changes down. */
  discarded?: boolean;
  /** The tracked changes were taken over, in words. */
  accepted?: string;
  /** The changes were taken back, in words. */
  undone?: string;
  /** What the button to the place in the file is called. */
  go: string;
}

/** The assistant's side of a turn: what it says, what it did or would do, and the way back. */
export function ChatAnswer({
  thoughts,
  say,
  earlier,
  done,
  notes,
  proposal,
  proposed,
  discarded,
  accepted,
  undone,
  go,
  panelRef,
  busy,
  waiting,
  failure,
  onUndo,
  onAccept,
  ...actions
}: ChatAnswerProps) {
  const id = useId();
  return (
    <section
      ref={panelRef}
      tabIndex={-1}
      className="chat-answer"
      aria-label={t('回答', 'Answer')}
      aria-busy={Boolean(waiting)}
    >
      <Thoughts steps={thoughts} running={Boolean(waiting)} />
      {earlier}
      {say}
      {done.map(({ lines, after }, i) => (
        <div key={i} className="chat-answer__done" data-undone={undone ? '' : undefined}>
          <DoneList {...{ lines, go }} undone={Boolean(undone)} />
          {!undone && after}
        </div>
      ))}
      {!undone && notes.length > 0 && (
        <ul className="chat-answer__issues">
          {notes.map((note, i) => (
            <li key={i}>
              <AlertCircle size={16} />
              {note}
            </li>
          ))}
        </ul>
      )}
      {proposal && !waiting && (
        <ProposalList proposal={proposal} busy={busy} go={go} {...actions} />
      )}
      {proposed && !discarded && (
        <div role="group" aria-labelledby={`${id}-proposed`} className="chat-answer__proposal">
          <h3 id={`${id}-proposed`}>{t('准备这样改，还没有应用', 'Proposed, not applied')}</h3>
          <ul className="chat-answer__lines">
            {proposed.map((line) => (
              <Line key={line.ids[0]} line={line} go={go} lead={<span>{line.text}</span>} />
            ))}
          </ul>
        </div>
      )}
      {discarded && <p className="field-help">{t('没有应用这些改动。', 'Not applied.')}</p>}
      {waiting && <Waiting {...waiting} lines={!say && !done.length} />}
      {failure && !waiting && <FailureNote {...failure} inFooter={Boolean(say || done.length)} />}
      {(undone || accepted) && (
        <p className="field-help" role="status">
          {undone || accepted}
        </p>
      )}
      {!undone && !waiting && (onUndo || onAccept) && (
        <div className="chat-answer__actions">
          {onAccept && (
            <Button size="compact" icon={<Check size={16} />} disabled={busy} onClick={onAccept}>
              {t('接受修订', 'Accept changes')}
            </Button>
          )}
          {onUndo && (
            <Button size="compact" icon={<Undo2 size={16} />} disabled={busy} onClick={onUndo}>
              {t('撤销', 'Undo')}
            </Button>
          )}
        </div>
      )}
    </section>
  );
}
