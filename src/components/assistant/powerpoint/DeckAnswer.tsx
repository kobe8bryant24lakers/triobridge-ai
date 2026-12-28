import { useId, useState, type ReactNode, type Ref } from 'react';
import type { NewSlides } from '../../../agent/deck/changes';
import { patchesOf } from '../../../agent/deck/review';
import type { TurnState } from '../../../agent/deck/turn';
import { changeLines, reason, valuesOf, type ChangeLine } from '../../../agent/deck/wording';
import { t } from '../../../i18n';
import { PATCH_LABELS } from '../../../presentation/editing';
import { WIDE } from '../../../presentation/render';
import type { PresentationSnapshot } from '../../../presentation/types';
import { Button } from '../../../ui/Button';
import { AlertCircle, Check, Undo2 } from '../../../ui/icons';
import { ChangeValue, editOutcome, OutcomeNotes } from '../../EditOutcome';
import { SlideCanvas } from '../../SlideCanvas';
import { WordTextPreview } from '../../WordTextPreview';
import { FailureNote, type FailureNoteProps } from '../../workbench/FailureNote';
import { Waiting, type WaitingInfo } from '../../workbench/Waiting';
import { DeckThoughts } from './DeckThoughts';

/** New slides as they will look, small, and one of them large when it is pressed. */
function NewSlidePictures({ made, size }: { made: NewSlides; size: PresentationSnapshot['size'] }) {
  const { slides, context, theme } = made;
  const [large, setLarge] = useState<number>();
  return (
    <ul className="deck-answer__pictures">
      {slides.map((slide, i) => (
        <li key={i} data-large={large === i ? '' : undefined}>
          <button
            type="button"
            aria-expanded={large === i}
            aria-label={
              slides.length > 1
                ? t(`第 ${i + 1} 页：${slide.title}`, `Slide ${i + 1}: ${slide.title}`)
                : slide.title
            }
            title={large === i ? t('缩小', 'Make smaller') : t('放大', 'Enlarge')}
            onClick={() => setLarge(large === i ? undefined : i)}
          >
            <SlideCanvas
              page={slide}
              index={i}
              total={slides.length}
              context={context}
              theme={theme}
              size={size ?? WIDE}
              label={slide.title}
              decorative
            />
          </button>
          <span aria-hidden="true">{slide.title}</span>
        </li>
      ))}
    </ul>
  );
}

/** What each object of a line had, and what it gets. */
function Values({ line, before }: { line: ChangeLine; before: PresentationSnapshot }) {
  const mixed = t('混合样式', 'mixed');
  return (
    <details className="deck-answer__values">
      <summary>{t('查看改动', 'Show changes')}</summary>
      <dl>
        {valuesOf(line, before).map(({ id, object, values }) => (
          <div key={id}>
            <dt>{object}</dt>
            {values.map(({ key, from, to }) =>
              key === 'text' ? (
                <dd key={key} className="deck-answer__text">
                  <del>{String(from ?? '')}</del>
                  <ins>{String(to)}</ins>
                </dd>
              ) : (
                <dd key={key}>
                  {PATCH_LABELS[key]}
                  {t('：', ': ')}
                  <ChangeValue value={from} empty={mixed} /> →{' '}
                  <ChangeValue value={to} empty={mixed} />
                </dd>
              ),
            )}
          </div>
        ))}
      </dl>
    </details>
  );
}

function Line({
  line,
  before,
  lead,
  onGoTo,
}: {
  line: ChangeLine;
  before: PresentationSnapshot;
  lead: ReactNode;
  onGoTo?: (slideId: string) => void;
}) {
  const { slideId } = line;
  return (
    <li>
      {lead}
      {slideId && onGoTo && (
        <button type="button" className="deck-answer__go" onClick={() => onGoTo(slideId)}>
          {t('去这一页', 'Go to slide')}
        </button>
      )}
      {line.made && <NewSlidePictures made={line.made} size={before.size} />}
      {line.edits.length > 0 && <Values line={line} before={before} />}
    </li>
  );
}

/** Changes that wait for the person: tick what to apply. */
function ProposalList({
  state,
  busy,
  onLeave,
  onApply,
  onDiscard,
  onAlways,
}: {
  state: TurnState;
  busy: boolean;
} & Required<Pick<DeckAnswerProps, 'onLeave' | 'onApply' | 'onDiscard' | 'onAlways'>>) {
  const id = useId();
  const { question, fewer, gone, doubt, unsure } = state;
  const figures = unsure?.slice(0, 5).join(t('、', ', '));
  // Why it asks, where it otherwise wouldn't.
  const why = question
    ? t(
        '你问的是问题，所以没有直接改。要改就点“应用”。',
        'You asked a question, so nothing was changed. Apply this if you want it.',
      )
    : fewer
      ? t(
          `这样改后，${fewer.from} 页会只剩 ${fewer.to} 页，所以还没有改。确定要改就点“应用”。`,
          `This would leave ${fewer.to} of ${fewer.from} slides, so nothing was changed yet. Apply it if you want that.`,
        )
      : gone
        ? t(
            `这样会删掉第 ${gone.join('、')} 页，而你没有这样要求，所以还没有改。确定要删就点“应用”。`,
            `This would delete slide${gone.length > 1 ? 's' : ''} ${gone.join(', ')}, which you didn’t ask for, so nothing was changed yet. Apply it if you want that.`,
          )
        : doubt
          ? t(
              `这样改可能不是你要的：${reason(doubt)}。所以还没有改，合适就点“应用”。`,
              `This may not be what you asked for: ${reason(doubt)}. Nothing was changed yet; apply it if it is right.`,
            )
          : figures &&
            t(
              `图表或表格里的 ${figures} 在演示稿、资料和对话里都找不到，所以还没有改。核对后再点“应用”。`,
              `${figures} in the chart or table ${unsure!.length > 1 ? 'are' : 'is'} in none of the slides, files and messages, so nothing was changed yet. Check before you apply it.`,
            );
  const { changes, before, left = [] } = state.proposal!;
  const lines = changeLines(changes, before);
  const ticked = ({ ids }: ChangeLine) => !left.includes(ids[0]);
  const chosen = lines.filter(ticked);
  const toggle = (line: ChangeLine) =>
    onLeave(
      ticked(line) ? [...left, ...line.ids] : left.filter((change) => !line.ids.includes(change)),
    );
  return (
    <div role="group" aria-labelledby={`${id}-title`} className="deck-answer__proposal">
      <h3 id={`${id}-title`}>
        {why ? t('要这样改吗？', 'Change it like this?') : t('准备这样改', 'Proposed changes')}
      </h3>
      {why && <p className="field-help">{why}</p>}
      <ul className="deck-answer__lines">
        {lines.map((line) => (
          <Line
            key={line.ids[0]}
            line={line}
            before={before}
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
      <div className="deck-answer__actions">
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

export interface DeckAnswerProps {
  state: TurnState;
  panelRef?: Ref<HTMLElement>;
  /** Something runs in the pane: nothing can be pressed. */
  busy: boolean;
  /** This turn is under way. */
  waiting?: WaitingInfo;
  failure?: FailureNoteProps;
  /** Says which of the proposed changes aren't ticked, and applies the others. */
  onLeave?: (ids: string[]) => void;
  onApply?: () => void;
  onDiscard?: () => void;
  /** Switches to Auto-edit for the changes to come. */
  onAlways?: () => void;
  /** The changes of this turn can be taken back. */
  onUndo?: () => void;
  onGoTo?: (slideId: string) => void;
}

/** The assistant's side of a turn: what it says, what it did or would do, and the way back. */
export function DeckAnswer({
  state,
  panelRef,
  busy,
  waiting,
  failure,
  onLeave,
  onApply,
  onDiscard,
  onAlways,
  onUndo,
  onGoTo,
}: DeckAnswerProps) {
  const { say, earlier, rounds, proposal, issues, omitted, undone, discarded } = state;
  const notes = undone ? [] : [...omitted, ...issues.slice(0, 5).map(({ person }) => person)];
  return (
    <section
      ref={panelRef}
      tabIndex={-1}
      className="deck-answer"
      aria-label={t('回答', 'Answer')}
      aria-busy={Boolean(waiting)}
    >
      <DeckThoughts steps={state.steps} running={Boolean(waiting)} />
      {earlier.map((text, i) => (
        <WordTextPreview key={i} text={text} className="deck-answer__earlier" />
      ))}
      {say && <WordTextPreview text={say} className="deck-answer__say" />}
      {rounds.map(({ changes, before, applied }, i) => (
        <div key={i} className="deck-answer__done" data-undone={undone ? '' : undefined}>
          <ul className="deck-answer__lines">
            {changeLines(changes, before).map((line) => (
              <Line
                key={line.ids[0]}
                line={line}
                before={before}
                onGoTo={undone ? undefined : onGoTo}
                lead={
                  <span className="deck-answer__made">
                    <Check size={16} />
                    {line.text}
                  </span>
                }
              />
            ))}
          </ul>
          {!undone && (
            <OutcomeNotes
              outcome={editOutcome(
                before,
                {
                  summary: '',
                  changes: changes.flatMap(patchesOf),
                },
                applied,
              )}
            />
          )}
        </div>
      ))}
      {notes.length > 0 && (
        <ul className="deck-answer__issues">
          {notes.map((note, i) => (
            <li key={i}>
              <AlertCircle size={16} />
              {note()}
            </li>
          ))}
        </ul>
      )}
      {proposal && !waiting && onLeave && onApply && onDiscard && onAlways && (
        <ProposalList
          state={state}
          busy={busy}
          onLeave={onLeave}
          onApply={onApply}
          onDiscard={onDiscard}
          onAlways={onAlways}
        />
      )}
      {discarded && <p className="field-help">{t('没有应用这些改动。', 'Not applied.')}</p>}
      {waiting && <Waiting {...waiting} lines={!say && !rounds.length} />}
      {failure && !waiting && <FailureNote {...failure} inFooter={Boolean(say || rounds.length)} />}
      {undone ? (
        <p className="field-help" role="status">
          {undone.left
            ? t(
                `已撤销。有 ${undone.left} 处后来改过或无法还原，保持原样。`,
                `Undone. ${undone.left === 1 ? '1 value was' : `${undone.left} values were`} changed since or can’t be restored, and stay.`,
              )
            : t('已撤销，页面和之前一样。', 'Undone. The slides are as they were.')}
        </p>
      ) : (
        onUndo &&
        !waiting && (
          <div className="deck-answer__actions">
            <Button size="compact" icon={<Undo2 size={16} />} disabled={busy} onClick={onUndo}>
              {t('撤销', 'Undo')}
            </Button>
          </div>
        )
      )}
    </section>
  );
}
