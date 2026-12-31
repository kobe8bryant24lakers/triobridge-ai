import { useState } from 'react';
import type { NewSlides } from '../../../agent/deck/changes';
import { patchesOf } from '../../../agent/deck/review';
import type { TurnState } from '../../../agent/deck/turn';
import {
  changeLines,
  reason,
  stepText,
  valuesOf,
  type ChangeLine,
} from '../../../agent/deck/wording';
import { t } from '../../../i18n';
import { PATCH_LABELS } from '../../../presentation/editing';
import { WIDE } from '../../../presentation/render';
import type { PresentationSnapshot } from '../../../presentation/types';
import { ChangeValue, editOutcome, OutcomeNotes } from '../../EditOutcome';
import { SlideCanvas } from '../../SlideCanvas';
import { WordTextPreview } from '../../WordTextPreview';
import {
  ChatAnswer,
  type ChatActions,
  type ChatLine,
  type ChatProposal,
  type ChatRunning,
} from '../chat/ChatAnswer';

/** New slides as they will look, small, and one of them large when it is pressed. */
function NewSlidePictures({ made, size }: { made: NewSlides; size: PresentationSnapshot['size'] }) {
  const { slides, context, theme } = made;
  const [large, setLarge] = useState<number>();
  return (
    <ul className="chat-answer__pictures">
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
    <details className="chat-answer__values">
      <summary>{t('查看改动', 'Show changes')}</summary>
      <dl>
        {valuesOf(line, before).map(({ id, object, values }) => (
          <div key={id}>
            <dt>{object}</dt>
            {values.map(({ key, from, to }) =>
              key === 'text' ? (
                <dd key={key} className="chat-answer__text">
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

export interface DeckAnswerProps extends ChatActions, ChatRunning {
  state: TurnState;
  onGoTo?: (slideId: string) => void;
}

/** An answer about the deck. */
export function DeckAnswer({ state, onGoTo, ...rest }: DeckAnswerProps) {
  const { say, earlier, rounds, proposal, issues, omitted, undone, discarded, steps } = state;
  const lineOf = (line: ChangeLine, before: PresentationSnapshot, goes: boolean): ChatLine => ({
    ids: line.ids,
    text: line.text,
    ...(goes && line.slideId && onGoTo && { onGo: () => onGoTo(line.slideId!) }),
    more: (
      <>
        {line.made && <NewSlidePictures made={line.made} size={before.size} />}
        {line.edits.length > 0 && <Values line={line} before={before} />}
      </>
    ),
  });
  const proposed: ChatProposal | undefined = proposal && {
    lines: changeLines(proposal.changes, proposal.before).map((line) =>
      lineOf(line, proposal.before, false),
    ),
    left: proposal.left ?? [],
    why: whyAsked(state),
  };
  return (
    <ChatAnswer
      {...rest}
      thoughts={steps.map((step) => ({
        text: stepText(step),
        ...(step.kind === 'thought' && { thought: step.text }),
        ...('seconds' in step && { seconds: step.seconds }),
      }))}
      earlier={
        earlier.length > 0 &&
        earlier.map((text, i) => (
          <WordTextPreview key={i} text={text} className="chat-answer__earlier" />
        ))
      }
      say={say && <WordTextPreview text={say} className="chat-answer__say" />}
      done={rounds.map(({ changes, before, applied }) => ({
        lines: changeLines(changes, before).map((line) => lineOf(line, before, true)),
        after: (
          <OutcomeNotes
            outcome={editOutcome(
              before,
              { summary: '', changes: changes.flatMap(patchesOf) },
              applied,
            )}
          />
        ),
      }))}
      notes={[...omitted, ...issues.slice(0, 5).map(({ person }) => person)].map((note) => note())}
      proposal={proposed}
      discarded={discarded}
      undone={
        undone &&
        (undone.left
          ? t(
              `已撤销。有 ${undone.left} 处后来改过或无法还原，保持原样。`,
              `Undone. ${undone.left === 1 ? '1 value was' : `${undone.left} values were`} changed since or can’t be restored, and stay.`,
            )
          : t('已撤销，页面和之前一样。', 'Undone. The slides are as they were.'))
      }
      go={t('去这一页', 'Go to slide')}
    />
  );
}
