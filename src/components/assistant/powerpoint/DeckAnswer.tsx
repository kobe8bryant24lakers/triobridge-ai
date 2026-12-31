import { useState } from 'react';
import type { NewSlides } from '../../../agent/deck/changes';
import { patchesOf } from '../../../agent/deck/review';
import { deckShown, type DeckMore } from '../../../agent/deck/shown';
import type { TurnState } from '../../../agent/deck/turn';
import type { ShownLine } from '../../../agent/shared/shown';
import { t } from '../../../i18n';
import { PATCH_LABELS } from '../../../presentation/editing';
import { WIDE } from '../../../presentation/render';
import type { PresentationSnapshot } from '../../../presentation/types';
import { ChangeValue, editOutcome, OutcomeNotes } from '../../EditOutcome';
import { SlideCanvas } from '../../SlideCanvas';
import { WordTextPreview } from '../../WordTextPreview';
import { ChatAnswer, type ChatActions, type ChatLine, type ChatRunning } from '../chat/ChatAnswer';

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
function Values({ objects }: { objects: NonNullable<DeckMore['objects']> }) {
  const mixed = t('混合样式', 'mixed');
  return (
    <details className="chat-answer__values">
      <summary>{t('查看改动', 'Show changes')}</summary>
      <dl>
        {objects.map(({ id, object, values }) => (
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

/** What is to be seen of a change: new slides as pictures, and what objects had and get. */
export function Changed({ made, size, objects }: DeckMore) {
  return (
    <>
      {made && <NewSlidePictures made={made} size={size ?? null} />}
      {objects && <Values objects={objects} />}
    </>
  );
}

/** The same of an earlier conversation, which has the titles of new slides and not their looks. */
export function KeptChange({
  slides,
  objects,
}: {
  slides?: string[];
  objects?: DeckMore['objects'];
}) {
  return (
    <>
      {slides && (
        <ul className="chat-answer__titles">
          {slides.map((title, i) => (
            <li key={i}>{title}</li>
          ))}
        </ul>
      )}
      {objects && <Values objects={objects} />}
    </>
  );
}

export interface DeckAnswerProps extends ChatActions, ChatRunning {
  state: TurnState;
  onGoTo?: (slideId: string) => void;
}

/** An answer about the deck. */
export function DeckAnswer({ state, onGoTo, ...rest }: DeckAnswerProps) {
  const { say, earlier, done, proposal, ...shown } = deckShown(state);
  const lineOf = ({ ids, text, more, place }: ShownLine<DeckMore, string>): ChatLine => ({
    ...{ ids, text },
    ...(place && onGoTo && { onGo: () => onGoTo(place) }),
    more: more && <Changed {...more} />,
  });
  return (
    <ChatAnswer
      {...rest}
      {...shown}
      earlier={
        earlier.length > 0 &&
        earlier.map((text, i) => (
          <WordTextPreview key={i} text={text} className="chat-answer__earlier" />
        ))
      }
      say={say && <WordTextPreview text={say} className="chat-answer__say" />}
      done={done.map((lines, i) => {
        const { changes, before, applied } = state.rounds[i];
        const asked = { summary: '', changes: changes.flatMap(patchesOf) };
        return {
          lines: lines.map(lineOf),
          after: <OutcomeNotes outcome={editOutcome(before, asked, applied)} />,
        };
      })}
      proposal={proposal && { ...proposal, lines: proposal.lines.map(lineOf) }}
      go={t('去这一页', 'Go to slide')}
    />
  );
}
