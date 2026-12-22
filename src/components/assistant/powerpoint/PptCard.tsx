import type { Ref } from 'react';
import { t } from '../../../i18n';
import { cx } from '../../../ui/cx';
import { MessageBar } from '../../../ui/MessageBar';
import { ActionFooter } from '../../workbench/ActionFooter';
import { FailureNote, type FailureNoteProps } from '../../workbench/FailureNote';
import { Waiting, type WaitingInfo } from '../../workbench/Waiting';
import type { CardParts } from '../../presentation/card-frame';
import type { CardKind } from './actions';

/** The cards' titles in both languages, so a finished run's summary follows the language. */
const TITLES: [string, string][] = [
  ['页面规划', 'Slide plan'],
  ['演示稿', 'Deck'],
  ['幻灯片修改', 'Slide changes'],
  ['图表', 'Chart'],
];

/** A card's title until its component reports one: a deck starts as its plan. */
export function startTitle(kind: CardKind): string {
  if (kind === 'deck') return t('页面规划', 'Slide plan');
  if (kind === 'slides') return t('幻灯片修改', 'Slide changes');
  return t('图表', 'Chart');
}

/** A card's title as shown now, for a finished run's summary. */
export function cardTitle(title: string): () => string {
  const pair = TITLES.find((names) => names.includes(title));
  return pair ? () => t(pair[0], pair[1]) : () => title;
}

export interface PptCardProps extends CardParts {
  panelRef: Ref<HTMLElement>;
  /** What the card holds, such as 页面规划 or 演示稿: its name, and its heading unless given one. */
  title: string;
  /** Its size, such as 10 页. */
  count?: string;
  status?: { text: string; tone: 'done' | 'warning' };
  /** A run under way, such as 正在规划页面, and the model when it waits for one. */
  waiting?: WaitingInfo;
  /** A failed or stopped run; with 重试 when it can run again. */
  failure?: FailureNoteProps;
  /** What the last run did. */
  notice?: string;
  onDismissNotice: () => void;
  onDiscard: () => void;
  discardDisabled: boolean;
}

/**
 * A PowerPoint card in the thread: its header, running and failed states, and footer match a
 * text result's, around what a deck, slide change or chart component shows.
 */
export function PptCard({
  panelRef,
  title,
  count,
  status,
  waiting,
  failure,
  notice,
  onDismissNotice,
  onDiscard,
  discardDisabled,
  heading,
  tools,
  bar,
  empty,
  children,
}: PptCardProps) {
  if (empty && (waiting || failure))
    return (
      <section
        ref={panelRef}
        tabIndex={-1}
        className="result-area ppt-card"
        aria-label={title}
        aria-busy={Boolean(waiting)}
      >
        {waiting ? <Waiting {...waiting} lines /> : failure && <FailureNote {...failure} />}
      </section>
    );
  return (
    <section
      ref={panelRef}
      tabIndex={-1}
      className="result-area has-result ppt-card"
      aria-label={title}
      aria-busy={Boolean(waiting)}
    >
      <div className="result-header">
        {heading ?? <h2>{title}</h2>}
        {/* As on a text result: once written, that takes the size's place on the row. */}
        {count && status?.tone !== 'done' && <span className="result-count">{count}</span>}
        {status && (
          <span className={cx('result-status', `result-status--${status.tone}`)}>
            {status.text}
          </span>
        )}
        <span className="result-header__spacer" />
        {tools}
      </div>
      {children}
      <ActionFooter
        label={bar?.label ?? title}
        primary={bar?.primary}
        secondary={bar?.secondary}
        alternatives={bar?.alternatives}
        menuLabel={bar?.menuLabel}
        toggleRef={bar?.toggleRef}
        notes={bar?.note ? [bar.note] : undefined}
        waiting={waiting}
        failure={failure && <FailureNote {...failure} inFooter />}
        notice={
          notice && (
            <MessageBar intent="success" onDismiss={onDismissNotice}>
              {notice}
            </MessageBar>
          )
        }
        onDiscard={onDiscard}
        discardDisabled={discardDisabled}
      >
        {bar?.children}
      </ActionFooter>
    </section>
  );
}
