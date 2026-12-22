import type { ReactNode, Ref, RefObject } from 'react';
import { isAnswer } from '../../core/tasks';
import { t } from '../../i18n';
import type {
  FormulaTarget,
  HostKind,
  ReportContent,
  SlideContent,
  TableContent,
  TaskSpec,
  WriteKind,
} from '../../core/types';
import { ArrowDown, ArrowDownToLine, Copy, FileInput } from '../../ui/icons';
import type { MenuEntry } from '../../ui/MenuButton';
import { ReportPreview, TablePreview } from '../StructuredPreview';
import { WordTextPreview } from '../WordTextPreview';
import { ActionFooter, type Written } from '../workbench/ActionFooter';
import { FailureNote, type FailureNoteProps } from '../workbench/FailureNote';
import { ResultPanel, type ResultPanelProps } from '../workbench/ResultPanel';
import type { WaitingInfo } from '../workbench/Waiting';
import { targetCell, type WriteOptions } from './result-meta';

/** The ways to use a result: the main write, the others behind its chevron, and Discard. */
export interface CardActions {
  options: WriteOptions;
  /** What was written; the ways to write again come back once the result changes. */
  written?: Written;
  /** Download saves a report, table or outline as JSON, anything else as text. */
  structured: boolean;
  writeDisabled: boolean;
  copyDisabled: boolean;
  discardDisabled: boolean;
  /** `choice` is 'column' for 填充到下方…, which always asks first. */
  onWrite: (kind: WriteKind, trigger: HTMLElement, choice?: 'column') => void;
  onCopy: () => void;
  onDownload: () => void;
  onDiscard: () => void;
  /** The chevron: a write chosen from its menu returns focus there. */
  toggleRef: RefObject<HTMLButtonElement | null>;
  /** What the last write or copy did, or why it failed. */
  notice?: ReactNode;
  /** What the main write does, shown under the buttons, such as where new slides go. */
  notes?: string[];
}

export interface ResultCardProps extends Omit<ResultPanelProps, 'children' | 'label' | 'checks'> {
  task: TaskSpec;
  host: HostKind;
  /** The result as reviewed: what the body shows. */
  text: string;
  report?: ReportContent;
  table?: TableContent;
  /** An outline's slides, shown as slides. */
  slides?: SlideContent[];
  formulaTarget?: FormulaTarget;
  checks?: ReactNode[];
  /** Replaces the preview, such as an editor or tracked changes. */
  content?: ReactNode;
  /** Marks the body while it is being edited or shows tracked changes. */
  contentMode?: 'editing' | 'markup';
  panelRef: Ref<HTMLElement>;
  /** Shown under a result; a pending or failed card has none. */
  actions?: CardActions;
}

function footer(actions: CardActions, failure?: FailureNoteProps, waiting?: WaitingInfo) {
  const { options, written, writeDisabled, toggleRef, onWrite } = actions;
  const fromMenu = (kind: WriteKind, choice?: 'column') => () => {
    if (toggleRef.current) onWrite(kind, toggleRef.current, choice);
  };
  const alternatives: MenuEntry[] = [
    ...(options.insert && !written
      ? [
          {
            kind: 'item' as const,
            id: 'insert',
            label: t('插入到光标处', 'Insert at cursor'),
            icon: <FileInput size={16} />,
            disabled: writeDisabled,
            onSelect: fromMenu('insert'),
          },
        ]
      : []),
    ...(options.fill && !written
      ? [
          {
            kind: 'item' as const,
            id: 'fill',
            label: t('填充到下方…', 'Fill down…'),
            icon: <ArrowDown size={16} />,
            disabled: writeDisabled,
            onSelect: fromMenu('formula', 'column'),
          },
        ]
      : []),
    ...(options.primary?.kind === 'formula'
      ? []
      : [
          {
            kind: 'item' as const,
            id: 'download',
            label: actions.structured
              ? t('下载 JSON', 'Download JSON')
              : t('下载文本', 'Download text'),
            icon: <ArrowDownToLine size={16} />,
            disabled: actions.discardDisabled,
            onSelect: actions.onDownload,
          },
        ]),
  ];
  const write = options.primary;
  return (
    <ActionFooter
      primary={
        write
          ? {
              label: write.label,
              icon: <FileInput size={16} />,
              disabled: writeDisabled,
              onClick: (event) => onWrite(write.kind, event.currentTarget),
            }
          : {
              label: t('复制', 'Copy'),
              icon: <Copy size={16} />,
              disabled: actions.copyDisabled,
              onClick: actions.onCopy,
              quiet: true,
            }
      }
      copy={(written || write) && { onCopy: actions.onCopy, disabled: actions.copyDisabled }}
      written={written}
      alternatives={alternatives}
      toggleRef={toggleRef}
      onDiscard={actions.onDiscard}
      discardDisabled={actions.discardDisabled}
      notes={actions.notes ?? []}
      waiting={waiting}
      failure={failure && <FailureNote {...failure} inFooter />}
      notice={actions.notice}
    />
  );
}

/** A formula as Excel's formula bar shows it: its cell, where one was read, then the formula. */
function FormulaBar({ text, target }: { text: string; target?: FormulaTarget }) {
  return (
    <div className="formula-bar">
      {target && (
        <span className="formula-bar-cell" title={target.address}>
          {targetCell(target.address)}
        </span>
      )}
      <span className="formula-bar-fx" aria-hidden="true">
        fx
      </span>
      <pre className="result-text formula-text">{text}</pre>
    </div>
  );
}

/** The live result: its title and size, the pending and failed states, and the preview. */
export function ResultCard({
  task,
  host,
  text,
  report,
  table,
  slides,
  formulaTarget,
  checks = [],
  content,
  contentMode,
  hasResult,
  title,
  actions,
  after,
  waiting,
  failure,
  ...panel
}: ResultCardProps) {
  return (
    <ResultPanel
      {...panel}
      hasResult={hasResult}
      title={title}
      label={hasResult ? title : t('结果', 'Result')}
      waiting={waiting}
      failure={failure}
      checks={checks}
      after={
        <>
          {after}
          {hasResult && actions && footer(actions, failure, waiting)}
        </>
      }
    >
      <div
        className={`result-content${contentMode ? ` result-content--${contentMode}` : ''}`}
        tabIndex={contentMode === 'editing' ? undefined : 0}
        role="region"
        aria-label={t('结果内容', 'Result content')}
      >
        {content ??
          (report ? (
            <ReportPreview report={report} />
          ) : table ? (
            <TablePreview table={table} />
          ) : slides ? (
            <ol className="slide-outline">
              {slides.map((slide, index) => (
                <li key={index}>
                  <span className="slide-number">{String(index + 1).padStart(2, '0')}</span>
                  <div>
                    <h3>{slide.title}</h3>
                    <ul>
                      {slide.bullets.map((bullet, item) => (
                        <li key={item}>{bullet}</li>
                      ))}
                    </ul>
                  </div>
                </li>
              ))}
            </ol>
          ) : // Word's text, and answers in every app, read as formatted text.
          (host === 'word' || isAnswer(task)) && task.output === 'text' ? (
            <WordTextPreview text={text} className="result-text" />
          ) : task.output === 'formula' ? (
            <FormulaBar text={text} target={formulaTarget} />
          ) : (
            <pre className="result-text">{text}</pre>
          ))}
      </div>
    </ResultPanel>
  );
}
