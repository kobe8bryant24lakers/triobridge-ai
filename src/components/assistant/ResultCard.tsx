import type { ReactNode, Ref } from 'react';
import { t } from '../../i18n';
import type {
  FormulaTarget,
  HostKind,
  ReportContent,
  TableContent,
  TaskSpec,
} from '../../core/types';
import { ReportPreview, TablePreview } from '../StructuredPreview';
import { WordTextPreview } from '../WordTextPreview';
import { ResultPanel, type ResultPanelProps } from '../workbench/ResultPanel';

export interface ResultCardProps extends Omit<
  ResultPanelProps,
  'children' | 'emptyText' | 'label' | 'checks'
> {
  task: TaskSpec;
  host: HostKind;
  /** The result as reviewed: what the body shows. */
  text: string;
  report?: ReportContent;
  table?: TableContent;
  formulaTarget?: FormulaTarget;
  checks?: ReactNode[];
  /** Replaces the preview, such as an editor or tracked changes. */
  content?: ReactNode;
  /** Marks the body while it is being edited or shows tracked changes. */
  contentMode?: 'editing' | 'markup';
  panelRef: Ref<HTMLElement>;
}

/** The live result: its title and size, the pending and failed states, and the preview. */
export function ResultCard({
  task,
  host,
  text,
  report,
  table,
  formulaTarget,
  checks = [],
  content,
  contentMode,
  hasResult,
  title,
  ...panel
}: ResultCardProps) {
  return (
    <ResultPanel
      {...panel}
      hasResult={hasResult}
      title={title}
      label={hasResult ? title : t('结果', 'Result')}
      emptyText=""
      checks={checks}
    >
      {task.output === 'formula' && formulaTarget && (
        <p className="formula-target">
          {t('公式目标：', 'Formula target: ')}
          {formulaTarget.label}
        </p>
      )}
      <div
        data-theme="light"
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
          ) : host === 'word' && task.output === 'text' ? (
            <WordTextPreview text={text} className="result-text" />
          ) : (
            <pre className={`result-text${task.output === 'formula' ? ' formula-text' : ''}`}>
              {text}
            </pre>
          ))}
      </div>
    </ResultPanel>
  );
}
