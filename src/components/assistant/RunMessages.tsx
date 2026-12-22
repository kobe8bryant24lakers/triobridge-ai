import { useId, useState } from 'react';
import { t } from '../../i18n';
import { uiMessage } from '../../i18n-errors';
import { officeError } from '../../office/bridge';
import { Button } from '../../ui/Button';
import { cx } from '../../ui/cx';
import { AlertCircle, ChevronDown, ChevronRight, Copy, MoreHorizontal } from '../../ui/icons';
import { MenuButton, type MenuEntry } from '../../ui/MenuButton';
import { WordTextPreview } from '../WordTextPreview';
import { copyText } from './result-meta';
import type { FrozenRun, RunMessage } from './run';

interface MessageActions {
  /** The live run's request offers 换成…: the same words again as another task. */
  redo?: { entries: MenuEntry[]; disabled: boolean };
  /** A request that read nothing and never ran offers 重试: the same request, read again. */
  retry?: { onRetry: () => void; disabled: boolean };
  /** …and, in PowerPoint, another way to run its words, such as 改为修改选中的页. */
  instead?: { label: string; onSelect: () => void; disabled: boolean };
}

/**
 * One sent message: its words, or its task when it was sent without any, then a line on what
 * went with them. What was read opens under that line, exactly as the model received it.
 */
function Message({ message, redo, retry, instead }: { message: RunMessage } & MessageActions) {
  const [open, setOpen] = useState(false);
  const id = useId();
  const { text, context, files, detail, error } = message;
  const redoable = redo && message.kind === 'request';
  return (
    <article className="assistant-message">
      <p className={cx('assistant-message-text', !text && 'assistant-message-tag')}>
        {text || message.tag()}
      </p>
      {(text || context || files || detail || redoable) && (
        <div className="assistant-message-meta">
          {text && <span className="assistant-message-tag">{message.tag()}</span>}
          {context && (
            <button
              type="button"
              className="assistant-chip"
              aria-expanded={open}
              aria-controls={open ? id : undefined}
              onClick={() => setOpen(!open)}
            >
              {context.label()}
              <ChevronDown size={16} />
            </button>
          )}
          {Boolean(files) && (
            <span className="assistant-chip assistant-chip--static">
              {t(`参考文件 · ${files}`, `Reference files · ${files}`)}
            </span>
          )}
          {detail && <span className="assistant-chip assistant-chip--static">{detail()}</span>}
          {redoable && (
            <MenuButton
              label={null}
              icon={<MoreHorizontal size={16} />}
              accessibleLabel={t('换成…', 'Redo as…')}
              title={t('换成…', 'Redo as…')}
              size="compact"
              align="end"
              className="assistant-redo"
              entries={redo.entries}
              disabled={redo.disabled}
            />
          )}
        </div>
      )}
      {context && open && (
        <pre
          id={id}
          className="assistant-context-text"
          role="region"
          aria-label={t('读取的内容', 'What was read')}
          tabIndex={0}
        >
          {context.text}
        </pre>
      )}
      {context?.warning && (
        <p className="field-help assistant-message-note">{uiMessage(context.warning)}</p>
      )}
      {error && (
        <p className="assistant-message-error">
          <AlertCircle size={16} aria-hidden="true" />
          {uiMessage(error)}
        </p>
      )}
      {error && (retry || instead) && message.kind === 'request' && (
        <div className="assistant-message-actions">
          {retry && (
            <Button
              variant="secondary"
              size="compact"
              onClick={retry.onRetry}
              disabled={retry.disabled}
            >
              {t('重试', 'Try again')}
            </Button>
          )}
          {instead && (
            <Button
              variant="secondary"
              size="compact"
              onClick={instead.onSelect}
              disabled={instead.disabled}
            >
              {instead.label}
            </Button>
          )}
        </div>
      )}
    </article>
  );
}

/** A run's sent messages: the request, then each refinement of its result. */
export function RunMessages({ messages, ...actions }: { messages: RunMessage[] } & MessageActions) {
  return messages.map((message) => <Message key={message.id} message={message} {...actions} />);
}

const OUTCOMES: Record<FrozenRun['outcome'], () => string> = {
  written: () => t('已写入', 'Written'),
  copied: () => t('已复制', 'Copied'),
  unused: () => t('未使用', 'Not used'),
};

/** Copy for a finished run's result, and whether it worked. */
function useCopy(text: string) {
  const [copied, setCopied] = useState<{ error?: string }>();
  async function copy() {
    try {
      await copyText(text);
      setCopied({});
    } catch (error) {
      setCopied({ error: officeError(error) });
    }
  }
  const status =
    copied &&
    (copied.error ? (
      <p className="field-error" role="alert">
        {uiMessage(copied.error)}
      </p>
    ) : (
      <p className="field-help" role="status">
        {t('结果已复制。', 'Result copied.')}
      </p>
    ));
  return { copy, status };
}

/**
 * An earlier answer, open in the thread and formatted as its card showed it, with Copy. It
 * says what became of it only when something did: 已写入 or 已复制.
 */
export function FrozenAnswer({ run }: { run: FrozenRun }) {
  const { copy, status } = useCopy(run.text);
  const id = useId();
  const name =
    run.outcome === 'unused' ? run.title() : `${run.title()} · ${OUTCOMES[run.outcome]()}`;
  return (
    <div className="assistant-answer" role="group" aria-labelledby={`${id}-name`}>
      <div className="assistant-summary-row">
        <span id={`${id}-name`} className="assistant-summary-text">
          {name}
        </span>
        <Button
          variant="subtle"
          size="compact"
          icon={<Copy size={16} />}
          aria-describedby={`${id}-name`}
          onClick={() => void copy()}
        >
          {t('复制', 'Copy')}
        </Button>
      </div>
      <WordTextPreview text={run.text} className="assistant-answer-text" />
      {status}
    </div>
  );
}

/** A finished run's result: one line, what became of it, and the result to show or copy. */
export function FrozenSummary({ run }: { run: FrozenRun }) {
  const [open, setOpen] = useState(false);
  const { copy, status } = useCopy(run.text);
  const id = useId();
  const summary = `${run.title()} · ${OUTCOMES[run.outcome]()}`;
  return (
    <div className="assistant-summary" role="group" aria-label={summary}>
      <div className="assistant-summary-row">
        <span id={`${id}-summary`} className="assistant-summary-text">
          {summary}
        </span>
        <Button
          variant="subtle"
          size="compact"
          icon={open ? <ChevronDown size={16} /> : <ChevronRight size={16} />}
          aria-expanded={open}
          aria-controls={open ? `${id}-text` : undefined}
          aria-describedby={`${id}-summary`}
          onClick={() => setOpen(!open)}
        >
          {open ? t('收起', 'Hide') : t('展开', 'Show')}
        </Button>
        <Button
          variant="subtle"
          size="compact"
          icon={<Copy size={16} />}
          aria-describedby={`${id}-summary`}
          onClick={() => void copy()}
        >
          {t('复制', 'Copy')}
        </Button>
      </div>
      {open && (
        <pre
          id={`${id}-text`}
          className="assistant-summary-result"
          role="region"
          aria-label={summary}
          tabIndex={0}
        >
          {run.text}
        </pre>
      )}
      {status}
    </div>
  );
}
