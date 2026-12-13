import { useId, useState } from 'react';
import { t } from '../../i18n';
import { uiMessage } from '../../i18n-errors';
import { AlertCircle, ChevronDown, ChevronRight } from '../../ui/icons';
import type { RunMessage, SentContext } from './run';

/** What a request read, as a chip that opens a read-only view of exactly that text. */
function ContextChip({ context }: { context: SentContext }) {
  const [open, setOpen] = useState(false);
  const id = useId();
  return (
    <>
      <button
        type="button"
        className="assistant-chip"
        aria-expanded={open}
        aria-controls={open ? id : undefined}
        onClick={() => setOpen(!open)}
      >
        {open ? <ChevronDown size={16} /> : <ChevronRight size={16} />}
        {context.label}
      </button>
      {open && (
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
      {context.warning && (
        <p className="field-help assistant-message-note">{uiMessage(context.warning)}</p>
      )}
    </>
  );
}

/** A run's sent messages: the task that ran, the words, what was read, and any read error. */
export function RunMessages({ messages }: { messages: RunMessage[] }) {
  return (
    <>
      {messages.map((message) => (
        <article key={message.id} className="assistant-message">
          <p className="assistant-message-tag">{message.tag}</p>
          {message.text && <p className="assistant-message-text">{message.text}</p>}
          {message.context && <ContextChip context={message.context} />}
          {Boolean(message.files) && (
            <span className="assistant-chip assistant-chip--static">
              {t(`参考文件 · ${message.files}`, `Reference files · ${message.files}`)}
            </span>
          )}
          {message.error && (
            <p className="assistant-message-error">
              <AlertCircle size={16} aria-hidden="true" />
              {uiMessage(message.error)}
            </p>
          )}
        </article>
      ))}
    </>
  );
}
