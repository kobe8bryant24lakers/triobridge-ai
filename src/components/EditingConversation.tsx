import { useRef } from 'react';
import { Send, Trash2 } from '../ui/icons';
import { AutoGrowTextarea } from '../ui/AutoGrowTextarea';
import { IconButton } from '../ui/Button';
import { MAX_EDITING_FOLLOW_UP_LENGTH, type EditingTurn } from '../core/editing-conversation';
import { t, useUiLanguage } from '../i18n';

interface Props {
  id: string;
  turns: readonly EditingTurn[];
  value: string;
  onChange: (value: string) => void;
  onSubmit: () => void;
  onReset: () => void;
  disabled?: boolean;
  unavailable?: boolean;
  stale?: boolean;
}

/**
 * Refine a result: one growing line to ask for a change, with the earlier rounds
 * behind 历史（n）. Enter sends and Shift+Enter starts a new line, outside an
 * input-method composition.
 */
export function EditingConversation({
  id,
  turns,
  value,
  onChange,
  onSubmit,
  onReset,
  disabled = false,
  unavailable = false,
  stale = false,
}: Props) {
  useUiLanguage();
  const composing = useRef(false);
  const input = useRef<HTMLTextAreaElement>(null);
  const tooLong = value.length > MAX_EDITING_FOLLOW_UP_LENGTH;
  const canSend = !disabled && !unavailable && !stale && Boolean(value.trim()) && !tooLong;

  return (
    <section className="editing-conversation" aria-labelledby={`${id}-heading`}>
      <h3 id={`${id}-heading`} className="sr-only">
        {t('编辑对话', 'Editing conversation')}
      </h3>
      <form
        className="refine"
        onSubmit={(event) => {
          event.preventDefault();
          if (canSend) onSubmit();
        }}
      >
        <label htmlFor={`${id}-input`} className="sr-only">
          {t('继续调整', 'Refine the result')}
        </label>
        <AutoGrowTextarea
          id={`${id}-input`}
          ref={input}
          className="refine__input"
          minRows={1}
          maxRows={4}
          value={value}
          disabled={disabled}
          placeholder={t('提出修改…', 'Ask for a change…')}
          aria-invalid={tooLong}
          aria-describedby={tooLong ? `${id}-error` : undefined}
          onChange={(event) => onChange(event.target.value)}
          onCompositionStart={() => {
            composing.current = true;
          }}
          onCompositionEnd={() => {
            composing.current = false;
          }}
          onKeyDown={(event) => {
            if (
              event.key === 'Enter' &&
              !event.shiftKey &&
              !event.nativeEvent.isComposing &&
              !composing.current &&
              event.keyCode !== 229
            ) {
              event.preventDefault();
              if (canSend) onSubmit();
            }
          }}
        />
        <IconButton
          type="submit"
          label={t('发送修改要求', 'Send changes')}
          icon={<Send size={16} />}
          disabled={!canSend}
        />
      </form>
      {tooLong && (
        <p className="field-error" role="alert" id={`${id}-error`}>
          {t(
            '修改要求超过 4,000 字符。内容已保留，请缩短后发送。',
            'Your changes exceed 4,000 characters. Your text is intact; shorten it before sending.',
          )}
        </p>
      )}
      {stale && (
        <p className="field-help" role="status">
          {t(
            '资料或任务已改变，请重新读取或生成预览后继续调整。',
            'The source or task changed. Read it again or generate a new preview before continuing.',
          )}
        </p>
      )}
      {unavailable && (
        <p className="field-help" role="status">
          {t(
            '请先连接可用模型，再继续编辑对话。',
            'Connect an available model to continue the editing conversation.',
          )}
        </p>
      )}
      {turns.length > 0 && (
        <details className="editing-conversation-history">
          <summary>{t(`历史（${turns.length}）`, `History (${turns.length})`)}</summary>
          <ol>
            {turns.map((turn, index) => (
              <li className="editing-conversation-turn" key={index}>
                <p>
                  <strong>{t(`第 ${index + 1} 轮`, `Round ${index + 1}`)}</strong>
                </p>
                <p>
                  {turn.instruction ||
                    t('按所选任务生成初稿', 'Generate the first draft for the selected task')}
                </p>
                <details>
                  <summary>{t('查看本轮结果', 'View this result')}</summary>
                  <pre className="editing-conversation-result" tabIndex={0}>
                    {turn.result}
                  </pre>
                </details>
              </li>
            ))}
          </ol>
          <button
            type="button"
            className="text-button"
            disabled={disabled}
            onClick={() => {
              onReset();
              input.current?.focus();
            }}
          >
            <Trash2 size={16} aria-hidden="true" />
            {t('清空编辑对话', 'Clear editing conversation')}
          </button>
        </details>
      )}
    </section>
  );
}
