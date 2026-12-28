import { useId, useLayoutEffect, useRef, type MouseEvent, type ReactNode, type Ref } from 'react';
import { t } from '../../i18n';
import { MAX_INSTRUCTION_LENGTH } from '../../core/tasks';
import { AutoGrowTextarea } from '../../ui/AutoGrowTextarea';
import { Button } from '../../ui/Button';
import { MenuButton, type MenuEntry } from '../../ui/MenuButton';
import { ArrowUp, Plus, Square } from '../../ui/icons';
import { useKeepFocusClear } from '../../ui/useKeepFocusClear';

/** What Send runs: `auto`, `refine`, or a task id. In PowerPoint, how changes are made. */
export interface ActionChoice {
  id: string;
  label: string;
  description?: string;
}

export interface ComposerProps {
  value: string;
  onChange: (value: string) => void;
  action: ActionChoice;
  actions: ActionChoice[];
  onAction: (id: string) => void;
  /** Names the button and its menu; 操作 unless given. */
  actionName?: string;
  onSend: () => void;
  onStop: () => void;
  generating: boolean;
  /** Disables the whole box: no model, or a write in progress. */
  disabled: boolean;
  /** Send has what it needs: words, or a task that runs without them. */
  canSend: boolean;
  placeholder: string;
  plusEntries: MenuEntry[];
  /** Shown above the box: pasted text, reference files. */
  panels?: ReactNode;
  /** Shown in the box above the words, such as the reference files chip. */
  attachments?: ReactNode;
  /** Shown in the button row after the action button, such as Outline first. */
  extra?: ReactNode;
  inputRef: Ref<HTMLTextAreaElement>;
  /** A conversation has started: the box opens one line tall rather than two. */
  started?: boolean;
}

/**
 * A mouse click on Send or Stop leaves the caret in the box, as Chat did, so the next question
 * can be typed at once. The keyboard still reaches both buttons.
 */
const keepCaret = (event: MouseEvent) => event.preventDefault();

/** The request box, always at the bottom of the window: the words, what Send runs, and Send. */
export function Composer({
  value,
  onChange,
  action,
  actions,
  onAction,
  actionName = t('操作', 'Action'),
  onSend,
  onStop,
  generating,
  disabled,
  canSend,
  placeholder,
  plusEntries,
  panels,
  attachments,
  extra,
  inputRef,
  started,
}: ComposerProps) {
  const id = useId();
  const composing = useRef(false);
  // The box stays at the bottom, so it must not hide a field focused in a card above it.
  const form = useRef<HTMLFormElement>(null);
  useKeepFocusClear(form);
  // A card's footer sticks just above the box (assistant.css), however tall the box is.
  useLayoutEffect(() => {
    const box = form.current;
    const area = box?.parentElement;
    if (!box || !area || typeof ResizeObserver === 'undefined') return;
    const measure = () =>
      area.style.setProperty('--composer-height', `${box.getBoundingClientRect().height}px`);
    measure();
    const observer = new ResizeObserver(measure);
    observer.observe(box);
    return () => observer.disconnect();
  }, []);
  const tooLong = value.length > MAX_INSTRUCTION_LENGTH;
  const sendable = !disabled && !generating && !tooLong && canSend;
  function send() {
    if (sendable) onSend();
  }
  return (
    <form
      ref={form}
      className="assistant-composer"
      onSubmit={(event) => {
        event.preventDefault();
        send();
      }}
    >
      {panels && <div className="assistant-panels">{panels}</div>}
      <div className="assistant-composer-box">
        {attachments && <div className="assistant-attachments">{attachments}</div>}
        <label htmlFor={`${id}-input`} className="sr-only">
          {t('输入要求', 'Your request')}
        </label>
        <AutoGrowTextarea
          id={`${id}-input`}
          ref={inputRef}
          className="assistant-input"
          minRows={started ? 1 : 2}
          maxRows={8}
          value={value}
          placeholder={placeholder}
          disabled={disabled}
          aria-invalid={tooLong}
          aria-describedby={`${id}-help${tooLong ? ` ${id}-error` : ''}`}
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
              send();
            }
          }}
        />
        <span id={`${id}-help`} className="sr-only">
          {t('Enter 发送，Shift + Enter 换行', 'Enter to send, Shift + Enter for a new line')}
        </span>
        <div className="assistant-composer-row">
          {plusEntries.length > 0 && (
            <MenuButton
              className="assistant-plus"
              label={<Plus size={16} />}
              accessibleLabel={t('添加内容', 'Add content')}
              title={t('添加内容', 'Add content')}
              size="compact"
              menuLabel={t('添加内容', 'Add content')}
              disabled={disabled || generating}
              entries={plusEntries}
            />
          )}
          <MenuButton
            className="assistant-action"
            label={action.label}
            accessibleLabel={actionName + t('：', ': ') + action.label}
            title={action.label}
            size="compact"
            chevron
            menuLabel={actionName}
            disabled={disabled || generating}
            entries={actions.map((choice): MenuEntry => ({
              kind: 'radio',
              id: choice.id,
              label: choice.label,
              description: choice.description,
              checked: choice.id === action.id,
              onSelect: () => onAction(choice.id),
            }))}
          />
          {extra}
          {generating ? (
            <Button
              className="assistant-stop"
              size="compact"
              icon={<Square size={16} />}
              onMouseDown={keepCaret}
              onClick={onStop}
            >
              {t('停止', 'Stop')}
            </Button>
          ) : (
            <Button
              className="assistant-send"
              type="submit"
              variant="primary"
              size="compact"
              aria-label={t('发送', 'Send')}
              title={t('发送', 'Send')}
              icon={<ArrowUp size={20} />}
              onMouseDown={keepCaret}
              disabled={!sendable}
            />
          )}
        </div>
      </div>
      {tooLong && (
        <p id={`${id}-error`} className="field-error" role="alert">
          {t(
            '要求超过 4,000 字符。内容已保留，请缩短后发送。',
            'Your request exceeds 4,000 characters. Your text is intact; shorten it before sending.',
          )}
        </p>
      )}
    </form>
  );
}
