import { useRef, type KeyboardEvent, type ReactNode, type Ref } from 'react';
import { t } from '../../i18n';
import { AutoGrowTextarea } from '../../ui/AutoGrowTextarea';
import { Button, IconButton } from '../../ui/Button';
import { Chip } from '../../ui/Chip';
import { ListOrdered, RefreshCw, Sparkles, Square } from '../../ui/icons';
import type { InstructionChip } from './chips';

export interface InstructionsProps {
  required: boolean;
  value: string;
  onChange: (value: string) => void;
  placeholder: string;
  disabled: boolean;
  error?: string;
  inputRef: Ref<HTMLTextAreaElement>;
  /** Ctrl+Enter or ⌘+Enter, outside an input-method composition. */
  onSubmit: () => void;
  chips: InstructionChip[];
  onChip: (chip: InstructionChip) => void;
  /** Translation's target language, shown in place of chips. */
  language?: ReactNode;
}

/** The instructions box, growing to four lines, with its quick requests underneath. */
export function Instructions({
  required,
  value,
  onChange,
  placeholder,
  disabled,
  error,
  inputRef,
  onSubmit,
  chips,
  onChip,
  language,
}: InstructionsProps) {
  const composing = useRef(false);
  function onKeyDown(event: KeyboardEvent<HTMLTextAreaElement>) {
    if (event.key !== 'Enter' || !(event.ctrlKey || event.metaKey)) return;
    if (event.nativeEvent.isComposing || composing.current || event.keyCode === 229) return;
    event.preventDefault();
    onSubmit();
  }
  return (
    <div className="instructions">
      <label className="instruction-label" htmlFor="instruction">
        {required ? t('具体要求', 'Requirements') : t('补充要求', 'Additional instructions')}{' '}
        <span className="muted">{required ? t('必填', 'Required') : t('可选', 'Optional')}</span>
      </label>
      <AutoGrowTextarea
        id="instruction"
        ref={inputRef}
        className="instruction-input"
        minRows={2}
        maxRows={4}
        value={value}
        disabled={disabled}
        placeholder={placeholder}
        aria-invalid={Boolean(error)}
        aria-describedby={error ? 'instruction-error' : undefined}
        onChange={(event) => onChange(event.target.value)}
        onKeyDown={onKeyDown}
        onCompositionStart={() => {
          composing.current = true;
        }}
        onCompositionEnd={() => {
          composing.current = false;
        }}
      />
      {error && (
        <p id="instruction-error" className="field-error" role="alert">
          {error}
        </p>
      )}
      {language ??
        (chips.length > 0 && (
          <div
            className="instruction-chips"
            role="group"
            aria-label={t('常用要求', 'Common requests')}
          >
            {chips.map((chip) => (
              <Chip
                key={chip.label}
                label={chip.label}
                disabled={disabled}
                onClick={() => onChip(chip)}
              />
            ))}
          </div>
        ))}
    </div>
  );
}

export interface GenerateBarProps {
  state: 'first' | 'again' | 'generating';
  onGenerate: () => void;
  onStop: () => void;
  disabled: boolean;
  describedBy?: string;
  generateRef: Ref<HTMLButtonElement>;
  stopRef: Ref<HTMLButtonElement>;
  /** A report's 先列提纲, shown beside Generate when not generating. */
  outline?: { onClick: () => void; disabled: boolean };
}

/** Generate, which becomes Stop while generating and an icon button once a result exists. */
export function GenerateBar({
  state,
  onGenerate,
  onStop,
  disabled,
  describedBy,
  generateRef,
  stopRef,
  outline,
}: GenerateBarProps) {
  return (
    <div className="generate-bar">
      {state === 'generating' ? (
        <Button ref={stopRef} variant="secondary" icon={<Square size={16} />} onClick={onStop}>
          {t('停止', 'Stop')}
        </Button>
      ) : state === 'again' ? (
        <IconButton
          ref={generateRef}
          label={t('重新生成', 'Generate again')}
          icon={<RefreshCw size={20} />}
          onClick={onGenerate}
          disabled={disabled}
          aria-describedby={describedBy}
          className="generate-again"
        />
      ) : (
        <Button
          ref={generateRef}
          variant="primary"
          icon={<Sparkles size={16} />}
          onClick={onGenerate}
          disabled={disabled}
          aria-describedby={describedBy}
        >
          {t('生成预览', 'Generate')}
        </Button>
      )}
      {outline && state !== 'generating' && (
        <Button
          variant="secondary"
          icon={<ListOrdered size={16} />}
          onClick={outline.onClick}
          disabled={outline.disabled}
          aria-describedby={describedBy}
        >
          {t('先列提纲', 'Outline first')}
        </Button>
      )}
    </div>
  );
}
