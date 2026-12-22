import { useEffect, useState, type ReactNode, type Ref } from 'react';
import { t } from '../../i18n';
import { IconButton } from '../../ui/Button';
import { Eye, EyeOff } from '../../ui/icons';

export interface ApiKeyFieldProps {
  id: string;
  label: string;
  /** Under the field: where a key is made, or that it can stay empty. */
  help?: ReactNode;
  placeholder: string;
  value: string;
  /** Not to be edited now. The key is covered meanwhile. */
  disabled: boolean;
  onChange: (value: string) => void;
  inputRef?: Ref<HTMLInputElement>;
}

/** An API key: covered until 显示密钥, and again once it is emptied. */
export function ApiKeyField({
  id,
  label,
  help,
  placeholder,
  value,
  disabled,
  onChange,
  inputRef,
}: ApiKeyFieldProps) {
  const [shown, setShown] = useState(false);
  const empty = !value;
  useEffect(() => {
    if (empty) setShown(false);
  }, [empty]);
  return (
    <>
      <div className="api-key-field">
        <label htmlFor={id}>{label}</label>
        <div className="api-key-controls">
          <input
            id={id}
            ref={inputRef}
            type={shown && !disabled ? 'text' : 'password'}
            value={value}
            onChange={(event) => onChange(event.target.value)}
            maxLength={4096}
            placeholder={placeholder}
            autoComplete="new-password"
            spellCheck={false}
            aria-describedby={help ? `${id}-help` : undefined}
          />
          <IconButton
            size="compact"
            label={shown ? t('隐藏密钥', 'Hide API key') : t('显示密钥', 'Show API key')}
            icon={shown ? <EyeOff size={16} /> : <Eye size={16} />}
            aria-pressed={shown}
            aria-controls={id}
            onClick={() => setShown(!shown)}
          />
        </div>
      </div>
      {help && (
        <p id={`${id}-help`} className="field-help">
          {help}
        </p>
      )}
    </>
  );
}
