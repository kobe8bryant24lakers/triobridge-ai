import { useEffect, useRef, useState, type KeyboardEvent } from 'react';
import { t } from '../i18n';
import { IconButton } from '../ui/Button';
import { cx } from '../ui/cx';
import { Pencil } from '../ui/icons';

/**
 * A deck's title, changed in place: its pencil turns it into a field. Enter or leaving the
 * field keeps the text, Escape puts back what was there; from the keyboard, focus returns to
 * the pencil.
 */
export function DeckTitle({
  value,
  label,
  heading,
  disabled,
  onChange,
}: {
  value: string;
  /** Names the field, such as 文件标题. */
  label: string;
  /** The card's own heading; otherwise a line of text. */
  heading?: boolean;
  disabled?: boolean;
  onChange: (value: string) => void;
}) {
  // The title as it was when the pencil was pressed, for Escape.
  const [before, setBefore] = useState<string>();
  const editing = before !== undefined;
  const field = useRef<HTMLInputElement>(null);
  const pencil = useRef<HTMLButtonElement>(null);
  const returns = useRef(false);
  useEffect(() => {
    if (editing) {
      field.current?.focus();
      field.current?.select();
    } else if (returns.current) pencil.current?.focus();
    returns.current = false;
  }, [editing]);

  function onKeyDown(event: KeyboardEvent<HTMLInputElement>) {
    // Enter that picks a character from an input method is not the end of the title.
    if (event.nativeEvent.isComposing || event.keyCode === 229) return;
    if (event.key !== 'Enter' && event.key !== 'Escape') return;
    event.preventDefault();
    if (event.key === 'Escape') onChange(before!);
    returns.current = true;
    setBefore(undefined);
  }

  if (editing)
    return (
      <div className="deck-title deck-title--editing">
        <input
          ref={field}
          className="deck-title__field"
          aria-label={label}
          value={value}
          maxLength={100}
          disabled={disabled}
          onChange={(event) => onChange(event.target.value)}
          onKeyDown={onKeyDown}
          onBlur={() => setBefore(undefined)}
        />
      </div>
    );
  const Title = heading ? 'h2' : 'p';
  return (
    <div className="deck-title">
      <Title className={cx('deck-title__text', !value.trim() && 'deck-title__text--none')}>
        {value.trim() ? value : t('未填写标题', 'No title yet')}
      </Title>
      <IconButton
        ref={pencil}
        size="compact"
        label={t(`修改${label}`, `Change ${label.toLowerCase()}`)}
        icon={<Pencil size={16} />}
        disabled={disabled}
        onClick={() => setBefore(value)}
      />
    </div>
  );
}
