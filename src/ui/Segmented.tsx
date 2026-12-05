import { useRef, type KeyboardEvent } from 'react';

export interface SegmentedProps {
  label: string;
  items: { id: string; label: string }[];
  selected: string;
  onSelect: (id: string) => void;
  disabled?: boolean;
}

/** A segmented control with radio-group semantics: arrows move focus and select. */
export function Segmented({ label, items, selected, onSelect, disabled }: SegmentedProps) {
  const options = useRef<(HTMLButtonElement | null)[]>([]);

  function pick(index: number) {
    const item = items[index];
    options.current[index]?.focus();
    if (item && item.id !== selected) onSelect(item.id);
  }

  function onKeyDown(event: KeyboardEvent<HTMLButtonElement>, index: number) {
    const last = items.length - 1;
    const forward = event.key === 'ArrowRight' || event.key === 'ArrowDown';
    const back = event.key === 'ArrowLeft' || event.key === 'ArrowUp';
    const next = forward
      ? index === last
        ? 0
        : index + 1
      : back
        ? index === 0
          ? last
          : index - 1
        : event.key === 'Home'
          ? 0
          : event.key === 'End'
            ? last
            : -1;
    if (next < 0) return;
    event.preventDefault();
    pick(next);
  }

  return (
    <div role="radiogroup" aria-label={label} className="ui-segmented">
      {items.map((item, index) => {
        const checked = item.id === selected;
        return (
          <button
            key={item.id}
            ref={(element) => {
              options.current[index] = element;
            }}
            type="button"
            role="radio"
            aria-checked={checked}
            tabIndex={checked ? 0 : -1}
            disabled={disabled}
            className="ui-segmented__option"
            onClick={() => {
              if (!checked) onSelect(item.id);
            }}
            onKeyDown={(event) => onKeyDown(event, index)}
          >
            {item.label}
          </button>
        );
      })}
    </div>
  );
}
