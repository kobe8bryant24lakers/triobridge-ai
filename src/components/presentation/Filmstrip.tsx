import type { KeyboardEvent, ReactNode, Ref } from 'react';

export interface FilmstripProps {
  count: number;
  current: number;
  onSelect: (index: number) => void;
  disabled: boolean;
  /** Names the list, such as 幻灯片缩略图. */
  label: string;
  /** Names each thumbnail, such as 第 2 页：标题. */
  itemLabel: (index: number) => string;
  renderThumbnail: (index: number) => ReactNode;
  listRef?: Ref<HTMLOListElement>;
}

const MOVES: Record<string, (from: number, last: number) => number> = {
  ArrowLeft: (from) => from - 1,
  ArrowRight: (from) => from + 1,
  Home: () => 0,
  End: (_, last) => last,
};

/**
 * The deck's slides as thumbnails. Click one to select it; on a thumbnail the arrow
 * keys, Home and End select and focus another.
 */
export function Filmstrip({
  count,
  current,
  onSelect,
  disabled,
  label,
  itemLabel,
  renderThumbnail,
  listRef,
}: FilmstripProps) {
  function onKeyDown(event: KeyboardEvent<HTMLOListElement>) {
    const move = MOVES[event.key];
    const from = (event.target as HTMLElement).closest<HTMLButtonElement>('.deck-thumbnail');
    if (!move || !from || disabled) return;
    const buttons = [...event.currentTarget.querySelectorAll<HTMLButtonElement>('.deck-thumbnail')];
    const to = Math.max(0, Math.min(count - 1, move(buttons.indexOf(from), count - 1)));
    event.preventDefault();
    onSelect(to);
    buttons[to]?.focus();
  }

  return (
    <ol ref={listRef} className="deck-thumbnails" aria-label={label} onKeyDown={onKeyDown}>
      {Array.from({ length: count }, (_, index) => (
        <li key={index}>
          <button
            type="button"
            className="deck-thumbnail"
            aria-label={itemLabel(index)}
            aria-current={index === current ? 'true' : undefined}
            // One Tab stop for the strip: the arrow keys move within it.
            tabIndex={index === current ? 0 : -1}
            disabled={disabled}
            onClick={() => onSelect(index)}
          >
            {renderThumbnail(index)}
            <span className="deck-thumbnail-number" aria-hidden="true">
              {index + 1}
            </span>
          </button>
        </li>
      ))}
    </ol>
  );
}
