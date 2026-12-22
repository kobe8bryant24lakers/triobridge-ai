import { useLayoutEffect, useRef, useState, type Ref, type TextareaHTMLAttributes } from 'react';

export type AutoGrowTextareaProps = TextareaHTMLAttributes<HTMLTextAreaElement> & {
  minRows?: number;
  maxRows?: number;
  ref?: Ref<HTMLTextAreaElement>;
};

function assignRef<T>(ref: Ref<T> | undefined, value: T | null) {
  if (typeof ref === 'function') ref(value);
  else if (ref) (ref as { current: T | null }).current = value;
}

/**
 * A textarea that grows with its text from `minRows` to `maxRows` lines, then scrolls.
 * Lines are counted from line breaks and, where layout exists, from wrapped height.
 */
export function AutoGrowTextarea({
  minRows = 1,
  maxRows = 4,
  value,
  placeholder,
  ref,
  ...rest
}: AutoGrowTextareaProps) {
  const element = useRef<HTMLTextAreaElement | null>(null);
  const [wrapped, setWrapped] = useState(0);
  const breaks = String(value ?? '').split('\n').length;

  // Measure wrapped lines at the smallest size: the text's, or the placeholder's while there is
  // none. jsdom has no layout and measures 0.
  useLayoutEffect(() => {
    const box = element.current;
    if (!box) return;
    const style = getComputedStyle(box);
    const line = parseFloat(style.lineHeight);
    if (!line || !box.scrollHeight) return setWrapped(0);
    const padding = (parseFloat(style.paddingTop) || 0) + (parseFloat(style.paddingBottom) || 0);
    const rows = box.rows;
    box.rows = minRows;
    setWrapped(Math.round((box.scrollHeight - padding) / line));
    box.rows = rows;
  }, [value, placeholder, minRows]);

  const rows = Math.max(minRows, Math.min(maxRows, Math.max(breaks, wrapped)));
  return (
    <textarea
      {...rest}
      ref={(node) => {
        element.current = node;
        assignRef(ref, node);
      }}
      rows={rows}
      value={value}
      placeholder={placeholder}
    />
  );
}
