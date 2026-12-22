import { useId, useRef, type ReactNode } from 'react';
import { useWideLayout } from '../../shell/useWideLayout';
import { ChevronDown, Pencil } from '../../ui/icons';
import { useRevealOpened } from '../../ui/reveal';

/**
 * The shown slide's fields. On desktop they are a column of their own; in the pane they fold
 * under a row that says what is inside, and their owner keeps them open or closed.
 */
export function SlideInspector({
  title,
  note,
  open,
  onOpen,
  children,
}: {
  title: string;
  /** What is inside, beside the title of the folded row. */
  note?: string;
  open: boolean;
  onOpen: (open: boolean) => void;
  children: ReactNode;
}) {
  const wide = useWideLayout();
  const headingId = useId();
  const details = useRef<HTMLDetailsElement>(null);
  useRevealOpened(details, open);
  if (wide)
    return (
      <section className="ppt-inspector" aria-labelledby={headingId}>
        <h3 id={headingId} className="ppt-inspector__title">
          {title}
        </h3>
        {children}
      </section>
    );
  return (
    <details
      ref={details}
      className="ppt-inspector ppt-section"
      open={open}
      onToggle={(event) => onOpen(event.currentTarget.open)}
    >
      <summary>
        <Pencil size={16} />
        <h3 className="ppt-inspector__title">{title}</h3>
        {note && <span className="ppt-section__note">{note}</span>}
        <ChevronDown size={16} />
      </summary>
      <div className="ppt-inspector__body">{children}</div>
    </details>
  );
}
