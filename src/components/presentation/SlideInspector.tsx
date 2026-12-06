import { useId, useState, type ReactNode } from 'react';
import { useWideLayout } from '../../shell/useWideLayout';

/**
 * The selected slide's details. On desktop it is a column of its own; in the pane it is
 * a disclosure that starts open and can be folded away.
 */
export function SlideInspector({ title, children }: { title: string; children: ReactNode }) {
  const wide = useWideLayout();
  const headingId = useId();
  const [open, setOpen] = useState(true);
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
      className="ppt-inspector"
      open={open}
      onToggle={(event) => setOpen(event.currentTarget.open)}
    >
      <summary>
        <h3 className="ppt-inspector__title">{title}</h3>
      </summary>
      {children}
    </details>
  );
}
