import { useRef, type KeyboardEvent, type ReactNode } from 'react';
import { Button } from '../../ui/Button';
import { ChevronDown } from '../../ui/icons';
import { ToolSheet } from './ToolSheet';

export interface ToolPanelProps {
  id: string;
  /** Names the toggle and its panel, such as 模板. */
  label: string;
  icon?: ReactNode;
  open: boolean;
  onToggle: (open: boolean) => void;
  disabled?: boolean;
  children: ReactNode;
}

/**
 * A toolbar toggle with its panel. In a `.ppt-toolbar` the panel opens under the row of
 * toggles at full width; Escape on the toggle or inside the panel closes it and returns
 * focus to the toggle.
 */
export function ToolPanel({ id, label, icon, open, onToggle, disabled, children }: ToolPanelProps) {
  const toggle = useRef<HTMLButtonElement>(null);

  function onKeyDown(event: KeyboardEvent<HTMLDivElement>) {
    if (event.key !== 'Escape' || !open) return;
    event.preventDefault();
    event.stopPropagation();
    onToggle(false);
    toggle.current?.focus();
  }

  return (
    <div className="ppt-tool" onKeyDown={onKeyDown}>
      <Button
        ref={toggle}
        variant="subtle"
        icon={icon}
        className="ppt-tool__toggle"
        aria-expanded={open}
        aria-controls={open ? id : undefined}
        disabled={disabled}
        onClick={() => onToggle(!open)}
      >
        {label}
        <ChevronDown size={16} className="ppt-tool__chevron" />
      </Button>
      {open && (
        <ToolSheet id={id} className="ppt-tool-panel" role="region" aria-label={label}>
          {children}
        </ToolSheet>
      )}
    </div>
  );
}
