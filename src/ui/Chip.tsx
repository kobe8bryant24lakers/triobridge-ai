/** A small button that fills in a common request. */
export function Chip({
  label,
  onClick,
  disabled,
}: {
  label: string;
  onClick: () => void;
  disabled?: boolean;
}) {
  return (
    <button type="button" className="ui-chip" onClick={onClick} disabled={disabled}>
      {label}
    </button>
  );
}
