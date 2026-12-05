import type { ButtonHTMLAttributes, ReactNode, Ref } from 'react';
import { cx } from './cx';

export type ButtonSize = 'default' | 'compact';

export type ButtonProps = ButtonHTMLAttributes<HTMLButtonElement> & {
  variant?: 'primary' | 'secondary' | 'subtle';
  size?: ButtonSize;
  icon?: ReactNode;
  ref?: Ref<HTMLButtonElement>;
};

/** An Office-sized button: 36px (default) or 32px (compact) tall. */
export function Button({
  variant = 'secondary',
  size = 'default',
  icon,
  className,
  children,
  type = 'button',
  ref,
  ...rest
}: ButtonProps) {
  return (
    <button
      ref={ref}
      type={type}
      className={cx('ui-button', `ui-button--${variant}`, `ui-button--${size}`, className)}
      {...rest}
    >
      {icon}
      {children}
    </button>
  );
}

export type IconButtonProps = Omit<ButtonHTMLAttributes<HTMLButtonElement>, 'children'> & {
  label: string;
  icon: ReactNode;
  size?: ButtonSize;
  ref?: Ref<HTMLButtonElement>;
};

/** A square icon-only button, named and titled by its label. */
export function IconButton({
  label,
  icon,
  size = 'default',
  className,
  type = 'button',
  ref,
  ...rest
}: IconButtonProps) {
  return (
    <button
      ref={ref}
      type={type}
      aria-label={label}
      title={label}
      className={cx(
        'ui-button',
        'ui-button--subtle',
        `ui-button--${size}`,
        'ui-icon-button',
        className,
      )}
      {...rest}
    >
      {icon}
    </button>
  );
}
