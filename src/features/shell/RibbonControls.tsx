import type { ReactNode } from 'react';
import { RibbonFlyout, RibbonGlyph, type RibbonItem } from './RibbonFlyout';

export interface RibbonGroupProps {
  readonly title: string;
  readonly className?: string;
  readonly disabled?: boolean;
  readonly launcher?: {
    readonly title: string;
    readonly onClick: () => void;
  };
  readonly children: ReactNode;
}

export function RibbonGroup({
  title,
  className,
  disabled,
  launcher,
  children,
}: RibbonGroupProps) {
  return (
    <fieldset className={className} disabled={disabled}>
      <legend>{title}</legend>
      {children}
      {launcher && (
        <button
          type="button"
          className="ribbon-launcher"
          title={launcher.title}
          aria-label={launcher.title}
          onClick={launcher.onClick}
        >
          <RibbonGlyph name="launcher" size={12} />
        </button>
      )}
    </fieldset>
  );
}

export interface RibbonLargeSplitButtonProps {
  readonly primaryLabel: string;
  readonly primaryTitle?: string;
  readonly icon?: string;
  readonly iconNode?: ReactNode;
  readonly iconSize?: number;
  readonly pressed?: boolean;
  readonly onPrimaryClick: () => void;
  readonly menuLabel: string;
  readonly caption?: ReactNode;
  readonly captionLines?: readonly [string, string];
  readonly items: readonly RibbonItem[] | (() => readonly RibbonItem[]);
  readonly preserveFocus?: boolean;
}

export function RibbonLargeSplitButton({
  primaryLabel,
  primaryTitle,
  icon,
  iconNode,
  iconSize = 28,
  pressed,
  onPrimaryClick,
  menuLabel,
  caption,
  captionLines,
  items,
  preserveFocus,
}: RibbonLargeSplitButtonProps) {
  return (
    <div className={'ribbon-stack ribbon-split-large' + (pressed ? ' active' : '')}>
      <button
        type="button"
        className="ribbon-command ribbon-split-large-primary"
        aria-label={primaryLabel}
        {...(pressed !== undefined && { 'aria-pressed': pressed })}
        title={primaryTitle ?? primaryLabel}
        onClick={onPrimaryClick}
      >
        {iconNode ?? (icon ? <RibbonGlyph name={icon} size={iconSize} /> : null)}
      </button>
      <RibbonFlyout
        label={menuLabel}
        {...(caption !== undefined && { caption })}
        {...(captionLines !== undefined && { captionLines })}
        items={items}
        {...(preserveFocus !== undefined && { preserveFocus })}
      />
    </div>
  );
}

export interface RibbonLargeMenuButtonProps {
  readonly label: string;
  readonly icon: string;
  readonly iconSize?: number;
  readonly caption?: ReactNode;
  readonly captionLines?: readonly [string, string];
  readonly items: readonly RibbonItem[] | (() => readonly RibbonItem[]);
  readonly disabled?: boolean;
  readonly preserveFocus?: boolean;
}

export function RibbonLargeMenuButton({
  label,
  icon,
  iconSize = 28,
  caption,
  captionLines,
  items,
  disabled,
  preserveFocus,
}: RibbonLargeMenuButtonProps) {
  return (
    <RibbonFlyout
      label={label}
      icon={icon}
      iconSize={iconSize}
      large
      {...(caption !== undefined && { caption })}
      {...(captionLines !== undefined && { captionLines })}
      items={items}
      {...(disabled !== undefined && { disabled })}
      {...(preserveFocus !== undefined && { preserveFocus })}
    />
  );
}
