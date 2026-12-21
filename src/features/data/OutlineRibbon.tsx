import { RibbonFlyout, RibbonGlyph } from '../shell/RibbonFlyout';

export interface OutlineRibbonProps {
  readonly subtotalDisabled?: boolean;
  readonly onGroup: () => void;
  readonly onAutoOutline: () => void;
  readonly onUngroup: () => void;
  readonly onClearOutline: () => void;
  readonly onSubtotal: () => void;
  readonly onShowDetail: () => void;
  readonly onHideDetail: () => void;
  readonly onOpenSettings: () => void;
  readonly onFocusGrid?: (() => void) | undefined;
  readonly disabled?: boolean;
}

export function OutlineRibbon({
  subtotalDisabled = false,
  onGroup,
  onAutoOutline,
  onUngroup,
  onClearOutline,
  onSubtotal,
  onShowDetail,
  onHideDetail,
  onOpenSettings,
  onFocusGrid,
  disabled,
}: OutlineRibbonProps) {
  return (
    <fieldset className="outline-ribbon" disabled={disabled}>
      <legend>Outline</legend>
      <div className="ribbon-stack outline-split-stack">
        <button
          type="button"
          className="ribbon-command outline-split-primary"
          aria-label="Group"
          title="Group (Shift+Alt+Right)"
          onClick={onGroup}
        >
          <RibbonGlyph name="Group" size={28} />
        </button>
        <RibbonFlyout
          label="Group options"
          caption={<span>Group</span>}
          items={[
            { label: 'Group...', icon: 'Group', select: onGroup },
            {
              label: 'Auto Outline',
              select: () => {
                onAutoOutline();
                onFocusGrid?.();
              },
            },
          ]}
        />
      </div>
      <div className="ribbon-stack outline-split-stack">
        <button
          type="button"
          className="ribbon-command outline-split-primary"
          aria-label="Ungroup"
          title="Ungroup (Shift+Alt+Left)"
          onClick={onUngroup}
        >
          <RibbonGlyph name="Ungroup" size={28} />
        </button>
        <RibbonFlyout
          label="Ungroup options"
          caption={<span>Ungroup</span>}
          items={[
            { label: 'Ungroup...', icon: 'Ungroup', select: onUngroup },
            {
              label: 'Clear Outline',
              select: () => {
                onClearOutline();
                onFocusGrid?.();
              },
            },
          ]}
        />
      </div>
      <button
        type="button"
        className="ribbon-command ribbon-large"
        disabled={subtotalDisabled}
        onClick={onSubtotal}
      >
        <RibbonGlyph name="Subtotal" size={30} />Subtotal
      </button>
      <div className="ribbon-stack outline-detail-stack">
        <button type="button" className="ribbon-command" onClick={onShowDetail}>
          <RibbonGlyph name="Show Detail" size={18} />Show Detail
        </button>
        <button type="button" className="ribbon-command" onClick={onHideDetail}>
          <RibbonGlyph name="Hide Detail" size={18} />Hide Detail
        </button>
      </div>
      <button
        type="button"
        className="ribbon-launcher"
        title="Outline Settings"
        aria-label="Outline Settings"
        onClick={onOpenSettings}
      >
        <RibbonGlyph name="launcher" size={12} />
      </button>
    </fieldset>
  );
}
