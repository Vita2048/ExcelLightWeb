import { RibbonGroup, RibbonLargeSplitButton } from '../shell/RibbonControls';
import { RibbonGlyph } from '../shell/RibbonFlyout';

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
    <RibbonGroup
      title="Outline"
      className="outline-ribbon"
      {...(disabled !== undefined && { disabled })}
      launcher={{ title: 'Outline Settings', onClick: onOpenSettings }}
    >
      <RibbonLargeSplitButton
        primaryLabel="Group"
        primaryTitle="Group (Shift+Alt+Right)"
        icon="Group"
        onPrimaryClick={onGroup}
        menuLabel="Group options"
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
      <RibbonLargeSplitButton
        primaryLabel="Ungroup"
        primaryTitle="Ungroup (Shift+Alt+Left)"
        icon="Ungroup"
        onPrimaryClick={onUngroup}
        menuLabel="Ungroup options"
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
    </RibbonGroup>
  );
}
