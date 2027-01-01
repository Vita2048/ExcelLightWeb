import { RibbonGroup, RibbonLargeSplitButton } from '../shell/RibbonControls';

export interface ReviewInkRibbonProps {
  readonly inkHidden: boolean;
  readonly sheetHasInk: boolean;
  readonly workbookHasInk: boolean;
  readonly sheetDeleteDisabled?: boolean;
  readonly workbookDeleteDisabled?: boolean;
  readonly onToggleHideInk: () => void;
  readonly onDeleteSheetInk: () => void;
  readonly onDeleteWorkbookInk: () => void;
  readonly disabled?: boolean;
}

export function ReviewInkRibbon({
  inkHidden,
  sheetHasInk,
  workbookHasInk,
  sheetDeleteDisabled = false,
  workbookDeleteDisabled = false,
  onToggleHideInk,
  onDeleteSheetInk,
  onDeleteWorkbookInk,
  disabled = false,
}: ReviewInkRibbonProps) {
  return (
    <RibbonGroup title="Ink" className="review-ink-ribbon" disabled={disabled}>
      <RibbonLargeSplitButton
        primaryLabel="Hide Ink"
        icon="Hide Ink"
        pressed={inkHidden}
        onPrimaryClick={onToggleHideInk}
        menuLabel="Hide Ink options"
        captionLines={['Hide', 'Ink']}
        items={[
          {
            label: 'Hide Ink',
            icon: 'Hide Ink',
            checked: inkHidden,
            select: onToggleHideInk,
          },
          {
            label: 'Delete All Ink on Sheet',
            icon: 'Delete All Ink on Sheet',
            disabled: !sheetHasInk || sheetDeleteDisabled,
            select: onDeleteSheetInk,
          },
          {
            label: 'Delete All Ink in Workbook',
            icon: 'Delete All Ink in Workbook',
            disabled: !workbookHasInk || workbookDeleteDisabled,
            select: onDeleteWorkbookInk,
          },
        ]}
      />
    </RibbonGroup>
  );
}
