import { RibbonGlyph } from '../shell/RibbonFlyout';

export interface ReviewProtectRibbonProps {
  readonly sheetProtected: boolean;
  readonly workbookProtected: boolean;
  readonly allowEditRangesDisabled?: boolean;
  readonly onProtectSheet: () => void;
  readonly onProtectWorkbook: () => void;
  readonly onAllowEditRanges: () => void;
}

export function ReviewProtectRibbon({
  sheetProtected,
  workbookProtected,
  allowEditRangesDisabled = false,
  onProtectSheet,
  onProtectWorkbook,
  onAllowEditRanges,
}: ReviewProtectRibbonProps) {
  return (
    <fieldset className="protect-ribbon">
      <legend>Protect</legend>
      <button
        type="button"
        className="ribbon-command ribbon-large"
        aria-pressed={sheetProtected}
        title={sheetProtected ? 'Unprotect Sheet' : 'Protect Sheet'}
        onClick={onProtectSheet}
      >
        <RibbonGlyph name={sheetProtected ? 'Unprotect Sheet' : 'Protect Sheet'} size={30} />
        {sheetProtected ? <>Unprotect<br />Sheet</> : <>Protect<br />Sheet</>}
      </button>
      <button
        type="button"
        className="ribbon-command ribbon-large"
        aria-pressed={workbookProtected}
        title={workbookProtected ? 'Unprotect Workbook' : 'Protect Workbook'}
        onClick={onProtectWorkbook}
      >
        <RibbonGlyph name={workbookProtected ? 'Unprotect Workbook' : 'Protect Workbook'} size={30} />
        {workbookProtected ? <>Unprotect<br />Workbook</> : <>Protect<br />Workbook</>}
      </button>
      <button
        type="button"
        className="ribbon-command ribbon-large"
        disabled={sheetProtected || allowEditRangesDisabled}
        title="Allow Edit Ranges"
        onClick={onAllowEditRanges}
      >
        <RibbonGlyph name="Allow Edit Ranges" size={30} />
        Allow Edit<br />Ranges
      </button>
    </fieldset>
  );
}
