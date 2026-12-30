import { useState, type FormEvent } from 'react';
import { DialogActions, ModalDialog } from '../dialogs';
import { MoreLinesIcon } from './ColorControl';

export interface RibbonWeightPreset {
  readonly pt: number;
  readonly label: string;
}

export const RIBBON_WEIGHT_PRESETS: readonly RibbonWeightPreset[] = Object.freeze([
  { pt: 0.25, label: '¼ pt' },
  { pt: 0.5, label: '½ pt' },
  { pt: 0.75, label: '¾ pt' },
  { pt: 1, label: '1 pt' },
  { pt: 1.5, label: '1½ pt' },
  { pt: 2.25, label: '2¼ pt' },
  { pt: 3, label: '3 pt' },
  { pt: 4.5, label: '4½ pt' },
  { pt: 6, label: '6 pt' },
]);

export interface RibbonWeightSubmenuProps {
  readonly currentWeight: number;
  readonly onSelectWeight: (pt: number) => void;
  readonly footerLabel: string;
  readonly onFooterAction: () => void;
}

export function RibbonWeightSubmenu({
  currentWeight,
  onSelectWeight,
  footerLabel,
  onFooterAction,
}: RibbonWeightSubmenuProps) {
  return (
    <>
      {RIBBON_WEIGHT_PRESETS.map(w => (
        <button
          key={w.pt}
          type="button"
          role="menuitemradio"
          className="ribbon-weight-row"
          aria-checked={Math.abs(currentWeight - w.pt) < 0.05}
          onClick={() => onSelectWeight(w.pt)}
        >
          <span className="chart-weight-label">{w.label}</span>
          <svg width="96" height="12" viewBox="0 0 96 12" aria-hidden="true">
            <line
              x1="2"
              y1="6"
              x2="94"
              y2="6"
              stroke="currentColor"
              strokeWidth={Math.max(0.5, Math.min(6, w.pt))}
            />
          </svg>
        </button>
      ))}
      <div className="ribbon-flyout-divider" role="none">
        <button
          type="button"
          role="menuitem"
          className="ribbon-weight-footer"
          onClick={onFooterAction}
        >
          <span className="ribbon-palette-action-icon" aria-hidden="true"><MoreLinesIcon /></span>
          <span>{footerLabel}</span>
        </button>
      </div>
    </>
  );
}

export interface CustomWeightDialogProps {
  readonly title?: string;
  readonly initialWeight: number;
  readonly min?: number;
  readonly max?: number;
  readonly onSubmit: (pt: number) => void;
  readonly onCancel: () => void;
}

export function CustomWeightDialog({
  title = 'Sparkline Weight',
  initialWeight,
  min = 0.25,
  max = 6,
  onSubmit,
  onCancel,
}: CustomWeightDialogProps) {
  const [valueText, setValueText] = useState(String(initialWeight));
  const [error, setError] = useState('');

  function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    const parsed = Number(valueText.trim());
    if (!Number.isFinite(parsed) || parsed < min || parsed > max) {
      setError(`Enter a weight between ${min} and ${max} pt.`);
      return;
    }
    onSubmit(parsed);
  }

  return (
    <ModalDialog
      title={title}
      size="sm"
      className="custom-weight-dialog"
      onSubmit={handleSubmit}
      onCancel={onCancel}
      footer={<DialogActions confirmLabel="OK" onCancel={onCancel} />}
    >
      <label className="custom-weight-field">
        <span>Weight (pt):</span>
        <input
          type="number"
          min={min}
          max={max}
          step={0.25}
          autoFocus
          value={valueText}
          onChange={e => { setValueText(e.currentTarget.value); setError(''); }}
        />
      </label>
      {error && <p className="dialog-error" role="alert">{error}</p>}
    </ModalDialog>
  );
}
