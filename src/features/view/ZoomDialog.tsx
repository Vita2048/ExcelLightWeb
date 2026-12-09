import { useState } from 'react';
import { DialogActions, ModalDialog } from '../dialogs';

const presets = [200, 100, 75, 50, 25] as const;

/** The desktop Zoom dialog: magnification presets, Fit selection and a 10–400% custom value. */
export function ZoomDialog({ current, onApply, onCancel }: {
  current: number;
  onApply: (zoom: number | 'fit') => void;
  onCancel: () => void;
}) {
  const [preset, setPreset] = useState<number | 'fit' | 'custom'>(
    presets.some(value => value === current) ? current : 'custom');
  const [custom, setCustom] = useState(String(current));

  function apply() {
    if (preset === 'fit') { onApply('fit'); return; }
    if (preset === 'custom') {
      const parsed = Number(custom);
      // The desktop NumberBox keeps the current zoom for an empty value and clamps typed values to 10–400.
      onApply(custom.trim() === '' || !Number.isFinite(parsed) ? current : Math.min(400, Math.max(10, Math.round(parsed))));
      return;
    }
    onApply(preset);
  }

  return (
    <ModalDialog
      title="Zoom"
      size="sm"
      className="zoom-dialog"
      onSubmit={event => { event.preventDefault(); apply(); }}
      onCancel={onCancel}
      footer={<DialogActions onCancel={onCancel} />}
    >
      <h3 className="zoom-heading">Magnification</h3>
      <div className="zoom-presets" role="radiogroup" aria-label="Magnification">
        {presets.map(value => <label key={value} className="zoom-check">
          <input type="radio" name="zoom-magnification" aria-label={value + '%'} checked={preset === value}
            onChange={() => setPreset(value)} />{value}%
        </label>)}
        <label className="zoom-check">
          <input type="radio" name="zoom-magnification" aria-label="Fit selection" checked={preset === 'fit'}
            onChange={() => setPreset('fit')} />Fit selection
        </label>
        <div className="zoom-custom">
          <label className="zoom-check">
            <input type="radio" name="zoom-magnification" aria-label="Custom" checked={preset === 'custom'}
              onChange={() => setPreset('custom')} />Custom:
          </label>
          <input type="number" aria-label="Custom zoom percentage, 10 to 400" step={1}
            value={custom} onChange={event => { setCustom(event.currentTarget.value); setPreset('custom'); }} />
          <span aria-hidden="true">%</span>
        </div>
      </div>
    </ModalDialog>
  );
}
