import type { GoalSeekState } from '../../calculation/goal-seek';
import { formatCellValue } from '../../core/formats/cell-format';
import { DialogActions, ModalDialog } from '../dialogs';

export interface GoalSeekStatusDialogProps {
  readonly cellAddress: string;
  readonly state: GoalSeekState;
  readonly paused: boolean;
  readonly numberFormat?: string | undefined;
  readonly onStep: () => void;
  readonly onTogglePause: () => void;
  readonly onApply: () => void;
  readonly onCancel: () => void;
}

function formatNumber(value: number | null): string {
  if (value === null) return '';
  if (!Number.isFinite(value)) return String(value);
  return Number(value.toPrecision(10)).toString();
}

export function GoalSeekStatusDialog({
  cellAddress,
  state,
  paused,
  numberFormat,
  onStep,
  onTogglePause,
  onApply,
  onCancel,
}: GoalSeekStatusDialogProps) {
  const isRunning = state.status === 'running';
  const headline = state.status === 'found'
    ? `Goal Seeking with Cell ${cellAddress} found a solution.`
    : state.status === 'running'
      ? `Goal Seeking with Cell ${cellAddress}...`
      : `Goal Seeking with Cell ${cellAddress} may not have found a solution.`;

  const currentDisplay = state.currentValue !== null
    ? (numberFormat
      ? formatCellValue({ id: '', row: 1, column: 1, content: { kind: 'number', value: state.currentValue } }, numberFormat).text
      : formatNumber(state.currentValue))
    : (state.error ?? '—');

  return (
    <ModalDialog
      title="Goal Seek Status"
      size="sm"
      className="goal-seek-status-dialog"
      onSubmit={event => {
        event.preventDefault();
        if (!isRunning) onApply();
      }}
      onCancel={onCancel}
      footer={
        <DialogActions
          confirmLabel="OK"
          disabled={isRunning}
          onCancel={onCancel}
        />
      }
    >
      <div className="goal-seek-status-body">
        <p className="goal-seek-status-message" role="status">{headline}</p>
        <div className="goal-seek-status-row">
          <div className="goal-seek-status-values">
            <span className="goal-seek-status-label">Target value:</span>
            <span className="goal-seek-status-num">{formatNumber(state.targetValue)}</span>
            <span className="goal-seek-status-label">Current value:</span>
            <span className="goal-seek-status-num">{currentDisplay}</span>
          </div>
          <div className="goal-seek-status-controls">
            <button type="button" disabled={!isRunning} onClick={onStep}>
              Step
            </button>
            <button type="button" disabled={!isRunning} onClick={onTogglePause}>
              {paused ? 'Resume' : 'Pause'}
            </button>
          </div>
        </div>
      </div>
    </ModalDialog>
  );
}
