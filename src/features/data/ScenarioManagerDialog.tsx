import { useEffect, useState } from 'react';
import {
  formatChangingCellsRef,
  isScenarioEditableOnSheet,
  isScenarioVisibleOnSheet,
  type SheetScenario,
} from '../../core/what-if';
import { DialogActions, ModalDialog } from '../dialogs';

export interface ScenarioManagerDialogProps {
  readonly scenarios: readonly SheetScenario[];
  readonly sheetProtected: boolean;
  readonly initialSelectedId?: string | undefined;
  readonly error?: string | undefined;
  readonly onAdd: () => void;
  readonly onEdit: (scenario: SheetScenario) => void;
  readonly onDelete: (scenario: SheetScenario) => void;
  readonly onMerge: () => void;
  readonly onSummary: () => void;
  readonly onShow: (scenario: SheetScenario) => void;
  readonly onClose: () => void;
}

export function ScenarioManagerDialog({
  scenarios,
  sheetProtected,
  initialSelectedId,
  error,
  onAdd,
  onEdit,
  onDelete,
  onMerge,
  onSummary,
  onShow,
  onClose,
}: ScenarioManagerDialogProps) {
  const visible = scenarios.filter(sc => isScenarioVisibleOnSheet(sc, sheetProtected));
  const [selectedId, setSelectedId] = useState<string | undefined>(
    () => (initialSelectedId && visible.some(sc => sc.id === initialSelectedId) ? initialSelectedId : visible[0]?.id),
  );

  useEffect(() => {
    if (!selectedId || !visible.some(sc => sc.id === selectedId)) {
      setSelectedId(visible[0]?.id);
    }
  }, [scenarios, sheetProtected, selectedId, visible]);

  const selected = visible.find(sc => sc.id === selectedId);
  const canEditSelected = selected ? isScenarioEditableOnSheet(selected, sheetProtected) : false;

  return (
    <ModalDialog
      title="Scenario Manager"
      size="md"
      className="scenario-manager-dialog"
      onSubmit={event => {
        event.preventDefault();
        if (selected) onShow(selected);
      }}
      onCancel={onClose}
      footer={
        <DialogActions
          confirmLabel="Show"
          cancelLabel="Close"
          disabled={!selected}
          onCancel={onClose}
        />
      }
    >
      <div className="scenario-manager-top">
        <div className="scenario-manager-list-col">
          <label className="scenario-label" htmlFor="scenario-manager-list">Scenarios:</label>
          {visible.length === 0 ? (
            <div className="scenario-empty-box" id="scenario-manager-list">
              No Scenarios defined. Choose Add to add scenarios.
            </div>
          ) : (
            <select
              id="scenario-manager-list"
              className="scenario-listbox"
              size={7}
              value={selected?.id ?? ''}
              onChange={event => setSelectedId(event.currentTarget.value)}
            >
              {visible.map(sc => (
                <option key={sc.id} value={sc.id}>{sc.name}</option>
              ))}
            </select>
          )}
        </div>
        <div className="scenario-manager-actions">
          <button type="button" onClick={onAdd}>Add...</button>
          <button type="button" disabled={!selected || !canEditSelected} onClick={() => selected && onDelete(selected)}>
            Delete
          </button>
          <button type="button" disabled={!selected || !canEditSelected} onClick={() => selected && onEdit(selected)}>
            Edit...
          </button>
          <button type="button" disabled={sheetProtected} onClick={onMerge}>
            Merge...
          </button>
          <button type="button" disabled={visible.length === 0} onClick={onSummary}>
            Summary...
          </button>
        </div>
      </div>

      <div className="scenario-manager-details">
        <label className="scenario-label" htmlFor="scenario-detail-changing">Changing cells:</label>
        <input
          id="scenario-detail-changing"
          type="text"
          readOnly
          value={selected ? formatChangingCellsRef(selected.changingCells) : ''}
        />
        <label className="scenario-label scenario-label-top" htmlFor="scenario-detail-comment">Comment:</label>
        <textarea
          id="scenario-detail-comment"
          readOnly
          rows={3}
          value={selected?.comment ?? ''}
        />
      </div>
      {error && <p className="dialog-error" role="alert">{error}</p>}
    </ModalDialog>
  );
}
