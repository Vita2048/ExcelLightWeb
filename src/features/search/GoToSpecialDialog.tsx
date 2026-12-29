import { useState } from 'react';
import type { GoToSpecialKind, GoToSpecialOptions, GoToSpecialValueFlags } from '../../application/go-to-special';
import { DialogActions, ModalDialog } from '../dialogs';

export function GoToSpecialDialog({
  onApply,
  onCancel,
}: {
  readonly onApply: (options: GoToSpecialOptions) => void;
  readonly onCancel: () => void;
}) {
  const [kind, setKind] = useState<GoToSpecialKind>('comments');
  const [valueFlags, setValueFlags] = useState<GoToSpecialValueFlags>({
    numbers: true,
    text: true,
    logicals: true,
    errors: true,
  });
  const [traceScope, setTraceScope] = useState<'direct' | 'all'>('direct');
  const [ruleScope, setRuleScope] = useState<'all' | 'same'>('all');

  const valueFlagsEnabled = kind === 'constants' || kind === 'formulas';
  const traceEnabled = kind === 'precedents' || kind === 'dependents';
  const ruleScopeEnabled = kind === 'dataValidation';

  const toggleFlag = (key: keyof GoToSpecialValueFlags) => {
    setValueFlags(prev => ({ ...prev, [key]: !prev[key] }));
  };

  return (
    <ModalDialog
      title="Go To Special"
      ariaLabel="Go To Special"
      className="go-to-special-dialog"
      onSubmit={event => {
        event.preventDefault();
        onApply({
          kind,
          valueFlags,
          traceScope,
          ruleScope,
        });
      }}
      onCancel={onCancel}
      footer={<DialogActions confirmLabel="OK" onCancel={onCancel} />}
    >
      <fieldset className="pivot-dialog-group go-to-special-group">
        <legend>Select</legend>
        <div className="go-to-special-columns">
          <div className="go-to-special-col">
            <label>
              <input type="radio" name="gts-kind" checked={kind === 'comments'} onChange={() => setKind('comments')} />
              Comments
            </label>
            <label>
              <input type="radio" name="gts-kind" checked={kind === 'constants'} onChange={() => setKind('constants')} />
              Constants
            </label>
            <label>
              <input type="radio" name="gts-kind" checked={kind === 'formulas'} onChange={() => setKind('formulas')} />
              Formulas
            </label>
            <div className="go-to-special-indent">
              <label>
                <input type="checkbox" disabled={!valueFlagsEnabled} checked={valueFlags.numbers} onChange={() => toggleFlag('numbers')} />
                Numbers
              </label>
              <label>
                <input type="checkbox" disabled={!valueFlagsEnabled} checked={valueFlags.text} onChange={() => toggleFlag('text')} />
                Text
              </label>
              <label>
                <input type="checkbox" disabled={!valueFlagsEnabled} checked={valueFlags.logicals} onChange={() => toggleFlag('logicals')} />
                Logicals
              </label>
              <label>
                <input type="checkbox" disabled={!valueFlagsEnabled} checked={valueFlags.errors} onChange={() => toggleFlag('errors')} />
                Errors
              </label>
            </div>
            <label>
              <input type="radio" name="gts-kind" checked={kind === 'blanks'} onChange={() => setKind('blanks')} />
              Blanks
            </label>
            <label>
              <input type="radio" name="gts-kind" checked={kind === 'currentRegion'} onChange={() => setKind('currentRegion')} />
              Current region
            </label>
            <label>
              <input type="radio" name="gts-kind" checked={kind === 'currentArray'} onChange={() => setKind('currentArray')} />
              Current array
            </label>
            <label>
              <input type="radio" name="gts-kind" checked={kind === 'objects'} onChange={() => setKind('objects')} />
              Objects
            </label>
          </div>

          <div className="go-to-special-col">
            <label>
              <input type="radio" name="gts-kind" checked={kind === 'rowDifferences'} onChange={() => setKind('rowDifferences')} />
              Row differences
            </label>
            <label>
              <input type="radio" name="gts-kind" checked={kind === 'columnDifferences'} onChange={() => setKind('columnDifferences')} />
              Column differences
            </label>
            <label>
              <input type="radio" name="gts-kind" checked={kind === 'precedents'} onChange={() => setKind('precedents')} />
              Precedents
            </label>
            <label>
              <input type="radio" name="gts-kind" checked={kind === 'dependents'} onChange={() => setKind('dependents')} />
              Dependents
            </label>
            <div className="go-to-special-indent">
              <label>
                <input type="radio" name="gts-trace" disabled={!traceEnabled} checked={traceScope === 'direct'} onChange={() => setTraceScope('direct')} />
                Direct only
              </label>
              <label>
                <input type="radio" name="gts-trace" disabled={!traceEnabled} checked={traceScope === 'all'} onChange={() => setTraceScope('all')} />
                All levels
              </label>
            </div>
            <label>
              <input type="radio" name="gts-kind" checked={kind === 'lastCell'} onChange={() => setKind('lastCell')} />
              Last cell
            </label>
            <label>
              <input type="radio" name="gts-kind" checked={kind === 'visibleCells'} onChange={() => setKind('visibleCells')} />
              Visible cells only
            </label>
            <label>
              <input type="radio" name="gts-kind" checked={kind === 'conditionalFormats'} onChange={() => setKind('conditionalFormats')} />
              Conditional formats
            </label>
            <label>
              <input type="radio" name="gts-kind" checked={kind === 'dataValidation'} onChange={() => setKind('dataValidation')} />
              Data validation
            </label>
            <div className="go-to-special-indent">
              <label>
                <input type="radio" name="gts-rule" disabled={!ruleScopeEnabled} checked={ruleScope === 'all'} onChange={() => setRuleScope('all')} />
                All
              </label>
              <label>
                <input type="radio" name="gts-rule" disabled={!ruleScopeEnabled} checked={ruleScope === 'same'} onChange={() => setRuleScope('same')} />
                Same
              </label>
            </div>
          </div>
        </div>
      </fieldset>
    </ModalDialog>
  );
}
