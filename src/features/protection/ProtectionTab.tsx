import { useEffect, useRef } from 'react';

export function ProtectionTab({
  locked,
  hidden,
  onChange,
}: {
  readonly locked: boolean | 'mixed';
  readonly hidden: boolean | 'mixed';
  readonly onChange: (patch: { readonly locked?: boolean; readonly hidden?: boolean }) => void;
}) {
  const lockedRef = useRef<HTMLInputElement>(null);
  const hiddenRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (lockedRef.current) lockedRef.current.indeterminate = locked === 'mixed';
  }, [locked]);

  useEffect(() => {
    if (hiddenRef.current) hiddenRef.current.indeterminate = hidden === 'mixed';
  }, [hidden]);

  return (
    <div className="protection-tab">
      <label className="protection-option">
        <input
          ref={lockedRef}
          type="checkbox"
          checked={locked === true}
          onChange={event => onChange({ locked: event.currentTarget.checked })}
        />
        <span>Locked</span>
      </label>
      <label className="protection-option">
        <input
          ref={hiddenRef}
          type="checkbox"
          checked={hidden === true}
          onChange={event => onChange({ hidden: event.currentTarget.checked })}
        />
        <span>Hidden</span>
      </label>
      <p className="protection-note">
        Locking cells or hiding formulas has no effect until you protect the worksheet (Review tab, Protect group, Protect Sheet button).
      </p>
    </div>
  );
}
