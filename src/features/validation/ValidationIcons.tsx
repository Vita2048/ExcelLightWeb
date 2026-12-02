import type { DataValidationErrorStyle } from '../../core/data-validation';

export function ValidationAlertIcon({ style, size = 36 }: {
  readonly style: DataValidationErrorStyle;
  readonly size?: number;
}) {
  if (style === 'stop') {
    return (
      <svg width={size} height={size} viewBox="0 0 36 36" aria-hidden="true" className="dv-alert-icon">
        <circle cx="18" cy="18" r="15" fill="#d32f2f" stroke="#ff7a7a" strokeWidth="1.2" />
        <path d="M12 12 L24 24 M24 12 L12 24" stroke="#ffffff" strokeWidth="3.2" strokeLinecap="round" />
      </svg>
    );
  }
  if (style === 'warning') {
    return (
      <svg width={size} height={size} viewBox="0 0 36 36" aria-hidden="true" className="dv-alert-icon">
        <path d="M18 4 L33 31 H3 Z" fill="#e5a100" stroke="#ffd24d" strokeWidth="1.2" strokeLinejoin="round" />
        <path d="M18 13 V22" stroke="#1b1b1b" strokeWidth="3" strokeLinecap="round" />
        <circle cx="18" cy="26.5" r="1.7" fill="#1b1b1b" />
      </svg>
    );
  }
  return (
    <svg width={size} height={size} viewBox="0 0 36 36" aria-hidden="true" className="dv-alert-icon">
      <circle cx="18" cy="18" r="15" fill="#1f6feb" stroke="#7ab4ff" strokeWidth="1.2" />
      <circle cx="18" cy="11.2" r="1.8" fill="#ffffff" />
      <path d="M18 16 V26" stroke="#ffffff" strokeWidth="3" strokeLinecap="round" />
    </svg>
  );
}
