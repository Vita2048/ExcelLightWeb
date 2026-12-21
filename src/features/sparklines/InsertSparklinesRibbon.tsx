import type { SparklineType } from '../../core/sparkline';

export function LineSparklineGlyph() {
  return (
    <svg className="ribbon-glyph" width={28} height={28} viewBox="0 0 28 28" aria-hidden="true">
      <path d="M3 7 H25 M3 21 H25 M6 4 V24" stroke="#b0b6c0" strokeWidth="1.4" fill="none" />
      <polyline
        points="6,14 10,18 15,11 19,17 24,10"
        fill="none"
        stroke="#4ea1ff"
        strokeWidth="2"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  );
}

export function ColumnSparklineGlyph() {
  return (
    <svg className="ribbon-glyph" width={28} height={28} viewBox="0 0 28 28" aria-hidden="true">
      <path d="M3 7 H25 M3 21 H25 M6 4 V24" stroke="#b0b6c0" strokeWidth="1.4" fill="none" />
      <rect x="8.5" y="13.5" width="3.5" height="6.5" fill="#2366b8" stroke="#4ea1ff" strokeWidth="1" />
      <rect x="13.5" y="9.5" width="3.5" height="10.5" fill="#2366b8" stroke="#4ea1ff" strokeWidth="1" />
      <rect x="18.5" y="11.5" width="3.5" height="8.5" fill="#2366b8" stroke="#4ea1ff" strokeWidth="1" />
    </svg>
  );
}

export function WinLossSparklineGlyph() {
  return (
    <svg className="ribbon-glyph" width={28} height={28} viewBox="0 0 28 28" aria-hidden="true">
      <path d="M3 7 H25 M3 21 H25 M6 4 V24" stroke="#b0b6c0" strokeWidth="1.4" fill="none" />
      <rect x="8" y="9.5" width="2.5" height="4" fill="#2366b8" stroke="#4ea1ff" strokeWidth="0.9" />
      <rect x="11.2" y="9.5" width="2.5" height="4" fill="#2366b8" stroke="#4ea1ff" strokeWidth="0.9" />
      <rect x="14.4" y="14.5" width="2.5" height="4" fill="#454b56" stroke="#d4d8df" strokeWidth="0.9" />
      <rect x="17.6" y="14.5" width="2.5" height="4" fill="#454b56" stroke="#d4d8df" strokeWidth="0.9" />
      <rect x="20.8" y="9.5" width="2.5" height="4" fill="#2366b8" stroke="#4ea1ff" strokeWidth="0.9" />
    </svg>
  );
}

export function InsertSparklinesRibbon({
  onInsertSparkline,
  disabled,
}: {
  readonly onInsertSparkline: (type: SparklineType) => void;
  readonly disabled?: boolean;
}) {
  return (
    <fieldset className="sparklines-ribbon" disabled={disabled}>
      <legend>Sparklines</legend>
      <button
        type="button"
        className="ribbon-command ribbon-large"
        onClick={() => onInsertSparkline('line')}
      >
        <LineSparklineGlyph />
        Line
      </button>
      <button
        type="button"
        className="ribbon-command ribbon-large"
        onClick={() => onInsertSparkline('column')}
      >
        <ColumnSparklineGlyph />
        Column
      </button>
      <button
        type="button"
        className="ribbon-command ribbon-large"
        onClick={() => onInsertSparkline('stacked')}
      >
        <WinLossSparklineGlyph />
        Win/Loss
      </button>
    </fieldset>
  );
}
