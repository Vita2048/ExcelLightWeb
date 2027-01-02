import { useState, type FormEvent } from 'react';
import type {
  ForecastAggregationCode, ForecastChartKind, ForecastMissingFill, ForecastSheetPlan,
} from '../../calculation/forecast-sheet';
import { DatePickerPopover } from '../dialogs/DatePickerPopover';
import { DialogActions, ModalDialog } from '../dialogs';

export interface ForecastSheetDialogProps {
  readonly isDateTimeline?: boolean | undefined;
  readonly chartKind: ForecastChartKind;
  readonly forecastStartText: string;
  readonly forecastEndText: string;
  readonly confidenceInterval: boolean;
  readonly confidencePercent: string;
  readonly seasonalityMode: 'auto' | 'manual';
  readonly seasonalityValue: string;
  readonly includeStats: boolean;
  readonly timelineRangeText: string;
  readonly valuesRangeText: string;
  readonly fillMissing: ForecastMissingFill;
  readonly aggregation: ForecastAggregationCode;
  readonly previewPlan?: ForecastSheetPlan | undefined;
  readonly previewError?: string | undefined;
  readonly error?: string | undefined;
  readonly rangePicking: boolean;
  readonly onChartKindChange: (kind: ForecastChartKind) => void;
  readonly onForecastStartChange: (text: string) => void;
  readonly onForecastEndChange: (text: string) => void;
  readonly onConfidenceIntervalChange: (checked: boolean) => void;
  readonly onConfidencePercentChange: (text: string) => void;
  readonly onSeasonalityModeChange: (mode: 'auto' | 'manual') => void;
  readonly onSeasonalityValueChange: (text: string) => void;
  readonly onIncludeStatsChange: (checked: boolean) => void;
  readonly onTimelineRangeChange: (text: string) => void;
  readonly onValuesRangeChange: (text: string) => void;
  readonly onPickTimelineRange: () => void;
  readonly onPickValuesRange: () => void;
  readonly onFillMissingChange: (fill: ForecastMissingFill) => void;
  readonly onAggregationChange: (agg: ForecastAggregationCode) => void;
  readonly onCreate: () => void;
  readonly onCancel: () => void;
}

const AGG_LABELS: readonly (readonly [ForecastAggregationCode, string])[] = [
  [1, 'Average'],
  [2, 'Count'],
  [3, 'CountA'],
  [4, 'Max'],
  [5, 'Median'],
  [6, 'Min'],
  [7, 'Sum'],
];

function ForecastPreviewSvg({ plan, chartKind, showConfidence }: {
  readonly plan?: ForecastSheetPlan | undefined;
  readonly chartKind: ForecastChartKind;
  readonly showConfidence: boolean;
}) {
  const width = 540;
  const height = 210;
  const padL = 44;
  const padR = 16;
  const padT = 16;
  const padB = 28;
  const plotW = width - padL - padR;
  const plotH = height - padT - padB;

  if (!plan || plan.previewPoints.length === 0) {
    return (
      <div className="forecast-preview-empty">
        Select a valid timeline and values range to preview the forecast.
      </div>
    );
  }

  const pts = plan.previewPoints;
  const vals: number[] = [];
  for (const p of pts) {
    if (p.actual !== undefined) vals.push(p.actual);
    if (p.forecast !== undefined) vals.push(p.forecast);
    if (showConfidence && p.lower !== undefined) vals.push(p.lower);
    if (showConfidence && p.upper !== undefined) vals.push(p.upper);
  }
  const minVal = Math.min(...vals, 0);
  const maxVal = Math.max(...vals, minVal + 1);
  const span = maxVal - minVal || 1;
  const xOf = (i: number) => padL + (pts.length > 1 ? (i / (pts.length - 1)) * plotW : plotW / 2);
  const yOf = (v: number) => padT + plotH - ((v - minVal) / span) * plotH;

  const polylineFor = (pick: (p: typeof pts[number]) => number | undefined) =>
    pts
      .map((p, i) => {
        const v = pick(p);
        return v === undefined ? null : `${xOf(i).toFixed(1)},${yOf(v).toFixed(1)}`;
      })
      .filter((s): s is string => s !== null)
      .join(' ');

  const actualLine = polylineFor(p => p.actual);
  const forecastLine = polylineFor(p => p.forecast);
  const lowerLine = showConfidence ? polylineFor(p => p.lower) : '';
  const upperLine = showConfidence ? polylineFor(p => p.upper) : '';

  const barW = Math.max(2, (plotW / Math.max(1, pts.length)) * 0.55);

  return (
    <div className="forecast-preview-box">
      <svg viewBox={`0 0 ${width} ${height}`} className="forecast-preview-svg" aria-label="Forecast preview chart">
        {[0, 0.5, 1].map(t => {
          const y = padT + plotH * (1 - t);
          const label = (minVal + span * t).toFixed(0);
          return (
            <g key={t}>
              <line x1={padL} y1={y} x2={width - padR} y2={y} className="forecast-gridline" />
              <text x={padL - 6} y={y + 3} textAnchor="end" className="forecast-axis-label">{label}</text>
            </g>
          );
        })}
        {chartKind === 'column' ? (
          <>
            {pts.map((p, i) => {
              const cx = xOf(i);
              const val = p.actual ?? p.forecast;
              if (val === undefined) return null;
              const y = yOf(val);
              const base = yOf(minVal);
              const cls = p.actual !== undefined ? 'forecast-bar-actual' : 'forecast-bar-future';
              return <rect key={i} x={cx - barW / 2} y={Math.min(y, base)} width={barW} height={Math.max(1, Math.abs(base - y))} className={cls} />;
            })}
          </>
        ) : (
          <>
            {showConfidence && lowerLine && <polyline points={lowerLine} fill="none" className="forecast-line-lower" />}
            {showConfidence && upperLine && <polyline points={upperLine} fill="none" className="forecast-line-upper" />}
            {actualLine && <polyline points={actualLine} fill="none" className="forecast-line-actual" />}
            {forecastLine && <polyline points={forecastLine} fill="none" className="forecast-line-future" />}
          </>
        )}
      </svg>
      <div className="forecast-preview-legend">
        <span><i className="legend-swatch actual" />Values</span>
        <span><i className="legend-swatch future" />Forecast</span>
        {showConfidence && <span><i className="legend-swatch lower" />Lower Confidence Bound</span>}
        {showConfidence && <span><i className="legend-swatch upper" />Upper Confidence Bound</span>}
      </div>
    </div>
  );
}

export function ForecastSheetDialog(props: ForecastSheetDialogProps) {
  const [optionsOpen, setOptionsOpen] = useState(false);

  const handleSubmit = (event: FormEvent<HTMLFormElement>) => {
    event.preventDefault();
    props.onCreate();
  };

  const activeError = props.error || props.previewError;

  return (
    <ModalDialog
      title="Create Forecast Worksheet"
      size="lg"
      className="forecast-sheet-dialog"
      suspended={props.rangePicking}
      onSubmit={handleSubmit}
      onCancel={props.onCancel}
      footer={
        <DialogActions
          confirmLabel="Create"
          cancelLabel="Cancel"
          disabled={Boolean(props.previewError && !props.previewPlan)}
          onCancel={props.onCancel}
        />
      }
    >
      <div className="forecast-header-row">
        <p className="forecast-description">
          Create a new worksheet to predict data trends using exponential smoothing (FORECAST.ETS).
        </p>
        <div className="forecast-chart-toggle" role="group" aria-label="Chart type">
          <button
            type="button"
            className={props.chartKind === 'line' ? 'active' : ''}
            aria-label="Line chart"
            title="Line chart"
            aria-pressed={props.chartKind === 'line'}
            onClick={() => props.onChartKindChange('line')}
          >
            <svg width="22" height="22" viewBox="0 0 24 24" fill="none" aria-hidden="true">
              <polyline points="3,12 7,7 14,15 21,6" stroke="var(--muted)" strokeWidth="1.75" strokeLinejoin="round" opacity="0.65" />
              <rect x="1.5" y="10.5" width="3" height="3" fill="var(--muted)" opacity="0.65" />
              <rect x="5.5" y="5.5" width="3" height="3" fill="var(--muted)" opacity="0.65" />
              <rect x="12.5" y="13.5" width="3" height="3" fill="var(--muted)" opacity="0.65" />
              <rect x="19.5" y="4.5" width="3" height="3" fill="var(--muted)" opacity="0.65" />
              <polyline points="3,18 12,6 21,14" stroke="var(--accent)" strokeWidth="2" strokeLinejoin="round" />
              <rect x="1.5" y="16.5" width="3" height="3" fill="var(--accent)" />
              <rect x="10.5" y="4.5" width="3" height="3" fill="var(--accent)" />
              <rect x="19.5" y="12.5" width="3" height="3" fill="var(--accent)" />
            </svg>
          </button>
          <button
            type="button"
            className={props.chartKind === 'column' ? 'active' : ''}
            aria-label="Column chart"
            title="Column chart"
            aria-pressed={props.chartKind === 'column'}
            onClick={() => props.onChartKindChange('column')}
          >
            <svg width="22" height="22" viewBox="0 0 24 24" fill="none" aria-hidden="true">
              <rect x="3" y="11" width="5" height="9" fill="var(--muted)" opacity="0.8" />
              <rect x="9.5" y="5" width="5" height="15" fill="var(--top-field)" stroke="var(--muted)" strokeWidth="1.5" />
              <rect x="16" y="8" width="5" height="12" fill="var(--accent)" />
            </svg>
          </button>
        </div>
      </div>

      <ForecastPreviewSvg
        plan={props.previewPlan}
        chartKind={props.chartKind}
        showConfidence={props.confidenceInterval}
      />

      <div className="forecast-end-row">
        <label htmlFor="forecast-end-input">Forecast End:</label>
        <div className="forecast-date-input-group">
          <input
            id="forecast-end-input"
            type="text"
            autoComplete="off"
            value={props.forecastEndText}
            onChange={e => props.onForecastEndChange(e.currentTarget.value)}
          />
          {props.isDateTimeline && (
            <DatePickerPopover
              valueIso={props.forecastEndText}
              ariaLabel="Pick Forecast End date"
              onSelectIso={props.onForecastEndChange}
            />
          )}
        </div>
        <button
          type="button"
          className="forecast-options-toggle"
          aria-expanded={optionsOpen}
          onClick={() => setOptionsOpen(v => !v)}
        >
          {optionsOpen ? 'Options ▾' : 'Options ▸'}
        </button>
      </div>

      {optionsOpen && (
        <div className="forecast-options-grid">
          <label htmlFor="forecast-start-input">Forecast Start:</label>
          <div className="forecast-date-input-group">
            <input
              id="forecast-start-input"
              type="text"
              autoComplete="off"
              value={props.forecastStartText}
              onChange={e => props.onForecastStartChange(e.currentTarget.value)}
            />
            {props.isDateTimeline && (
              <DatePickerPopover
                valueIso={props.forecastStartText}
                ariaLabel="Pick Forecast Start date"
                onSelectIso={props.onForecastStartChange}
              />
            )}
          </div>

          <label className="forecast-inline-check">
            <input
              type="checkbox"
              checked={props.confidenceInterval}
              onChange={e => props.onConfidenceIntervalChange(e.currentTarget.checked)}
            />
            Confidence Interval
          </label>
          <div className="forecast-input-with-suffix">
            <input
              id="forecast-confidence-input"
              type="number"
              min={1}
              max={99}
              step={1}
              disabled={!props.confidenceInterval}
              aria-label="Confidence Interval percent"
              value={props.confidencePercent}
              onChange={e => props.onConfidencePercentChange(e.currentTarget.value)}
            />
            <span>%</span>
          </div>

          <span className="forecast-row-label">Seasonality:</span>
          <div className="forecast-seasonality-controls">
            <label>
              <input
                type="radio"
                name="forecast-seasonality"
                checked={props.seasonalityMode === 'auto'}
                onChange={() => props.onSeasonalityModeChange('auto')}
              />
              Detect Automatically
            </label>
            <label>
              <input
                type="radio"
                name="forecast-seasonality"
                checked={props.seasonalityMode === 'manual'}
                onChange={() => props.onSeasonalityModeChange('manual')}
              />
              Set Manually
            </label>
            <input
              type="number"
              min={0}
              max={8760}
              step={1}
              disabled={props.seasonalityMode !== 'manual'}
              aria-label="Manual seasonality"
              value={props.seasonalityValue}
              onChange={e => props.onSeasonalityValueChange(e.currentTarget.value)}
            />
          </div>

          <label htmlFor="forecast-timeline-range">Timeline Range:</label>
          <div className="scenario-input-row">
            <input
              id="forecast-timeline-range"
              type="text"
              autoComplete="off"
              value={props.timelineRangeText}
              onChange={e => props.onTimelineRangeChange(e.currentTarget.value)}
            />
            <button
              type="button"
              className="range-pick-trigger"
              title="Select Timeline Range"
              aria-label="Select Timeline Range"
              onClick={props.onPickTimelineRange}
            >
              ...
            </button>
          </div>

          <label htmlFor="forecast-values-range">Values Range:</label>
          <div className="scenario-input-row">
            <input
              id="forecast-values-range"
              type="text"
              autoComplete="off"
              value={props.valuesRangeText}
              onChange={e => props.onValuesRangeChange(e.currentTarget.value)}
            />
            <button
              type="button"
              className="range-pick-trigger"
              title="Select Values Range"
              aria-label="Select Values Range"
              onClick={props.onPickValuesRange}
            >
              ...
            </button>
          </div>

          <label htmlFor="forecast-fill-missing">Fill Missing Points Using:</label>
          <select
            id="forecast-fill-missing"
            value={props.fillMissing}
            onChange={e => props.onFillMissingChange(Number(e.currentTarget.value) as ForecastMissingFill)}
          >
            <option value={1}>Interpolation</option>
            <option value={0}>Zeros</option>
          </select>

          <label htmlFor="forecast-aggregation">Aggregate Duplicates Using:</label>
          <select
            id="forecast-aggregation"
            value={props.aggregation}
            onChange={e => props.onAggregationChange(Number(e.currentTarget.value) as ForecastAggregationCode)}
          >
            {AGG_LABELS.map(([code, label]) => (
              <option key={code} value={code}>{label}</option>
            ))}
          </select>

          <label className="forecast-stats-check">
            <input
              type="checkbox"
              checked={props.includeStats}
              onChange={e => props.onIncludeStatsChange(e.currentTarget.checked)}
            />
            Include forecast statistics
          </label>
        </div>
      )}

      {activeError && <p className="dialog-error" role="alert">{activeError}</p>}
    </ModalDialog>
  );
}
