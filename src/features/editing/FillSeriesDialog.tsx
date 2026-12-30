import { useEffect, useId, useRef, useState } from 'react';
import type {
  FillSeriesOptions,
  SeriesDateUnit,
  SeriesIn,
  SeriesType,
} from '../../application/fill-commands';
import { formatLocale } from '../../core/formats/format-locales';
import { temporalParts } from '../../core/formats/format-code';
import { parseTemporalEntry } from '../../core/formats/temporal';
import { DialogActions, ModalDialog } from '../dialogs';

export interface FillSeriesDialogProps {
  readonly initial: FillSeriesOptions;
  readonly dateFormat?: string;
  readonly locale?: string;
  readonly error?: string;
  readonly onSubmit: (options: FillSeriesOptions) => void;
  readonly onCancel: () => void;
}

export function FillSeriesDialog({
  initial,
  dateFormat,
  locale,
  error: externalError,
  onSubmit,
  onCancel,
}: FillSeriesDialogProps) {
  const titleId = useId();
  const [seriesIn, setSeriesIn] = useState<SeriesIn>(initial.seriesIn);
  const [type, setType] = useState<SeriesType>(initial.type);
  const [dateUnit, setDateUnit] = useState<SeriesDateUnit>(initial.dateUnit);
  const [trend, setTrend] = useState<boolean>(initial.trend);
  const [stepText, setStepText] = useState<string>(String(initial.stepValue));
  const [stopText, setStopText] = useState<string>(initial.stopValue !== undefined ? String(initial.stopValue) : '');
  const [localError, setLocalError] = useState<string>('');
  const initialRadioRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    initialRadioRef.current?.focus();
  }, []);

  const trendDisabled = type === 'date' || type === 'autoFill';
  const dateUnitDisabled = type !== 'date' || trend;
  const valuesDisabled = type === 'autoFill' || trend;
  const errorMessage = localError || externalError || '';

  function handleTypeChange(nextType: SeriesType) {
    setType(nextType);
    if (nextType === 'date' || nextType === 'autoFill') {
      setTrend(false);
    }
    setLocalError('');
  }

  function handleSubmit(event: React.FormEvent<HTMLFormElement>) {
    event.preventDefault();
    setLocalError('');

    let stepValue = initial.stepValue;
    let stopValue: number | undefined;

    if (!valuesDisabled) {
      const trimmedStep = stepText.trim();
      const parsedStep = trimmedStep === '' ? NaN : Number(trimmedStep);
      if (!Number.isFinite(parsedStep)) {
        setLocalError('Enter a valid step value.');
        return;
      }
      stepValue = parsedStep;

      const trimmedStop = stopText.trim();
      if (trimmedStop !== '') {
        let parsedStop: number | undefined;
        if (type === 'date') {
          const effectiveFormat = dateFormat && temporalParts(dateFormat).date
            ? dateFormat
            : formatLocale(locale).shortDate;
          parsedStop = parseTemporalEntry(trimmedStop, effectiveFormat, locale)
            ?? parseTemporalEntry(trimmedStop, 'dd.mm.yyyy', 'cs-CZ')
            ?? parseTemporalEntry(trimmedStop, 'm/d/yyyy', 'en-US');
          if (parsedStop === undefined) {
            const numeric = Number(trimmedStop);
            if (Number.isFinite(numeric)) parsedStop = numeric;
          }
        } else {
          const numeric = Number(trimmedStop);
          if (Number.isFinite(numeric)) parsedStop = numeric;
        }
        if (parsedStop === undefined || !Number.isFinite(parsedStop)) {
          setLocalError('Enter a valid stop value.');
          return;
        }
        stopValue = parsedStop;
      }
    }

    onSubmit({
      seriesIn,
      type,
      dateUnit,
      trend: trendDisabled ? false : trend,
      stepValue,
      ...(stopValue !== undefined && { stopValue }),
    });
  }

  return (
    <ModalDialog
      title="Series"
      titleId={titleId}
      size="sm"
      className="fill-series-dialog"
      onSubmit={handleSubmit}
      onCancel={onCancel}
      footer={<DialogActions confirmLabel="OK" onCancel={onCancel} />}
    >
      <div className="fill-series-groups">
        <fieldset className="fill-series-group">
          <legend>Series in</legend>
          <div className="fill-series-radio-col">
            <label>
              <input
                ref={seriesIn === 'rows' ? initialRadioRef : undefined}
                type="radio"
                name="fill-series-in"
                checked={seriesIn === 'rows'}
                onChange={() => setSeriesIn('rows')}
              />
              Rows
            </label>
            <label>
              <input
                ref={seriesIn === 'columns' ? initialRadioRef : undefined}
                type="radio"
                name="fill-series-in"
                checked={seriesIn === 'columns'}
                onChange={() => setSeriesIn('columns')}
              />
              Columns
            </label>
          </div>
        </fieldset>

        <fieldset className="fill-series-group">
          <legend>Type</legend>
          <div className="fill-series-radio-col">
            <label>
              <input
                type="radio"
                name="fill-series-type"
                checked={type === 'linear'}
                onChange={() => handleTypeChange('linear')}
              />
              Linear
            </label>
            <label>
              <input
                type="radio"
                name="fill-series-type"
                checked={type === 'growth'}
                onChange={() => handleTypeChange('growth')}
              />
              Growth
            </label>
            <label>
              <input
                type="radio"
                name="fill-series-type"
                checked={type === 'date'}
                onChange={() => handleTypeChange('date')}
              />
              Date
            </label>
            <label>
              <input
                type="radio"
                name="fill-series-type"
                checked={type === 'autoFill'}
                onChange={() => handleTypeChange('autoFill')}
              />
              AutoFill
            </label>
          </div>
        </fieldset>

        <fieldset className="fill-series-group" disabled={dateUnitDisabled}>
          <legend>Date unit</legend>
          <div className="fill-series-radio-col">
            <label>
              <input
                type="radio"
                name="fill-series-date-unit"
                checked={dateUnit === 'day'}
                onChange={() => setDateUnit('day')}
              />
              Day
            </label>
            <label>
              <input
                type="radio"
                name="fill-series-date-unit"
                checked={dateUnit === 'weekday'}
                onChange={() => setDateUnit('weekday')}
              />
              Weekday
            </label>
            <label>
              <input
                type="radio"
                name="fill-series-date-unit"
                checked={dateUnit === 'month'}
                onChange={() => setDateUnit('month')}
              />
              Month
            </label>
            <label>
              <input
                type="radio"
                name="fill-series-date-unit"
                checked={dateUnit === 'year'}
                onChange={() => setDateUnit('year')}
              />
              Year
            </label>
          </div>
        </fieldset>
      </div>

      <label className="fill-series-trend">
        <input
          type="checkbox"
          checked={trend}
          disabled={trendDisabled}
          onChange={e => setTrend(e.target.checked)}
        />
        Trend
      </label>

      <div className="fill-series-values">
        <label>
          <span>Step value:</span>
          <input
            type="text"
            aria-label="Step value"
            value={stepText}
            disabled={valuesDisabled}
            onChange={e => { setStepText(e.target.value); setLocalError(''); }}
          />
        </label>
        <label>
          <span>Stop value:</span>
          <input
            type="text"
            aria-label="Stop value"
            value={stopText}
            disabled={valuesDisabled}
            onChange={e => { setStopText(e.target.value); setLocalError(''); }}
          />
        </label>
      </div>

      {errorMessage && <p className="dialog-error" role="alert">{errorMessage}</p>}
    </ModalDialog>
  );
}
