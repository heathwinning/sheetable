import { useEffect, useId, useRef, useState } from 'react';
import { RATE_TIME_UNITS, type RateXAxisKind } from './chartData';
import type { AggregateFunc, ChartConfig, ChartRateSmoothing, ChartRateTimeUnit } from './types';

export type ChartRateMode = 'rate' | 'rolling';
type ChartRateSettings =
  | { mode: 'rate'; aggregate: AggregateFunc; source?: ChartConfig['rateSource'] }
  | { mode: 'rolling'; window: ChartRateSmoothing };

interface ChartRateConfigProps {
  mode: ChartRateMode;
  legacyWindow?: boolean;
  aggregate: AggregateFunc;
  aggregateOptions: { value: AggregateFunc; label: string }[];
  rollingWindow?: ChartRateSmoothing;
  rateSource?: ChartConfig['rateSource'];
  rateXAxisKind: RateXAxisKind | undefined;
  onApply: (settings: ChartRateSettings) => void;
  onClose: () => void;
  onChooseXColumn: () => void;
}

export function ChartRateConfig({
  mode, legacyWindow, aggregate, aggregateOptions, rollingWindow, rateSource, rateXAxisKind, onApply, onClose, onChooseXColumn,
}: ChartRateConfigProps) {
  const id = useId();
  const dialogRef = useRef<HTMLDialogElement>(null);
  const [rateAggregate, setRateAggregate] = useState(aggregate);
  const [source, setSource] = useState(rateSource);
  const [windowInput, setWindowInput] = useState(() => ({ amount: String(rollingWindow?.size ?? ''), badInput: false }));
  const [windowUnit, setWindowUnit] = useState<ChartRateTimeUnit>(rollingWindow?.unit ?? 'day');
  const [weighting, setWeighting] = useState(rollingWindow?.weighting);
  const isRolling = mode === 'rolling';
  const usesTime = rateXAxisKind === 'date';
  const windowSize = Number(windowInput.amount);
  const windowDuration = windowSize * (usesTime ? RATE_TIME_UNITS.find(unit => unit.value === windowUnit)?.milliseconds ?? 1 : 1);
  const validWindow = !isRolling || (!windowInput.badInput && Number.isFinite(windowDuration) && windowDuration > 0);

  useEffect(() => {
    const dialog = dialogRef.current;
    if (!dialog) return;
    dialog.showModal();
    return () => dialog.close();
  }, []);

  return (
    <dialog
      ref={dialogRef}
      className="app-dialog chart-option-dialog"
      aria-labelledby={id + '-title'}
      aria-describedby={id + '-description'}
      onCancel={event => { event.preventDefault(); onClose(); }}
    >
      <h2 className="app-dialog-title" id={id + '-title'}>{isRolling ? 'Configure rolling average' : 'Configure rate of change'}</h2>
      <p className="app-dialog-message" id={id + '-description'}>
        {rateXAxisKind
          ? isRolling ? 'Average totals over a trailing window and express the result per unit.'
            : 'Measure change between consecutive observations using the actual X interval.'
          : 'Choose a numeric X column or a date column set to Raw value, Year, or Year-Month. Week of year and Day of year also work when grouped by Year of the same date column.'}
      </p>
      {rateXAxisKind && legacyWindow && isRolling && weighting !== 'recent' && (
        <p className="app-dialog-message">Equal weighting uses the smoothed-rate calculation saved with this chart.</p>
      )}
      <form onSubmit={event => {
        event.preventDefault();
        if (!rateXAxisKind || !validWindow) return;
        onApply(isRolling
          ? { mode: 'rolling', window: { size: windowSize, unit: usesTime ? windowUnit : undefined, weighting } }
          : { mode: 'rate', aggregate: source === 'cumulative-sum' ? 'sum' : rateAggregate, source });
      }}>
        {rateXAxisKind && !isRolling && (
          <>
            <div className="app-dialog-field">
              <label className="app-dialog-label" htmlFor={id + '-source'}>Rate input</label>
              <select
                id={id + '-source'}
                className="app-dialog-select"
                value={source ?? ''}
                onInput={event => setSource(event.currentTarget.value === 'cumulative-sum' ? 'cumulative-sum' : undefined)}
              >
                <option value="">Aggregated values</option>
                <option value="cumulative-sum">Cumulative sum</option>
              </select>
            </div>
            {source !== 'cumulative-sum' && (
              <div className="app-dialog-field">
                <label className="app-dialog-label" htmlFor={id + '-aggregate'}>Aggregate per X value</label>
                <select
                  id={id + '-aggregate'}
                  className="app-dialog-select"
                  value={rateAggregate}
                  onInput={event => setRateAggregate(event.currentTarget.value as AggregateFunc)}
                >
                  {aggregateOptions.map(option => <option key={option.value} value={option.value}>{option.label}</option>)}
                </select>
              </div>
            )}
          </>
        )}
        {rateXAxisKind && isRolling && (
          <>
            <div className="app-dialog-field">
              <label className="app-dialog-label" htmlFor={id + '-smoothing-amount'}>
                {usesTime ? 'Window' : 'Window (X units)'}
              </label>
              <input
                id={id + '-smoothing-amount'}
                className="app-dialog-input"
                type="number"
                inputMode="decimal"
                min={0}
                step="any"
                defaultValue={rollingWindow?.size ?? ''}
                onInput={event => {
                  const { value, validity } = event.currentTarget;
                  setWindowInput({ amount: value, badInput: validity.badInput });
                }}
                aria-invalid={!validWindow}
                aria-describedby={id + '-smoothing-hint'}
              />
              <p className="chart-config-hint" id={id + '-smoothing-hint'}>
                {validWindow
                  ? 'Results start once observations span the window.'
                  : 'Enter a window greater than zero.'}
              </p>
            </div>
            {usesTime && (
              <div className="app-dialog-field">
                <label className="app-dialog-label" htmlFor={id + '-smoothing-unit'}>Window time unit</label>
                <select id={id + '-smoothing-unit'} className="app-dialog-select" value={windowUnit} onInput={event => setWindowUnit(event.currentTarget.value as ChartRateTimeUnit)}>
                  {RATE_TIME_UNITS.map(option => <option key={option.value} value={option.value}>{option.label}</option>)}
                </select>
              </div>
            )}
            <div className="app-dialog-field">
              <label className="app-dialog-label" htmlFor={id + '-weighting'}>Window weighting</label>
              <select
                id={id + '-weighting'}
                className="app-dialog-select"
                value={weighting ?? ''}
                onInput={event => setWeighting(event.currentTarget.value === 'recent' ? 'recent' : undefined)}
                aria-describedby={id + '-weighting-hint'}
              >
                <option value="">Equal</option>
                <option value="recent">More weight on recent values</option>
              </select>
              <p className="chart-config-hint" id={id + '-weighting-hint'}>
                Recent weighting gives newer values more influence and tapers older values toward zero.
              </p>
            </div>
          </>
        )}
        <div className="app-dialog-actions">
          <button type="button" className="app-dialog-btn app-dialog-btn-secondary" onClick={onClose}>Cancel</button>
          {rateXAxisKind ? (
            <button type="submit" className="app-dialog-btn app-dialog-btn-primary" disabled={!validWindow}>Apply</button>
          ) : (
            <button type="button" className="app-dialog-btn app-dialog-btn-primary" onClick={onChooseXColumn}>Choose X column</button>
          )}
        </div>
      </form>
    </dialog>
  );
}
