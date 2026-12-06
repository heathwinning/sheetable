import { useEffect, useId, useRef, useState } from 'react';
import { RATE_TIME_UNITS, type RateXAxisKind } from './chartData';
import type { AggregateFunc, ChartConfig, ChartRateSpan, ChartRateTimeUnit } from './types';

interface ChartRateConfigProps {
  aggregate: AggregateFunc;
  aggregateOptions: { value: AggregateFunc; label: string }[];
  rateXStep?: ChartRateSpan;
  rateSmoothing?: ChartRateSpan;
  rateSource?: ChartConfig['rateSource'];
  rateXAxisKind: RateXAxisKind | undefined;
  onApply: (aggregate: AggregateFunc, step: ChartRateSpan, smoothing?: ChartRateSpan, source?: ChartConfig['rateSource']) => void;
  onClose: () => void;
  onChooseXColumn: () => void;
}

export function ChartRateConfig({
  aggregate, aggregateOptions, rateXStep, rateSmoothing, rateSource, rateXAxisKind, onApply, onClose, onChooseXColumn,
}: ChartRateConfigProps) {
  const id = useId();
  const dialogRef = useRef<HTMLDialogElement>(null);
  const [rateAggregate, setRateAggregate] = useState(aggregate);
  const [source, setSource] = useState(rateSource);
  const [amount, setAmount] = useState(() => String(rateXStep?.size ?? 1));
  const [unit, setUnit] = useState<ChartRateTimeUnit>(rateXStep?.unit ?? 'day');
  const [windowInput, setWindowInput] = useState(() => ({ amount: String(rateSmoothing?.size ?? ''), badInput: false }));
  const [windowUnit, setWindowUnit] = useState<ChartRateTimeUnit>(rateSmoothing?.unit ?? 'day');
  const usesTime = rateXAxisKind === 'date';
  const size = Number(amount);
  const validSize = Number.isFinite(size) && size > 0;
  const windowSize = Number(windowInput.amount);
  const validWindow = !windowInput.badInput
    && (windowInput.amount === '' || (Number.isFinite(windowSize) && windowSize > 0));
  const valid = validSize && validWindow;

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
      <h2 className="app-dialog-title" id={id + '-title'}>Configure rate of change</h2>
      <p className="app-dialog-message" id={id + '-description'}>
        {rateXAxisKind
          ? 'Measure change over an X interval and express it in the chosen rate units.'
          : 'Choose a numeric X column or a date column set to Raw value, Year, or Year-Month. Week of year and Day of year also work when grouped by Year of the same date column.'}
      </p>
      <form onSubmit={event => {
        event.preventDefault();
        if (rateXAxisKind && valid) {
          onApply(
            source === 'cumulative-sum' ? 'sum' : rateAggregate,
            { size, unit: usesTime ? unit : undefined },
            windowInput.amount === '' ? undefined : { size: windowSize, unit: usesTime ? windowUnit : undefined },
            source,
          );
        }
      }}>
        {rateXAxisKind && (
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
            <div className="app-dialog-field">
              <label className="app-dialog-label" htmlFor={id + '-amount'}>
                {usesTime ? 'Rate per' : 'Rate per (X units)'}
              </label>
              <input
                id={id + '-amount'}
                className="app-dialog-input"
                type="number"
                inputMode="decimal"
                min={0}
                step="any"
                value={amount}
                onChange={event => setAmount(event.target.value)}
                aria-invalid={!validSize}
                aria-describedby={validSize ? undefined : id + '-amount-error'}
              />
              {!validSize && <p className="chart-config-hint" id={id + '-amount-error'}>Enter an amount greater than zero.</p>}
            </div>
            {usesTime && (
              <div className="app-dialog-field">
                <label className="app-dialog-label" htmlFor={id + '-unit'}>Time unit</label>
                <select id={id + '-unit'} className="app-dialog-select" value={unit} onInput={event => setUnit(event.currentTarget.value as ChartRateTimeUnit)}>
                  {RATE_TIME_UNITS.map(option => <option key={option.value} value={option.value}>{option.label}</option>)}
                </select>
              </div>
            )}
            <div className="app-dialog-field">
              <label className="app-dialog-label" htmlFor={id + '-smoothing-amount'}>
                {usesTime ? 'Smoothing window' : 'Smoothing window (X units)'}
              </label>
              <input
                id={id + '-smoothing-amount'}
                className="app-dialog-input"
                type="number"
                inputMode="decimal"
                min={0}
                step="any"
                defaultValue={rateSmoothing?.size ?? ''}
                onInput={event => {
                  const { value, validity } = event.currentTarget;
                  setWindowInput({ amount: value, badInput: validity.badInput });
                }}
                aria-invalid={!validWindow}
                aria-describedby={id + '-smoothing-hint'}
              />
              <p className="chart-config-hint" id={id + '-smoothing-hint'}>
                {validWindow
                  ? 'Use a trailing window on the X axis. Smoothed rates start once observations span it. Leave blank for point-to-point rates.'
                  : 'Enter an amount greater than zero or leave blank for point-to-point rates.'}
              </p>
            </div>
            {usesTime && (
              <div className="app-dialog-field">
                <label className="app-dialog-label" htmlFor={id + '-smoothing-unit'}>Smoothing time unit</label>
                <select id={id + '-smoothing-unit'} className="app-dialog-select" value={windowUnit} onInput={event => setWindowUnit(event.currentTarget.value as ChartRateTimeUnit)}>
                  {RATE_TIME_UNITS.map(option => <option key={option.value} value={option.value}>{option.label}</option>)}
                </select>
              </div>
            )}
          </>
        )}
        <div className="app-dialog-actions">
          <button type="button" className="app-dialog-btn app-dialog-btn-secondary" onClick={onClose}>Cancel</button>
          {rateXAxisKind ? (
            <button type="submit" className="app-dialog-btn app-dialog-btn-primary" disabled={!valid}>Apply</button>
          ) : (
            <button type="button" className="app-dialog-btn app-dialog-btn-primary" onClick={onChooseXColumn}>Choose X column</button>
          )}
        </div>
      </form>
    </dialog>
  );
}
