import { useEffect, useId, useRef, useState } from 'react';
import { RATE_TIME_UNITS, type RateXAxisKind } from './chartData';
import type { AggregateFunc, ChartConfig, ChartRateTimeUnit } from './types';

type RateStep = NonNullable<ChartConfig['rateXStep']>;

interface ChartRateConfigProps {
  aggregate: AggregateFunc;
  aggregateOptions: { value: AggregateFunc; label: string }[];
  rateXStep?: RateStep;
  rateXAxisKind: RateXAxisKind | undefined;
  onApply: (aggregate: AggregateFunc, step: RateStep) => void;
  onClose: () => void;
  onChooseXColumn: () => void;
}

export function ChartRateConfig({
  aggregate, aggregateOptions, rateXStep, rateXAxisKind, onApply, onClose, onChooseXColumn,
}: ChartRateConfigProps) {
  const id = useId();
  const dialogRef = useRef<HTMLDialogElement>(null);
  const [rateAggregate, setRateAggregate] = useState(aggregate);
  const [amount, setAmount] = useState(() => String(rateXStep?.size ?? 1));
  const [unit, setUnit] = useState<ChartRateTimeUnit>(rateXStep?.unit ?? 'day');
  const usesTime = rateXAxisKind === 'date';
  const size = Number(amount);
  const validSize = Number.isFinite(size) && size > 0;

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
          ? 'Measure the change from the previous observation using the actual gap on the X axis.'
          : 'Choose a numeric X column or a date column set to Raw value, Year, or Year-Month.'}
      </p>
      <form onSubmit={event => {
        event.preventDefault();
        if (rateXAxisKind && validSize) onApply(rateAggregate, { size, unit: usesTime ? unit : undefined });
      }}>
        {rateXAxisKind && (
          <>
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
          </>
        )}
        <div className="app-dialog-actions">
          <button type="button" className="app-dialog-btn app-dialog-btn-secondary" onClick={onClose}>Cancel</button>
          {rateXAxisKind ? (
            <button type="submit" className="app-dialog-btn app-dialog-btn-primary" disabled={!validSize}>Apply</button>
          ) : (
            <button type="button" className="app-dialog-btn app-dialog-btn-primary" onClick={onChooseXColumn}>Choose X column</button>
          )}
        </div>
      </form>
    </dialog>
  );
}
