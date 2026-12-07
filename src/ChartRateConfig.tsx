import { useEffect, useId, useState, type KeyboardEvent } from 'react';
import Select from 'react-select';
import { dialogSelectStyles } from './selectStyles';
import { RATE_TIME_UNITS, type RateXAxisKind } from './chartData';
import type { AggregateFunc, ChartConfig, ChartRateSmoothing, ChartRateTimeUnit } from './types';

const RATE_SOURCE_OPTIONS = [
  { value: '', label: 'Aggregated values' },
  { value: 'cumulative-sum', label: 'Cumulative sum' },
] as const;
const WEIGHTING_OPTIONS = [
  { value: '', label: 'Equal' },
  { value: 'recent', label: 'More weight on recent values' },
  { value: 'centered', label: 'Centered' },
] as const;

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
  const [dialog, setDialog] = useState<HTMLDialogElement | null>(null);
  const [menuOpen, setMenuOpen] = useState(false);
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
    if (!dialog) return;
    dialog.showModal();
    return () => dialog.close();
  }, [dialog]);

  const selectProps = {
    styles: dialogSelectStyles,
    isSearchable: false,
    tabSelectsValue: false,
    menuPortalTarget: dialog,
    menuPosition: 'fixed',
    menuPlacement: 'auto',
    onMenuOpen: () => setMenuOpen(true),
    onMenuClose: () => setMenuOpen(false),
    onKeyDown: (event: KeyboardEvent) => {
      if (event.key === 'Escape' && !menuOpen) {
        event.preventDefault();
        onClose();
      }
    },
  } as const;

  return (
    <dialog
      ref={setDialog}
      className="app-dialog chart-option-dialog"
      aria-labelledby={id + '-title'}
      aria-describedby={id + '-description'}
      onCancel={event => { event.preventDefault(); onClose(); }}
    >
      <h2 className="app-dialog-title" id={id + '-title'}>{isRolling ? 'Configure rolling average' : 'Configure rate of change'}</h2>
      <p className="app-dialog-message" id={id + '-description'}>
        {rateXAxisKind
          ? isRolling ? 'Average totals over a window and express the result per unit.'
            : 'Measure change between consecutive observations using the actual X interval.'
          : 'Choose a numeric X column or a date column set to Raw value, Year, or Year-Month. Week of year and Day of year also work when grouped by Year of the same date column.'}
      </p>
      {rateXAxisKind && legacyWindow && isRolling && !weighting && (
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
              <Select
                {...selectProps}
                inputId={id + '-source'}
                options={RATE_SOURCE_OPTIONS}
                value={RATE_SOURCE_OPTIONS.find(option => option.value === (source ?? ''))}
                onChange={option => setSource(option?.value || undefined)}
              />
            </div>
            {source !== 'cumulative-sum' && (
              <div className="app-dialog-field">
                <label className="app-dialog-label" htmlFor={id + '-aggregate'}>Aggregate per X value</label>
                <Select
                  {...selectProps}
                  inputId={id + '-aggregate'}
                  options={aggregateOptions}
                  value={aggregateOptions.find(option => option.value === rateAggregate)}
                  onChange={option => { if (option) setRateAggregate(option.value); }}
                />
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
                <Select
                  {...selectProps}
                  inputId={id + '-smoothing-unit'}
                  options={RATE_TIME_UNITS}
                  value={RATE_TIME_UNITS.find(option => option.value === windowUnit)}
                  onChange={option => { if (option) setWindowUnit(option.value); }}
                />
              </div>
            )}
            <div className="app-dialog-field">
              <label className="app-dialog-label" htmlFor={id + '-weighting'}>Window weighting</label>
              <Select
                {...selectProps}
                inputId={id + '-weighting'}
                options={WEIGHTING_OPTIONS}
                value={WEIGHTING_OPTIONS.find(option => option.value === (weighting ?? ''))}
                onChange={option => setWeighting(option?.value || undefined)}
              />
              <p className="chart-config-hint">
                {weighting === 'centered'
                  ? 'Gives the most weight to the middle of the window. Points appear where the window fits on both sides.'
                  : 'Recent weighting gives newer values more influence and tapers older values toward zero.'}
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
