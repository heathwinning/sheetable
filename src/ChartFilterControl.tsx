import { useEffect, useId, useRef, useState } from 'react';
import Select from 'react-select';
import { chartRangeBounds } from './chartFilters';
import type { ChartFilter, ChartFilterValue, ChartRange, ChartRangeKind } from './chartFilters';
import { dialogSelectStyles } from './selectStyles';

const EMPTY_RANGE: ChartRange = { from: '', through: '' };

export function ChartFilterControl({ filter, value, options, onChange }: {
  filter: ChartFilter;
  value: ChartFilterValue | undefined;
  options: string[];
  onChange: (value: ChartFilterValue) => void;
}) {
  const [rangeOpen, setRangeOpen] = useState(false);
  if (filter.type !== 'range') {
    const selected = value && 'values' in value ? value.values.map(toOption) : [];
    const isMulti = filter.type === 'multi';
    return (
      <Select<{ value: string; label: string }, boolean>
        styles={dialogSelectStyles}
        aria-label={filter.label}
        isMulti={isMulti}
        value={isMulti ? selected : selected[0] ?? null}
        options={options.map(toOption)}
        onChange={selection => onChange({ values: !selection ? []
          : 'value' in selection ? [selection.value] : selection.map(option => option.value) })}
        placeholder={filter.label}
        isClearable
        menuPortalTarget={document.body}
        menuPlacement="auto"
      />
    );
  }

  const range = value && 'from' in value ? value : EMPTY_RANGE;
  const summary = range.from && range.through ? `${range.from} to ${range.through}`
    : range.from ? `from ${range.from}` : range.through ? `through ${range.through}` : '';
  return (
    <>
      <button
        type="button"
        className="btn-secondary btn-sm chart-range-filter"
        aria-haspopup="dialog"
        aria-label={`Filter ${filter.label} by range${summary ? ` (${summary})` : ''}`}
        onClick={() => setRangeOpen(true)}
      >{filter.label}{summary && ` (${summary})`}</button>
      {rangeOpen && (
        <ChartRangeDialog
          label={filter.label}
          kind={filter.kind}
          initial={range}
          onApply={next => { onChange(next); setRangeOpen(false); }}
          onClose={() => setRangeOpen(false)}
        />
      )}
    </>
  );
}

function toOption(value: string) { return { value, label: value }; }

function ChartRangeDialog({ label, kind, initial, onApply, onClose }: {
  label: string;
  kind: ChartRangeKind;
  initial: ChartRange;
  onApply: (value: ChartRange) => void;
  onClose: () => void;
}) {
  const id = useId();
  const dialogRef = useRef<HTMLDialogElement>(null);
  const [draft, setDraft] = useState(initial);
  const invalid = !chartRangeBounds(draft, kind);

  useEffect(() => {
    const dialog = dialogRef.current;
    dialog?.showModal();
    return () => dialog?.close();
  }, []);

  return (
    <dialog
      ref={dialogRef}
      className="app-dialog chart-option-dialog"
      aria-labelledby={`${id}-title`}
      onCancel={event => { event.preventDefault(); onClose(); }}
    >
      <h2 id={`${id}-title`} className="app-dialog-title">Filter {label}</h2>
      <form onSubmit={event => { event.preventDefault(); if (!invalid) onApply(draft); }}>
        <div className="chart-config-pair">
          <label className="app-dialog-field">
            <span className="app-dialog-label">{kind === 'date' ? 'From' : 'Minimum'}</span>
            <input type={kind} step={kind === 'number' ? 'any' : undefined} className="app-dialog-input" value={draft.from}
              onInput={event => {
                const from = event.currentTarget.value;
                setDraft(current => ({ ...current, from }));
              }} />
          </label>
          <label className="app-dialog-field">
            <span className="app-dialog-label">{kind === 'date' ? 'Through' : 'Maximum'}</span>
            <input type={kind} step={kind === 'number' ? 'any' : undefined} className="app-dialog-input" value={draft.through}
              aria-invalid={invalid || undefined} aria-describedby={invalid ? `${id}-error` : undefined}
              onInput={event => {
                const through = event.currentTarget.value;
                setDraft(current => ({ ...current, through }));
              }} />
          </label>
        </div>
        {invalid && <p id={`${id}-error`} className="chart-config-hint" role="alert">
          {kind === 'date' ? 'Through must be on or after From.' : 'Maximum must be at least Minimum.'}
        </p>}
        <div className="app-dialog-actions">
          <button type="button" className="app-dialog-btn app-dialog-btn-secondary" onClick={onClose}>Cancel</button>
          <button type="button" className="app-dialog-btn app-dialog-btn-secondary" onClick={() => onApply(EMPTY_RANGE)}>Clear</button>
          <button type="submit" className="app-dialog-btn app-dialog-btn-primary" disabled={invalid}>Apply</button>
        </div>
      </form>
    </dialog>
  );
}
