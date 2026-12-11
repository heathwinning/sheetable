import { useId, useRef } from 'react';
import Select from './Select';
import { dialogSelectStyles, gridCellSelectStyles } from './selectStyles';

interface FormatFieldProps {
  label: string;
  value: string;
  options: readonly { value: string; label: string }[];
  onChange: (value: string) => void;
  placeholder?: string;
  defaultLabel?: string;
  compact?: boolean;
  preview?: string;
}

interface FormatPresetSelectProps {
  label: string;
  value: string;
  options: readonly { value: string; label: string }[];
  onChange: (value: string) => void;
  defaultLabel?: string;
  compact?: boolean;
}

export function FormatPresetSelect({ label, value, options, onChange, defaultLabel = 'Default', compact }: FormatPresetSelectProps) {
  const presetOptions = defaultLabel
    ? [{ value: '', label: defaultLabel }, ...options]
    : options;
  const selected = presetOptions.find(option => option.value === value) ?? null;

  return (
    <Select<{ value: string; label: string }>
      styles={compact ? gridCellSelectStyles : dialogSelectStyles}
      aria-label={label}
      value={selected}
      options={presetOptions}
      onChange={option => onChange(option?.value ?? '')}
      placeholder="Presets"
      isClearable={false}
      isSearchable={false}
    />
  );
}

export default function FormatField({
  label, value, options, onChange, placeholder, defaultLabel, compact, preview,
}: FormatFieldProps) {
  const id = useId();
  const input = useRef<HTMLInputElement>(null);

  return (
    <div className={`format-field${compact ? ' format-field-compact' : ''}`}>
      <label className={compact ? 'sr-only' : 'app-dialog-label'} htmlFor={id}>{label}</label>
      <div className="format-field-controls">
        <FormatPresetSelect
          label={`${label} preset`}
          value={value}
          options={options}
          defaultLabel={defaultLabel}
          compact={compact}
          onChange={nextValue => {
            onChange(nextValue);
            input.current?.focus();
          }}
        />
        <input
          ref={input}
          id={id}
          className="app-dialog-input format-field-template"
          value={value}
          onChange={event => onChange(event.target.value)}
          placeholder={placeholder}
          spellCheck={false}
          autoComplete="off"
          aria-describedby={preview ? `${id}-preview` : undefined}
        />
      </div>
      {preview && <div id={`${id}-preview`} className="format-field-preview">Preview <output>{preview}</output></div>}
    </div>
  );
}
