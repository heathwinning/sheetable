import { useEffect, useId, useRef } from 'react';

interface FormatFieldProps {
  label: string;
  value: string;
  options: readonly { value: string; label: string }[];
  onChange: (value: string) => void;
  placeholder?: string;
  defaultLabel?: string;
  compact?: boolean;
  preview?: string;
  autoFocus?: boolean;
}

export default function FormatField({
  label, value, options, onChange, placeholder, defaultLabel = 'Default', compact, preview, autoFocus,
}: FormatFieldProps) {
  const id = useId();
  const input = useRef<HTMLInputElement>(null);
  const selected = options.find(option => option.value === value)?.value
    ?? (!value && defaultLabel ? '' : 'custom');

  useEffect(() => {
    if (autoFocus) input.current?.focus();
  }, [autoFocus]);

  return (
    <div className={`format-field${compact ? ' format-field-compact' : ''}`}>
      <label className={compact ? 'sr-only' : 'app-dialog-label'} htmlFor={id}>{label}</label>
      <div className="format-field-controls">
        <select
          className="app-dialog-select"
          aria-label={`${label} preset`}
          value={selected}
          onChange={event => {
            onChange(event.target.value);
            input.current?.focus();
          }}
        >
          <option value="custom" disabled>Presets</option>
          {defaultLabel && <option value="">{defaultLabel}</option>}
          {options.map(option => <option key={option.value} value={option.value}>{option.label}</option>)}
        </select>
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
