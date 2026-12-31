import { DragDropProvider, useDraggable, useDroppable } from '@dnd-kit/react';
import { useContext, useId, useState, type ReactNode } from 'react';
import { createPortal } from 'react-dom';
import { validGradientLimits, type ReportColumnFormat, type ReportTableView } from '../shared/reportTypes';
import { tableSchemes } from './reportChartColors';
import { TableContext, useTableView, type ReportColumn } from './reportTableView';
import Select from 'react-select';
import { dialogSelectStyles } from './selectStyles';
import { moveItem } from './moveItem';

const option = (value: string) => ({ value, label: value || '(Blank)' });

function gradient(low: string, high: string, middle: string) {
  return { backgroundImage: `linear-gradient(to right, ${low}, ${middle}, ${high})` };
}

export function ReportColumnOrder({ source, columns, children }: {
  source: string; columns: { key: string }[]; children: ReactNode;
}) {
  const { view, update, enableControls } = useTableView(source);
  if (!update) return children;
  const keys = columns.map(column => column.key);
  function save(columnOrder?: string[]) {
    update?.({ ...view, source, filters: view?.filters ?? {}, columnOrder });
  }
  return <DragDropProvider onDragEnd={({ canceled, operation: { source, target } }) => {
    if (canceled || !source || !target || source.id === target.id) return;
    const from = keys.indexOf(String(source.id));
    const to = keys.indexOf(String(target.id));
    if (from >= 0 && to >= 0) save(moveItem(keys, from, to));
  }}>
    {view?.columnOrder && <div className="report-order-reset" ref={enableControls}>
      <button type="button" className="btn-secondary btn-sm" onClick={() => save()}>Reset column order</button>
    </div>}
    {children}
  </DragDropProvider>;
}

function HeaderTools({ columnKey, name, children }: { columnKey: string; name: string; children: ReactNode }) {
  const { enableControls } = useContext(TableContext);
  const { ref, isDragging } = useDraggable({ id: columnKey });
  const { ref: dropRef, isDropTarget } = useDroppable({ id: columnKey });
  return <div ref={enableControls}>
    <div className="report-header-tools" ref={dropRef} data-drop-target={isDropTarget && !isDragging}>
      <button type="button" className="report-column-grip" ref={ref}
        aria-label={`Move ${name}`} title={`Drag to move ${name}`}>⠿</button>
      {children}
    </div>
  </div>;
}

function ColumnFormatDialog<T>({ column, onApply, onClose }: {
  column: ReportColumn<T>; onApply: (format: ReportColumnFormat) => void; onClose: () => void;
}) {
  const title = useId();
  const initial = column.format;
  const [type, setType] = useState(initial?.type === 'scale' && !column.number ? 'off' : initial?.type ?? 'off');
  const [colors, setColors] = useState(initial?.type === 'scale'
    ? { low: initial.low, high: initial.high } : tableSchemes[0]);
  const multiplier = column.percentage ? 100 : 1;
  const scale = initial?.type === 'scale' ? initial : undefined;
  function inputValue(value?: number) {
    if (value === undefined) return '';
    return column.percentage ? String(Number((value * multiplier).toPrecision(15))) : String(value);
  }
  const [lower, setLower] = useState(() => inputValue(scale?.lowerLimit));
  const [midpoint, setMidpoint] = useState(() => inputValue(scale?.midpoint ?? 0));
  const [upper, setUpper] = useState(() => inputValue(scale?.upperLimit));
  const limits = {
    lowerLimit: lower === '' ? undefined : Number(lower) / multiplier,
    midpoint: Number(midpoint) / multiplier,
    upperLimit: upper === '' ? undefined : Number(upper) / multiplier,
  };
  const invalidLimits = type === 'scale' && !validGradientLimits(limits);
  const unit = column.percentage ? ' (%)' : '';
  const [midColor, setMidColor] = useState(initial?.type === 'scale' ? initial.midColor ?? '#ffffff' : '#ffffff');
  const [color, setColor] = useState(initial?.type === 'fill' ? initial.color : '#dbeafe');
  const [includeTotal, setIncludeTotal] = useState(initial?.type !== 'off' && !!initial?.includeTotal);
  const total = column.hasTotal ? { includeTotal } : {};

  return createPortal(
    <dialog ref={dialog => { if (dialog && !dialog.open) dialog.showModal(); }}
      className="app-dialog report-column-format" aria-labelledby={title} onClose={onClose}>
      <h2 id={title} className="app-dialog-title">Format {column.description ?? column.label}</h2>
      <form onSubmit={event => {
        event.preventDefault();
        if (invalidLimits) return;
        onApply(type === 'scale' ? { type, low: colors.low, high: colors.high, midColor, ...limits, ...total }
          : type === 'fill' ? { type, color, ...total } : { type });
        event.currentTarget.closest('dialog')?.close();
      }}>
        <label className="app-dialog-field">
          <span className="app-dialog-label">Formatting</span>
          <select className="app-dialog-select" autoFocus value={type}
            onChange={event => setType(event.target.value as ReportColumnFormat['type'])}>
            <option value="off">Off</option>
            {column.number && <option value="scale">Gradient</option>}
            <option value="fill">Solid fill</option>
          </select>
        </label>
        {type === 'scale' && <>
          <fieldset className="report-format-presets">
            <legend className="app-dialog-label">Gradient presets</legend>
            {tableSchemes.map(scheme => <button key={scheme.label} type="button" title={scheme.label}
              aria-label={scheme.label} aria-pressed={colors.low === scheme.low && colors.high === scheme.high}
              style={gradient(scheme.low, scheme.high, midColor)} onClick={() => setColors(scheme)} />)}
          </fieldset>
          <div className="report-format-gradient">
            <div className="report-format-preview" style={gradient(colors.low, colors.high, midColor)} aria-hidden />
            <div className="report-format-stops">
              <label>Low <input type="color" value={colors.low}
                onChange={event => setColors({ ...colors, low: event.target.value })} /></label>
              <label>Midpoint <input type="color" aria-label="Midpoint colour" value={midColor}
                onChange={event => setMidColor(event.target.value)} /></label>
              <label>High <input type="color" value={colors.high}
                onChange={event => setColors({ ...colors, high: event.target.value })} /></label>
            </div>
            <div className="report-format-limits">
              <label>Low limit{unit}
                <input type="number" step="any" className="app-dialog-input" placeholder="Auto" value={lower}
                  onChange={event => setLower(event.target.value)} />
              </label>
              <label>Midpoint{unit}
                <input type="number" required step="any" className="app-dialog-input" value={midpoint}
                  onChange={event => setMidpoint(event.target.value)} />
              </label>
              <label>High limit{unit}
                <input type="number" step="any" className="app-dialog-input" placeholder="Auto" value={upper}
                  onChange={event => setUpper(event.target.value)} />
              </label>
            </div>
            {invalidLimits
              ? <p role="alert">The low limit must be below the midpoint and the high limit above it.</p>
              : <p className="chart-config-hint">Values beyond a limit keep its colour. Leave a limit blank for automatic shading.</p>}
            <div className="report-format-actions">
              <button type="button" className="btn-secondary btn-sm"
                onClick={() => setColors({ low: colors.high, high: colors.low })}>Swap colours</button>
              <button type="button" className="btn-secondary btn-sm"
                onClick={() => { setMidpoint('0'); setMidColor('#ffffff'); }}>Reset midpoint</button>
            </div>
          </div>
        </>}
        {type === 'fill' && <label className="app-dialog-field">
          <span className="app-dialog-label">Fill colour</span>
          <input type="color" value={color} onChange={event => setColor(event.target.value)} />
        </label>}
        {column.hasTotal && type !== 'off' && <label className="report-format-total">
          <input type="checkbox" checked={includeTotal} onChange={event => setIncludeTotal(event.target.checked)} />
          Include footer total
        </label>}
        <div className="app-dialog-actions">
          <button type="button" className="btn-secondary btn-sm"
            onClick={event => event.currentTarget.closest('dialog')?.close()}>Cancel</button>
          <button type="submit" disabled={invalidLimits} className="btn-primary btn-sm">Apply</button>
        </div>
      </form>
    </dialog>, document.body);
}

export function ReportHeader<T>({ column, rows, source, rowSpan }: {
  column: ReportColumn<T>; rows: T[]; source: string; rowSpan?: number;
}) {
  const { view, update } = useTableView(source);
  const [open, setOpen] = useState(false);
  const [formatOpen, setFormatOpen] = useState(false);
  const id = useId();
  const [renaming, setRenaming] = useState(false);
  const { key } = column;
  const custom = view?.columnLabels && Object.hasOwn(view.columnLabels, key) ? view.columnLabels[key] : undefined;
  const label = custom ?? column.label;
  const name = custom ?? column.description ?? label;
  function rename(value: string) {
    setRenaming(false);
    const next = value.trim();
    if (!update || next === label || (!next && !custom)) return;
    const columnLabels = { ...view?.columnLabels, [key]: next };
    if (!next || next === column.label) delete columnLabels[key];
    update({ ...view, source, filters, columnLabels });
  }
  const dir = view?.sort?.key === key ? view.sort.dir : undefined;
  const filters = view?.filters ?? {};
  const values = Object.hasOwn(filters, key) ? filters[key] : [];
  const sort: ReportTableView['sort'] = dir === 'desc' ? undefined : { key, dir: dir ? 'desc' : 'asc' };
  return <th scope="col" rowSpan={rowSpan} aria-sort={dir && (dir === 'asc' ? 'ascending' : 'descending')}>
    {!update ? label : <HeaderTools columnKey={key} name={name}>
      {renaming ? <input className="report-column-name" aria-label={`Column name for ${column.description ?? column.label}`}
        title="Clear to restore the original heading" placeholder={column.label} defaultValue={label}
        autoFocus onFocus={event => event.currentTarget.select()}
        onBlur={event => rename(event.currentTarget.value)}
        onKeyDown={event => {
          event.stopPropagation();
          if (event.nativeEvent.isComposing) return;
          if (event.key === 'Enter' || event.key === 'Escape') {
            event.preventDefault();
            if (event.key === 'Escape') event.currentTarget.value = label;
            event.currentTarget.blur();
          }
        }} /> : <>
        {column.orderDependent ? label : <button type="button" className="report-column-sort" aria-label={`Sort by ${label}`} onClick={() => update({ ...view, source, filters, sort })}>
          {label}&nbsp;<span aria-hidden>{dir === 'asc' ? '↑' : dir === 'desc' ? '↓' : '↕'}</span>
        </button>}
        <button type="button" title={`Rename ${name} (clear to reset)`} aria-label={`Rename ${name}`}
          onClick={() => setRenaming(true)}>
          <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeWidth="1.4" strokeLinejoin="round" aria-hidden>
            <path d="M2 14l3.5-.8 8.3-8.3a1.9 1.9 0 0 0-2.7-2.7L2.8 10.5 2 14ZM9.5 3.8l2.7 2.7" />
          </svg>
        </button>
      </>}
      {!column.orderDependent && <button type="button" aria-label={`Filter ${label}`} aria-pressed={!!values.length} aria-haspopup="dialog"
        onClick={() => setOpen(true)}>
        <svg width="14" height="14" viewBox="0 0 16 16" fill={values.length ? 'currentColor' : 'none'} stroke="currentColor" strokeLinejoin="round" strokeWidth="1.5" aria-hidden>
          <path d="M1 2h14L9.5 8v5l-3 1V8Z" />
        </svg>
      </button>}
      <button type="button" title={`Format ${name}`} aria-label={`Format ${name}`} aria-haspopup="dialog"
        aria-pressed={!!column.format && column.format.type !== 'off'} onClick={() => setFormatOpen(true)}>
        <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeWidth="1.4" aria-hidden>
          <path d="M8 1.5a6.5 6.5 0 0 0 0 13h1a1.4 1.4 0 0 0 1-2.4 1.2 1.2 0 0 1 .9-2h1.5a2 2 0 0 0 2-2A6.5 6.5 0 0 0 8 1.5Z" />
          <path d="M4.5 6h.1m3-2h.1m3.3 1.5h.1M4 9h.1" strokeLinecap="round" />
        </svg>
      </button>
      {formatOpen && <ColumnFormatDialog column={{ ...column, description: name }} onClose={() => setFormatOpen(false)}
        onApply={format => update({ ...view, source, filters, formats: { ...view?.formats, [key]: format } })} />}
      {open && createPortal(
        <dialog ref={dialog => { if (dialog && !dialog.open) dialog.showModal(); }}
          className="app-dialog report-column-filter" aria-labelledby={id} onClose={() => setOpen(false)}>
          <h2 id={id} className="app-dialog-title">Filter {label}</h2>
          <Select isMulti autoFocus menuIsOpen closeMenuOnSelect={false} aria-label={label}
            maxMenuHeight={210} styles={{ ...dialogSelectStyles,
              menu: base => ({ ...base, ...dialogSelectStyles.menu(base), position: 'static' }),
            }} options={Array.from(new Set(rows.map(column.display)), option)}
            value={values.map(option)} placeholder="All values"
            onChange={selection => {
              const next = { ...filters, [key]: selection.map(item => item.value) };
              if (!selection.length) delete next[key];
              update({ ...view, source, filters: next });
            }} />
          <form method="dialog" className="app-dialog-actions">
            <button className="btn-primary btn-sm">Done</button>
          </form>
        </dialog>, document.body)}
    </HeaderTools>}
  </th>;
}
