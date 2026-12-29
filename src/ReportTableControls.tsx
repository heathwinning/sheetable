import { useId, useState } from 'react';
import { createPortal } from 'react-dom';
import type { ReportTableView } from '../shared/reportTypes';
import { useTableView, type ReportColumn } from './reportTableView';
import Select from 'react-select';
import { dialogSelectStyles } from './selectStyles';

const option = (value: string) => ({ value, label: value || '(Blank)' });

export function ReportHeader<T>({ column, rows, source, rowSpan }: {
  column: ReportColumn<T>; rows: T[]; source: string; rowSpan?: number;
}) {
  const { view, update, enableControls } = useTableView(source);
  const [open, setOpen] = useState(false);
  const id = useId();
  const { key, label } = column;
  const dir = view?.sort?.key === key ? view.sort.dir : undefined;
  const filters = view?.filters ?? {};
  const values = Object.hasOwn(filters, key) ? filters[key] : [];
  const sort: ReportTableView['sort'] = dir === 'desc' ? undefined : { key, dir: dir ? 'desc' : 'asc' };
  return <th scope="col" rowSpan={rowSpan} aria-sort={dir && (dir === 'asc' ? 'ascending' : 'descending')}>
    {!update ? label : <div className="report-header-tools" ref={enableControls}>
      <button type="button" aria-label={`Sort by ${label}`} onClick={() => update({ source, filters, sort })}>
        {label} <span aria-hidden>{dir === 'asc' ? '↑' : dir === 'desc' ? '↓' : '↕'}</span>
      </button>
      <button type="button" aria-label={`Filter ${label}`} aria-pressed={!!values.length} aria-haspopup="dialog"
        onClick={() => setOpen(true)}>
        <svg width="14" height="14" viewBox="0 0 16 16" fill={values.length ? 'currentColor' : 'none'} stroke="currentColor" strokeLinejoin="round" strokeWidth="1.5" aria-hidden>
          <path d="M1 2h14L9.5 8v5l-3 1V8Z" />
        </svg>
      </button>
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
              update({ source, filters: next, sort: view?.sort });
            }} />
          <form method="dialog" className="app-dialog-actions">
            <button className="btn-primary btn-sm">Done</button>
          </form>
        </dialog>, document.body)}
    </div>}
  </th>;
}
