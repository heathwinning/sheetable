import { useEffect, useId, useRef, useState } from 'react';
import type { RefObject } from 'react';
import { downloadCsv } from './csv';
import type { GridExportHandle, GridExportScope } from './SpreadsheetGrid';

export function GridExportButton({ grid, tableName }: {
  grid: RefObject<GridExportHandle | null>;
  tableName: string;
}) {
  const dialog = useRef<HTMLDialogElement>(null);
  const titleId = useId();
  const [selection, setSelection] = useState<'cells' | 'rows' | null>(null);
  const [scope, setScope] = useState<GridExportScope>('whole');
  const [error, setError] = useState('');
  const [copied, setCopied] = useState(false);

  useEffect(() => {
    if (!copied) return;
    const timeout = setTimeout(() => setCopied(false), 2000);
    return () => clearTimeout(timeout);
  }, [copied]);

  function open() {
    if (!grid.current) return;
    const currentSelection = grid.current.getSelection();
    setSelection(currentSelection);
    setScope(currentSelection ?? 'whole');
    setError('');
    setCopied(false);
    dialog.current?.showModal();
  }

  async function exportGrid(format: 'copy' | 'csv') {
    setError('');
    try {
      const data = grid.current?.getText(scope, format === 'copy' ? '\t' : ',');
      if (!data) {
        setError('There are no rows to export in this scope.');
        return;
      }
      if (format === 'copy') {
        await navigator.clipboard.writeText(data);
        setCopied(true);
      } else {
        downloadCsv(data, `${tableName}.csv`);
      }
      dialog.current?.close();
    } catch {
      setError(format === 'copy' ? 'Could not copy to the clipboard.' : 'Could not download the CSV.');
    }
  }

  return (
    <>
      <button type="button" className="header-action-btn" aria-haspopup="dialog" title="Export" onClick={open}>
        <svg aria-hidden="true" width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
          <path d="M21 15v4a2 2 0 01-2 2H5a2 2 0 01-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/>
        </svg>
        <span className="header-action-label">{copied ? 'Copied' : 'Export'}</span>
      </button>
      <span className="sr-only" role="status">{copied ? 'Copied to clipboard.' : ''}</span>
      <dialog ref={dialog} className="app-dialog grid-export-dialog" aria-labelledby={titleId}>
        <h2 className="app-dialog-title" id={titleId}>Export grid</h2>
        <label className="app-dialog-field">
          <span className="app-dialog-label">Scope</span>
          <select className="app-dialog-select" value={scope} onChange={event => {
            setScope(event.target.value as GridExportScope);
            setError('');
          }}>
            <option value="whole">Whole grid</option>
            <option value="cells" disabled={selection !== 'cells'}>Selected cell range</option>
            {selection === 'rows' && <option value="rows">Selected rows</option>}
          </select>
        </label>
        {!selection && <p className="app-dialog-message">To export a range, turn on Σ Sum and select two opposite corners first.</p>}
        {error && <p className="app-dialog-message" role="alert">{error}</p>}
        <div className="app-dialog-actions">
          <button type="button" className="app-dialog-btn app-dialog-btn-secondary" onClick={() => dialog.current?.close()}>Cancel</button>
          <button type="button" className="app-dialog-btn app-dialog-btn-secondary" onClick={() => void exportGrid('csv')}>Download CSV</button>
          <button type="button" className="app-dialog-btn app-dialog-btn-primary" onClick={() => void exportGrid('copy')}>Copy</button>
        </div>
      </dialog>
    </>
  );
}
