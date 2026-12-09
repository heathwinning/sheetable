import { useCallback, useEffect, useId, useRef, useState } from 'react';
import type { RefObject } from 'react';
import { downloadCsv } from './csv';
import type { GridExportHandle, GridExportScope } from './SpreadsheetGrid';

export function GridExportButton({ grid, tableName }: {
  grid: RefObject<GridExportHandle | null>;
  tableName: string;
}) {
  const wrapper = useRef<HTMLDivElement>(null);
  const trigger = useRef<HTMLButtonElement>(null);
  const firstAction = useRef<HTMLButtonElement>(null);
  const stopPicking = useRef<(() => void) | null>(null);
  const menuId = useId();
  const [step, setStep] = useState<'closed' | 'scope' | 'picking' | 'format'>('closed');
  const [scope, setScope] = useState<GridExportScope>('whole');
  const [error, setError] = useState('');
  const [copied, setCopied] = useState(false);
  const open = step === 'scope' || step === 'format';

  const clearRange = useCallback(() => {
    stopPicking.current?.();
    stopPicking.current = null;
  }, []);

  const close = useCallback((restoreFocus = true) => {
    clearRange();
    setStep('closed');
    if (restoreFocus) trigger.current?.focus();
  }, [clearRange]);

  useEffect(() => clearRange, [clearRange]);

  useEffect(() => {
    if (!copied) return;
    const timeout = setTimeout(() => setCopied(false), 2000);
    return () => clearTimeout(timeout);
  }, [copied]);

  useEffect(() => {
    if (step === 'closed') return;
    function onKeyDown(event: KeyboardEvent) {
      if (event.key === 'Escape') {
        event.preventDefault();
        close();
      }
    }
    function onPointerDown(event: PointerEvent) {
      if (!wrapper.current?.contains(event.target as Node)) close(false);
    }
    document.addEventListener('keydown', onKeyDown);
    if (open) document.addEventListener('pointerdown', onPointerDown);
    return () => {
      document.removeEventListener('keydown', onKeyDown);
      document.removeEventListener('pointerdown', onPointerDown);
    };
  }, [close, open, step]);

  useEffect(() => {
    if (open) firstAction.current?.focus();
  }, [open, step]);

  function chooseScope(next: GridExportScope) {
    const handle = grid.current;
    if (!handle) return;
    setScope(next);
    setError('');
    if (next !== 'cells') {
      setStep('format');
      return;
    }
    setStep('picking');
    stopPicking.current = handle.pickRange(selected => {
      if (selected) {
        setStep('format');
      } else {
        clearRange();
        setStep('scope');
      }
    });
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
      close();
    } catch {
      setError(format === 'copy' ? 'Could not copy to the clipboard.' : 'Could not download the CSV.');
    }
  }

  return (
    <div className="header-action-dropdown-wrap" ref={wrapper}>
      <button ref={trigger} type="button" className="header-action-btn" aria-expanded={open}
        aria-controls={open ? menuId : undefined} title="Export" onClick={() => {
          if (step !== 'closed') {
            close();
          } else if (grid.current) {
            setError('');
            setCopied(false);
            setStep('scope');
          }
        }}>
        <svg aria-hidden="true" width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
          <path d="M21 15v4a2 2 0 01-2 2H5a2 2 0 01-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/>
        </svg>
        <span className="header-action-label">{copied ? 'Copied' : 'Export'}</span>
      </button>
      <span className="sr-only" role="status">{copied ? 'Copied to clipboard.' : ''}</span>
      {open && (
        <div className="header-action-dropdown grid-export-dropdown" id={menuId} role="group" aria-label="Export options">
          {step === 'scope' ? (
            <>
              <button ref={firstAction} type="button" className="header-action-dropdown-item" onClick={() => chooseScope('whole')}>Whole grid</button>
              <button type="button" className="header-action-dropdown-item" onClick={() => chooseScope('cells')}>Selected cell range</button>
              {grid.current?.hasSelectedRows() && (
                <button type="button" className="header-action-dropdown-item" onClick={() => chooseScope('rows')}>Selected rows</button>
              )}
            </>
          ) : (
            <>
              <button ref={firstAction} type="button" className="header-action-dropdown-item" onClick={() => void exportGrid('copy')}>Copy</button>
              <button type="button" className="header-action-dropdown-item" onClick={() => void exportGrid('csv')}>Download CSV</button>
              <button type="button" className="header-action-dropdown-item" onClick={() => {
                clearRange();
                setError('');
                setStep('scope');
              }}>Back</button>
              {error && <p className="grid-export-error" role="alert">{error}</p>}
            </>
          )}
        </div>
      )}
    </div>
  );
}
