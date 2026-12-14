import type { SheetOrderEntry, SheetType } from '../shared/reportTypes';
import React, { useState, useEffect, useRef, useMemo, useCallback, lazy, Suspense } from 'react';
import { createPortal } from 'react-dom';
import { autoUpdate, flip, hide, offset, shift, size, useFloating } from '@floating-ui/react-dom';
import { useMatches, useNavigate, useParams, Link, NavLink, useLocation, Navigate, Outlet, useOutletContext, useSearchParams } from 'react-router-dom';
import { AgGridReact } from 'ag-grid-react';
import { AllCommunityModule, themeQuartz } from 'ag-grid-community';
import type { ColDef, RowDragEndEvent } from 'ag-grid-community';
import { useAppState } from './useAppState';
import { SpreadsheetGrid } from './SpreadsheetGrid';
import type { GridExportHandle } from './SpreadsheetGrid';
import { GridExportButton } from './GridExportButton';
import { useAlert, usePromptInput, useConfirm, useDialog } from './DialogProvider';
import { useSheetRows } from './useSheetRows';
import { useHistoryOverlay } from './useHistoryOverlay';
import { useReturnTo } from './useReturnTo';
import { bookHome, flowState, NEW_BOOK_PATH, withBook } from './navigation';
import { downloadCsv, rowsToCSV } from './csv';
import * as api from './api';
import type { UseAppStateReturn } from './useAppState';
import type { BookMember, BookInvite, Row, TableSchema } from './types';
import { INTERNAL_ROW_ID } from './types';
import { sharedDefaultColDef } from './gridDefaults';
import { CalendarView } from './CalendarView';
import { RecordCard } from './RecordCard';
import './App.css';

const EditTablePage = lazy(() => import('./EditTablePage').then(m => ({ default: m.EditTablePage })));
const ChartSheetPage = lazy(() => import('./ChartSheetPage').then(m => ({ default: m.ChartSheetPage })));
const ReportSheetPage = lazy(() => import('./ReportSheetPage'));
const ImportPage = lazy(() => import('./ImportPage').then(m => ({ default: m.ImportPage })));

const RESTORED_TABLE_NAME = /^(.+) \(restored from [^)]+\)(?: \(\d+\))?$/;

type WorkbookContext = {
  state: UseAppStateReturn;
  gridExportRef: React.RefObject<GridExportHandle | null>;
};

const SheetRoute: React.FC<{
  state: UseAppStateReturn;
  rows?: 'table' | 'view' | 'all';
  children: React.ReactNode;
}> = ({ state, rows, children }) => {
  const { bookId, tableId, viewId } = useParams();
  const routeReady = !bookId || !state.user || state.activeBookName === bookId;
  const view = viewId ? state.getViewSheet(viewId) : undefined;
  const table = rows === 'view' ? view?.tableName : tableId;
  const roots = !routeReady ? [] : rows === 'all' ? state.tableIds : rows && table ? [table] : [];
  const rowData = useSheetRows(state, roots);
  const error = state.bookLoadError ?? rowData.error;
  if (!routeReady && !state.booksLoading && !state.books.some(book => book.name === bookId)) {
    return <div className="empty-state-main">Workbook not found</div>;
  }
  if (error && routeReady) {
    return (
      <div className="empty-state-main">
        <p>{error}</p>
        <button className="btn-secondary" onClick={state.bookLoadError ? state.reloadBookData : rowData.retry}>Retry</button>
      </div>
    );
  }
  if (state.booksLoading || !routeReady || !state.bookReady || rowData.loading) {
    return <div className="empty-state-main" role="status">Loading sheet…</div>;
  }
  return <React.Fragment key={state.activeBookId}>{children}</React.Fragment>;
};

// --- Add Sheet Menu (dropdown for "+ Spreadsheet" / "+ Chart") ---
const AddSheetMenu: React.FC<{ state: UseAppStateReturn; bookId?: string; onOpenReorderTabs?: () => void }> = ({ state, bookId, onOpenReorderTabs }) => {
  const [open, setOpen] = useState(false);
  const {
    refs: { setReference, setFloating },
    elements: { reference, floating },
    floatingStyles,
    isPositioned,
    middlewareData,
  } = useFloating({
    open,
    strategy: 'fixed',
    placement: 'bottom-start',
    whileElementsMounted: autoUpdate,
    middleware: [
      offset(2),
      flip({ padding: 4 }),
      shift({ padding: 4 }),
      size({
        padding: 4,
        apply({ availableHeight, elements }) {
          elements.floating.style.maxHeight = `${Math.max(0, availableHeight)}px`;
        },
      }),
      hide(),
    ],
  });
  const navigate = useNavigate();
  const origin = flowState(useLocation());
  const promptInput = usePromptInput();

  useEffect(() => {
    if (!open) return;
    const handler = (e: MouseEvent) => {
      const target = e.target as Node;
      if (!floating?.contains(target) && !(reference instanceof Element && reference.contains(target))) {
        setOpen(false);
      }
    };
    document.addEventListener('mousedown', handler);
    return () => document.removeEventListener('mousedown', handler);
  }, [open, floating, reference]);

  const addChart = async () => {
    setOpen(false);
    const name = await promptInput('Enter a name for the chart sheet:', 'New Chart Sheet', 'Chart name');
    if (!name?.trim()) return;
    state.createChartSheet(name.trim());
    navigate(withBook(bookId, `/chart/${encodeURIComponent(name.trim())}`));
  };

  const { showDialog } = useDialog();
  const addView = async () => {
    setOpen(false);
    const tableIds = state.tableIds;
    const label = 'Calendar';
    const viewType = 'calendar';
    // Build table options: existing tables + "New table" option
    const tableOptions = [
      ...tableIds.map(id => ({ label: id, value: id })),
      { label: '＋ New table', value: '__new__' },
    ];
    // Default to first table with a date column (if any), else first table
    const defaultTable =
      tableIds.find(id => state.getSchema(id)?.columns.some(c => c.type === 'date' || c.type === 'datetime'))
      ?? tableIds[0]
      ?? '__new__';
    const result = await showDialog({
      title: `New ${label} View`,
      message: 'Choose a table to use as the data source and give the view a name.',
      selectLabel: 'Data source table',
      selectOptions: tableOptions,
      selectDefault: defaultTable,
      inputPlaceholder: 'View name',
      buttons: [
        { label: 'Cancel', value: 'cancel', variant: 'secondary' },
        { label: 'Create', value: 'ok', variant: 'primary' },
      ],
    });
    if (!result) return;
    let viewName: string;
    let tableName: string;
    try {
      const parsed = JSON.parse(result) as { input: string; select: string };
      viewName = parsed.input.trim();
      tableName = parsed.select;
    } catch {
      return;
    }
    if (!viewName) return;
    if (tableName === '__new__') {
      // Navigate to new table creation, passing the pending view so EditTablePage
      // creates the view and redirects there after the table is saved.
      navigate(withBook(bookId, '/table/new'), {
        state: { ...origin, pendingView: { name: viewName, type: viewType }, tableName: viewName },
      });
      return;
    }
    await state.createViewSheet(viewName, tableName, viewType);
    navigate(withBook(bookId, `/view/${encodeURIComponent(viewName)}`));
  };

  return (
    <>
      <button ref={setReference} className="table-tab add-tab" onClick={() => setOpen(o => !o)} title="Add sheet" aria-label="Add sheet" aria-expanded={open}>
        +
      </button>
      {open && createPortal(
        <div
          className="add-sheet-dropdown"
          ref={setFloating}
          style={{
            ...floatingStyles,
            visibility: isPositioned && !middlewareData.hide?.referenceHidden ? 'visible' : 'hidden',
          }}
          onClick={() => setOpen(false)}
        >
          <Link className="add-sheet-option" to={withBook(bookId, '/table/new')} state={origin}>
            Spreadsheet
          </Link>
          <button className="add-sheet-option" onClick={addChart}>
            Chart
          </button>
          <button className="add-sheet-option" onClick={() => { void addView(); }}>
            Calendar View
          </button>
          <Link className="add-sheet-option" to={withBook(bookId, '/report/new')} state={origin}>
            Report
          </Link>
          <button
            className="add-sheet-option"
            onClick={() => {
              setOpen(false);
              onOpenReorderTabs?.();
            }}
          >
            Reorder tabs
          </button>

        </div>,
        document.body,
      )}
    </>
  );
};

const TabOrderModal: React.FC<{ open: boolean; onClose: () => void; state: UseAppStateReturn }> = ({ open, onClose, state }) => {
  if (!open) return null;

  const sections: Array<{
    title: string;
    ids: string[];
    label?: (id: string) => string;
    move: (fromIndex: number, toIndex: number) => void;
  }> = [
    { title: 'Spreadsheets', ids: state.tableIds, move: state.reorderTables },
    { title: 'Charts', ids: state.chartSheetIds, move: state.reorderCharts },
    { title: 'Views', ids: state.viewSheetIds, move: state.reorderViews },
    {
      title: 'Reports',
      ids: state.sortedSheets.filter(sheet => sheet.type === 'report').map(sheet => sheet.name),
      label: id => state.reportSheets.find(report => report.id === id)?.name ?? id,
      move: (fromIndex, toIndex) => {
        const items = [...state.sortedSheets];
        const indices = items.flatMap((sheet, index) => sheet.type === 'report' ? [index] : []);
        const from = indices[fromIndex];
        const to = indices[toIndex];
        [items[from], items[to]] = [items[to], items[from]];
        state.reorderAllSheetsTo(items);
      },
    },
  ];

  return (
    <div
      className="app-dialog-overlay"
      onMouseDown={(e) => { if (e.target === e.currentTarget) onClose(); }}
    >
      <div className="app-dialog" style={{ width: 'min(560px, 94vw)', display: 'flex', flexDirection: 'column', color: 'var(--color-text)', overflow: 'hidden' }}>
        <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', padding: '14px 20px', borderBottom: '1px solid var(--color-border)' }}>
          <span style={{ fontWeight: 600, fontSize: 15 }}>Reorder Tabs</span>
          <button onClick={onClose} className="app-dialog-close" aria-label="Close">×</button>
        </div>
        <div style={{ padding: '14px 20px', display: 'flex', flexDirection: 'column', gap: 14, maxHeight: '70vh', overflowY: 'auto' }}>
          {sections.map((section) => (
            <div key={section.title} style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
              <div className="app-dialog-label">{section.title}</div>
              {section.ids.length === 0 ? (
                <div style={{ fontSize: 13, color: 'var(--color-text-muted)' }}>No {section.title.toLowerCase()}.</div>
              ) : (
                <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
                  {section.ids.map((id, index) => (
                    <div
                      key={id}
                      style={{
                        display: 'grid',
                        gridTemplateColumns: '1fr auto auto',
                        alignItems: 'center',
                        gap: 8,
                        padding: '8px 10px',
                        border: '1px solid var(--color-border)',
                        borderRadius: 8,
                        background: 'var(--color-surface)',
                      }}
                    >
                      <span style={{ fontSize: 13 }}>{section.label?.(id) ?? id}</span>
                      <button
                        className="app-dialog-btn app-dialog-btn-secondary"
                        onClick={() => section.move(index, index - 1)}
                        disabled={index === 0}
                        title="Move up"
                      >
                        ↑
                      </button>
                      <button
                        className="app-dialog-btn app-dialog-btn-secondary"
                        onClick={() => section.move(index, index + 1)}
                        disabled={index === section.ids.length - 1}
                        title="Move down"
                      >
                        ↓
                      </button>
                    </div>
                  ))}
                </div>
              )}
            </div>
          ))}
        </div>
        <div style={{ display: 'flex', justifyContent: 'flex-end', padding: '12px 20px', borderTop: '1px solid var(--color-border)' }}>
          <button className="app-dialog-btn app-dialog-btn-primary" onClick={onClose}>Done</button>
        </div>
      </div>
    </div>
  );
};

// --- Chart Layout Toggle button (header) ---
const ChartLayoutToggle: React.FC = () => {
  const [searchParams, setSearchParams] = useSearchParams();
  const editLayout = searchParams.get('editLayout') === '1';
  const toggle = () => setSearchParams(prev => {
    const next = new URLSearchParams(prev);
    if (editLayout) next.delete('editLayout'); else next.set('editLayout', '1');
    return next;
  }, { replace: true });
  return (
    <button className={`header-action-btn${editLayout ? ' header-action-btn--active' : ''}`} onClick={toggle} title="Edit chart layout">
      <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M11 4H4a2 2 0 00-2 2v14a2 2 0 002 2h14a2 2 0 002-2v-7"/><path d="M18.5 2.5a2.121 2.121 0 013 3L12 15l-4 1 1-4 9.5-9.5z"/></svg>
      <span className="header-action-label">{editLayout ? 'Done' : 'Edit'}</span>
    </button>
  );
};

// --- Import Menu (dropdown combining import options) ---
const ImportMenu: React.FC<{ bookId?: string; tableId: string }> = ({ bookId, tableId }) => {
  const origin = flowState(useLocation());
  const [open, setOpen] = useState(false);
  const menuRef = useRef<HTMLDivElement>(null);
  const btnRef = useRef<HTMLButtonElement>(null);

  useEffect(() => {
    if (!open) return;
    const handler = (e: MouseEvent) => {
      if (menuRef.current && !menuRef.current.contains(e.target as Node) &&
          btnRef.current && !btnRef.current.contains(e.target as Node)) {
        setOpen(false);
      }
    };
    document.addEventListener('mousedown', handler);
    return () => document.removeEventListener('mousedown', handler);
  }, [open]);

  return (
    <div className="header-action-dropdown-wrap">
      <button ref={btnRef} className="header-action-btn" onClick={() => setOpen(o => !o)} title="Import data">
        <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M21 15v4a2 2 0 01-2 2H5a2 2 0 01-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg>
        <span className="header-action-label">Import</span>
      </button>
      {open && (
        <div className="header-action-dropdown" ref={menuRef} onClick={() => setOpen(false)}>
          <Link className="header-action-dropdown-item" to={withBook(bookId, `/table/${encodeURIComponent(tableId)}/import`)} state={origin}>
            Import into "{tableId}"
          </Link>
          <Link className="header-action-dropdown-item" to={withBook(bookId, '/import')} state={origin}>
            Import as new table
          </Link>
        </div>
      )}
    </div>
  );
};

// --- Table View Page ---
const TableViewPage: React.FC<WorkbookContext> = ({ state, gridExportRef }) => {
  const { tableId, bookId } = useParams<{ tableId: string; bookId?: string }>();
  const { key: locationKey } = useLocation();
  const showAlert = useAlert();
  const { value: record, open: openRecord, close: closeRecord } = useHistoryOverlay<{
    bookId: string | null;
    tableId: string;
    rowId: string;
  }>('spreadsheetRecord');

  const activeSchema = tableId ? state.getSchema(tableId) : null;
  const activeRows = tableId ? state.getRows(tableId) : [];
  const recordId = record && record.bookId === state.activeBookId && record.tableId === tableId ? record.rowId : undefined;
  const openRecordRow = recordId ? activeRows.find(row => row[INTERNAL_ROW_ID] === recordId) : undefined;

  type ReferenceModal = {
    tableId: string;
    initialValues: Row;
    resolve: (rowId: string | null) => void;
  };
  const referenceOwner = JSON.stringify([locationKey, state.activeBookId, tableId, openRecordRow && recordId]);
  const [createReferences, setCreateReferences] = useState<{ owner: string; modals: ReferenceModal[] } | null>(null);
  const createRefModalStack = createReferences?.owner === referenceOwner ? createReferences.modals : null;
  const pendingReferences = useRef(new Set<ReferenceModal['resolve']>());

  // A pending picker belongs to the current grid or card, which navigation can remove.
  if (createReferences && createReferences.owner !== referenceOwner) setCreateReferences(null);
  useEffect(() => {
    const pending = pendingReferences.current;
    return () => {
      for (const resolve of pending) resolve(null);
      pending.clear();
    };
  }, [referenceOwner]);

  // Sync URL param to active table
  useEffect(() => {
    if (tableId && state.tableIds.includes(tableId)) {
      state.setActiveTableId(tableId);
    }
  }, [tableId, state.tableIds]); // eslint-disable-line react-hooks/exhaustive-deps

  const buildReferenceInitialValues = useCallback((schema: TableSchema, seedText: string): Row => {
    const values: Row = { [INTERNAL_ROW_ID]: '' };
    for (const col of schema.columns) {
      if (col.name === INTERNAL_ROW_ID) continue;
      values[col.name] = '';
    }

    const seed = seedText.trim();
    if (!seed) return values;

    const uniqueTextKey = schema.uniqueKeys.find(keyName => {
      const col = schema.columns.find(c => c.name === keyName);
      return col?.type === 'text';
    });
    if (uniqueTextKey) {
      values[uniqueTextKey] = seed;
      return values;
    }

    const firstTextCol = schema.columns.find(c => c.name !== INTERNAL_ROW_ID && c.type === 'text');
    if (firstTextCol) {
      values[firstTextCol.name] = seed;
    }

    return values;
  }, []);

  const closeTopCreateReferenceModal = useCallback((createdRowId: string | null) => {
    const modal = createRefModalStack?.at(-1);
    if (!modal) return;
    pendingReferences.current.delete(modal.resolve);
    modal.resolve(createdRowId);
    const remaining = createRefModalStack?.slice(0, -1) ?? [];
    setCreateReferences(remaining.length ? { owner: referenceOwner, modals: remaining } : null);
  }, [createRefModalStack, referenceOwner]);

  const openCreateReferenceRow = useCallback((refTable: string, seedText: string): Promise<string | null> => {
    const schema = state.getSchema(refTable);
    if (!schema) {
      return Promise.resolve(null);
    }

    const initialValues = buildReferenceInitialValues(schema, seedText);

    return new Promise<string | null>((resolve) => {
      pendingReferences.current.add(resolve);
      setCreateReferences(prev => ({
        owner: referenceOwner,
        modals: [...(prev?.owner === referenceOwner ? prev.modals : []), { tableId: refTable, initialValues, resolve }],
      }));
    });
  }, [state, buildReferenceInitialValues, referenceOwner]);

  const handleCreateReferenceSave = useCallback((values: Row): import('./types').ValidationError[] => {
    const modal = createRefModalStack?.at(-1);
    if (!modal) return [];

    const existingRowIds = new Set(state.getRows(modal.tableId).map(row => row[INTERNAL_ROW_ID]));
    const errs = state.insertRow(modal.tableId, values);
    if (errs.length > 0) return errs;

    const createdRow = state.getRows(modal.tableId).find(row => !existingRowIds.has(row[INTERNAL_ROW_ID]));
    closeTopCreateReferenceModal(createdRow?.[INTERNAL_ROW_ID] ?? null);
    return [];
  }, [createRefModalStack, state, closeTopCreateReferenceModal]);

  const handleOpenRecord = (row: Row) => {
    const rowId = row[INTERNAL_ROW_ID];
    if (tableId && rowId && activeRows.some(row => row[INTERNAL_ROW_ID] === rowId)) {
      openRecord({ bookId: state.activeBookId, tableId, rowId });
    }
  };

  const handleRecordCardSave = useCallback((values: Row): import('./types').ValidationError[] => {
    if (!tableId || !recordId) return [];
    const rows = state.getRows(tableId);
    const rowIndex = rows.findIndex(row => row[INTERNAL_ROW_ID] === recordId);
    if (rowIndex < 0) return [{ message: 'Row not found', rowIndex }];
    for (const col of (activeSchema?.columns ?? [])) {
      if (col.name === INTERNAL_ROW_ID) continue;
      const newVal = values[col.name] ?? '';
      const oldVal = rows[rowIndex][col.name] ?? '';
      if (newVal !== oldVal) {
        const errs = state.applyEdit(tableId, rowIndex, col.name, newVal);
        if (errs.length > 0) return errs;
      }
    }
    closeRecord();
    return [];
  }, [tableId, recordId, activeSchema, state, closeRecord]);

  const runUndo = () => {
    const errors = state.undo();
    if (errors.length > 0) {
      showAlert(errors[0].message, 'Undo Failed');
    }
  };

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      const isUndo = (e.metaKey || e.ctrlKey) && !e.shiftKey && e.key.toLowerCase() === 'z';
      if (!isUndo) return;
      // Avoid hijacking undo while typing in editable fields.
      const target = e.target as HTMLElement | null;
      const tag = target?.tagName?.toLowerCase();
      if (tag === 'input' || tag === 'textarea' || target?.isContentEditable) return;
      e.preventDefault();
      runUndo();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [state]);

  return (
    <div className="app-body">
      {/* Main content */}
      <div className="main-content">
        {tableId && activeSchema ? (
          <>
            <SpreadsheetGrid
              key={tableId}
              exportRef={gridExportRef}
              schema={activeSchema}
              rows={activeRows}
              readOnly={state.activeBookRole === 'viewer'}
              onEdit={(rowIndex, columnName, newValue) =>
                state.applyEdit(tableId, rowIndex, columnName, newValue)
              }
              onPaste={edits => state.applyPaste(tableId, edits)}
              onInsert={(row) => state.insertRow(tableId, row)}
              onDeleteRow={(rowIndex) => state.deleteRow(tableId, rowIndex)}
              onDeleteRows={(rowIndices) => state.deleteRows(tableId, rowIndices)}
              onColumnWidthChange={(widths) => {
                const updated = activeSchema.columns.map(c =>
                  widths[c.name] !== undefined ? { ...c, width: Math.round(widths[c.name]) } : c
                );
                if (updated.every((c, i) => c.width === activeSchema.columns[i].width)) return;
                state.updateSchema(tableId, {
                  ...activeSchema,
                  columns: updated,
                });
              }}
              onOpenRecord={state.activeBookRole !== 'viewer' ? handleOpenRecord : undefined}
              revision={state.revision}
              bookId={state.activeBookId ?? null}
              getReferencedRow={state.getReferencedRow}
              getReferenceRows={state.getReferenceRows}
              resolveColumnPath={state.resolveColumnPath}
              resolveCalculatedValue={state.resolveCalculatedValue}
              resolveColumnPathLabel={state.resolveColumnPathLabel}
              resolveColumnPathLeafLabel={state.resolveColumnPathLeafLabel}
              onCreateReferenceRow={state.activeBookRole !== 'viewer' ? openCreateReferenceRow : undefined}
              keepEditorAlive={Boolean(createRefModalStack?.length)}
            />
            {openRecordRow && activeSchema && (
              <RecordCard
                key={locationKey}
                schema={activeSchema}
                title={openRecordRow[activeSchema.columns[0]?.name] || 'Record'}
                initialValues={openRecordRow}
                readOnly={state.activeBookRole === 'viewer'}
                onSave={handleRecordCardSave}
                onClose={closeRecord}
                getReferenceRows={state.getReferenceRows}
                resolveColumnPath={state.resolveColumnPath}
                onCreateReferenceRow={state.activeBookRole !== 'viewer' ? openCreateReferenceRow : undefined}
                bookId={state.activeBookId}
              />
            )}
            {createRefModalStack?.map((modal, idx) => {
              const schema = state.getSchema(modal.tableId);
              if (!schema) return null;
              const isTopModal = idx === createRefModalStack.length - 1;
              return (
                // Stop mousedown events from reaching document-level AG Grid listeners
                // so the popup cell editor stays open while this modal is visible.
                <div key={`${modal.tableId}-${idx}`} onMouseDown={e => e.nativeEvent.stopImmediatePropagation()}>
                  <RecordCard
                    schema={schema}
                    title={`New ${modal.tableId} record`}
                    initialValues={modal.initialValues}
                    readOnly={state.activeBookRole === 'viewer'}
                    onSave={isTopModal ? handleCreateReferenceSave : undefined}
                    onClose={() => {
                      if (!isTopModal) return;
                      closeTopCreateReferenceModal(null);
                    }}
                    getReferenceRows={state.getReferenceRows}
                    resolveColumnPath={state.resolveColumnPath}
                    onCreateReferenceRow={state.activeBookRole !== 'viewer' ? openCreateReferenceRow : undefined}
                    bookId={state.activeBookId}
                  />
                </div>
              );
            })}
          </>
        ) : (
          <div className="empty-state-main">
            <h2>No table selected</h2>
            <p>Create a new table to get started.</p>
            {state.isLoading ? (
              <button className="btn-primary" disabled style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                <span className="drive-status-dot connecting" style={{ position: 'static', border: 'none' }} />
                Loading…
              </button>
            ) : (
              <Link className="btn-primary" to={withBook(bookId, '/table/new')}>
                Create Table
              </Link>
            )}
          </div>
        )}
      </div>
    </div>
  );
};

const visibleSheets = (state: UseAppStateReturn) => state.sortedSheets.filter(sheet => {
  if (sheet.hidden) return false;
  if (sheet.type !== 'table' || sheet.hidden === false) return true;
  return !state.viewSheetIds.some(viewId => {
    const view = state.getViewSheet(viewId);
    return view?.tableName === sheet.name && view.hideSourceTableTab;
  });
});

const sheetPath = (bookId: string | undefined, sheet: SheetOrderEntry) =>
  withBook(bookId, `/${sheet.type}/${encodeURIComponent(sheet.name)}`);

// --- Home Page (redirect to first sheet or show empty state) ---
const HomePage: React.FC<{ state: UseAppStateReturn }> = ({ state }) => {
  const { bookId } = useParams<{ bookId?: string }>();
  const origin = flowState(useLocation());
  if (state.booksLoading) return <div className="empty-state-main" role="status">Loading books…</div>;
  if (!bookId && state.activeBookName) return <Navigate to={bookHome(state.activeBookName)} replace />;
  const firstSheet = visibleSheets(state)[0];
  if (firstSheet) return <Navigate to={sheetPath(bookId, firstSheet)} replace />;

  return (
    <div className="app-body">
      <div className="main-content">
        <div className="empty-state-main">
          {bookId ? (
            <>
              <h2>No tables yet</h2>
              <p>Create a new table to get started.</p>
              {state.isLoading ? (
                <button className="btn-primary" disabled style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                  <span className="drive-status-dot connecting" style={{ position: 'static', border: 'none' }} />
                  Loading…
                </button>
              ) : (
                <Link className="btn-primary" to={withBook(bookId, '/table/new')} state={origin}>
                  Create Table
                </Link>
              )}
              <Link className="btn-secondary" to={withBook(bookId, '/import')} state={origin}>
                Import from CSV / Sheet
              </Link>
            </>
          ) : (
            <>
              <h2>Welcome to Sheetable</h2>
              <p>Create or open a book to get started.</p>
              <Link className="btn-primary" to={NEW_BOOK_PATH} state={origin}>
                Create Book
              </Link>
            </>
          )}
        </div>
      </div>
    </div>
  );
};

// --- User Status Button ---
const UserButton: React.FC<{ state: UseAppStateReturn }> = ({ state }) => {
  const [open, setOpen] = useState(false);
  const menuRef = useRef<HTMLDivElement>(null);

  // Close on outside click
  useEffect(() => {
    if (!open) return;
    const handler = (e: MouseEvent) => {
      if (menuRef.current && !menuRef.current.contains(e.target as Node)) {
        setOpen(false);
      }
    };
    document.addEventListener('mousedown', handler);
    return () => document.removeEventListener('mousedown', handler);
  }, [open]);

  if (state.isLoading) {
    return (
      <span className="drive-btn drive-btn-loading">
        <span className="drive-status-dot connecting" style={{ position: 'static', border: 'none' }} />
        Loading…
      </span>
    );
  }

  if (!state.user) {
    return (
      <button onClick={() => state.signIn()} className="drive-btn drive-btn-signin">
        <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
          <path d="M15 3h4a2 2 0 012 2v14a2 2 0 01-2 2h-4M10 17l5-5-5-5M15 12H3" />
        </svg>
        Sign in
      </button>
    );
  }

  return (
    <div className="drive-status-wrapper" ref={menuRef}>
      <button
        className="drive-btn drive-btn-status"
        onClick={() => setOpen(o => !o)}
        title={state.user.name}
      >
        <svg className="drive-avatar-placeholder" viewBox="0 0 28 28" fill="none">
          <circle cx="14" cy="11" r="4" fill="white"/>
          <path d="M6 23c0-4.4 3.6-8 8-8s8 3.6 8 8" fill="white"/>
        </svg>
        <span className="drive-status-dot synced" />
      </button>
      {open && (
        <div className="drive-dropdown">
          <div className="drive-dropdown-user">
            <div className="drive-dropdown-name">{state.user.name}</div>
            {state.user.email && (
              <div className="drive-dropdown-email">{state.user.email}</div>
            )}
          </div>
          <div className="drive-dropdown-divider" />
          <button
            className="drive-dropdown-item"
            onClick={() => { void state.signOut(); setOpen(false); }}
          >
            Sign out
          </button>
        </div>
      )}
    </div>
  );
};

const BookSidebar: React.FC<{ state: UseAppStateReturn; routeBook?: string; onMinimize: () => void }> = ({ state, routeBook, onMinimize }) => {
  const location = useLocation();
  const routeBookName = routeBook ?? state.activeBookName;

  return (
    <aside className="book-sidebar">
      <div className="book-sidebar-header">
        <button
          className="book-sidebar-toggle"
          onClick={onMinimize}
          title="Minimize books"
          aria-label="Minimize books"
        >
          ⟨
        </button>
        <span className="book-sidebar-title">Books</span>
      </div>
      <div className="book-sidebar-list">
        <Link className="book-sidebar-nav-new" to={NEW_BOOK_PATH} state={flowState(location)} onClick={onMinimize}>+ New Book</Link>
        {state.books.map(book => {
          const isActive = book.name === routeBookName;
          return (
            <div key={book.id} className={`book-sidebar-item ${isActive ? 'active' : ''}`}>
              <Link
                className="book-sidebar-link"
                to={bookHome(book.name)}
                onClick={onMinimize}
                title={book.name}
              >
                {book.name}
              </Link>
              <Link
                className="book-sidebar-edit"
                to={withBook(book.name, '/settings')}
                state={isActive && location.pathname !== withBook(book.name, '/settings') ? flowState(location) : undefined}
                onClick={onMinimize}
                title="Edit book"
              >
                Edit
              </Link>
            </div>
          );
        })}
      </div>
    </aside>
  );
};

// --- View Sheet Page ---
const ViewSheetPage: React.FC<WorkbookContext> = ({ state, gridExportRef }) => {
  const { viewId, bookId } = useParams<{ viewId: string; bookId?: string }>();
  const location = useLocation();
  const navigate = useNavigate();
  const confirm = useConfirm();
  const viewPath = withBook(bookId, `/view/${encodeURIComponent(viewId ?? '')}`);
  const { returnTo: closeConfig, replaceWith } = useReturnTo(viewPath);

  const viewSheet = viewId ? state.getViewSheet(viewId) : undefined;

  // Config editors
  const [searchParams] = useSearchParams();
  const editOpen = searchParams.get('configure') === '1';
  const [editTable, setEditTable] = useState('');
  const [editName, setEditName] = useState('');
  const [editViewType, setEditViewType] = useState<'grid' | 'calendar'>('calendar');
  const [editDateCol, setEditDateCol] = useState('');
  const [editDisplayCols, setEditDisplayCols] = useState<string[]>([]);
  const [viewDisplayCols, setViewDisplayCols] = useState<string[]>([]);
  const [hideSourceTableTab, setHideSourceTableTab] = useState(false);

  const getCalColsStorageKey = (tableName: string) => `sheetable-cal-cols-${state.activeBookId}-${tableName}`;

  const loadStoredDisplayCols = (tableName: string): string[] => {
    try {
      const saved = localStorage.getItem(getCalColsStorageKey(tableName));
      return saved ? JSON.parse(saved) as string[] : [];
    } catch {
      return [];
    }
  };

  useEffect(() => {
    if (!viewSheet) return;
    setEditName(viewSheet.name);
    setEditTable(viewSheet.tableName);
    setEditViewType(viewSheet.viewType === 'schedule' ? 'calendar' : viewSheet.viewType);
    setEditDateCol(viewSheet.dateColumn ?? '');
    const cols = loadStoredDisplayCols(viewSheet.tableName);
    setEditDisplayCols(cols);
    setViewDisplayCols(cols);
    setHideSourceTableTab(viewSheet.hideSourceTableTab ?? false);
  }, [viewSheet?.name]); // eslint-disable-line react-hooks/exhaustive-deps

  useEffect(() => {
    if (!editOpen || !editTable) return;
    setEditDisplayCols(loadStoredDisplayCols(editTable));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [editOpen, editTable]);

  const dateColumnsForTable = useMemo(
    () => state.getSchema(editTable)?.columns.filter(c => c.type === 'date' || c.type === 'datetime') ?? [],
    [editTable, state.revision], // eslint-disable-line react-hooks/exhaustive-deps
  );

  const displayableColsForTable = useMemo(
    () => state.getSchema(editTable)?.columns.filter(c => c.name !== INTERNAL_ROW_ID && c.type !== 'date' && c.type !== 'datetime' && c.type !== 'image') ?? [],
    [editTable, state.revision], // eslint-disable-line react-hooks/exhaustive-deps
  );

  const saveConfig = async () => {
    if (!viewId || !viewSheet) return;
    const targetName = editName.trim();
    if (!targetName) return;

    let currentViewId = viewId;
    if (targetName !== viewId) {
      await state.renameViewSheet(viewId, targetName);
      currentViewId = targetName;
    }

    if (editViewType === 'calendar') {
      localStorage.setItem(getCalColsStorageKey(editTable), JSON.stringify(editDisplayCols));
      if (editTable === viewSheet.tableName) {
        setViewDisplayCols(editDisplayCols);
      }
    }
    await state.updateViewSheet(currentViewId, {
      tableName: editTable,
      viewType: editViewType,
      dateColumn: editDateCol || undefined,
      hideSourceTableTab: hideSourceTableTab || undefined,
    });

    if (editTable !== viewSheet.tableName) {
      setViewDisplayCols(editDisplayCols);
    }

    if (currentViewId !== viewId) {
      replaceWith(withBook(bookId, `/view/${encodeURIComponent(currentViewId)}`));
      return;
    }

    closeConfig();
  };

  const doDelete = async () => {
    if (!viewId) return;
    const confirmed = await confirm(`Delete view "${viewId}"?`, 'Delete View');
    if (!confirmed) return;
    await state.deleteViewSheet(viewId);
    replaceWith(bookHome(bookId));
  };

  if (!viewSheet) {
    return (
      <div className="app-body">
        <div className="main-content">
          <div className="empty-state-main">
            <h2>View not found</h2>
          </div>
        </div>
      </div>
    );
  }

  const schema = state.getSchema(viewSheet.tableName);
  const rows = state.getRows(viewSheet.tableName);
  const dateColumns = schema?.columns.filter(c => c.type === 'date' || c.type === 'datetime') ?? [];
  const dateColumn = (viewSheet.dateColumn && dateColumns.some(c => c.name === viewSheet.dateColumn))
    ? viewSheet.dateColumn
    : (dateColumns[0]?.name ?? null);

  const handleDateColumnChange = (col: string) => {
    void state.updateViewSheet(viewSheet.name, { dateColumn: col });
  };

  const canEdit = state.activeBookRole === 'owner' || state.activeBookRole === 'editor';

  return (
    <div className="app-body">
      {/* Config modal */}
      {editOpen && (
        <div
          className="app-dialog-overlay"
          onMouseDown={e => { if (e.target === e.currentTarget) closeConfig(); }}
        >
          <div className="app-dialog" style={{ width: 'min(420px, 94vw)', display: 'flex', flexDirection: 'column', color: 'var(--color-text)', overflow: 'hidden' }}>
            <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', padding: '14px 20px', borderBottom: '1px solid var(--color-border)' }}>
              <span style={{ fontWeight: 600, fontSize: 15 }}>Configure View</span>
              <button onClick={closeConfig} className="app-dialog-close" aria-label="Close">×</button>
            </div>
            <div style={{ padding: '16px 20px', display: 'flex', flexDirection: 'column', gap: 12 }}>
              <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
                <label className="app-dialog-label">View name</label>
                <input
                  className="app-dialog-input"
                  value={editName}
                  onChange={e => setEditName(e.target.value)}
                  placeholder="View name"
                />
              </div>
              <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
                <label className="app-dialog-label">Table</label>
                <select className="app-dialog-select" value={editTable} onChange={e => { setEditTable(e.target.value); setEditDateCol(''); }}>
                  {state.tableIds.map(id => <option key={id} value={id}>{id}</option>)}
                </select>
              </div>
              <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
                <label className="app-dialog-label">View type</label>
                <select className="app-dialog-select" value={editViewType} onChange={e => setEditViewType(e.target.value as 'grid' | 'calendar')}>
                  <option value="grid">Grid</option>
                  <option value="calendar">Calendar</option>
                </select>
              </div>
              {editViewType === 'calendar' && dateColumnsForTable.length > 0 && (
                <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
                  <label className="app-dialog-label">Date column</label>
                  <select className="app-dialog-select" value={editDateCol || dateColumnsForTable[0]?.name} onChange={e => setEditDateCol(e.target.value)}>
                    {dateColumnsForTable.map(c => <option key={c.name} value={c.name}>{c.displayName ?? c.name}</option>)}
                  </select>
                </div>
              )}
              {editViewType === 'calendar' && (
                <div style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
                  <label className="app-dialog-label">Event text columns</label>
                  {displayableColsForTable.length === 0 ? (
                    <div style={{ fontSize: 13, color: 'var(--color-text-muted)' }}>No columns available</div>
                  ) : (
                    <div style={{ maxHeight: 170, overflowY: 'auto', border: '1px solid var(--color-border)', borderRadius: 8, padding: '8px 10px', background: 'var(--color-surface)' }}>
                      {displayableColsForTable.map(col => {
                        const checked = editDisplayCols.includes(col.name);
                        return (
                          <label key={col.name} style={{ display: 'flex', alignItems: 'center', gap: 8, padding: '4px 0', cursor: 'pointer', fontSize: 13 }}>
                            <input
                              type="checkbox"
                              checked={checked}
                              onChange={() => {
                                setEditDisplayCols(prev => prev.includes(col.name) ? prev.filter(n => n !== col.name) : [...prev, col.name]);
                              }}
                              style={{ accentColor: 'var(--color-primary)' }}
                            />
                            <span>{col.displayName ?? col.name}</span>
                            <span style={{ marginLeft: 'auto', fontSize: 11, color: 'var(--color-text-muted)' }}>{col.type}</span>
                          </label>
                        );
                      })}
                    </div>
                  )}
                </div>
              )}
              {editViewType === 'calendar' && (
                <label style={{ display: 'flex', alignItems: 'center', gap: 8, padding: '8px 0', cursor: 'pointer', fontSize: 13 }}>
                  <input
                    type="checkbox"
                    checked={hideSourceTableTab}
                    onChange={(e) => setHideSourceTableTab(e.target.checked)}
                    style={{ accentColor: 'var(--color-primary)' }}
                  />
                  <span>Hide spreadsheet tab for this table</span>
                </label>
              )}
            </div>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 8, padding: '12px 20px', borderTop: '1px solid var(--color-border)' }}>
              <div style={{ display: 'flex', gap: 8 }}>
                <button className="app-dialog-btn app-dialog-btn-secondary" style={{ color: 'var(--color-danger)' }} onClick={() => { void doDelete(); }}>Delete</button>
                {editTable && (
                  <button className="app-dialog-btn app-dialog-btn-secondary" onClick={() => navigate(withBook(bookId, `/table/${encodeURIComponent(editTable)}/edit`), { replace: true, state: { flowOrigin: location.state?.flowOrigin, returnTo: viewPath } })}>Edit table…</button>
                )}
              </div>
              <div style={{ display: 'flex', gap: 8 }}>
                <button className="app-dialog-btn app-dialog-btn-secondary" onClick={closeConfig}>Cancel</button>
                <button className="app-dialog-btn app-dialog-btn-primary" disabled={!editName.trim()} onClick={() => { void saveConfig(); }}>Save</button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* View content */}
      <div className="main-content">
        {!schema ? (
          <div className="empty-state-main">
            <h2>Table &ldquo;{viewSheet.tableName}&rdquo; not found</h2>
            {canEdit && <p>Open Configure to pick a different table.</p>}
          </div>
        ) : viewSheet.viewType === 'calendar' && dateColumn ? (
          <CalendarView
            key={JSON.stringify([viewId, viewSheet.tableName])}
            schema={schema}
            rows={rows}
            dateColumn={dateColumn}
            onDateColumnChange={handleDateColumnChange}
            resolveColumnPath={(row, path) => state.resolveColumnPath(viewSheet.tableName, row, path)}
            onCreateRow={canEdit ? (row) => state.insertRow(viewSheet.tableName, row) : undefined}
            onUpdateField={canEdit ? (rowIndex, col, val) => state.applyEdit(viewSheet.tableName, rowIndex, col, val) : undefined}
            getReferenceRows={(refTable) => state.getReferenceRows(refTable)}
            resolveReferencePath={state.resolveColumnPath}
            readOnly={!canEdit}
            bookId={state.activeBookId}
            configKey={`${state.activeBookId}-${viewSheet.tableName}`}
            displayColumnNames={viewDisplayCols}
            onDisplayColumnNamesChange={setViewDisplayCols}
            showInlineConfig={false}
          />
        ) : (
          <SpreadsheetGrid
            key={JSON.stringify([viewSheet.name, viewSheet.tableName])}
            exportRef={gridExportRef}
            schema={schema}
            rows={rows}
            readOnly={true}
            onEdit={() => []}
            onInsert={() => []}
            onDeleteRow={() => []}
            onDeleteRows={() => []}
            revision={state.revision}
            bookId={state.activeBookId ?? null}
            getReferencedRow={state.getReferencedRow}
            getReferenceRows={state.getReferenceRows}
            resolveColumnPath={state.resolveColumnPath}
            resolveCalculatedValue={state.resolveCalculatedValue}
            resolveColumnPathLabel={state.resolveColumnPathLabel}
            resolveColumnPathLeafLabel={state.resolveColumnPathLeafLabel}
          />
        )}
      </div>
    </div>
  );
};

type SheetOrderItem = { id: string; label: string; type: SheetType; hidden: boolean };

const SHEET_TYPE_LABELS: Record<SheetOrderItem['type'], string> = {
  table: 'Table',
  chart: 'Chart',
  view: 'View',
  report: 'Report',
};
const SHEET_TYPE_COLORS: Record<SheetOrderItem['type'], string> = {
  table: '#3b82f6',
  chart: '#22c55e',
  view: '#f59e0b',
  report: '#7c3aed',
};

const SheetTypeBadge: React.FC<{ value: SheetOrderItem['type'] }> = ({ value }) => (
  <span style={{
    fontSize: 10, fontWeight: 600, letterSpacing: '0.03em', textTransform: 'uppercase',
    padding: '1px 6px', borderRadius: 4, color: '#fff',
    background: SHEET_TYPE_COLORS[value] ?? '#888',
  }}>
    {SHEET_TYPE_LABELS[value] ?? value}
  </span>
);

const sheetOrderTheme = themeQuartz.withParams({ rowHeight: 32, fontSize: 13, spacing: 4 });
const previewGridTheme = themeQuartz.withParams({ rowHeight: 28, fontSize: 12, spacing: 4, cellHorizontalPaddingScale: 0.5 });

const SheetOrderGrid: React.FC<{
  sheets: SheetOrderEntry[];
  getViewSheet: (id: string) => { tableName: string; hideSourceTableTab?: boolean } | undefined;
  viewSheetIds: string[];
  reportSheets: UseAppStateReturn['reportSheets'];
  onReorderAll: (items: SheetOrderEntry[]) => void;
}> = ({ sheets, getViewSheet, viewSheetIds, reportSheets, onReorderAll }) => {
  const rowData = useMemo<SheetOrderItem[]>(() =>
    sheets.map(sheet => {
      let hidden = sheet.hidden === true;
      if (!hidden && sheet.type === 'table' && sheet.hidden !== false) {
        hidden = viewSheetIds.some(viewId => {
          const view = getViewSheet(viewId);
          return view?.tableName === sheet.name && view?.hideSourceTableTab === true;
        });
      }
      const label = sheet.type === 'report' ? reportSheets.find(report => report.id === sheet.name)?.name : sheet.name;
      return { id: sheet.name, label: label ?? sheet.name, type: sheet.type, hidden };
    }),
  [sheets, viewSheetIds, getViewSheet, reportSheets]);

  const handleToggle = useCallback((id: string, type: SheetOrderItem['type'], makeVisible: boolean) => {
    const newItems = sheets.map(s =>
      s.name === id && s.type === type
        ? { ...s, hidden: makeVisible ? (false as boolean | undefined) : true as boolean | undefined }
        : s
    );
    onReorderAll(newItems);
  }, [sheets, onReorderAll]);

  const colDefs = useMemo<ColDef<SheetOrderItem>[]>(() => [
    { field: 'label', headerName: 'Name', flex: 1, rowDrag: true, suppressMovable: true },
    {
      field: 'type', headerName: 'Type', width: 80, suppressMovable: true,
      cellRenderer: ({ value }: { value: SheetOrderItem['type'] }) => <SheetTypeBadge value={value} />,
    },
    {
      field: 'hidden', headerName: 'Visible', width: 72, suppressMovable: true,
      cellRenderer: ({ data, value }: { data?: SheetOrderItem; value: boolean }) => {
        if (!data) return null;
        return (
          <input
            type="checkbox"
            checked={!value}
            style={{ cursor: 'pointer', width: 15, height: 15, marginTop: 8 }}
            onChange={(e) => handleToggle(data.id, data.type, e.target.checked)}
          />
        );
      },
    },
  ], [handleToggle]);

  const onRowDragEnd = useCallback((e: RowDragEndEvent<SheetOrderItem>) => {
    const newOrder: SheetOrderItem[] = [];
    e.api.forEachNode(node => { if (node.data) newOrder.push(node.data); });
    const hiddenMap = new Map(rowData.map(r => [`${r.type}:${r.id}`, r.hidden]));
    onReorderAll(newOrder.map(r => ({
      type: r.type,
      name: r.id,
      hidden: hiddenMap.get(`${r.type}:${r.id}`) ? true : undefined,
    })));
  }, [onReorderAll, rowData]);

  return (
    <div style={{ height: sheets.length * 32 + 34 }}>
      <AgGridReact<SheetOrderItem>
        theme={sheetOrderTheme}
        modules={[AllCommunityModule]}
        rowData={rowData}
        columnDefs={colDefs}
        rowDragManaged
        suppressCellFocus
        onRowDragEnd={onRowDragEnd}
      />
    </div>
  );
};

// --- Backup Modal ---

const BackupModal: React.FC<{
  bookId: string;
  onRestored: (newBookName: string) => void;
  onTableRestored: () => void;
  onClose: () => void;
}> = ({ bookId, onRestored, onTableRestored, onClose }) => {
  const alertDialog = useAlert();

  // Schedule state
  const [schedule, setSchedule] = useState<api.SnapshotSchedule>({ enabled: false, intervalDays: 1, nextRunAt: null, updatedAt: null });
  const [scheduleLoading, setScheduleLoading] = useState(true);
  const [scheduleSaving, setScheduleSaving] = useState(false);

  useEffect(() => {
    api.getSnapshotSchedule(bookId).then(setSchedule).catch(() => {}).finally(() => setScheduleLoading(false));
  }, [bookId]);

  const saveSchedule = async (updates: Partial<api.SnapshotSchedule>) => {
    setScheduleSaving(true);
    try {
      const result = await api.updateSnapshotSchedule(bookId, updates);
      setSchedule(result);
    } catch (err) {
      void alertDialog(`Failed to save schedule: ${err instanceof Error ? err.message : String(err)}`);
    } finally {
      setScheduleSaving(false);
    }
  };

  const doExport = async () => {
    try {
      const data = await api.exportBook(bookId);
      const json = JSON.stringify(data, null, 2);
      const blob = new Blob([json], { type: 'application/json' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `${data.bookName.replace(/[^a-zA-Z0-9_-]/g, '_')}-export-${new Date().toISOString().split('T')[0]}.json`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    } catch (err) {
      void alertDialog(`Export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  };

  const nextRunLabel = schedule.nextRunAt
    ? new Date(schedule.nextRunAt).toLocaleString()
    : 'Not scheduled';

  // Snapshot list state
  const [snapshots, setSnapshots] = useState<api.SnapshotMeta[]>([]);
  const [loading, setLoading] = useState(true);
  const [creating, setCreating] = useState(false);
  const [restoring, setRestoring] = useState<string | null>(null);

  // Preview state
  const [previewId, setPreviewId] = useState<string | null>(null);
  const [previewData, setPreviewData] = useState<api.SnapshotDetail | null>(null);
  const [previewLoading, setPreviewLoading] = useState(false);
  const [restoringTable, setRestoringTable] = useState<string | null>(null);
  const [expandedTable, setExpandedTable] = useState<string | null>(null);

  // Restored tables list
  const [restoredTables, setRestoredTables] = useState<string[]>([]);

  const refreshRestoredTables = useCallback(() => {
    api.listTables(bookId).then(tables => {
      setRestoredTables(tables.filter(t => RESTORED_TABLE_NAME.test(t.name)).map(t => t.name));
    }).catch(() => {});
  }, [bookId]);

  useEffect(() => { refreshRestoredTables(); }, [refreshRestoredTables]);

  const loadSnapshots = useCallback(async () => {
    try { setSnapshots(await api.listSnapshots(bookId)); } catch { /* ignore */ }
    finally { setLoading(false); }
  }, [bookId]);

  useEffect(() => { void loadSnapshots(); }, [loadSnapshots]);

  const doCreate = async () => {
    setCreating(true);
    try { await api.createSnapshot(bookId, `Snapshot ${new Date().toLocaleDateString()}`); await loadSnapshots(); }
    catch (err) { void alertDialog(`Failed: ${err instanceof Error ? err.message : String(err)}`); }
    finally { setCreating(false); }
  };

  const doRestore = async (snapshotId: string) => {
    setRestoring(snapshotId);
    try { const r = await api.restoreSnapshot(bookId, snapshotId); onRestored(r.bookName); }
    catch (err) { void alertDialog(`Restore failed: ${err instanceof Error ? err.message : String(err)}`); }
    finally { setRestoring(null); }
  };

  const doRestoreFile = async () => {
    const input = document.createElement('input');
    input.type = 'file'; input.accept = '.json';
    input.onchange = async () => {
      const file = input.files?.[0]; if (!file) return;
      try {
        const data = JSON.parse(await file.text()) as api.ExportPayload;
        if (!data.version || !data.bookName || !data.tables) { void alertDialog('Invalid backup file.'); return; }
        const r = await api.importBook(data);
        onRestored(r.bookName);
      } catch (err) { void alertDialog(`Restore failed: ${err instanceof Error ? err.message : String(err)}`); }
    };
    input.click();
  };

  const doDelete = async (snapshotId: string) => {
    try { await api.deleteSnapshot(bookId, snapshotId); await loadSnapshots(); }
    catch (err) { void alertDialog(`Delete failed: ${err instanceof Error ? err.message : String(err)}`); }
  };

  const doPreview = async (snapshotId: string) => {
    setPreviewId(snapshotId); setPreviewLoading(true); setExpandedTable(null);
    try { setPreviewData(await api.getSnapshot(bookId, snapshotId)); }
    catch (err) { void alertDialog(`Preview failed: ${err instanceof Error ? err.message : String(err)}`); setPreviewId(null); }
    finally { setPreviewLoading(false); }
  };

  const doRestoreTable = async (snapshotId: string, tableName: string, replace = false) => {
    setRestoringTable(`${snapshotId}:${tableName}`);
    try { await api.restoreSnapshotTable(bookId, snapshotId, tableName, replace); }
    catch (err) { void alertDialog(`Restore table failed: ${err instanceof Error ? err.message : String(err)}`); }
    finally { setRestoringTable(null); onTableRestored(); refreshRestoredTables(); }
  };

  return (
    <div className="app-dialog-overlay" onClick={onClose}>
      <div className="app-dialog" style={{ maxWidth: 700, maxHeight: '85vh', overflow: 'auto' }} onClick={e => e.stopPropagation()}>
        <button className="app-dialog-close" onClick={onClose}>×</button>
        <h3 style={{ margin: '0 0 16px 0' }}>Backups</h3>

        {/* ── Snapshots ── */}
        <div style={{ marginBottom: 16, padding: '12px 16px', background: 'var(--color-surface-2)', borderRadius: 8 }}>
          <label className="app-dialog-label" style={{ marginBottom: 0 }}>Snapshots</label>
          <div style={{ display: 'flex', gap: 8, marginTop: 8, flexWrap: 'wrap' }}>
            <button className="btn-primary" onClick={doCreate} disabled={creating}>
              {creating ? 'Creating…' : 'Create Snapshot'}
            </button>
            <button className="btn-secondary" onClick={doExport}>
              Download JSON
            </button>
          </div>
          <div style={{ marginTop: 12 }}>
            {loading && <div className="book-settings-note">Loading snapshots…</div>}
            {!loading && snapshots.length === 0 && <div className="book-settings-note">No snapshots yet.</div>}
            {snapshots.length > 0 && (
              <div style={{ display: 'flex', flexDirection: 'column', gap: 8, maxHeight: 280, overflowY: 'auto' }}>
            {snapshots.map(s => (
              <div key={s.id} style={{
                display: 'flex', alignItems: 'center', justifyContent: 'space-between',
                padding: '10px 14px', borderRadius: 8,
                border: '1px solid var(--color-border)',
                background: 'var(--color-surface)',
              }}>
                <div style={{ flex: 1, minWidth: 0 }}>
                  <div style={{ fontWeight: 600, fontSize: 14, marginBottom: 3 }}>
                    {s.label || 'Unnamed snapshot'}
                  </div>
                  <div className="text-text-muted" style={{ fontSize: 12 }}>
                    {new Date(s.createdAt).toLocaleString()} · {s.tableCount} table{s.tableCount !== 1 ? 's' : ''} · {s.rowCount} row{s.rowCount !== 1 ? 's' : ''}
                    {s.viewCount > 0 && ` · ${s.viewCount} view${s.viewCount !== 1 ? 's' : ''}`}
                    {s.chartCount > 0 && ` · ${s.chartCount} chart${s.chartCount !== 1 ? 's' : ''}`}
                  </div>
                </div>
                <span style={{ display: 'flex', gap: 4, whiteSpace: 'nowrap', flexShrink: 0, marginLeft: 12 }}>
                  <button className="btn-secondary btn-sm" onClick={() => { void doPreview(s.id); }}>Preview</button>
                  <button className="btn-secondary btn-sm" onClick={() => { void doRestore(s.id); }} disabled={restoring === s.id}>
                    {restoring === s.id ? 'Restoring…' : 'Restore'}
                  </button>
                  <button className="btn-ghost btn-sm" onClick={() => { void doDelete(s.id); }}>Delete</button>
                </span>
              </div>
            ))}
          </div>
        )}
          </div>
        </div>

        {/* ── Restored Tables ── */}
        {restoredTables.length > 0 && (
          <div style={{ marginBottom: 16, padding: '12px 16px', background: 'var(--color-surface-2)', borderRadius: 8 }}>
            <label className="app-dialog-label" style={{ marginBottom: 0 }}>Restored Tables</label>
            <div style={{ display: 'flex', flexDirection: 'column', gap: 8, marginTop: 8 }}>
              {restoredTables.map(name => {
                const originalName = name.match(RESTORED_TABLE_NAME)?.[1] ?? name;
                return (
                  <div key={name} style={{
                    display: 'flex', alignItems: 'center', justifyContent: 'space-between',
                    padding: '10px 14px', borderRadius: 8,
                    border: '1px solid var(--color-border)',
                    background: 'var(--color-surface)',
                  }}>
                    <div style={{ flex: 1, minWidth: 0 }}>
                      <div style={{ fontWeight: 600, fontSize: 14 }}>{name}</div>
                      <div className="text-text-muted" style={{ fontSize: 12 }}>
                        Replaces &ldquo;{originalName}&rdquo;
                      </div>
                    </div>
                    <button className="btn-primary btn-sm" style={{ marginLeft: 12, whiteSpace: 'nowrap', flexShrink: 0 }}
                      onClick={async () => {
                        try {
                          await api.swapRestoredTable(bookId, name);
                          onTableRestored();
                          setRestoredTables(prev => prev.filter(n => n !== name));
                        } catch (err) {
                          void alertDialog(`Use This Version failed: ${err instanceof Error ? err.message : String(err)}`);
                        }
                      }}>
                      Use This Version
                    </button>
                  </div>
                );
              })}
            </div>
          </div>
        )}

        {/* ── Restore ── */}
        <div style={{ marginBottom: 16, padding: '12px 16px', background: 'var(--color-surface-2)', borderRadius: 8 }}>
          <label className="app-dialog-label" style={{ marginBottom: 0 }}>Restore</label>
          <div style={{ marginTop: 8 }}>
            <div style={{
              display: 'flex', alignItems: 'center', justifyContent: 'space-between',
              padding: '10px 14px', borderRadius: 8,
              border: '1px solid var(--color-border)',
              background: 'var(--color-surface)',
            }}>
              <div style={{ flex: 1, minWidth: 0 }}>
                <div style={{ fontWeight: 600, fontSize: 14, marginBottom: 3 }}>
                  Restore from File
                </div>
                <div className="text-text-muted" style={{ fontSize: 12 }}>
                  Upload a previously exported JSON backup to create a new book.
                </div>
              </div>
              <button className="btn-secondary btn-sm" onClick={doRestoreFile} style={{ marginLeft: 12, whiteSpace: 'nowrap', flexShrink: 0 }}>
                Restore…
              </button>
            </div>
          </div>
        </div>

        {/* ── Schedule ── */}
        <div style={{ marginBottom: 16, padding: '12px 16px', background: 'var(--color-surface-2)', borderRadius: 8 }}>
          <label className="app-dialog-label" style={{ marginBottom: 0 }}>Auto-Snapshot Schedule</label>
          {scheduleLoading ? <div className="book-settings-note">Loading…</div> : (
            <div style={{ marginTop: 8 }}>
              <div style={{
                padding: '10px 14px', borderRadius: 8,
                border: '1px solid var(--color-border)',
                background: 'var(--color-surface)',
              }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: 12, flexWrap: 'wrap' }}>
                  <label style={{ display: 'flex', alignItems: 'center', gap: 6, fontSize: 14, fontWeight: 600, cursor: 'pointer' }}>
                    <input type="checkbox" checked={schedule.enabled}
                      onChange={e => { void saveSchedule({ enabled: e.target.checked }); }} disabled={scheduleSaving} />
                    Enabled
                  </label>
                  {scheduleSaving && <span className="book-settings-note">Saving…</span>}
                </div>
                <div style={{ display: 'flex', alignItems: 'center', gap: 8, marginTop: 8, flexWrap: 'wrap' }}>
                  <label className="app-dialog-label" style={{ marginBottom: 0, fontSize: 13 }}>Every</label>
                  <input className="app-dialog-input" type="number" min={1} max={365} value={schedule.intervalDays}
                    onChange={e => setSchedule({ ...schedule, intervalDays: Math.max(1, Math.min(365, Number(e.target.value) || 1)) })}
                    onBlur={() => { void saveSchedule({ intervalDays: schedule.intervalDays }); }}
                    style={{ width: 60, marginBottom: 0 }} />
                  <span className="text-text-muted" style={{ fontSize: 12 }}>days</span>
                </div>
                <div className="book-settings-note" style={{ marginTop: 6 }}>
                  {schedule.enabled ? `Next: ${nextRunLabel}` : 'Enable to auto-create snapshots.'}<br />
                  Retention: last 30 daily, 12 monthly, annual unlimited.
                </div>
              </div>
            </div>
          )}
        </div>

        {/* Preview Modal (nested) */}
        {previewId && (
          <div className="app-dialog-overlay" onClick={() => { setPreviewId(null); setPreviewData(null); }} style={{ zIndex: 10 }}>
            <div className="app-dialog preview-dialog" onClick={e => e.stopPropagation()}>
              <button className="app-dialog-close" onClick={() => { setPreviewId(null); setPreviewData(null); }}>×</button>
              <h3 style={{ margin: '0 0 12px 0' }}>Snapshot Preview</h3>
              {previewLoading && <div className="book-settings-note">Loading…</div>}
              {previewData && (
                <div>
                  <div className="text-text-muted" style={{ marginBottom: 12, fontSize: 13 }}>
                    {previewData.label || 'Unnamed'} · {new Date(previewData.createdAt).toLocaleString()}
                  </div>
                  {previewData.data.tables.map(t => (
                    <div key={t.name} className="preview-table-card">
                      <div className="preview-table-header">
                        <div className="preview-table-info" onClick={() => setExpandedTable(expandedTable === t.name ? null : t.name)}>
                          <strong style={{ display: 'block', marginBottom: 3 }}>{t.name}</strong>
                          <span className="text-text-muted" style={{ fontSize: 12 }}>
                            {t.rows.length} row{t.rows.length !== 1 ? 's' : ''}
                            {t.schema && ` · ${t.schema.columns.length} column${t.schema.columns.length !== 1 ? 's' : ''}`}
                          </span>
                          <button className="btn-ghost btn-sm" style={{ marginLeft: 6, padding: '0 4px', fontSize: 10, lineHeight: 1 }}
                            tabIndex={-1} aria-hidden="true">
                            {expandedTable === t.name ? '▲' : '▼'}
                          </button>
                        </div>
                        <div className="preview-table-actions">
                          <button className="btn-secondary btn-sm"
                            onClick={() => { void doRestoreTable(previewId!, t.name); }}
                            disabled={restoringTable === `${previewId}:${t.name}`}>
                            {restoringTable === `${previewId}:${t.name}` ? 'Restoring…' : 'Restore'}
                          </button>
                          <button className="btn-secondary btn-sm"
                            onClick={() => { void doRestoreTable(previewId!, t.name, true); }}
                            disabled={restoringTable === `${previewId}:${t.name}`}
                            title="Use this restored version and keep the current table as an archive.">
                            {restoringTable === `${previewId}:${t.name}` ? 'Restoring…' : 'Replace'}
                          </button>
                        </div>
                      </div>
                      {t.schema && (
                        <div className="preview-table-schema">
                          {t.schema.columns.map(c => c.name).join(', ')}
                        </div>
                      )}
                      {expandedTable === t.name && (
                        <div className="book-settings-note" style={{ marginTop: 6, fontSize: 12 }}>
                          Tip: Restore first to inspect, then Replace to swap it in.
                        </div>
                      )}
                      {/* Expanded row view */}
                      {expandedTable === t.name && t.rows.length > 0 && (() => {
                        const colKeys = Object.keys(t.rows[0]).filter(k => k !== '_resolved');
                        const colDefs: ColDef[] = colKeys.map(k => ({
                          field: k,
                          headerName: k === '_rowId' ? 'ID' : k,
                          width: k === '_rowId' ? 220 : 130,
                          suppressSizeToFit: false,
                          wrapHeaderText: false,
                          headerTooltip: k,
                        }));
                        return (
                          <div className="preview-grid-wrapper">
                            <AgGridReact
                              theme={previewGridTheme}
                              modules={[AllCommunityModule]}
                              rowData={t.rows}
                              columnDefs={colDefs}
                              defaultColDef={sharedDefaultColDef}
                              suppressMovableColumns={true}
                              pagination={true}
                              paginationPageSize={50}
                              domLayout="normal"
                            />
                          </div>
                        );
                      })()}
                    </div>
                  ))}
                  {!!previewData.data.views?.length && (
                    <div style={{ marginTop: 12, fontSize: 13 }}>
                      <strong>Views:</strong> {previewData.data.views.map(v => `${v.name} (${v.viewType})`).join(', ')}
                    </div>
                  )}
                  {!!previewData.data.charts?.length && (
                    <div style={{ marginTop: 4, fontSize: 13 }}>
                      <strong>Charts:</strong> {previewData.data.charts.map(c => c.name).join(', ')}
                    </div>
                  )}
                  {!!previewData.data.reports?.length && (
                    <div style={{ marginTop: 4, fontSize: 13 }}>
                      <strong>Reports:</strong> {previewData.data.reports.map(report => report.name).join(', ')}
                    </div>
                  )}
                </div>
              )}
            </div>
          </div>
        )}
      </div>
    </div>
  );
};

const BookSettingsPage: React.FC<{ state: UseAppStateReturn; createMode?: boolean }> = ({ state, createMode = false }) => {
  const { bookId } = useParams<{ bookId: string }>();
  const navigate = useNavigate();
  const { returnTo: returnToBook, replaceWith } = useReturnTo(bookHome(bookId));
  const confirm = useConfirm();
  const currentBook = createMode ? undefined : state.books.find(book => book.name === bookId);

  const [name, setName] = useState(currentBook?.name ?? '');
  const [shareEmail, setShareEmail] = useState('');
  const [shareRole, setShareRole] = useState<'editor' | 'viewer'>('editor');
  const [members, setMembers] = useState<BookMember[]>([]);
  const [invites, setInvites] = useState<BookInvite[]>([]);
  const [status, setStatus] = useState<string | null>(null);
  const [backupOpen, setBackupOpen] = useState(false);

  // Load members when viewing existing book
  useEffect(() => {
    if (createMode || !currentBook) return;
    let current = true;
    api.listMembers(currentBook.id).then(data => {
      if (!current) return;
      setMembers(data.members);
      setInvites(data.invites);
    }).catch(() => {});
    return () => { current = false; };
  }, [createMode, currentBook]);

  if (!createMode && !currentBook) {
    return (
      <div className="book-settings-page">
        <div className="book-settings-card">
          <h2>Book not found</h2>
          <button className="btn-secondary" onClick={() => navigate('/', { replace: true })}>Go Home</button>
        </div>
      </div>
    );
  }

  const saveName = async () => {
    const trimmed = name.trim();
    if (!trimmed) {
      setStatus('Book name cannot be empty.');
      return;
    }
    if (createMode) {
      const createdId = await state.createBook(trimmed);
      if (!createdId) {
        setStatus('Failed to create book.');
        return;
      }
      replaceWith(withBook(trimmed, '/settings'));
      return;
    }

    if (!currentBook) {
      setStatus('Book not found.');
      return;
    }

    if (trimmed === currentBook.name) return;
    try {
      await state.renameBook(currentBook.id, trimmed);
      replaceWith(withBook(trimmed, '/settings'));
    } catch (error) {
      setStatus(error instanceof Error ? error.message : 'Failed to rename book.');
    }
  };

  const doShare = async () => {
    if (createMode || !currentBook) {
      setStatus('Create the book first to enable sharing.');
      return;
    }
    if (!state.user) {
      setStatus('Sign in to share this book.');
      return;
    }
    if (!shareEmail.trim()) {
      setStatus('Enter an email address to share.');
      return;
    }
    try {
      const result = await api.addMember(currentBook.id, shareEmail.trim(), shareRole);
      if (result.invited) {
        const link = `${window.location.origin}/#/invite/${currentBook.id}`;
        void navigator.clipboard.writeText(link);
        setStatus(`Invited ${shareEmail.trim()} as ${shareRole}. Invite link copied to clipboard.`);
      } else {
        setStatus(`Added ${shareEmail.trim()} as ${shareRole}.`);
      }
      setShareEmail('');
      // Refresh member + invite list
      const updated = await api.listMembers(currentBook.id);
      setMembers(updated.members);
      setInvites(updated.invites);
    } catch (err) {
      const message = err instanceof Error ? err.message : 'Failed to add member.';
      setStatus(message);
    }
  };

  const changeRole = async (email: string, newRole: string) => {
    if (!currentBook) return;
    try {
      await api.addMember(currentBook.id, email, newRole);
      const updated = await api.listMembers(currentBook.id);
      setMembers(updated.members);
      setInvites(updated.invites);
    } catch (err) {
      const message = err instanceof Error ? err.message : 'Failed to change role.';
      setStatus(message);
    }
  };

  const removeMember = async (userId: string) => {
    if (!currentBook) return;
    try {
      await api.removeMember(currentBook.id, userId);
      setMembers(prev => prev.filter(m => m.userId !== userId));
      setStatus('Member removed.');
    } catch (err) {
      const message = err instanceof Error ? err.message : 'Failed to remove member.';
      setStatus(message);
    }
  };

  const cancelInvite = async (email: string) => {
    if (!currentBook) return;
    try {
      await api.cancelInvite(currentBook.id, email);
      setInvites(prev => prev.filter(i => i.email !== email));
      setStatus('Invitation cancelled.');
    } catch (err) {
      const message = err instanceof Error ? err.message : 'Failed to cancel invitation.';
      setStatus(message);
    }
  };

  const copyInviteLink = (bookId: string) => {
    const link = `${window.location.origin}/#/invite/${bookId}`;
    void navigator.clipboard.writeText(link);
    setStatus('Invite link copied to clipboard.');
  };

  const doDelete = async () => {
    if (createMode || !currentBook) return;
    const confirmed = await confirm(`Delete book "${currentBook.name}"? This cannot be undone.`, 'Delete Book');
    if (!confirmed) return;
    await state.deleteBook(currentBook.id);
    replaceWith('/');
  };

  const isOwner = !createMode && currentBook?.role === 'owner';

  return (
    <div className="book-settings-page">
      <div className="book-settings-card">
        <div className="book-settings-header">
          <h2>{createMode ? 'New Book' : 'Book Settings'}</h2>
          <button className="btn-secondary btn-sm" onClick={returnToBook}>
            ← Back to Book
          </button>
        </div>

        {(createMode || isOwner) && (
        <div className="book-settings-section">
          <label className="book-settings-label">Book Name</label>
          <div className="book-settings-row">
            <input
              className="edit-table-input"
              type="text"
              value={name}
              onChange={(e) => setName(e.target.value)}
              placeholder="Book name"
            />
            <button className="btn-primary" onClick={() => { void saveName(); }}>
              {createMode ? 'Create Book' : 'Save Name'}
            </button>
          </div>
        </div>
        )}

        <div className="book-settings-section">
          <label className="book-settings-label">Members</label>
          <div className="members-list">
            {members.map(m => (
              <div key={m.userId} className="member-row">
                <span className="member-name">{m.name || m.email}</span>
                <span className="member-role">
                  {m.role === 'owner' ? (
                    <span className="text-text-muted">owner</span>
                  ) : isOwner ? (
                    <select
                      className="workbook-toolbar-select"
                      value={m.role}
                      onChange={(e) => { void changeRole(m.email, e.target.value); }}
                      style={{ fontSize: 12, padding: '2px 4px' }}
                    >
                      <option value="editor">Editor</option>
                      <option value="viewer">Viewer</option>
                    </select>
                  ) : (
                    <span className="text-text-muted">{m.role}</span>
                  )}
                </span>
                <span className="member-actions">
                  {m.role !== 'owner' && isOwner && (
                    <button className="btn-ghost btn-sm" onClick={() => { void removeMember(m.userId); }}>Remove</button>
                  )}
                </span>
              </div>
            ))}
            {isOwner && invites.map(inv => (
              <div key={inv.email} className="member-row">
                <span className="member-name">{inv.email} <span className="text-text-muted">(invited)</span></span>
                <span className="member-role">
                  <select
                    className="workbook-toolbar-select"
                    value={inv.role}
                    onChange={(e) => { void changeRole(inv.email, e.target.value); }}
                    style={{ fontSize: 12, padding: '2px 4px' }}
                  >
                    <option value="editor">Editor</option>
                    <option value="viewer">Viewer</option>
                  </select>
                </span>
                <span className="member-actions">
                  <button className="btn-ghost btn-sm" onClick={() => currentBook && copyInviteLink(currentBook.id)}>Copy Link</button>
                  <button className="btn-ghost btn-sm" onClick={() => { void cancelInvite(inv.email); }}>Cancel</button>
                </span>
              </div>
            ))}
            {(createMode || isOwner) && (
            <div className="member-row member-add-row">
              <input
                className="edit-table-input"
                type="email"
                value={shareEmail}
                onChange={(e) => setShareEmail(e.target.value)}
                placeholder="user@example.com"
                disabled={!state.user || createMode}
              />
              <span className="member-role">
                <select
                  className="workbook-toolbar-select"
                  value={shareRole}
                  onChange={(e) => setShareRole(e.target.value as 'editor' | 'viewer')}
                  disabled={!state.user || createMode}
                >
                  <option value="editor">Editor</option>
                  <option value="viewer">Viewer</option>
                </select>
              </span>
              <span className="member-actions">
                <button className="btn-secondary" onClick={() => { void doShare(); }} disabled={!state.user || createMode}>
                  Add Member
                </button>
              </span>
            </div>
            )}
          </div>
          {createMode && <div className="book-settings-note">Create this book first, then add members.</div>}
          {!createMode && !state.user && <div className="book-settings-note">Sign in to manage members.</div>}
        </div>

        {!createMode && state.sortedSheets.length > 0 && (
          <div className="book-settings-section">
            <label className="book-settings-label">Sheet Order</label>
            <SheetOrderGrid
              sheets={state.sortedSheets}
              getViewSheet={state.getViewSheet}
              viewSheetIds={state.viewSheetIds}
              reportSheets={state.reportSheets}
              onReorderAll={state.reorderAllSheetsTo}
            />
          </div>
        )}

        {!createMode && currentBook && (
          <div className="book-settings-section">
            <label className="book-settings-label">Backups</label>
            <div className="book-settings-row">
              <button className="btn-secondary" onClick={() => setBackupOpen(true)}>
                Manage Backups
              </button>
            </div>
            {backupOpen && (
              <BackupModal
                bookId={currentBook.id}
                onRestored={(newBookName) => {
                  setBackupOpen(false);
                  void state.refreshBooks().then(() => {
                    navigate(`/book/${encodeURIComponent(newBookName)}`);
                  });
                }}
                onTableRestored={state.reloadBookData}
                onClose={() => setBackupOpen(false)}
              />
            )}
          </div>
        )}

        {!createMode && currentBook && isOwner && (
          <div className="book-settings-section">
            <label className="book-settings-label">Danger Zone</label>
            <div className="book-settings-row">
              <button className="btn-danger" onClick={() => { void doDelete(); }}>
                Delete Book
              </button>
            </div>
          </div>
        )}

        {status && <div className="edit-table-notice edit-table-notice-info">{status}</div>}
      </div>
    </div>
  );
};

// --- Invite Accept Page ---
const InviteAcceptPage: React.FC<{ state: ReturnType<typeof useAppState> }> = ({ state }) => {
  const { bookId } = useParams<{ bookId: string }>();
  const navigate = useNavigate();
  const [info, setInfo] = useState<{ bookName: string; status: string; role?: string } | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [accepting, setAccepting] = useState(false);

  useEffect(() => {
    if (!bookId) return;
    api.getInviteStatus(bookId).then(setInfo).catch(() => setError('Failed to load invitation.'));
  }, [bookId]);

  useEffect(() => {
    if (!info) return;
    if (info.status === 'already-member') {
      navigate(`/book/${encodeURIComponent(info.bookName)}`, { replace: true });
    }
  }, [info, navigate]);

  const doAccept = async () => {
    if (!bookId || !info) return;
    setAccepting(true);
    try {
      await api.acceptInvite(bookId);
      // Refresh books list then navigate
      await state.refreshBooks();
      navigate(`/book/${encodeURIComponent(info.bookName)}`, { replace: true });
    } catch {
      setError('Failed to accept invitation.');
      setAccepting(false);
    }
  };

  if (error) {
    return (
      <div className="book-settings-page">
        <div className="book-settings-card">
          <h2>Invitation</h2>
          <p>{error}</p>
          <button className="btn-secondary" onClick={() => navigate('/')}>Go Home</button>
        </div>
      </div>
    );
  }

  if (!info) {
    return (
      <div className="book-settings-page">
        <div className="book-settings-card">
          <h2>Loading invitation…</h2>
        </div>
      </div>
    );
  }

  return (
    <div className="book-settings-page">
      <div className="book-settings-card">
        <h2>You&apos;re invited to join &ldquo;{info.bookName}&rdquo;</h2>
        {info.status === 'sign-in-required' && (
          <>
            <p>Sign in with Google to accept this invitation.</p>
            <button className="btn-primary" onClick={() => state.signIn()}>Sign in with Google</button>
          </>
        )}
        {info.status === 'pending' && (
          <>
            <p>You&apos;ve been invited as <strong>{info.role}</strong>.</p>
            <button className="btn-primary" onClick={() => { void doAccept(); }} disabled={accepting}>
              {accepting ? 'Joining…' : 'Accept Invitation'}
            </button>
          </>
        )}
        {info.status === 'no-invite' && (
          <>
            <p>No pending invitation found for {state.user?.email}. The book owner needs to invite your email address first.</p>
            <button className="btn-secondary" onClick={() => navigate('/')}>Go Home</button>
          </>
        )}
      </div>
    </div>
  );
};

// --- Main App Shell ---
const App: React.FC = () => {
  const state = useAppState();
  const gridExportRef = useRef<GridExportHandle>(null);
  const [sidebarCollapsed, setSidebarCollapsed] = useState(true);
  const [tabOrderOpen, setTabOrderOpen] = useState(false);
  const location = useLocation();
  const route = useMatches().at(-1)!;
  const { bookId, tableId, viewId, chartId, reportId } = route.params;
  const headerBookId = route.id === 'invite' ? undefined : bookId;
  const navigate = useNavigate();
  const [searchParams, setSearchParams] = useSearchParams();
  const confirm = useConfirm();
  const alertDialog = useAlert();

  // Sync AG Grid dark mode with system preference
  useEffect(() => {
    const mq = window.matchMedia('(prefers-color-scheme: dark)');
    const apply = () => {
      document.documentElement.setAttribute('data-ag-theme-mode', mq.matches ? 'dark' : 'light');
    };
    apply();
    mq.addEventListener('change', apply);
    return () => mq.removeEventListener('change', apply);
  }, []);

  // After login, redirect back to the page the user was on (e.g. invite page)
  useEffect(() => {
    if (!state.user) return;
    const redirect = localStorage.getItem('sheetable-post-login-redirect');
    if (redirect) {
      localStorage.removeItem('sheetable-post-login-redirect');
      const path = redirect.replace(/^#/, '');
      if (path && path !== '/' && path !== `${location.pathname}${location.search}${location.hash}`) {
        navigate(path, { replace: true });
      }
    }
  }, [state.user]); // eslint-disable-line react-hooks/exhaustive-deps

  // Keyboard shortcut: Ctrl+S / Cmd+S to prevent default
  useEffect(() => {
    const handler = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key === 's') {
        e.preventDefault();
      }
    };
    window.addEventListener('keydown', handler);
    return () => window.removeEventListener('keydown', handler);
  }, []);

  // The URL selects the book after navigation has been accepted.
  const routeBookId = state.books.find(book => book.name === headerBookId)?.id;
  const { activeBookId, switchBook } = state;
  useEffect(() => {
    if (routeBookId && routeBookId !== activeBookId) void switchBook(routeBookId);
  }, [routeBookId, activeBookId, switchBook]);

  const isOnSheetRoute = route.handle === 'sheet';
  const headerTableId = route.id === 'table' ? tableId : undefined;
  const isTableView = !!headerTableId && !!state.getSchema(headerTableId);
  const headerViewId = viewId;
  const headerView = viewId ? state.getViewSheet(viewId) : undefined;
  const headerViewTableId = headerView?.tableName;
  const isCalendarView = headerView?.viewType === 'calendar' && state.getSchema(headerView.tableName)?.columns
    .some(column => column.type === 'date' || column.type === 'datetime');
  const headerChartId = chartId;
  const isChartView = !!chartId && !!state.getChartSheet(chartId);
  const headerReportName = state.reportSheets.find(report => report.id === reportId)?.name;
  const showSignIn = !state.user && route.id !== 'invite';

  // Update document title based on current sheet
  useEffect(() => {
    const sheetName = headerTableId ?? headerChartId ?? headerViewId ?? headerReportName;
    if (showSignIn) {
      document.title = 'Sheetable';
    } else if (sheetName && headerBookId) {
      document.title = `${sheetName} — ${headerBookId}`;
    } else if (headerBookId) {
      document.title = headerBookId;
    } else {
      document.title = 'Sheetable';
    }
  }, [showSignIn, headerTableId, headerChartId, headerViewId, headerReportName, headerBookId]);

  const bookIsReady = !state.booksLoading && state.bookReady && (!headerBookId || state.activeBookName === headerBookId);
  const canEdit = bookIsReady
    && (state.activeBookRole === 'owner' || state.activeBookRole === 'editor');

  const showAlert = useAlert();
  const runUndo = () => {
    const errors = state.undo();
    if (errors.length > 0) {
      void showAlert(errors[0].message, 'Undo Failed');
    }
  };

  const exportTableCsv = async (tableId: string) => {
    if (!state.bookReady || (headerBookId && headerBookId !== state.activeBookName)) return;
    try {
      await state.loadRows([tableId]);
    } catch (error) {
      void showAlert(error instanceof Error ? error.message : 'Failed to load rows for export');
      return;
    }
    const schema = state.getSchema(tableId);
    const rows = state.getRows(tableId);
    if (!schema) return;
    downloadCsv(rowsToCSV(schema, rows), `${tableId}.csv`);
  };

  if (showSignIn) {
    const account = state.rememberedAccount;
    return (
      <div className="app">
        <main className="empty-state-main guest-sign-in">
          {state.isLoading ? (
            <p role="status">Loading…</p>
          ) : (
            <>
              <h1>Welcome to Sheetable</h1>
              {account ? (
                <>
                  <button type="button" className="btn-primary" onClick={() => state.signIn(account.id)}>
                    Continue as {account.email}
                  </button>
                  <button type="button" className="btn-ghost" onClick={() => state.signIn()}>
                    Use another Google account
                  </button>
                </>
              ) : (
                <button type="button" className="btn-primary" onClick={() => state.signIn()}>Sign in with Google</button>
              )}
            </>
          )}
        </main>
      </div>
    );
  }

  return (
    <div className="app">
      <TabOrderModal open={tabOrderOpen} onClose={() => setTabOrderOpen(false)} state={state} />
      {/* Top bar */}
      <header className="app-header">
        <div className="header-left">
          <button
            className="book-sidebar-toggle"
            onClick={() => setSidebarCollapsed(c => !c)}
            title={sidebarCollapsed ? 'Show books' : 'Hide books'}
            aria-label={sidebarCollapsed ? 'Show books' : 'Hide books'}
          >
            ☰
          </button>
          <Link to="/" className="app-title-link">
            <h1 className="app-title">Sheetable</h1>
          </Link>
          {headerBookId && (
            <Link to={withBook(headerBookId, '/settings')} state={route.id === 'book-settings' ? location.state : flowState(location)} className="header-book-name" title={headerBookId}>
              {headerBookId}
            </Link>
          )}
          {state.activeBookRole && state.activeBookRole !== 'owner' && (
            <span className="header-role-badge">{state.activeBookRole}</span>
          )}
        </div>
        {isOnSheetRoute && bookIsReady && (state.sortedSheets.length > 0 || canEdit) && (
          <div className="header-tabs">
            {visibleSheets(state).map(sheet => {
              const to = sheetPath(headerBookId, sheet);
              const label = sheet.type === 'report'
                ? state.reportSheets.find(report => report.id === sheet.name)?.name
                : sheet.name;
              if (!label) return null;
              return (
                <NavLink
                  key={`${sheet.type}-${sheet.name}`}
                  className={sheet.type === 'table' ? 'table-tab' : `table-tab ${sheet.type}-tab`}
                  to={to}
                  caseSensitive
                  end={sheet.type !== 'table'}
                  state={location.pathname === to && !location.search ? location.state : undefined}
                >
                  {label}
                </NavLink>
              );
            })}
            {state.isLoading ? (
              <span className="table-tab add-tab disabled" title="Loading…" style={{ opacity: 0.5, cursor: 'default' }}>
                <span className="drive-status-dot connecting" style={{ position: 'static', border: 'none' }} />
              </span>
            ) : canEdit ? (
              <AddSheetMenu state={state} bookId={headerBookId} onOpenReorderTabs={() => setTabOrderOpen(true)} />
            ) : null}
          </div>
        )}
        <div className="header-right">
          {isChartView && canEdit && (() => {
            const editLayout = searchParams.get('editLayout') === '1';
            const handleAddChart = () => setSearchParams(prev => { const n = new URLSearchParams(prev); n.set('addChart', '1'); return n; }, { replace: true });
            const handleDeleteSheet = async () => {
              if (!headerChartId) return;
              const ok = await confirm(`Delete chart sheet "${headerChartId}"?`, 'Delete');
              if (!ok) return;
              await state.deleteChartSheet(headerChartId);
              navigate(bookHome(headerBookId), { replace: true });
            };
            return (
              <div className="header-actions">
                {editLayout && (
                  <button className="header-action-btn" style={{ color: 'var(--color-danger)' }} onClick={() => { void handleDeleteSheet(); }} title="Delete sheet">Delete sheet</button>
                )}
                {editLayout && state.tableIds.length > 0 && (
                  <button className="btn-primary btn-sm" onClick={handleAddChart}>+ Add chart</button>
                )}
                <ChartLayoutToggle />
              </div>
            );
          })()}
          {bookIsReady && headerViewId && headerViewTableId && (
            <div className="header-actions">
              {canEdit && (
                <>
                  <button
                    className="header-action-btn"
                    onClick={runUndo}
                    disabled={!state.canUndo}
                    title="Undo (Ctrl/Cmd+Z)"
                  >
                    <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" style={{display:'block',margin:'0 auto'}}>
                      <path d="M3 12h13a5 5 0 1 1 0 10h-1" />
                      <polyline points="8 17 3 12 8 7" />
                    </svg>
                  </button>
                  <ImportMenu bookId={headerBookId} tableId={headerViewTableId} />
                </>
              )}
              {isCalendarView ? (
                <button
                  className="header-action-btn"
                  onClick={() => void exportTableCsv(headerViewTableId)}
                  title="Export as CSV"
                >
                  <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M21 15v4a2 2 0 01-2 2H5a2 2 0 01-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/></svg>
                  <span className="header-action-label">Export</span>
                </button>
              ) : (
                <GridExportButton key={location.pathname} grid={gridExportRef} tableName={headerViewTableId} />
              )}
              {canEdit && (
                <Link
                  className="header-action-btn"
                  to={withBook(headerBookId, `/view/${encodeURIComponent(headerViewId)}?configure=1`)}
                  state={{ ...location.state, ...flowState(location) }}
                  title="Configure view"
                >
                  <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M11 4H4a2 2 0 00-2 2v14a2 2 0 002 2h14a2 2 0 002-2v-7"/><path d="M18.5 2.5a2.121 2.121 0 013 3L12 15l-4 1 1-4 9.5-9.5z"/></svg>
                  <span className="header-action-label">Edit</span>
                </Link>
              )}
            </div>
          )}
          {bookIsReady && isTableView && headerTableId && (
            <div className="header-actions">
              {canEdit && (
                <>
                  <button
                    className="header-action-btn"
                    onClick={runUndo}
                    disabled={!state.canUndo}
                    title="Undo (Ctrl/Cmd+Z)"
                  >
                    <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" style={{display:'block',margin:'0 auto'}}>
                      <path d="M3 12h13a5 5 0 1 1 0 10h-1" />
                      <polyline points="8 17 3 12 8 7" />
                    </svg>
                  </button>
                  <ImportMenu bookId={headerBookId} tableId={headerTableId} />
                </>
              )}
              <GridExportButton key={location.pathname} grid={gridExportRef} tableName={headerTableId} />
              {canEdit && RESTORED_TABLE_NAME.test(headerTableId) && (
                <button
                  className="header-action-btn"
                  onClick={() => {
                    void (async () => {
                      try {
                        const result = await api.swapRestoredTable(state.activeBookId!, headerTableId);
                        state.reloadBookData();
                        navigate(withBook(headerBookId, `/table/${encodeURIComponent(result.newName)}`), { replace: true });
                      } catch (err) {
                        void alertDialog(`Use This Version failed: ${err instanceof Error ? err.message : String(err)}`);
                      }
                    })();
                  }}
                  title="Use this restored version and keep the current table as an archive"
                >
                  <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><polyline points="17 1 21 5 17 9"/><path d="M3 11V9a4 4 0 014-4h14"/><polyline points="7 23 3 19 7 15"/><path d="M21 13v2a4 4 0 01-4 4H3"/></svg>
                  <span className="header-action-label">Replace Original</span>
                </button>
              )}
              {canEdit && (
                <Link
                  className="header-action-btn"
                  to={withBook(headerBookId, `/table/${encodeURIComponent(headerTableId)}/edit`)}
                  state={flowState(location)}
                  title="Edit table schema"
                >
                  <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M11 4H4a2 2 0 00-2 2v14a2 2 0 002 2h14a2 2 0 002-2v-7"/><path d="M18.5 2.5a2.121 2.121 0 013 3L12 15l-4 1 1-4 9.5-9.5z"/></svg>
                  <span className="header-action-label">Edit</span>
                </Link>
              )}
            </div>
          )}
          <UserButton state={state} />
        </div>
      </header>

      <div className="app-shell">
        {!sidebarCollapsed && (
          <>
            <div className="sidebar-overlay" onClick={() => setSidebarCollapsed(true)} />
            <BookSidebar state={state} routeBook={headerBookId} onMinimize={() => setSidebarCollapsed(true)} />
          </>
        )}
        <div className="app-main">
          <Suspense fallback={<div className="empty-state-main" role="status">Loading sheet…</div>}>
            <Outlet context={{ state, gridExportRef } satisfies WorkbookContext} />
          </Suspense>
        </div>
      </div>
    </div>
  );
};

const WorkbookPage = ({ component: Component, rows, legacy }: {
  component: React.ComponentType<WorkbookContext>;
  rows?: 'table' | 'view' | 'all';
  legacy?: boolean;
}) => {
  const context = useOutletContext<WorkbookContext>();
  const { state } = context;
  const { tableId } = useParams();
  const location = useLocation();
  if (legacy && state.activeBookName) {
    const { pathname, search, hash } = location;
    return <Navigate to={{ pathname: withBook(state.activeBookName, pathname), search, hash }} state={location.state} replace />;
  }
  return <SheetRoute rows={rows} state={state}><Component key={tableId} {...context} /></SheetRoute>;
};

const SettingsRoute = ({ createMode }: { createMode?: boolean }) => {
  const { state } = useOutletContext<WorkbookContext>();
  const { bookId } = useParams();
  if (!createMode && state.booksLoading) return <div className="empty-state-main" role="status">Loading books…</div>;
  return <BookSettingsPage key={bookId ?? 'create'} createMode={createMode} state={state} />;
};

const InviteRoute = () => <InviteAcceptPage state={useOutletContext<WorkbookContext>().state} />;

export { App, WorkbookPage, HomePage, InviteRoute, SettingsRoute, EditTablePage, TableViewPage, ImportPage, ChartSheetPage, ReportSheetPage, ViewSheetPage };
