import React, { useState, useCallback, useMemo, useRef, useEffect, useLayoutEffect, useImperativeHandle } from 'react';
import type { TableSchema, Row, ValidationError, CellEdit } from './types';
import { INTERNAL_ROW_ID } from './types';
import { log } from './DebugLogger';
import { useConfirm } from './DialogProvider';
import { AgGridReact } from 'ag-grid-react';
import { AllCommunityModule, themeQuartz } from 'ag-grid-community';
import type { ColDef, GetRowIdParams, ValueSetterParams, RowClassParams, SelectionChangedEvent, PostSortRowsParams, FilterChangedEvent, ColumnResizedEvent, FirstDataRenderedEvent, CellEditingStartedEvent, CellEditingStoppedEvent, SelectionColumnDef } from 'ag-grid-community';
import { SelectionSumBar } from './SelectionSumBar';
import type { SelectionStats } from './SelectionSumBar';
import type { CustomCellRendererProps } from 'ag-grid-react';
import RefCellEditor from './RefCellEditor';
import DateCellEditor from './DateCellEditor';
import ListTagsEditor from './ListTagsEditor';
import { RefListCellEditor, resolveRefLabel } from './RefListEditor';
import { useImageListDialog } from './ImageListEditor';
import { parseListItems } from './listValue';
import { Thumb } from './Thumb';
import { ImageCellRenderer, useImageDialog } from './ImageCell';
import { normalizeTemporalString, parseTemporalUnknown, formatDateCanonical, formatDateTimeCanonical } from './dateFormat';
import { sharedDefaultColDef } from './gridDefaults';
import { parseClipboardText } from './csv';
import { getColumnDisplayFormat } from './columnDisplayFormat';

const DRAFT_ROW_ID = '_draft';
const isDraftRowId = (rowId: unknown): rowId is string =>
  typeof rowId === 'string' && rowId.startsWith(DRAFT_ROW_ID);

type GridCellPosition = { rowIndex: number; colId: string };

export type GridExportScope = 'whole' | 'cells' | 'rows';

export interface GridExportHandle {
  hasSelectedRows: () => boolean;
  pickRange: (onFinish: (selected: boolean) => void) => () => void;
  getText: (scope: GridExportScope, separator: ',' | '\t') => string | undefined;
}

const ListTagsRenderer: React.FC<CustomCellRendererProps & { formatItem?: (item: string) => string }> = ({ value, formatItem }) => {
  const items = parseListItems(value ?? '');
  if (items.length === 0) return null;
  return (
    <div style={{ display: 'flex', flexWrap: 'wrap', gap: 3, alignItems: 'center', paddingTop: 2 }}>
      {items.map((item, i) => (
        <span
          key={i}
          style={{
            background: 'color-mix(in srgb, var(--color-primary, #4f6bed) 22%, transparent)',
            color: 'var(--color-text, #1e1e2e)',
            border: '1px solid color-mix(in srgb, var(--color-primary, #4f6bed) 45%, transparent)', borderRadius: 3,
            padding: '0 6px',
            fontSize: 11,
            lineHeight: '17px',
            display: 'inline-block',
          }}
        >
          {formatItem ? formatItem(item) : item}
        </span>
      ))}
    </div>
  );
};

const OpenRecordButton: React.FC<CustomCellRendererProps & { onOpen: (row: Row) => void }> = ({ data, onOpen }) => {
  if (!data || isDraftRowId(data[INTERNAL_ROW_ID])) return null;
  return (
    <button
      title="Open record"
      aria-label="Open record"
      onClick={(e) => { e.stopPropagation(); onOpen(data as Row); }}
      style={{ background: 'none', border: 'none', cursor: 'pointer', fontSize: 16, padding: 0, lineHeight: 1, color: 'var(--color-text-muted,#888)', width: '100%', height: '100%', display: 'flex', alignItems: 'center', justifyContent: 'center' }}
    >
      ⤢
    </button>
  );
};

function toSortableDateEpoch(value: unknown): number {
  const parsed = parseTemporalUnknown(value);
  if (!parsed) return Number.POSITIVE_INFINITY;
  const ts = parsed.getTime();
  return Number.isNaN(ts) ? Number.POSITIVE_INFINITY : ts;
}

interface SpreadsheetGridProps {
  exportRef?: React.Ref<GridExportHandle>;
  schema: TableSchema;
  rows: Row[];
  onEdit: (rowIndex: number, columnName: string, newValue: string) => ValidationError[];
  onPaste?: (edits: CellEdit[]) => Promise<ValidationError[]>;
  onInsert: (row: Row) => ValidationError[];
  onDeleteRow: (rowIndex: number) => ValidationError[] | Promise<ValidationError[]>;
  onDeleteRows: (rowIndices: number[]) => ValidationError[] | Promise<ValidationError[]>;
  onColumnWidthChange?: (columnWidths: Record<string, number>) => void;
  /** Called when the user clicks the open-record button on a row. */
  onOpenRecord?: (row: Row) => void;
  revision: number;
  bookId: string | null;
  readOnly?: boolean;
  // Reference helpers (from useAppState)
  getReferencedRow: (refTable: string, rowId: string) => Row | undefined;
  getReferenceRows: (refTable: string) => Row[];
  resolveColumnPath: (tableName: string, row: Row, path: string) => string;
  resolveCalculatedValue: (tableName: string, row: Row, columnName: string) => number;
  resolveColumnPathLabel: (tableName: string, path: string) => string;
  resolveColumnPathLeafLabel: (tableName: string, path: string) => string;
  onCreateReferenceRow?: (refTable: string, seedText: string) => Promise<string | null>;
  /** When true, the grid will not stop editing when cells lose focus (use while a create-reference modal is open) */
  keepEditorAlive?: boolean;
  /** Called whenever the cell selection changes with numeric stats, or null if nothing numeric is selected. */
  onCellSelectionStats?: (stats: SelectionStats | null) => void;
}

const gridTheme = themeQuartz.withParams({
  cellHorizontalPaddingScale: 0.5,
  headerFontSize: 12,
  fontSize: 13,
  rowHeight: 26,
  headerHeight: 28,
  columnBorder: true,
});

const selectionColumnDef: SelectionColumnDef = {
  width: 28,
  maxWidth: 28,
  minWidth: 28,
  pinned: false,
  suppressHeaderMenuButton: true,
};

export const SpreadsheetGrid: React.FC<SpreadsheetGridProps> = ({
  exportRef,
  schema,
  rows,
  onEdit,
  onPaste,
  onInsert,
  onDeleteRows,
  onColumnWidthChange,
  onOpenRecord,
  revision,
  bookId,
  readOnly,
  getReferencedRow,
  getReferenceRows,
  resolveColumnPath,
  resolveCalculatedValue,
  resolveColumnPathLabel,
  resolveColumnPathLeafLabel,
  onCreateReferenceRow,
  keepEditorAlive,
  onCellSelectionStats,
}) => {
  const [error, setError] = useState<string | null>(null);
  const [pasteStatus, setPasteStatus] = useState<'saving' | 'saved' | null>(null);
  const gridRef = useRef<AgGridReact>(null);
  const gridWrapperRef = useRef<HTMLDivElement>(null);
  const draftCounter = useRef(0);
  const draftIdCounter = useRef(0);
  const draftRowsRef = useRef(new Map<string, Row>());
  const draftSchemaRef = useRef(schema);
  const [draftIds, setDraftIds] = useState([DRAFT_ROW_ID]);
  const { openDialog, dialogElement } = useImageDialog();
  const { openListDialog, openImageViewer, listDialogElement, viewerElement } = useImageListDialog();
  const [filterActive, setFilterActive] = useState(false);
  const [displayedRowCount, setDisplayedRowCount] = useState<number | null>(null);
  const [selectedRowIds, setSelectedRowIds] = useState<Set<string>>(new Set());
  const [bulkEditCol, setBulkEditCol] = useState('');
  const [bulkEditValue, setBulkEditValue] = useState('');
  const callbacksRef = useRef({ onEdit, onInsert, onOpenRecord, onCreateReferenceRow });
  useLayoutEffect(() => {
    callbacksRef.current = { onEdit, onInsert, onOpenRecord, onCreateReferenceRow };
  }, [onEdit, onInsert, onOpenRecord, onCreateReferenceRow]);
  const commitRowEdit = useCallback((rowIndex: number, columnName: string, newValue: string) =>
    callbacksRef.current.onEdit(rowIndex, columnName, newValue), []);
  const insertDraftRow = useCallback((row: Row) => callbacksRef.current.onInsert(row), []);
  const openRecord = useCallback((row: Row) => callbacksRef.current.onOpenRecord?.(row), []);
  const createReferenceRow = useCallback((refTable: string, seedText: string) =>
    callbacksRef.current.onCreateReferenceRow?.(refTable, seedText) ?? Promise.resolve(null), []);
  const hasOpenRecordColumn = Boolean(onOpenRecord);

  const onSelectionChanged = useCallback((event: SelectionChangedEvent) => {
    const selected = event.api.getSelectedRows() as Row[];
    const ids = new Set(selected.map(r => r[INTERNAL_ROW_ID]).filter(id => !isDraftRowId(id)));
    setSelectedRowIds(ids);
  }, []);

  const [cellStats, setCellStats] = useState<SelectionStats | null>(null);

  // ── Select mode ────────────────────────────────────────────────────────────
  const [sumMode, setSumMode] = useState(false);
  const [exportMode, setExportMode] = useState<'picking' | 'ready' | null>(null);
  const [hasRange, setHasRange] = useState(false);
  const finishRangeRef = useRef<((selected: boolean) => void) | null>(null);
  const selectMode = sumMode || exportMode !== null;
  const selectModeRef = useRef(false);
  useLayoutEffect(() => { selectModeRef.current = selectMode; }, [selectMode]);

  // Current selection range stored as { minRow, maxRow, minColIdx, maxColIdx }
  const selectionRef = useRef<{ minRow: number; maxRow: number; minColIdx: number; maxColIdx: number } | null>(null);
  const selectionAnchorRef = useRef<GridCellPosition | null>(null);
  // Ordered list of column IDs (kept in sync with the grid)
  const colOrderRef = useRef<string[]>([]);

  const clearCellSelection = useCallback(() => {
    selectionAnchorRef.current = null;
    if (!selectionRef.current) return;
    selectionRef.current = null;
    setHasRange(false);
    gridRef.current?.api?.refreshCells({ force: true });
    setCellStats(null);
    onCellSelectionStats?.(null);
  }, [onCellSelectionStats]);

  useImperativeHandle(exportRef, () => ({
    hasSelectedRows: () => selectedRowIds.size > 0,
    pickRange: (onFinish) => {
      clearCellSelection();
      setSumMode(false);
      finishRangeRef.current = onFinish;
      setExportMode('picking');
      gridWrapperRef.current?.focus({ preventScroll: true });
      return () => {
        finishRangeRef.current = null;
        clearCellSelection();
        setExportMode(null);
      };
    },
    getText: (scope, separator) => {
      const api = gridRef.current?.api;
      if (!api) return;
      const range = scope === 'cells' ? selectionRef.current : null;
      if (scope === 'cells' && !range) return;
      const columns = colOrderRef.current;
      const columnKeys = range ? columns.slice(range.minColIdx, range.maxColIdx + 1) : columns;
      if (columnKeys.length === 0) return;

      let hasRows = false;
      const data = api.getDataAsCsv({
        columnKeys,
        columnSeparator: separator,
        onlySelected: scope === 'rows',
        shouldRowBeSkipped: ({ node }) => {
          if (!node.data || isDraftRowId(node.data[INTERNAL_ROW_ID]) || node.rowIndex === null) return true;
          if (range && (node.rowIndex < range.minRow || node.rowIndex > range.maxRow)) return true;
          hasRows = true;
          return false;
        },
      });
      return hasRows ? data : undefined;
    },
  }), [clearCellSelection, selectedRowIds.size]);

  // Highlight / un-highlight the cell being edited (AG Grid doesn't highlight
  // cells that use popup editors).
  const setCellHighlight = useCallback((rowIndex: number | null, colId: string | null, on: boolean) => {
    if (rowIndex === null || !colId) return;
    const gridEl = gridWrapperRef.current;
    if (!gridEl) return;
    const cell = gridEl.querySelector(
      `.ag-row[row-index="${rowIndex}"] .ag-cell[col-id="${CSS.escape(colId)}"]`,
    ) as HTMLElement | null;
    if (cell) {
      cell.classList.toggle('ag-cell-popup-editing', on);
    }
  }, []);

  const createDraftId = useCallback(() => {
    draftIdCounter.current += 1;
    return `${DRAFT_ROW_ID}_${draftIdCounter.current}`;
  }, []);

  const activateDraftRow = useCallback((activeDraftId: string) => {
    const newReserveId = createDraftId();
    setDraftIds(current => {
      if (current.includes(activeDraftId)) {
        if (current.length === 2) return current;
        if (current.length < 2) return [...current, newReserveId];
        const reserveId = [...current].reverse().find(id => id !== activeDraftId);
        return current.filter(id => id === activeDraftId || id === reserveId);
      }
      const reserveId = current[current.length - 1] ?? newReserveId;
      return [activeDraftId, reserveId];
    });
  }, [createDraftId]);

  const removeDraftRow = useCallback((draftId: string) => {
    setDraftIds(current => current.includes(draftId)
      ? current.filter(id => id !== draftId)
      : current);
  }, []);

  const onCellEditingStarted = useCallback((event: CellEditingStartedEvent) => {
    if (selectModeRef.current) {
      event.api.stopEditing(true);
      return;
    }
    const colId = event.column.getColId();
    const rowIndex = event.node.rowIndex;
    if (rowIndex !== null) {
      const rowId = String(event.node.data?.[INTERNAL_ROW_ID] ?? event.node.id ?? '');
      if (isDraftRowId(rowId)) activateDraftRow(rowId);
      // Highlight the cell (AG Grid only highlights inline editors by default).
      setCellHighlight(rowIndex, colId, true);
    }
    // Show numeric keypad on mobile for number columns (integer / decimal).
    // AG Grid's default text editor renders a plain <input type="text">,
    // so we set inputMode after the editor element appears in the DOM.
    const colField = event.colDef.field;
    if (colField) {
      const colType = schema.columns.find(c => c.name === colField)?.type;
      if (colType === 'integer' || colType === 'decimal') {
        setTimeout(() => {
          const input = document.querySelector('.ag-cell-inline-editing input') as HTMLInputElement | null;
          if (input) {
            input.inputMode = 'decimal';
          }
        }, 0);
      }
    }
  }, [schema, activateDraftRow, setCellHighlight]);

  const onCellEditingStopped = useCallback((event: CellEditingStoppedEvent) => {
    const colId = event.column.getColId();
    const rowIndex = event.node.rowIndex;
    setCellHighlight(rowIndex ?? null, colId, false);
    const stoppedDraftId = event.node.data?.[INTERNAL_ROW_ID];
    requestAnimationFrame(() => {
      const activeDraftId = event.api.getEditingCells()
        .map(cell => event.api.getDisplayedRowAtIndex(cell.rowIndex)?.data?.[INTERNAL_ROW_ID])
        .find(isDraftRowId);
      setDraftIds(current => {
        let next: string[];
        if (activeDraftId) {
          const reserveId = [...current].reverse().find(id => id !== activeDraftId);
          if (!reserveId) return current;
          next = current.filter(id => id === activeDraftId || id === reserveId);
        } else {
          const preferredId = isDraftRowId(stoppedDraftId) ? stoppedDraftId : null;
          const retainedId = preferredId && current.includes(preferredId)
            ? preferredId
            : current[current.length - 1];
          if (!retainedId) return current;
          next = [retainedId];
        }
        return next.length === current.length && next.every((id, index) => id === current[index])
          ? current
          : next;
      });
    });
  }, [setCellHighlight]);

  const updateColOrder = useCallback(({ api }: Pick<FirstDataRenderedEvent, 'api'>) => {
    const columns = api.getAllDisplayedColumns()
      .filter(column => column.getColDef().field || column.getColDef().valueGetter)
      .map(column => column.getColId());
    const previous = colOrderRef.current;
    if (columns.length === previous.length && columns.every((column, index) => column === previous[index])) return;
    colOrderRef.current = columns;
    clearCellSelection();
  }, [clearCellSelection]);

  // Create a fresh draft row (local-only, not yet persisted)
  const makeDraftRow = useCallback((rowId: string): Row => {
    draftCounter.current += 1;
    const row: Row = { [INTERNAL_ROW_ID]: rowId };
    const now = new Date();
    for (const col of schema.columns) {
      const dv = col.defaultValue;
      if (dv === '__TODAY__') {
        if (col.type === 'datetime') {
          row[col.name] = formatDateTimeCanonical(now);
        } else {
          row[col.name] = formatDateCanonical(now);
        }
      } else if (dv) {
        row[col.name] = dv;
      } else {
        row[col.name] = '';
      }
    }
    return row;
  }, [schema]);

  const draftPosition = schema.draftRowPosition ?? 'bottom';
  const showBottomDraftSpacer = !readOnly && !filterActive && draftPosition === 'bottom';

  const rowData = useMemo(() => {
    if (readOnly) return [...rows];
    if (draftSchemaRef.current !== schema) {
      draftRowsRef.current.clear();
      draftSchemaRef.current = schema;
    }
    const visibleDraftIds = filterActive ? [] : draftIds;
    const drafts = visibleDraftIds.map(rowId => {
      let draftRow = draftRowsRef.current.get(rowId);
      if (!draftRow) {
        draftRow = makeDraftRow(rowId);
        draftRowsRef.current.set(rowId, draftRow);
      }
      return draftRow;
    });
    const visibleDraftIdSet = new Set(visibleDraftIds);
    for (const rowId of draftRowsRef.current.keys()) {
      if (!visibleDraftIdSet.has(rowId)) draftRowsRef.current.delete(rowId);
    }
    if (drafts.length === 0) return [...rows];
    return draftPosition === 'top' ? [...drafts, ...rows] : [...rows, ...drafts];
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [rows, rows.length, makeDraftRow, draftIds, draftPosition, filterActive, readOnly]);

  // Keep draft row pinned at top or bottom regardless of sorting
  const postSortRows = useCallback((params: PostSortRowsParams) => {
    if (filterActive) return;
    const nodes = params.nodes;
    const draftNodes = nodes.filter(n => isDraftRowId(n.data?.[INTERNAL_ROW_ID]));
    if (draftNodes.length === 0) return;
    draftNodes.sort((left, right) =>
      draftIds.indexOf(String(left.data?.[INTERNAL_ROW_ID])) - draftIds.indexOf(String(right.data?.[INTERNAL_ROW_ID])),
    );
    for (const draftNode of draftNodes) {
      const draftIdx = nodes.indexOf(draftNode);
      if (draftIdx >= 0) nodes.splice(draftIdx, 1);
    }
    if (draftPosition === 'top') {
      nodes.unshift(...draftNodes);
    } else {
      nodes.push(...draftNodes);
    }
  }, [draftIds, draftPosition, filterActive]);

  const onFilterChanged = useCallback((event: FilterChangedEvent) => {
    const model = event.api.getFilterModel();
    const isFiltered = Object.keys(model).length > 0;
    setFilterActive(isFiltered);
    setDisplayedRowCount(isFiltered ? event.api.getDisplayedRowCount() : null);
  }, []);

  const hasAutosized = useRef(false);
  const hasInitialDraftScroll = useRef(false);


  const autosizeGridColumns = useCallback((api: FirstDataRenderedEvent['api']) => {
    // Autosize columns that lack an explicit user-set width and aren't truncate-mode.
    // Pass skipHeader=false so header text is also considered.
    const colIds: string[] = [];
    for (const col of schema.columns) {
      if (col.width || col.truncate || col.type === 'image') continue;
      if (col.type === 'reference' && col.refDisplayColumns && col.refDisplayColumns.length > 0) {
        for (const dp of col.refDisplayColumns) colIds.push(`${col.name}::${dp}`);
      } else if (col.type !== 'calculated') {
        colIds.push(col.name);
      } else if (col.showInGrid) {
        colIds.push(`__calc__${col.name}`);
      }
    }
    if (colIds.length > 0) api.autoSizeColumns(colIds, false);
  }, [schema.columns]);

  const scrollToDraftBottom = useCallback((api: FirstDataRenderedEvent['api']) => {
    const displayedCount = api.getDisplayedRowCount();
    if (displayedCount === 0) return false;
    api.ensureIndexVisible(displayedCount - 1, 'bottom');
    return true;
  }, []);

  const onFirstDataRendered = useCallback((event: FirstDataRenderedEvent) => {
    if (!hasInitialDraftScroll.current && draftPosition === 'bottom' && !readOnly && !filterActive && rows.length > 0) {
      hasInitialDraftScroll.current = scrollToDraftBottom(event.api);
    }
    autosizeGridColumns(event.api);
    hasAutosized.current = true;
    updateColOrder(event);
  }, [draftPosition, readOnly, filterActive, rows.length, autosizeGridColumns, scrollToDraftBottom, updateColOrder]);

  // Handle async data: if rows arrive after onFirstDataRendered (e.g. network load),
  // run autosize once when the first non-empty batch appears.
  const onRowDataUpdated = useCallback((event: { api: FirstDataRenderedEvent['api'] }) => {
    if (!hasInitialDraftScroll.current && draftPosition === 'bottom' && !readOnly && !filterActive && rows.length > 0) {
      hasInitialDraftScroll.current = scrollToDraftBottom(event.api);
    }

    if (hasAutosized.current) return;
    if (event.api.getDisplayedRowCount() === 0) return;
    autosizeGridColumns(event.api);
    hasAutosized.current = true;
  }, [draftPosition, readOnly, filterActive, rows.length, autosizeGridColumns, scrollToDraftBottom]);

  const clearAllFilters = useCallback(() => {
    gridRef.current?.api?.setFilterModel(null);
    setFilterActive(false);
  }, []);

  const onColumnResized = useCallback((event: ColumnResizedEvent) => {
    // Only persist widths from explicit user drag-resizes, never from autosize or API calls.
    if (!event.finished || !onColumnWidthChange || event.source !== 'uiColumnResized') return;
    const schemaColNames = new Set(schema.columns.map(c => c.name));
    const widths: Record<string, number> = {};
    for (const col of event.columns ?? []) {
      const id = col.getColId();
      if (schemaColNames.has(id)) {
        widths[id] = col.getActualWidth();
      }
    }
    if (Object.keys(widths).length > 0) {
      onColumnWidthChange(widths);
    }
  }, [onColumnWidthChange, schema.columns]);

  // Map row _rowId to index in the real rows array (excluding draft)
  const rowIdToIndex = useMemo(() => {
    const map = new Map<string, number>();
    rows.forEach((row, i) => map.set(row[INTERNAL_ROW_ID], i));
    return map;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [rows, rows.length]);

  const rowIdToIndexRef = useRef(rowIdToIndex);
  useLayoutEffect(() => {
    rowIdToIndexRef.current = rowIdToIndex;
  }, [rowIdToIndex]);

  const getCurrentRowIndex = useCallback((rowId: string) => rowIdToIndexRef.current.get(rowId), []);

  const confirm = useConfirm();

  const applyBulkEdit = useCallback(async () => {
    if (!bulkEditCol || selectedRowIds.size === 0) return;
    const isKeyCol = (schema.uniqueKeys ?? []).includes(bulkEditCol);
    if (isKeyCol) {
      const ok = await confirm(
        `"${bulkEditCol}" is part of the unique key for this table. Setting it to the same value on multiple rows will likely cause conflicts. Are you sure you want to bulk-edit this column?`,
        'Bulk-edit a key column?',
      );
      if (!ok) return;
    }
    const bulkColType = schema.columns.find(c => c.name === bulkEditCol)?.type;
    const normalizedBulkValue = bulkColType
      ? normalizeTemporalString(bulkEditValue, bulkColType)
      : bulkEditValue;
    let successCount = 0;
    const errors: string[] = [];
    for (const rowId of selectedRowIds) {
      const idx = rowIdToIndex.get(rowId);
      if (idx === undefined) continue;
      const errs = onEdit(idx, bulkEditCol, normalizedBulkValue);
      if (errs.length > 0) {
        errors.push(errs[0].message);
      } else {
        successCount++;
      }
    }
    if (errors.length > 0) {
      setError(`Bulk edit: ${successCount} updated, ${errors.length} failed — ${errors[0]}`);
    } else {
      setError(null);
    }
    setBulkEditValue('');
    gridRef.current?.api?.deselectAll();
  }, [bulkEditCol, bulkEditValue, schema.columns, schema.uniqueKeys, selectedRowIds, rowIdToIndex, onEdit, confirm]);

  const deleteSelectedRows = useCallback(async () => {
    if (selectedRowIds.size === 0) return;
    const indices = Array.from(selectedRowIds)
      .map(id => rowIdToIndex.get(id))
      .filter((idx): idx is number => idx !== undefined);

    const errors = await onDeleteRows(indices);

    if (errors.length > 0) {
      const deleted = indices.length - errors.length;
      setError(`Delete: ${deleted} removed, ${errors.length} failed — ${errors[0].message}`);
    } else {
      setError(null);
    }
    gridRef.current?.api?.deselectAll();
  }, [selectedRowIds, rowIdToIndex, onDeleteRows]);

  const getRowId = useCallback((params: GetRowIdParams) => {
    return params.data[INTERNAL_ROW_ID] ?? 'fallback';
  }, []);

  useEffect(() => {
    gridRef.current?.api?.refreshCells({ force: true });
  }, [revision]);

  const pasteCells = async (event: React.ClipboardEvent<HTMLDivElement>) => {
    if (readOnly || selectMode || !onPaste || event.defaultPrevented) return;
    const api = gridRef.current?.api;
    const focused = api?.getFocusedCell();
    if (!api || !focused || focused.rowPinned) return;

    const target = event.target as HTMLElement;
    const cell = target.closest('.ag-cell[col-id]');
    if (cell?.getAttribute('col-id') !== focused.column.getColId()
      || cell.closest('.ag-row')?.getAttribute('row-index') !== String(focused.rowIndex)) return;
    const text = event.clipboardData.getData('text/plain');
    if (!text) return;
    const values = parseClipboardText(text);
    const isEditing = target.matches('input, textarea, [contenteditable]') || target.isContentEditable;
    const isBlock = values.length > 1 || values[0]?.length > 1;
    if (isEditing && (!isBlock || !target.matches('input.ag-input-field-input'))) return;

    event.preventDefault();
    if (pasteStatus === 'saving') return;
    const displayedColumns = colOrderRef.current;
    const startColumn = displayedColumns.indexOf(focused.column.getColId());
    if (startColumn === -1) {
      setError('Select a data cell before pasting.');
      return;
    }
    const columns = new Map(schema.columns.map(column => [column.name, column]));
    const edits: CellEdit[] = [];
    for (const [offset, fields] of values.entries()) {
      const node = api.getDisplayedRowAtIndex(focused.rowIndex + offset);
      const rowId = node?.data?.[INTERNAL_ROW_ID];
      const rowIndex = rowId && !isDraftRowId(rowId) ? getCurrentRowIndex(rowId) : undefined;
      if (!node || rowIndex === undefined) {
        setError('The pasted data extends beyond the existing rows.');
        return;
      }
      for (const [index, field] of fields.entries()) {
        const colId = displayedColumns[startColumn + index];
        if (!colId) {
          setError('The pasted data extends beyond the visible columns.');
          return;
        }
        const gridColumn = api.getColumn(colId);
        const columnName = gridColumn?.getColDef().field;
        const column = columnName && columns.get(columnName);
        if (!column || !gridColumn?.isCellEditable(node) || column.listOf === 'image') {
          setError(`Cannot paste into "${gridColumn?.getColDef().headerName ?? colId}".`);
          return;
        }
        const value = normalizeTemporalString(field.trim(), column.type);
        edits.push({ rowIndex, columnName: column.name, value });
      }
    }
    if (isEditing) api.stopEditing(true);
    setError(null);
    setPasteStatus('saving');
    try {
      const errors = await onPaste(edits);
      if (errors.length) {
        const { message, rowIndex, columnName } = errors[0];
        const edit = edits.find(item => item.rowIndex === rowIndex && item.columnName === columnName);
        const label = edit ? columns.get(edit.columnName)?.displayName || edit.columnName : '';
        setError(label ? `${label}: ${message}` : message);
        setPasteStatus(null);
        return;
      }
      setPasteStatus('saved');
    } catch {
      setError('Could not save pasted cells.');
      setPasteStatus(null);
    }
  };

  useEffect(() => {
    if (pasteStatus !== 'saved') return;
    const timer = setTimeout(() => setPasteStatus(null), 3000);
    return () => clearTimeout(timer);
  }, [pasteStatus]);

  // Build AG Grid column definitions with valueSetter for validation
  const columnDefs: ColDef[] = useMemo(() => {
    const cols: ColDef[] = schema.columns.flatMap((col) => {
      if (col.type === 'calculated') return []; // handled separately below
      const sortEntry = (schema.defaultSort ?? []).find(s => s.column === col.name);
      const sortIdx = (schema.defaultSort ?? []).findIndex(s => s.column === col.name);
      const def: ColDef = {
        field: col.name,
        headerName: col.displayName || col.name,
        editable: !readOnly,
        minWidth: 80,
        ...(col.width ? { width: col.width } : {}),
        resizable: true,
        ...(sortEntry ? { sort: sortEntry.direction, sortIndex: sortIdx } : {}),
        valueSetter: (params: ValueSetterParams) => {
          const rawValue = String(params.newValue ?? '');
          const newValue = normalizeTemporalString(rawValue, col.type);
            const oldValue = params.oldValue ?? '';
            log('valueSetter', col.name, 'old:', oldValue, 'new:', newValue);
            if (newValue === oldValue) return false;

            const rowId = params.data[INTERNAL_ROW_ID];

            // Draft row: insert it via API
            if (isDraftRowId(rowId)) {
              const newRow: Row = {};
              for (const c of schema.columns) {
                newRow[c.name] = c.name === col.name ? newValue : (params.data[c.name] ?? '');
              }
              // Auto-generate a placeholder key if the edited column isn't a key column
              for (const keyColName of (schema.uniqueKeys ?? [])) {
                if (!newRow[keyColName]) {
                  newRow[keyColName] = `new-${draftCounter.current}`;
                }
              }
              const errors = insertDraftRow(newRow);
              if (errors.length > 0) {
                setError(errors[0].message);
                log('draft insert error:', errors[0].message);
                return false;
              }
              setError(null);
              removeDraftRow(rowId);
              log('draft promoted via', col.name, '->', newValue);
              return false; // Return false because the real data comes from the newly inserted row
            }

            // Normal row: apply edit via API
            const idx = getCurrentRowIndex(rowId);
            if (idx === undefined) {
              log('valueSetter: row not found for', rowId);
              return false;
            }

            const errors = commitRowEdit(idx, col.name, newValue);
            if (errors.length > 0) {
              setError(errors[0].message);
              log('valueSetter error:', errors[0].message);
              return false;
            }
            setError(null);
            log('valueSetter OK:', col.name, oldValue, '->', newValue);
            return true;
        },
      };

      // Reference columns: custom editor with search, display resolved values
      if (col.type === 'reference' && col.refTable) {
        const refTable = col.refTable;
        const displayCols = col.refDisplayColumns ?? [];
        const searchCols = col.refSearchColumns ?? [];

        const setReferenceValue = (params: ValueSetterParams, newValueRaw: string) => {
          const newValue = newValueRaw ?? '';
          const oldValue = params.data?.[col.name] ?? '';
          if (newValue === oldValue) return false;

          const rowId = params.data?.[INTERNAL_ROW_ID];

          // Draft row: insert it via API
          if (isDraftRowId(rowId)) {
            const newRow: Row = {};
            for (const c of schema.columns) {
              if (c.name === col.name) {
                newRow[c.name] = newValue;
              } else {
                newRow[c.name] = params.data?.[c.name] ?? '';
              }
            }
            for (const keyColName of (schema.uniqueKeys ?? [])) {
              if (!newRow[keyColName]) {
                newRow[keyColName] = `new-${draftCounter.current}`;
              }
            }
            const errors = insertDraftRow(newRow);
            if (errors.length > 0) {
              setError(errors[0].message);
              return false;
            }
            setError(null);
            removeDraftRow(rowId);
            return false;
          }

          const idx = getCurrentRowIndex(rowId);
          if (idx === undefined) return false;
          const errors = commitRowEdit(idx, col.name, newValue);
          if (errors.length > 0) {
            setError(errors[0].message);
            return false;
          }
          setError(null);
          return true;
        };

        const resolveRefDisplay = (rowId: string): string => {
          if (!rowId) return '';
          const refRow = getReferencedRow(refTable, rowId);
          if (!refRow) return `[missing: ${rowId}]`;
          const cols = displayCols.length > 0 ? displayCols : searchCols;
          if (cols.length === 0) return `Row ${rowId}`;
          return cols.map(c => resolveColumnPath(refTable, refRow, c)).filter(Boolean).join(' · ');
        };

        // Show display columns instead of raw _rowId, resolving nested references
        def.valueFormatter = (params) => resolveRefDisplay(params.value);

        // Sort by resolved display text (what users see), not raw hidden _rowId.
        def.comparator = (a, b) => {
          const left = resolveRefDisplay(a ?? '').toLocaleLowerCase();
          const right = resolveRefDisplay(b ?? '').toLocaleLowerCase();
          return left.localeCompare(right);
        };

        // Filter on resolved display text, not raw _rowId
        def.filterValueGetter = (params) => resolveRefDisplay(params.data?.[col.name] ?? '');

        def.cellEditorSelector = () => {
          return {
            component: RefCellEditor,
            params: {
              refRows: getReferenceRows(refTable),
              refTable,
              resolveColumnPath,
              searchColumns: searchCols,
              displayColumns: displayCols,
              onCreateRecord: createReferenceRow,
            },
          };
        };

        def.valueSetter = (params: ValueSetterParams) => setReferenceValue(params, params.newValue ?? '');

        const derivedDefs: ColDef[] = displayCols.map((displayPath) => {
          const leafResolvedLabel = resolveColumnPathLeafLabel(refTable, displayPath)
            || resolveColumnPathLabel(refTable, displayPath).split(' → ').pop()
            || displayPath;
          return ({
          colId: `${col.name}::${displayPath}`,
          headerName: leafResolvedLabel,
          editable: true,
          minWidth: 120,
          resizable: true,
          filter: 'agTextColumnFilter',
          headerClass: 'reference-derived-header',
          cellClass: 'reference-derived-cell',
          valueGetter: (params) => {
            const rowId = params.data?.[col.name] ?? '';
            if (!rowId) return '';
            const refRow = getReferencedRow(refTable, rowId);
            if (!refRow) return '';
            return resolveColumnPath(refTable, refRow, displayPath);
          },
          comparator: (a, b) => String(a ?? '').toLowerCase().localeCompare(String(b ?? '').toLowerCase()),
          cellEditorSelector: def.cellEditorSelector,
          valueSetter: (params: ValueSetterParams) => setReferenceValue(params, params.newValue ?? ''),
          });
        });

        if (derivedDefs.length > 0) {
          const hiddenBackingDef: ColDef = {
            ...def,
            hide: true,
            lockVisible: true,
            suppressColumnsToolPanel: true,
          };
          return [hiddenBackingDef, ...derivedDefs];
        }
        return [def];
      }

      // Set filter type based on column type
      if (col.type === 'integer' || col.type === 'decimal') {
        def.filter = 'agNumberColumnFilter';
        def.comparator = (a, b) => {
          const na = a == null || a === '' ? -Infinity : Number(a);
          const nb = b == null || b === '' ? -Infinity : Number(b);
          return na - nb;
        };
      } else if (col.type === 'date' || col.type === 'datetime') {
        def.filter = 'agDateColumnFilter';
        def.comparator = (a, b) => toSortableDateEpoch(a) - toSortableDateEpoch(b);
        def.valueFormatter = (params) => {
          const parsed = parseTemporalUnknown(params.value);
          if (!parsed) return String(params.value ?? '');
          return col.type === 'datetime' ? formatDateTimeCanonical(parsed) : formatDateCanonical(parsed);
        };
      } else if (col.type !== 'image') {
        def.filter = 'agTextColumnFilter';
      }

      const displayFormat = getColumnDisplayFormat(col.type, col.displayFormat);
      if (displayFormat) {
        def.valueFormatter = params => displayFormat(String(params.value ?? ''));
        def.useValueFormatterForExport = false;
      }

      // Bool columns: use a select dropdown
      if (col.type === 'bool') {
        def.cellEditor = 'agSelectCellEditor';
        def.cellEditorParams = {
          values: ['', 'true', 'false'],
        };
      }

      // Date columns: inline editor with portal date picker
      if (col.type === 'date' || col.type === 'datetime') {
        def.cellEditor = DateCellEditor;
      }

      // Truncate mode: fixed display width, ellipsis for overflow (AG Grid default cell behaviour)
      if (col.truncate) {
        if (!col.width) def.width = 160;
        def.maxWidth = col.width ?? 160;
      }

      // List columns: chip/tag renderer + popup tag editor
      if (col.type === 'list') {
        def.cellRenderer = ListTagsRenderer;
        def.cellEditor = ListTagsEditor;
        def.cellEditorParams = { listOf: col.listOf };
        def.cellEditorPopup = true;
        def.cellEditorPopupPosition = 'under';
        def.autoHeight = true;

        if (col.listOf === 'reference' && col.refTable) {
          const refTable = col.refTable;
          const displayCols = col.refDisplayColumns ?? [];
          const searchCols = col.refSearchColumns ?? [];
          const formatItem = (rowId: string) =>
            resolveRefLabel(rowId, getReferenceRows(refTable), refTable, resolveColumnPath, displayCols, searchCols);
          def.cellRenderer = (params: CustomCellRendererProps) => <ListTagsRenderer {...params} formatItem={formatItem} />;
          def.valueFormatter = (params) => parseListItems(params.value ?? '').map(formatItem).join(', ');
          def.filterValueGetter = (params) => parseListItems(params.data?.[col.name] ?? '').map(formatItem).join(', ');
          def.cellEditorSelector = () => ({
            component: RefListCellEditor,
            popup: true,
            popupPosition: 'under',
            params: {
              refRows: getReferenceRows(refTable),
              refTable,
              resolveColumnPath,
              searchColumns: searchCols,
              displayColumns: displayCols,
              onCreateRecord: createReferenceRow,
              autoFocus: true,
            },
          });
        }

        if (col.listOf === 'image') {
          def.cellRenderer = (params: CustomCellRendererProps) => {
            const keys = parseListItems(params.value ?? '');
            if (keys.length === 0 || !bookId) return null;
            return (
              <div style={{ display: 'flex', gap: 3, alignItems: 'center', height: '100%' }}>
                {keys.slice(0, 3).map((key, index) => (
                  <Thumb
                    key={`${key}-${index}`}
                    bookId={bookId}
                    imageKey={key}
                    title="View full size"
                    onClick={event => { event.stopPropagation(); openImageViewer(keys, index, bookId); }}
                    style={{ height: 20, width: 20, objectFit: 'cover', borderRadius: 3, cursor: 'zoom-in' }}
                  />
                ))}
                {keys.length > 3 && <span style={{ fontSize: 11 }}>+{keys.length - 3}</span>}
              </div>
            );
          };
          def.autoHeight = false;
          def.editable = false;
          def.onCellClicked = (params) => {
            if (!bookId) {
              setError('Sign in and open a book to upload images');
              return;
            }
            const rowId = params.data[INTERNAL_ROW_ID];
            if (isDraftRowId(rowId) && readOnly) return;
            openListDialog(params.value ?? "", bookId, !!readOnly, (newValue) => {
              if (isDraftRowId(rowId)) {
                const newRow: Row = {};
                for (const c of schema.columns) newRow[c.name] = c.name === col.name ? newValue : (params.data?.[c.name] ?? '');
                for (const keyColName of (schema.uniqueKeys ?? [])) {
                  if (!newRow[keyColName]) newRow[keyColName] = `new-${draftCounter.current}`;
                }
                const errors = insertDraftRow(newRow);
                if (errors.length > 0) setError(errors[0].message);
                else removeDraftRow(rowId);
                return;
              }
              const idx = getCurrentRowIndex(rowId);
              if (idx === undefined) return;
              const errors = commitRowEdit(idx, col.name, newValue);
              if (errors.length > 0) setError(errors[0].message);
            });
          };
        }
      }

      // Image columns: icon indicator in-cell, click to open upload/preview dialog
      if (col.type === 'image') {
        def.cellRenderer = ImageCellRenderer;
        def.editable = false;
        def.onCellClicked = (params) => {
          if (!bookId) {
            setError('Sign in and open a book to upload images');
            return;
          }
          const rowId = params.data[INTERNAL_ROW_ID];
          if (isDraftRowId(rowId)) return;

          const currentKey = params.value || null;
          openDialog(currentKey, bookId, schema.name, (newKey) => {
            const idx = getCurrentRowIndex(rowId);
            if (idx !== undefined) {
              const errors = commitRowEdit(idx, col.name, newKey ?? '');
              if (errors.length > 0) {
                setError(errors[0].message);
              }
            }
          });
        };
      }

      return [def];
    });

    // Append read-only calculated columns (showInGrid === true)
    for (const calc of schema.columns.filter(c => c.type === 'calculated' && c.showInGrid)) {
      if (!calc.expression) continue;
      const displayFormat = getColumnDisplayFormat(calc.type, calc.displayFormat);
      cols.push({
        field: `__calc__${calc.name}`,
        headerName: calc.displayName || calc.name,
        editable: false,
        suppressMovable: true,
        valueFormatter: displayFormat && (params => displayFormat(String(params.value ?? ''))),
        useValueFormatterForExport: false,
        valueGetter: (params) => {
          if (!params.data || isDraftRowId(params.data[INTERNAL_ROW_ID])) return '';
          const result = resolveCalculatedValue(schema.name, params.data, calc.name);
          return Number.isFinite(result) ? result : '';
        },
        cellStyle: { color: 'var(--color-text-muted, #888)', fontStyle: 'italic' },
      });
    }

    // Open-record button column (leading, narrow)
    if (hasOpenRecordColumn) {
      cols.unshift({
        colId: '__open_record__',
        headerName: '',
        width: 32,
        maxWidth: 32,
        minWidth: 32,
        resizable: false,
        sortable: false,
        filter: false,
        editable: false,
        suppressMovable: true,
        cellRenderer: (params: CustomCellRendererProps) => (
          <OpenRecordButton {...params} onOpen={openRecord} />
        ),
      });
    }

    return cols;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [schema, bookId, hasOpenRecordColumn, getReferencedRow, getReferenceRows, resolveColumnPath, resolveCalculatedValue, resolveColumnPathLabel, removeDraftRow, getCurrentRowIndex, insertDraftRow, commitRowEdit, createReferenceRow, openRecord]);

  // Style draft row with dimmer text
  const getRowClass = useCallback((params: RowClassParams) => {
    if (isDraftRowId(params.data?.[INTERNAL_ROW_ID])) {
      return 'draft-row';
    }
    return undefined;
  }, []);

  // Clear error after timeout
  React.useEffect(() => {
    if (error) {
      const timer = setTimeout(() => setError(null), 4000);
      return () => clearTimeout(timer);
    }
  }, [error]);



  const isRowSelectable = useCallback((params: { data?: Row }) => {
    return !isDraftRowId(params.data?.[INTERNAL_ROW_ID]);
  }, []);

  const rowSelectionConfig = useMemo(() => ({
    mode: 'multiRow' as const,
    checkboxes: true,
    headerCheckbox: true,
    selectAll: 'filtered' as const,
    isRowSelectable,
  }), [isRowSelectable]);

  const popupParent = useMemo(() => {
    return typeof document !== 'undefined' ? document.body : undefined;
  }, []);

  const defaultColDef = useMemo(() => ({
    ...sharedDefaultColDef,
    suppressMovable: true,
    cellClassRules: {
      'cell-selected': (params: { node: { rowIndex: number | null }; column: { getColId: () => string } }) => {
        if (!selectModeRef.current || !selectionRef.current) return false;
        const rowIndex = params.node.rowIndex;
        if (rowIndex === null) return false;
        const sel = selectionRef.current;
        if (rowIndex < sel.minRow || rowIndex > sel.maxRow) return false;
        const colId = params.column.getColId();
        const colIdx = colOrderRef.current.indexOf(colId);
        return colIdx >= sel.minColIdx && colIdx <= sel.maxColIdx;
      },
    },
  }), []); // stable — reads from refs only

  // Editable column options for bulk edit dropdown
  const editableColumnOptions = useMemo(() =>
    schema.columns
      .filter(c => c.type !== 'image' && c.type !== 'list')
      .map(c => ({ value: c.name, label: c.displayName || c.name })),
    [schema],
  );

  const ZOOM_KEY = 'sheetable-grid-zoom';
  const [zoom, setZoom] = useState(() => {
    const stored = localStorage.getItem(ZOOM_KEY);
    return stored ? Math.max(0.25, Math.min(2, Number(stored) || 1)) : 1;
  });
  const zoomRef = useRef(zoom);
  React.useEffect(() => { zoomRef.current = zoom; }, [zoom]);
  const changeZoom = useCallback((next: number) => {
    const clamped = Math.max(0.25, Math.min(2, Math.round(next * 100) / 100));
    setZoom(clamped);
    localStorage.setItem(ZOOM_KEY, String(clamped));
  }, []);

  // Pinch-to-zoom via Pointer Events
  React.useEffect(() => {
    const el = gridWrapperRef.current;
    if (!el) return;
    const pointers = new Map<number, { x: number; y: number }>();
    let startDist = 0;
    let startZoom = 1;
    const dist = () => {
      const [a, b] = Array.from(pointers.values());
      return Math.hypot(a.x - b.x, a.y - b.y);
    };
    const onDown = (e: PointerEvent) => {
      pointers.set(e.pointerId, { x: e.clientX, y: e.clientY });
      if (pointers.size === 2) {
        startDist = dist();
        startZoom = zoomRef.current;
      }
    };
    const onMove = (e: PointerEvent) => {
      if (!pointers.has(e.pointerId)) return;
      pointers.set(e.pointerId, { x: e.clientX, y: e.clientY });
      if (pointers.size === 2 && startDist > 0) {
        changeZoom(startZoom * (dist() / startDist));
      }
    };
    const onUp = (e: PointerEvent) => {
      pointers.delete(e.pointerId);
      if (pointers.size < 2) startDist = 0;
    };
    const onWheel = (e: WheelEvent) => {
      if (!e.ctrlKey && !e.metaKey) return;
      e.preventDefault();
      // deltaY is negative when scrolling up (zoom in), positive when down (zoom out)
      const delta = -e.deltaY * (e.deltaMode === 1 ? 0.05 : 0.001);
      changeZoom(zoomRef.current * (1 + delta));
    };
    el.addEventListener('pointerdown', onDown);
    el.addEventListener('pointermove', onMove);
    el.addEventListener('pointerup', onUp);
    el.addEventListener('pointercancel', onUp);
    el.addEventListener('wheel', onWheel, { passive: false });
    return () => {
      el.removeEventListener('pointerdown', onDown);
      el.removeEventListener('pointermove', onMove);
      el.removeEventListener('pointerup', onUp);
      el.removeEventListener('pointercancel', onUp);
      el.removeEventListener('wheel', onWheel);
    };
  }, [changeZoom]);

  // ── Cell selection: tap-to-anchor, tap-to-extend model ───────────────────
  // First tap: anchor + single cell. Second tap outside selection: extend
  // rectangle from anchor to tapped cell. Tap inside selection: clear.
  useEffect(() => {
    const el = gridWrapperRef.current;
    if (!el) return;

    let pointerStart: { x: number; y: number } | null = null;

    const getCellAt = (x: number, y: number): GridCellPosition | null => {
      let node = document.elementFromPoint(x, y) as HTMLElement | null;
      if (!el.contains(node)) return null;
      while (node && !node.classList.contains('ag-cell')) node = node.parentElement;
      if (!node) return null;
      const colId = node.getAttribute('col-id');
      let row = node.parentElement;
      while (row && !row.classList.contains('ag-row')) row = row.parentElement;
      if (!row || !colId) return null;
      if (row.classList.contains('ag-row-pinned')) return null;
      const rowIndex = parseInt(row.getAttribute('row-index') ?? '', 10);
      if (isNaN(rowIndex) || rowIndex < 0) return null;
      const data = gridRef.current?.api.getDisplayedRowAtIndex(rowIndex)?.data;
      if (!data || isDraftRowId(data[INTERNAL_ROW_ID])) return null;
      return { rowIndex, colId };
    };

    const applyRange = (from: GridCellPosition, to: GridCellPosition) => {
      const api = gridRef.current?.api;
      if (!api) return;
      const colIds = colOrderRef.current;
      const fromColIdx = colIds.indexOf(from.colId);
      const toColIdx = colIds.indexOf(to.colId);
      if (fromColIdx < 0 || toColIdx < 0) return;
      selectionRef.current = {
        minRow: Math.min(from.rowIndex, to.rowIndex),
        maxRow: Math.max(from.rowIndex, to.rowIndex),
        minColIdx: Math.min(fromColIdx, toColIdx),
        maxColIdx: Math.max(fromColIdx, toColIdx),
      };
      setHasRange(true);
      api.refreshCells({ force: true });
      if (finishRangeRef.current) return;
      const sel = selectionRef.current;
      const nums: number[] = [];
      for (let r = sel.minRow; r <= sel.maxRow; r++) {
        const rowNode = api.getDisplayedRowAtIndex(r);
        if (!rowNode) continue;
        for (let ci = sel.minColIdx; ci <= sel.maxColIdx; ci++) {
          const cid = colIds[ci];
          if (!cid) continue;
          const raw = api.getCellValue({ rowNode, colKey: cid });
          if (raw === null || raw === undefined || raw === '') continue;
          const n = Number(raw);
          if (!isNaN(n)) nums.push(n);
        }
      }
      if (nums.length === 0) {
        setCellStats(null);
        onCellSelectionStats?.(null);
      } else {
        const sum = nums.reduce((a, b) => a + b, 0);
        setCellStats({ sum, count: nums.length, avg: sum / nums.length });
        onCellSelectionStats?.({ sum, count: nums.length, avg: sum / nums.length });
      }
    };

    const isCellInSelection = (cell: GridCellPosition): boolean => {
      if (!selectionRef.current) return false;
      const sel = selectionRef.current;
      const colIdx = colOrderRef.current.indexOf(cell.colId);
      return (
        cell.rowIndex >= sel.minRow && cell.rowIndex <= sel.maxRow &&
        colIdx >= sel.minColIdx && colIdx <= sel.maxColIdx
      );
    };

    const onPointerDown = (e: PointerEvent) => {
      if (!selectModeRef.current || !e.isPrimary || e.button !== 0) return;
      pointerStart = { x: e.clientX, y: e.clientY };
    };

    const onPointerUp = (e: PointerEvent) => {
      if (!selectModeRef.current || !e.isPrimary || e.button !== 0 || !pointerStart) return;
      const { x, y } = pointerStart;
      pointerStart = null;
      const cell = getCellAt(e.clientX, e.clientY);
      if (Math.hypot(e.clientX - x, e.clientY - y) > 8) {
        // Mouse drag can select a range. Touch movement scrolls the grid.
        if (!finishRangeRef.current || e.pointerType !== 'mouse' || !cell) return;
        const start = getCellAt(x, y);
        if (start && colOrderRef.current.includes(start.colId) && colOrderRef.current.includes(cell.colId)) {
          selectionAnchorRef.current = start;
          applyRange(start, cell);
        }
        return;
      }
      if (!cell) {
        clearCellSelection();
        return;
      }
      if (!colOrderRef.current.includes(cell.colId)) return;

      const anchorCell = selectionAnchorRef.current;
      if (!anchorCell) {
        // No anchor yet: set anchor and highlight single cell
        selectionAnchorRef.current = cell;
        applyRange(cell, cell);
      } else if (!finishRangeRef.current && isCellInSelection(cell)) {
        // Tapped inside existing selection → clear
        clearCellSelection();
      } else {
        // Tapped outside selection → extend rectangle from anchor
        applyRange(anchorCell, cell);
      }
    };

    const onPointerCancel = () => { pointerStart = null; };
    el.addEventListener('pointerdown', onPointerDown);
    el.addEventListener('pointerup', onPointerUp);
    el.addEventListener('pointercancel', onPointerCancel);
    return () => {
      el.removeEventListener('pointerdown', onPointerDown);
      el.removeEventListener('pointerup', onPointerUp);
      el.removeEventListener('pointercancel', onPointerCancel);
    };
  }, [clearCellSelection, onCellSelectionStats]);

  return (
    <div className="spreadsheet-container" style={{ width: '100%', height: '100%', display: 'flex', flexDirection: 'column' }}>
      {error && (
        <div className="error-banner">
          {error}
        </div>
      )}

      {filterActive && (
        <div className="bulk-edit-bar" style={{ marginBottom: 8 }}>
          <span className="bulk-edit-count">Filters are active</span>
          <button className="btn-secondary btn-sm" onClick={clearAllFilters}>
            Clear Filters
          </button>
        </div>
      )}

      {selectedRowIds.size > 0 && !readOnly && (
        <div className="bulk-edit-bar">
          <span className="bulk-edit-count">{selectedRowIds.size} row{selectedRowIds.size > 1 ? 's' : ''} selected</span>
          <select
            className="bulk-edit-select"
            value={bulkEditCol}
            onChange={(e) => setBulkEditCol(e.target.value)}
          >
            <option value="">Column...</option>
            {editableColumnOptions.map(o => (
              <option key={o.value} value={o.value}>{o.label}</option>
            ))}
          </select>
          <input
            className="bulk-edit-input"
            type="text"
            placeholder="New value"
            value={bulkEditValue}
            onChange={(e) => setBulkEditValue(e.target.value)}
            onKeyDown={(e) => { if (e.key === 'Enter') applyBulkEdit(); }}
            disabled={!bulkEditCol}
          />
          <button className="btn-primary btn-sm" onClick={applyBulkEdit} disabled={!bulkEditCol}>
            Apply
          </button>
          <button className="btn-danger btn-sm" onClick={deleteSelectedRows}>
            Delete Selected
          </button>
          <button className="btn-secondary btn-sm" onClick={() => gridRef.current?.api?.deselectAll()}>
            Clear
          </button>
        </div>
      )}
      {dialogElement}
      {listDialogElement}
      {viewerElement}
      <div className="grid-status-bar">
        <span className="grid-row-count">
          {rows.length} row{rows.length !== 1 ? 's' : ''}{displayedRowCount !== null ? ` (${displayedRowCount} shown)` : ''}
        </span>
        <span className="grid-status-spacer" />
        <span role="status">{pasteStatus === 'saving' ? 'Saving pasted cells…' : pasteStatus === 'saved' ? 'Pasted cells saved' : ''}</span>
        {exportMode === 'picking' ? (
          <div className="grid-range-picker">
            <span role="status">Click two corners or drag to select cells.</span>
            <button type="button" className="btn-ghost btn-sm" onClick={() => finishRangeRef.current?.(false)}>Cancel</button>
            <button type="button" className="btn-primary btn-sm" disabled={!hasRange} onClick={() => {
              setExportMode('ready');
              finishRangeRef.current?.(true);
            }}>Done</button>
          </div>
        ) : (
          <button
            className={`btn-ghost btn-sm grid-sum-mode-btn${sumMode ? ' active' : ''}`}
            aria-pressed={sumMode}
            disabled={exportMode !== null}
            title={sumMode ? 'Clear cell selection' : 'Tap two corners to sum cells'}
            onClick={() => {
              if (sumMode) clearCellSelection();
              setSumMode(!sumMode);
            }}
          >
            Σ {sumMode ? 'Summing' : 'Sum'}
          </button>
        )}
      </div>
      <div
        className={`grid-wrapper${showBottomDraftSpacer ? ' grid-wrapper--bottom-draft-spacer' : ''}`}
        ref={gridWrapperRef}
        onPasteCapture={event => void pasteCells(event)}
        tabIndex={-1}
        data-picking-range={exportMode === 'picking' || undefined}
        style={{ flex: 1, minHeight: 0, zoom, touchAction: 'pan-x pan-y' }}
        onClickCapture={event => {
          if (exportMode && (event.target as Element).closest('.ag-cell[col-id]')) event.stopPropagation();
        }}
      >
        <AgGridReact
          ref={gridRef}
          modules={[AllCommunityModule]}
          theme={gridTheme}
          animateRows={false}
          popupParent={popupParent}
          rowData={rowData}
          columnDefs={columnDefs}
          getRowId={getRowId}
          getRowClass={getRowClass}
          singleClickEdit={!selectMode}
          suppressCellFocus={selectMode}
          stopEditingWhenCellsLoseFocus={!keepEditorAlive}
          suppressScrollOnNewData={true}
          suppressScrollWhenPopupsAreOpen={true}
          enterNavigatesVertically={true}
          enterNavigatesVerticallyAfterEdit={true}
          suppressNoRowsOverlay={true}
          postSortRows={postSortRows}
          rowSelection={rowSelectionConfig}
          selectionColumnDef={selectionColumnDef}
          onSelectionChanged={onSelectionChanged}
          onFilterChanged={onFilterChanged}
          onModelUpdated={clearCellSelection}
          onFirstDataRendered={onFirstDataRendered}
          onRowDataUpdated={onRowDataUpdated}
          defaultColDef={defaultColDef}
          onColumnResized={onColumnResized}
          onDisplayedColumnsChanged={updateColOrder}
          onCellEditingStarted={onCellEditingStarted}
          onCellEditingStopped={onCellEditingStopped}
        />
      </div>
      <SelectionSumBar stats={cellStats} />
    </div>
  );
};
