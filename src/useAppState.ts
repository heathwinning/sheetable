import type { ReportSummary, SheetOrderEntry } from '../shared/reportTypes';
import { useState, useCallback, useRef, useEffect, useMemo } from 'react';
import type { TableSchema, ColumnDef, Row, ValidationError, ChartSheet, ChartConfig, ChartLayoutItem, ViewSheet, UndoEntry, SessionUser, BookInfo, CellEdit } from './types';
import { INTERNAL_ROW_ID } from './types';
import * as api from './api';
import { log } from './DebugLogger';
import { applyChartValueFormat, getCalc } from './chartFormat';
import type { ColumnPath } from './columnExpressions';

type RememberedAccount = Pick<SessionUser, 'id' | 'email'>;
const REMEMBERED_ACCOUNT_KEY = 'sheetable-remembered-account';

function readRememberedAccount(): RememberedAccount | null {
  try {
    const saved = localStorage.getItem(REMEMBERED_ACCOUNT_KEY);
    if (!saved) return null;
    const account = JSON.parse(saved) as Partial<RememberedAccount> | null;
    if (typeof account?.id === 'string' && account.id && typeof account.email === 'string' && account.email) {
      return { id: account.id, email: account.email };
    }
  } catch {
    // An unavailable or malformed browser preference should not block sign-in.
  }
  return null;
}

export interface UseAppStateReturn {
  // Auth
  user: SessionUser | null;
  isLoading: boolean;
  booksLoading: boolean;
  rememberedAccount: RememberedAccount | null;
  signIn: (loginHint?: string) => void;
  signOut: () => Promise<void>;

  // Books
  books: BookInfo[];
  activeBookId: string | null;
  activeBookName: string | null;
  activeBookRole: 'owner' | 'editor' | 'viewer' | null;
  switchBook: (bookId: string) => Promise<void>;
  refreshBooks: () => Promise<void>;
  createBook: (name: string) => Promise<string | null>;
  renameBook: (bookId: string, name: string) => Promise<void>;
  deleteBook: (bookId: string) => Promise<void>;

  // Tables
  bookReady: boolean;
  bookLoadError: string | null;
  reloadBookData: () => void;
  getRequiredTables: (roots: string[]) => string[];
  hasRows: (tableId: string) => boolean;
  loadRows: (tables: string[]) => Promise<void>;
  tableIds: string[];
  activeTableId: string | null;
  setActiveTableId: (id: string | null) => void;
  getSchema: (tableId: string) => TableSchema | undefined;
  getRows: (tableId: string) => Row[];
  setRows: (tableId: string, rows: Row[]) => void;
  createTable: (schema: TableSchema, rows?: Row[]) => Promise<void>;
  deleteTable: (tableId: string) => Promise<void>;
  renameTable: (oldName: string, newName: string) => Promise<void>;
  renameColumn: (tableId: string, oldName: string, newName: string) => void;
  reorderTables: (fromIndex: number, toIndex: number) => void;
  reorderCharts: (fromIndex: number, toIndex: number) => void;
  reorderViews: (fromIndex: number, toIndex: number) => void;
  reorderTablesTo: (ids: string[]) => void;
  reorderChartsTo: (ids: string[]) => void;
  reorderViewsTo: (ids: string[]) => void;
  sortedSheets: SheetOrderEntry[];
  reorderAllSheetsTo: (items: SheetOrderEntry[]) => void;
  updateSchema: (tableId: string, schema: TableSchema, migration?: api.ColumnValueMigration) => Promise<void>;

  // Row operations
  applyEdit: (tableId: string, rowIndex: number, columnName: string, newValue: string) => ValidationError[];
  applyPaste: (tableId: string, edits: CellEdit[]) => Promise<ValidationError[]>;
  insertRow: (tableId: string, row: Row) => ValidationError[];
  deleteRow: (tableId: string, rowIndex: number) => Promise<ValidationError[]>;
  deleteRows: (tableId: string, rowIndices: number[]) => Promise<ValidationError[]>;

  // Undo
  undo: () => ValidationError[];
  canUndo: boolean;

  // Charts
  chartSheetIds: string[];
  getChartSheet: (id: string) => ChartSheet | undefined;
  createChartSheet: (name: string) => Promise<void>;
  deleteChartSheet: (name: string) => Promise<void>;
  renameChartSheet: (oldName: string, newName: string) => Promise<void>;
  updateChartSheet: (name: string, charts: ChartConfig[], layout: ChartLayoutItem[]) => Promise<void>;

  // View sheets
  viewSheetIds: string[];
  getViewSheet: (id: string) => ViewSheet | undefined;
  createViewSheet: (name: string, tableName: string, viewType: ViewSheet['viewType'], dateColumn?: string) => Promise<void>;
  deleteViewSheet: (name: string) => Promise<void>;
  renameViewSheet: (oldName: string, newName: string) => Promise<void>;
  updateViewSheet: (name: string, updates: Partial<Pick<ViewSheet, 'name' | 'tableName' | 'viewType' | 'dateColumn' | 'hideSourceTableTab'>>) => Promise<void>;

  reportSheets: ReportSummary[];
  updateReportTab: (bookId: string, report: ReportSummary) => void;
  removeReportTab: (bookId: string, id: string) => void;

  // Reference helpers (replacement for DataModel methods)
  getReferencedRow: (refTable: string, rowId: string) => Row | undefined;
  getReferenceRows: (refTable: string) => Row[];
  resolveColumnPath: (tableName: string, row: Row, path: string) => string;
  resolveCalculatedValue: (tableName: string, row: Row, columnName: string) => number;
  resolveColumnPathLabel: (tableName: string, path: string) => string;
  resolveColumnPathLeafLabel: (tableName: string, path: string) => string;
  getColumnPaths: (tableName: string | undefined, rootColumns?: ColumnDef[]) => ColumnPath[];

  // Revision counter
  revision: number;
}

// ---- Validation helpers ----

function validateType(type: string, value: string, rowIndex: number, columnName: string): ValidationError[] {
  if (value === '') return [];
  switch (type) {
    case 'integer':
      if (!/^-?\d+$/.test(value))
        return [{ message: `"${value}" is not a valid integer`, rowIndex, columnName }];
      break;
    case 'decimal':
      if (isNaN(Number(value)) || value.trim() === '')
        return [{ message: `"${value}" is not a valid decimal`, rowIndex, columnName }];
      break;
    case 'date':
      if (!/^\d{4}[-/]\d{2}[-/]\d{2}$/.test(value) || isNaN(Date.parse(value.replace(/\//g, '-'))))
        return [{ message: `"${value}" is not a valid date (YYYY/MM/DD)`, rowIndex, columnName }];
      break;
    case 'datetime':
      if (isNaN(Date.parse(value)))
        return [{ message: `"${value}" is not a valid datetime`, rowIndex, columnName }];
      break;
    case 'bool':
      if (!['true', 'false', '1', '0', 'yes', 'no'].includes(value.toLowerCase()))
        return [{ message: `"${value}" is not a valid boolean (true/false)`, rowIndex, columnName }];
      break;
    case 'list':
      try {
        if (!Array.isArray(JSON.parse(value))) throw new Error('not an array');
      } catch {
        return [{ message: `"${value}" is not a valid list (must be JSON array)`, rowIndex, columnName }];
      }
      break;
  }
  return [];
}

function parseListIds(value: string): string[] {
  try {
    const parsed = JSON.parse(value);
    return Array.isArray(parsed) ? parsed.map(String) : [];
  } catch {
    return [];
  }
}

function columnReferencesRow(col: ColumnDef, cellValue: string | undefined, rowId: string): boolean {
  if (!cellValue) return false;
  if (col.type === 'reference') return cellValue === rowId;
  if (col.type === 'list' && col.listOf === 'reference') return parseListIds(cellValue).includes(rowId);
  return false;
}

function referencedTable(col: ColumnDef): string | undefined {
  if (col.type === 'reference' || (col.type === 'list' && col.listOf === 'reference')) return col.refTable;
  return undefined;
}

function missingReference(col: ColumnDef, value: string, refRows: Row[] | undefined): boolean {
  if (!value) return false;
  const ids = col.type === 'list' ? parseListIds(value) : [value];
  return ids.some(id => !refRows?.some(r => r[INTERNAL_ROW_ID] === id));
}

function validateUniqueKey(rows: Row[], _schema: TableSchema, keyValues: Record<string, string>, excludeRow: number): ValidationError[] {
  const keyColumns = Object.keys(keyValues);
  for (let i = 0; i < rows.length; i++) {
    if (i === excludeRow) continue;
    const matches = keyColumns.every(col => rows[i][col] === keyValues[col]);
    if (matches) {
      const keyStr = keyColumns.map(c => `${c}="${keyValues[c]}"`).join(', ');
      return [{
        message: keyColumns.length === 1
          ? `Duplicate key "${keyValues[keyColumns[0]]}" in column "${keyColumns[0]}"`
          : `Duplicate composite key: ${keyStr}`,
        rowIndex: excludeRow,
        columnName: keyColumns[0],
      }];
    }
  }
  return [];
}

// ---- Per-row write queue ----

const rowQueues = new Map<string, Promise<void>>();
const EMPTY_ROWS: Row[] = [];

interface PendingCell {
  confirmed: string;
  latest: symbol;
}

function enqueueWrites<T>(keys: string[], write: () => Promise<T>): Promise<T> {
  const pending = keys.map(key => rowQueues.get(key));
  const result = Promise.all(pending).then(write);
  const settled = result.then(release, release);
  function release() {
    for (const key of keys) {
      if (rowQueues.get(key) === settled) rowQueues.delete(key);
    }
  }
  for (const key of keys) rowQueues.set(key, settled);
  return result;
}

type UpdateEntry = UndoEntry & { column: string; oldValue: string; newValue: string };
type UndoAction = UndoEntry | { type: 'paste'; tableId: string; updates: UpdateEntry[]; pending: boolean };
type RowUpdate = { row: Row; entry: UpdateEntry };

// ---- Main hook ----

export function useAppState(): UseAppStateReturn {
  const [user, setUser] = useState<SessionUser | null>(null);
  const [rememberedAccount, setRememberedAccount] = useState(readRememberedAccount);
  const [isLoading, setIsLoading] = useState(true);
  const [booksLoading, setBooksLoading] = useState(true);
  const [books, setBooks] = useState<BookInfo[]>([]);
  const [activeBookId, setActiveBookId] = useState<string | null>(null);
  const [revision, setRevision] = useState(0);
  const [reloadCount, setReloadCount] = useState(0);
  const [loadedBook, setLoadedBook] = useState<{ id: string; reload: number } | null>(null);
  const [bookFailure, setBookFailure] = useState<{ id: string; reload: number; message: string } | null>(null);
  const bookLoadError = bookFailure?.id === activeBookId && bookFailure.reload === reloadCount ? bookFailure.message : null;
  const bookReady = activeBookId === null || (loadedBook?.id === activeBookId && loadedBook.reload === reloadCount);
  const reloadBookData = useCallback(() => {
    setReloadCount(count => count + 1);
  }, []);
  const [activeTableId, setActiveTableId] = useState<string | null>(null);
  const [tableOrder, setTableOrder] = useState<string[]>([]);
  const [chartSheetOrder, setChartSheetOrder] = useState<string[]>([]);
  const [viewSheetOrder, setViewSheetOrder] = useState<string[]>([]);
  const [reportsByBook, setReportsByBook] = useState<Record<string, ReportSummary[]>>({});
  const reportSheets = activeBookId ? reportsByBook[activeBookId] : undefined;

  const updateReportTab = useCallback((bookId: string, { id, name }: ReportSummary) => {
    setReportsByBook(current => {
      const reports = current[bookId] ?? [];
      return {
        ...current,
        [bookId]: reports.some(report => report.id === id)
          ? reports.map(report => report.id === id ? { id, name } : report)
          : [...reports, { id, name }],
      };
    });
  }, []);

  const removeReportTab = useCallback((bookId: string, id: string) => {
    setReportsByBook(current => ({
      ...current,
      [bookId]: (current[bookId] ?? []).filter(report => report.id !== id),
    }));
  }, []);

  // In-memory data store (replaces DataModel)
  const schemasRef = useRef<Map<string, TableSchema>>(new Map());
  const rowsRef = useRef<Map<string, Row[]>>(new Map());
  const chartSheetsRef = useRef<Map<string, ChartSheet>>(new Map());
  const viewSheetsRef = useRef<Map<string, ViewSheet>>(new Map());
  const undoStackRef = useRef<UndoAction[]>([]);
  const rowIndexCacheRef = useRef<Map<string, { rows: Row[]; length: number; byId: Map<string, Row> }>>(new Map());
  const rowLoadsRef = useRef(new Map<string, Promise<void>>());
  const pendingCellsRef = useRef(new WeakMap<Row, Map<string, PendingCell>>());

  const bump = useCallback(() => setRevision(r => r + 1), []);

  // ---- Check auth on mount ----
  useEffect(() => {
    api.getMe()
      .then(u => {
        setUser(u);
        if (!u.id || !u.email) return;
        const account = { id: u.id, email: u.email };
        setRememberedAccount(account);
        try {
          localStorage.setItem(REMEMBERED_ACCOUNT_KEY, JSON.stringify(account));
        } catch {
          // The account can still be offered in this tab after sign-out.
        }
      })
      .catch(() => {})
      .finally(() => setIsLoading(false));
  }, []);

  // ---- Load books when user changes ----
  useEffect(() => {
    if (!user) { setBooks([]); setActiveBookId(null); return; }
    let current = true;
    setBooksLoading(true);
    api.listBooks().then(b => {
      if (!current) return;
      setBooks(b);
      setActiveBookId(id => id ?? b[0]?.id ?? null);
    }).catch(console.error).finally(() => {
      if (current) setBooksLoading(false);
    });
    return () => { current = false; };
  }, [user]);

  // ---- Load tables + charts when active book changes ----
  useEffect(() => {
    schemasRef.current.clear();
    rowIndexCacheRef.current.clear();
    rowsRef.current = new Map();
    rowLoadsRef.current = new Map();
    chartSheetsRef.current.clear();
    viewSheetsRef.current.clear();
    undoStackRef.current = [];
    setLoadedBook(null);
    setTableOrder([]);
    setChartSheetOrder([]);
    setViewSheetOrder([]);
    setActiveTableId(null);
    bump();

    if (!activeBookId) return;
    let cancelled = false;

    (async () => {
      try {
        const [schemas, charts, views, reports] = await Promise.all([
          api.listTables(activeBookId),
          api.listCharts(activeBookId),
          api.listViews(activeBookId),
          api.listReports(activeBookId),
        ]);

        if (cancelled) return;

        const order: string[] = [];
        for (const schema of schemas) {
          schemasRef.current.set(schema.name, schema);
          order.push(schema.name);
        }
        setTableOrder(order);

        chartSheetsRef.current.clear();
        const chartOrder: string[] = [];
        for (const chart of charts) {
          const raw = (chart as { charts?: unknown }).charts;
          let parsedCharts: ChartConfig[] = [];
          let parsedLayout: ChartLayoutItem[] = [];
          if (raw && typeof raw === 'object' && !Array.isArray(raw)) {
            const cfg = raw as { charts?: unknown; layout?: unknown };
            if (Array.isArray(cfg.charts)) parsedCharts = cfg.charts as ChartConfig[];
            if (Array.isArray(cfg.layout)) parsedLayout = cfg.layout as ChartLayoutItem[];
          }
          chartSheetsRef.current.set(chart.name, { name: chart.name, charts: parsedCharts, layout: parsedLayout });
          chartOrder.push(chart.name);
        }
        setChartSheetOrder(chartOrder);

        viewSheetsRef.current.clear();
        const viewOrder: string[] = [];
        for (const view of views) {
          viewSheetsRef.current.set(view.name, view);
          viewOrder.push(view.name);
        }
        setViewSheetOrder(viewOrder);
        setReportsByBook(current => ({ ...current, [activeBookId]: reports }));

        setLoadedBook({ id: activeBookId, reload: reloadCount });
        bump();
      } catch (err) {
        if (!cancelled) {
          setBookFailure({
            id: activeBookId,
            reload: reloadCount,
            message: err instanceof Error ? err.message : 'Failed to load workbook',
          });
        }
      }
    })();

    return () => {
      cancelled = true;
      rowsRef.current = new Map();
    };
  }, [activeBookId, reloadCount, bump]);

  const getRequiredTables = useCallback((roots: string[]): string[] => {
    const required = new Set<string>();
    const visit = (table: string) => {
      const schema = schemasRef.current.get(table);
      if (!schema || required.has(table)) return;
      required.add(table);
      for (const column of schema.columns) {
        const reference = referencedTable(column);
        if (reference) visit(reference);
      }
    };
    roots.forEach(visit);
    return [...required];
  }, []);

  const hasRows = useCallback((table: string) => rowsRef.current.has(table), []);

  const loadRows = useCallback(async (tables: string[]) => {
    if (!bookReady || !activeBookId) throw new Error('Workbook is still loading');
    const rowsByTable = rowsRef.current;
    const pending = rowLoadsRef.current;
    await Promise.all(tables.map(table => {
      if (rowsByTable.has(table) || !schemasRef.current.has(table)) return;
      const existing = pending.get(table);
      if (existing) return existing;
      const request = api.listRows(activeBookId, table).then(rows => {
        if (rowsRef.current === rowsByTable && !rowsByTable.has(table) && schemasRef.current.has(table)) {
          rowsByTable.set(table, rows);
          bump();
        }
      }).finally(() => pending.delete(table));
      pending.set(table, request);
      return request;
    }));
    if (rowsRef.current !== rowsByTable) throw new Error('Workbook changed while rows were loading');
  }, [activeBookId, bookReady, bump]);

  const activeBookName = useMemo(() => {
    return books.find(b => b.id === activeBookId)?.name ?? null;
  }, [books, activeBookId]);

  const activeBookRole = useMemo(() => {
    return (books.find(b => b.id === activeBookId)?.role ?? null) as 'owner' | 'editor' | 'viewer' | null;
  }, [books, activeBookId]);

  // ---- Auth ----
  const signIn = useCallback((loginHint?: string) => {
    // Save current hash route so we can redirect back after OAuth
    const hash = window.location.hash;
    if (hash && hash !== '#/' && hash !== '#') {
      localStorage.setItem('sheetable-post-login-redirect', hash);
    } else {
      localStorage.removeItem('sheetable-post-login-redirect');
    }
    window.location.href = api.loginUrl(loginHint);
  }, []);

  const signOut = useCallback(async () => {
    await api.logout();
    setUser(null);
    setBooks([]);
    setActiveBookId(null);
  }, []);

  // ---- Books ----
  const refreshBooks = useCallback(async () => {
    const b = await api.listBooks();
    setBooks(b);
  }, []);

  const switchBook = useCallback(async (bookId: string) => {
    setActiveBookId(bookId);
  }, []);

  const createBook = useCallback(async (name: string): Promise<string | null> => {
    try {
      const book = await api.createBook(name);
      setBooks(prev => [...prev, { id: book.id, name: book.name, owner_id: user?.id ?? '', role: 'owner', created_at: new Date().toISOString() }]);
      setActiveBookId(book.id);
      return book.id;
    } catch (err) {
      console.error('Failed to create book:', err);
      return null;
    }
  }, [user]);

  const renameBook = useCallback(async (bookId: string, name: string) => {
    await api.renameBook(bookId, name);
    setBooks(prev => prev.map(b => b.id === bookId ? { ...b, name } : b));
  }, []);

  const doDeleteBook = useCallback(async (bookId: string) => {
    await api.deleteBook(bookId);
    setBooks(prev => {
      const next = prev.filter(b => b.id !== bookId);
      if (activeBookId === bookId) {
        setActiveBookId(next.length > 0 ? next[0].id : null);
      }
      return next;
    });
  }, [activeBookId]);

  // ---- Reference helpers (replaces DataModel) ----
  const getReferencedRow = useCallback((refTable: string, rowId: string): Row | undefined => {
    const rows = rowsRef.current.get(refTable);
    if (!rows) return undefined;
    let entry = rowIndexCacheRef.current.get(refTable);
    if (entry && entry.rows === rows && entry.length === rows.length) {
      const hit = entry.byId.get(rowId);
      if (hit && hit[INTERNAL_ROW_ID] === rowId) return hit;
      if (!hit) return rows.find(r => r[INTERNAL_ROW_ID] === rowId);
    }
    const byId = new Map<string, Row>();
    for (const row of rows) byId.set(row[INTERNAL_ROW_ID], row);
    entry = { rows, length: rows.length, byId };
    rowIndexCacheRef.current.set(refTable, entry);
    return byId.get(rowId);
  }, []);

  const getReferenceRows = useCallback((refTable: string): Row[] => {
    return rowsRef.current.get(refTable) ?? EMPTY_ROWS;
  }, []);

  const resolveColumnValue = useCallback((tableName: string, row: Row, path: string, raw: boolean): string | number => {
    const active = new Map<Row, Set<ColumnDef>>();

    const resolve = (table: string, currentRow: Row, columnPath: string, useRawValue: boolean): string | number => {
      const schema = schemasRef.current.get(table);
      if (!schema) return '';

      const [name, ...rest] = columnPath.split('.');
      const col = schema.columns.find(candidate => candidate.name === name);
      const value = currentRow[name] ?? '';

      if (!rest.length && col?.type === 'calculated' && col.expression) {
        const evaluating = active.get(currentRow) ?? new Set<ColumnDef>();
        if (evaluating.has(col)) return NaN;
        active.set(currentRow, evaluating);
        evaluating.add(col);
        const ctx = Object.fromEntries(schema.columns.map(column => [column.name, Number(currentRow[column.name]) || 0]));
        const result = getCalc(col.expression)(0, ctx, reference => {
          const referencedValue = resolve(table, currentRow, reference, true);
          return typeof referencedValue === 'number' ? referencedValue : Number(referencedValue) || 0;
        });
        evaluating.delete(col);
        if (!evaluating.size) active.delete(currentRow);
        return useRawValue ? result : applyChartValueFormat(result, {});
      }

      if (col?.type !== 'reference' || !col.refTable || !value) return rest.length ? '' : value;
      if (!rest.length && useRawValue) return value;

      const refTable = col.refTable;
      const refRow = getReferencedRow(refTable, value);
      if (!refRow) return '';
      if (rest.length) return resolve(refTable, refRow, rest.join('.'), useRawValue);
      const displayCols = col.refDisplayColumns ?? [];
      return displayCols.length
        ? displayCols.map(displayPath => resolve(refTable, refRow, displayPath, false)).filter(Boolean).join(' · ')
        : value;
    };

    return resolve(tableName, row, path, raw);
  }, [getReferencedRow]);

  const resolveColumnPath = useCallback((tableName: string, row: Row, path: string): string =>
    String(resolveColumnValue(tableName, row, path, false)), [resolveColumnValue]);

  const resolveCalculatedValue = useCallback((tableName: string, row: Row, columnName: string): number =>
    Number(resolveColumnValue(tableName, row, columnName, true)), [resolveColumnValue]);

  const resolveColumnPathLabel = useCallback((tableName: string, path: string): string => {
    const parts = path.split('.').filter(Boolean);
    if (parts.length === 0) return '';

    const labels: string[] = [];
    let currentTable = tableName;

    for (const part of parts) {
      const schema = schemasRef.current.get(currentTable);
      if (!schema) { labels.push(part); break; }
      const col = schema.columns.find(c => c.name === part);
      if (!col) { labels.push(part); break; }
      labels.push(col.displayName || col.name);
      if (col.type !== 'reference' || !col.refTable) break;
      currentTable = col.refTable;
    }

    return labels.join(' → ');
  }, []);

  // Resolve the effective leaf display label for a path, following terminal reference
  // columns into their configured display columns.
  const resolveColumnPathLeafLabel = useCallback((tableName: string, path: string): string => {
    const MAX_DEPTH = 8;

    const walk = (table: string, p: string, depth: number): string => {
      if (!p || depth > MAX_DEPTH) return '';
      const parts = p.split('.').filter(Boolean);
      if (parts.length === 0) return '';

      const schema = schemasRef.current.get(table);
      if (!schema) return parts[parts.length - 1];

      const [head, ...rest] = parts;
      const col = schema.columns.find(c => c.name === head);
      if (!col) return head;

      if (rest.length > 0) {
        if (col.type === 'reference' && col.refTable) {
          return walk(col.refTable, rest.join('.'), depth + 1);
        }
        return col.displayName || col.name;
      }

      if (col.type === 'reference' && col.refTable) {
        const displayCols = col.refDisplayColumns?.length
          ? col.refDisplayColumns
          : col.refSearchColumns?.length
            ? col.refSearchColumns
            : [];
        if (displayCols.length > 0) {
          const labels = displayCols.map(dp => walk(col.refTable!, dp, depth + 1)).filter(Boolean);
          if (labels.length > 0) return labels.join(' · ');
        }
      }

      return col.displayName || col.name;
    };

    return walk(tableName, path, 0);
  }, []);

  const getColumnPaths = useCallback((tableName: string | undefined, rootColumns?: ColumnDef[]): ColumnPath[] => {
    const MAX_DEPTH = 3;
    const result: ColumnPath[] = [];
    const seen = new Set<string | undefined>(); // prevent cycles

    const walk = (table: string | undefined, prefix: string, labelPrefix: string, depth: number) => {
      if (depth > MAX_DEPTH || seen.has(table)) return;
      const columns = (depth === 0 ? rootColumns : undefined) ?? (table === undefined ? undefined : schemasRef.current.get(table)?.columns);
      if (!columns) return;
      seen.add(table);
      for (const col of columns) {
        const path = prefix ? `${prefix}.${col.name}` : col.name;
        const colLabel = col.displayName || col.name;
        const label = labelPrefix ? `${labelPrefix} → ${colLabel}` : colLabel;
        if (col.type === 'reference' && col.refTable) {
          walk(col.refTable, path, label, depth + 1);
        } else {
          result.push({ path, label, type: col.type });
        }
      }
      seen.delete(table);
    };

    walk(tableName, '', '', 0);
    return result;
  }, []);

  // ---- Table CRUD ----
  const getSchema = useCallback((tableId: string) => schemasRef.current.get(tableId), []);
  const getRows = useCallback((tableId: string) => rowsRef.current.get(tableId) ?? EMPTY_ROWS, []);

  const doCreateTable = useCallback(async (schema: TableSchema, rows?: Row[]) => {
    if (!activeBookId) return;
    await api.createTable(activeBookId, schema, rows);

    schemasRef.current.set(schema.name, schema);
    rowsRef.current.set(schema.name, rows ?? []);
    setTableOrder(prev => [...prev, schema.name]);
    setActiveTableId(schema.name);

    // Reload rows from server to get server-assigned IDs
    const serverRows = await api.listRows(activeBookId, schema.name);
    rowsRef.current.set(schema.name, serverRows);
    bump();
  }, [activeBookId, bump]);

  const doDeleteTable = useCallback(async (tableId: string) => {
    if (!activeBookId) return;
    await api.deleteTable(activeBookId, tableId);
    schemasRef.current.delete(tableId);
    rowsRef.current.delete(tableId);
    setTableOrder(prev => {
      const next = prev.filter(id => id !== tableId);
      if (activeTableId === tableId) {
        setActiveTableId(next.length > 0 ? next[0] : null);
      }
      return next;
    });
    bump();
  }, [activeBookId, activeTableId, bump]);

  const doRenameTable = useCallback(async (oldName: string, newName: string) => {
    if (!activeBookId) return;
    await api.renameTable(activeBookId, oldName, newName);

    const schema = schemasRef.current.get(oldName);
    if (schema) {
      schema.name = newName;
      schemasRef.current.delete(oldName);
      schemasRef.current.set(newName, schema);
    }
    const rows = rowsRef.current.get(oldName);
    if (rows) {
      rowsRef.current.delete(oldName);
      rowsRef.current.set(newName, rows);
    }
    // Update references in other tables
    for (const [, s] of schemasRef.current) {
      for (const col of s.columns) {
        if (col.refTable === oldName) col.refTable = newName;
      }
    }
    // Update view sheets
    for (const [, view] of viewSheetsRef.current) {
      if (view.tableName === oldName) {
        view.tableName = newName;
        api.updateView(activeBookId, view.name, { tableName: newName }).catch(console.error);
      }
    }
    // Update chart sheets
    for (const [, sheet] of chartSheetsRef.current) {
      let dirty = false;
      for (const chart of sheet.charts) {
        if (chart.table === oldName) { chart.table = newName; dirty = true; }
      }
      if (dirty) {
        api.updateChart(activeBookId, sheet.name, { charts: { charts: sheet.charts, layout: sheet.layout } }).catch(console.error);
      }
    }
    setTableOrder(prev => prev.map(id => id === oldName ? newName : id));
    if (activeTableId === oldName) setActiveTableId(newName);
    bump();
  }, [activeBookId, activeTableId, bump]);

  const doRenameColumn = useCallback((tableId: string, oldName: string, newName: string) => {
    if (!activeBookId || !oldName || !newName || oldName === newName) return;

    const schema = schemasRef.current.get(tableId);
    const rows = rowsRef.current.get(tableId);
    if (!schema || !rows) return;

    // Rename in rows
    for (const row of rows) {
      if (oldName in row) {
        row[newName] = row[oldName] ?? '';
        delete row[oldName];
      }
    }

    // Rename in schema
    for (const col of schema.columns) {
      if (col.name === oldName) col.name = newName;
    }
    schema.uniqueKeys = schema.uniqueKeys.map(k => k === oldName ? newName : k);
    if (schema.defaultSort) {
      schema.defaultSort = schema.defaultSort.map(s => s.column === oldName ? { ...s, column: newName } : s);
    }

    // Update reference paths in other schemas
    for (const [, s] of schemasRef.current) {
      for (const col of s.columns) {
        if (referencedTable(col) === tableId) {
          if (col.refDisplayColumns) {
            col.refDisplayColumns = col.refDisplayColumns.map(p => rewritePath(p, oldName, newName));
          }
          if (col.refSearchColumns) {
            col.refSearchColumns = col.refSearchColumns.map(p => rewritePath(p, oldName, newName));
          }
        }
      }
    }

    // Update view sheets
    for (const [, view] of viewSheetsRef.current) {
      if (view.tableName === tableId && view.dateColumn === oldName) {
        view.dateColumn = newName;
        api.updateView(activeBookId, view.name, { dateColumn: newName }).catch(console.error);
      }
    }
    // Update chart sheets
    for (const [, sheet] of chartSheetsRef.current) {
      let dirty = false;
      for (const chart of sheet.charts) {
        if (chart.table !== tableId) continue;
        const rw = (s: string) => rewriteColumnExpr(s, oldName, newName);
        if (chart.xColumn) { const r = rw(chart.xColumn); if (r !== chart.xColumn) { chart.xColumn = r; dirty = true; } }
        if (chart.yColumn) { const r = rw(chart.yColumn); if (r !== chart.yColumn) { chart.yColumn = r; dirty = true; } }
        if (chart.groupBy) { const r = rw(chart.groupBy); if (r !== chart.groupBy) { chart.groupBy = r; dirty = true; } }
        if (chart.filterColumn) { const r = rw(chart.filterColumn); if (r !== chart.filterColumn) { chart.filterColumn = r; dirty = true; } }
        if (chart.filters) {
          const nf = chart.filters.map(f => ({ ...f, column: rw(f.column) }));
          if (nf.some((f, i) => f.column !== chart.filters![i].column)) { chart.filters = nf; dirty = true; }
        }
        if (chart.tableRows) { const rr = chart.tableRows.map(rw); if (rr.some((v, i) => v !== chart.tableRows![i])) { chart.tableRows = rr; dirty = true; } }
        if (chart.tableColumns) { const rc = chart.tableColumns.map(rw); if (rc.some((v, i) => v !== chart.tableColumns![i])) { chart.tableColumns = rc; dirty = true; } }
        if (chart.tableSort) { const rk = rw(chart.tableSort.key); if (rk !== chart.tableSort.key) { chart.tableSort = { ...chart.tableSort, key: rk }; dirty = true; } }
      }
      if (dirty) {
        api.updateChart(activeBookId, sheet.name, { charts: { charts: sheet.charts, layout: sheet.layout } }).catch(console.error);
      }
    }
    // Note: no API call for schemas here — the caller (handleSave) follows with updateSchema which persists everything.
    bump();
  }, [activeBookId, bump]);

  const doReorderTablesTo = useCallback((ids: string[]) => {
    setTableOrder(ids);
    if (activeBookId) api.reorderSheets(activeBookId, ids).catch(console.error);
  }, [activeBookId]);

  const doReorderChartsTo = useCallback((ids: string[]) => {
    setChartSheetOrder(ids);
    if (activeBookId) api.reorderSheets(activeBookId, undefined, ids).catch(console.error);
  }, [activeBookId]);

  const doReorderViewsTo = useCallback((ids: string[]) => {
    setViewSheetOrder(ids);
    if (activeBookId) {
      Promise.all(ids.map((name, i) => api.updateView(activeBookId, name, { displayOrder: i }))).catch(console.error);
    }
  }, [activeBookId]);

  // ---- Global cross-type sheet ordering ----
  const sortedSheets = useMemo(() => {
    if (!bookReady) return [];
    const reportOrder = reportSheets?.map(report => report.id) ?? [];
    const book = books.find(b => b.id === activeBookId);
    const raw = book?.sheet_order;
    if (raw) {
      try {
        const parsed: SheetOrderEntry[] = JSON.parse(raw);
        const existing = new Set<string>();
        const result: SheetOrderEntry[] = [];
        for (const item of parsed) {
          const key = `${item.type}:${item.name}`;
          if (
            (item.type === 'table' && tableOrder.includes(item.name)) ||
            (item.type === 'chart' && chartSheetOrder.includes(item.name)) ||
            (item.type === 'view' && viewSheetOrder.includes(item.name)) ||
            (item.type === 'report' && reportOrder.includes(item.name))
          ) {
            result.push(item);
            existing.add(key);
          }
        }
        for (const name of tableOrder) {
          if (!existing.has(`table:${name}`)) result.push({ type: 'table', name });
        }
        for (const name of chartSheetOrder) {
          if (!existing.has(`chart:${name}`)) result.push({ type: 'chart', name });
        }
        for (const name of viewSheetOrder) {
          if (!existing.has(`view:${name}`)) result.push({ type: 'view', name });
        }
        for (const name of reportOrder) {
          if (!existing.has(`report:${name}`)) result.push({ type: 'report', name });
        }
        return result;
      } catch { /* fall through */ }
    }
    return [
      ...tableOrder.map(name => ({ type: 'table' as const, name })),
      ...chartSheetOrder.map(name => ({ type: 'chart' as const, name })),
      ...viewSheetOrder.map(name => ({ type: 'view' as const, name })),
      ...reportOrder.map(name => ({ type: 'report' as const, name })),
    ];
  }, [books, activeBookId, tableOrder, chartSheetOrder, viewSheetOrder, reportSheets, bookReady]);

  const doReorderAllSheetsTo = useCallback((items: SheetOrderEntry[]) => {
    const newTableOrder = items.filter(i => i.type === 'table').map(i => i.name);
    const newChartOrder = items.filter(i => i.type === 'chart').map(i => i.name);
    const newViewOrder = items.filter(i => i.type === 'view').map(i => i.name);
    setTableOrder(newTableOrder);
    setChartSheetOrder(newChartOrder);
    setViewSheetOrder(newViewOrder);
    if (activeBookId) {
      setBooks(prev => prev.map(b => b.id === activeBookId ? { ...b, sheet_order: JSON.stringify(items) } : b));
      api.reorderAllSheets(activeBookId, items).catch(console.error);
    }
  }, [activeBookId]);

  const doReorderTables = useCallback((fromIndex: number, toIndex: number) => {
    setTableOrder(prev => {
      const next = [...prev];
      const [moved] = next.splice(fromIndex, 1);
      next.splice(toIndex, 0, moved);
      if (activeBookId) {
        api.reorderSheets(activeBookId, next).catch(console.error);
      }
      return next;
    });
  }, [activeBookId]);

  const doReorderCharts = useCallback((fromIndex: number, toIndex: number) => {
    setChartSheetOrder(prev => {
      const next = [...prev];
      const [moved] = next.splice(fromIndex, 1);
      next.splice(toIndex, 0, moved);
      if (activeBookId) {
        api.reorderSheets(activeBookId, undefined, next).catch(console.error);
      }
      return next;
    });
  }, [activeBookId]);

  const doReorderViews = useCallback((fromIndex: number, toIndex: number) => {
    setViewSheetOrder(prev => {
      const next = [...prev];
      const [moved] = next.splice(fromIndex, 1);
      next.splice(toIndex, 0, moved);
      if (activeBookId) {
        Promise.all(next.map((name, i) => api.updateView(activeBookId, name, { displayOrder: i }))).catch(console.error);
      }
      return next;
    });
  }, [activeBookId]);

  const doUpdateSchema = useCallback(async (tableId: string, schema: TableSchema, migration?: api.ColumnValueMigration) => {
    if (!activeBookId) return;

    const oldSchema = schemasRef.current.get(tableId);
    const rows = rowsRef.current.get(tableId);

    if (migration) await api.updateTableSchema(activeBookId, tableId, schema, migration);

    if (rows && oldSchema) {
      const oldCols = new Set(oldSchema.columns.map(c => c.name));
      const newCols = new Set(schema.columns.map(c => c.name));
      for (const row of rows) {
        for (const col of schema.columns) {
          if (!oldCols.has(col.name) && !(col.name in row)) row[col.name] = '';
        }
        for (const oldCol of oldCols) {
          if (!newCols.has(oldCol)) delete row[oldCol];
        }
      }
    }

    if (rows && migration) {
      const valuesByRowId = new Map(migration.rows.map(update => [update.rowId, update.value]));
      for (const row of rows) {
        const value = valuesByRowId.get(row[INTERNAL_ROW_ID]);
        if (value !== undefined) row[migration.columnName] = value;
      }
    }

    schemasRef.current.set(tableId, schema);
    if (!migration) await api.updateTableSchema(activeBookId, tableId, schema);
    bump();
  }, [activeBookId, bump]);

  // ---- Row operations with client-side validation + async server writes ----

  const persistUpdates = useCallback(async (table: string, updates: RowUpdate[]) => {
    if (!activeBookId || updates.length === 0) return null;
    const rowsByTable = rowsRef.current;
    const version = Symbol();
    const byRowId = new Map<string, Record<string, string>>();
    const pending = updates.map(({ row, entry }) => {
      const cells = pendingCellsRef.current.get(row) ?? new Map<string, PendingCell>();
      pendingCellsRef.current.set(row, cells);
      const cell = cells.get(entry.column) ?? { confirmed: entry.oldValue, latest: version };
      cell.latest = version;
      cells.set(entry.column, cell);
      const values = byRowId.get(entry.rowId) ?? Object.create(null) as Record<string, string>;
      values[entry.column] = entry.newValue;
      byRowId.set(entry.rowId, values);
      return { row, entry, cell, cells };
    });
    const keys = [...byRowId.keys()].map(rowId => JSON.stringify([activeBookId, table, rowId]));

    return enqueueWrites(keys, async () => {
      for (const { entry, cell } of pending) entry.oldValue = cell.confirmed;
      try {
        if (byRowId.size === 1) {
          const [rowId, values] = byRowId.entries().next().value!;
          await api.updateRow(activeBookId, table, rowId, values);
        } else {
          await api.bulkRowOps(activeBookId, table, [...byRowId].map(([rowId, data]) =>
            ({ type: 'update', rowId, data })));
        }
        for (const { entry, cell } of pending) cell.confirmed = entry.newValue;
        return null;
      } catch (error) {
        console.error('Server write failed:', error);
        return error instanceof Error ? error.message : 'Could not save edits';
      } finally {
        for (const { row, entry, cell, cells } of pending) {
          if (cell.latest === version) {
            cells.delete(entry.column);
            row[entry.column] = cell.confirmed;
          }
        }
        if (rowsRef.current === rowsByTable) bump();
      }
    });
  }, [activeBookId, bump]);

  const validateEdit = useCallback((col: ColumnDef, value: string, rowIndex: number): ValidationError[] => {
    const errors = validateType(col.type, value, rowIndex, col.name);
    if (errors.length > 0) return errors;
    const refTable = referencedTable(col);
    if (refTable && missingReference(col, value, rowsRef.current.get(refTable))) {
      return [{ message: `Referenced row not found in "${refTable}"`, rowIndex, columnName: col.name }];
    }
    return [];
  }, []);

  const applyEdit = useCallback((tableId: string, rowIndex: number, columnName: string, newValue: string): ValidationError[] => {
    const schema = schemasRef.current.get(tableId);
    const rows = rowsRef.current.get(tableId);
    if (!schema || !rows || rowIndex < 0 || rowIndex >= rows.length) {
      return [{ message: 'Table or row not found', rowIndex }];
    }

    const col = schema.columns.find(c => c.name === columnName);
    if (!col) return [{ message: `Column "${columnName}" not found`, rowIndex }];

    const validation = validateEdit(col, newValue, rowIndex);
    if (validation.length > 0) return validation;

    // Unique key validation
    if (schema.uniqueKeys.includes(columnName)) {
      const keyValues: Record<string, string> = {};
      for (const keyCol of schema.uniqueKeys) {
        keyValues[keyCol] = keyCol === columnName ? newValue : rows[rowIndex][keyCol];
      }
      const errors = validateUniqueKey(rows, schema, keyValues, rowIndex);
      if (errors.length > 0) return errors;
    }

    // Apply optimistic update
    const oldValue = rows[rowIndex][columnName] ?? '';
    const rowId = rows[rowIndex][INTERNAL_ROW_ID];
    rows[rowIndex][columnName] = newValue;

    const entry: UpdateEntry = { type: 'update', tableId, rowId, column: columnName, oldValue, newValue };
    const undoStack = undoStackRef.current;
    undoStack.push(entry);
    log('applyEdit:', tableId, rowId, columnName, oldValue, '->', newValue);
    void persistUpdates(tableId, [{ row: rows[rowIndex], entry }]).then(error => {
      if (!error) return;
      const index = undoStack.indexOf(entry);
      if (index !== -1) undoStack.splice(index, 1);
      if (undoStackRef.current === undoStack) bump();
    });

    bump();
    return [];
  }, [bump, persistUpdates, validateEdit]);

  const savePaste = useCallback(async (tableId: string, updates: RowUpdate[], entries: UpdateEntry[]) => {
    const rowsById = new Map<string, RowUpdate[]>();
    for (const update of updates) {
      const id = update.entry.rowId;
      const rowUpdates = rowsById.get(id) ?? [];
      rowUpdates.push(update);
      rowsById.set(id, rowUpdates);
    }

    // The bulk endpoint writes up to 100 row statements in one D1 transaction.
    const groups = [...rowsById.values()];
    const writes = [];
    for (let start = 0; start < groups.length; start += 100) {
      const chunk = groups.slice(start, start + 100).flat();
      writes.push(persistUpdates(tableId, chunk).then(error => ({ chunk, error })));
    }
    const results = await Promise.all(writes);
    const failed = new Set(results.filter(result => result.error).flatMap(result => result.chunk.map(({ entry }) => entry)));
    if (!failed.size) return null;
    for (let i = entries.length - 1; i >= 0; i--) {
      if (failed.has(entries[i])) entries.splice(i, 1);
    }
    return `${updates.length - failed.size} of ${updates.length} cell changes saved. ${results.find(result => result.error)?.error}`;
  }, [persistUpdates]);

  const applyPaste = useCallback(async (tableId: string, edits: CellEdit[]): Promise<ValidationError[]> => {
    const schema = schemasRef.current.get(tableId);
    const rows = rowsRef.current.get(tableId);
    if (!schema || !rows) return [{ message: 'Table not found', rowIndex: -1 }];

    const columns = new Map(schema.columns.map(col => [col.name, col]));
    const proposed = new Map<number, Row>();
    const keyEdits = new Set<number>();
    const updates: RowUpdate[] = [];
    for (const { rowIndex, columnName, value } of edits) {
      const row = rows[rowIndex];
      const column = columns.get(columnName);
      if (!row || !column) return [{ message: 'Target cell not found', rowIndex, columnName }];
      const oldValue = row[columnName] ?? '';
      if (oldValue === value) continue;
      const errors = validateEdit(column, value, rowIndex);
      if (errors.length) return errors;
      const nextRow = proposed.get(rowIndex) ?? { ...row };
      nextRow[columnName] = value;
      proposed.set(rowIndex, nextRow);
      if (schema.uniqueKeys.includes(columnName)) keyEdits.add(rowIndex);
      updates.push({ row, entry: { type: 'update', tableId, rowId: row[INTERNAL_ROW_ID], column: columnName, oldValue, newValue: value } });
    }
    if (!updates.length) return [];

    if (keyEdits.size) {
      const finalRows = rows.map((row, index) => proposed.get(index) ?? row);
      for (const index of keyEdits) {
        const row = finalRows[index];
        const keys = Object.fromEntries(schema.uniqueKeys.map(column => [column, row[column]]));
        const errors = validateUniqueKey(finalRows, schema, keys, index);
        if (errors.length) return errors;
      }
    }

    const undoStack = undoStackRef.current;
    const entries = updates.map(({ entry }) => entry);
    const action: UndoAction = { type: 'paste', tableId, updates: entries, pending: true };
    for (const { row, entry } of updates) row[entry.column] = entry.newValue;
    undoStack.push(action);
    const saving = savePaste(tableId, updates, entries);
    bump();
    const error = await saving;
    action.pending = false;
    if (entries.length === 0) {
      const index = undoStack.indexOf(action);
      if (index !== -1) undoStack.splice(index, 1);
    }
    if (undoStackRef.current === undoStack) bump();
    return error ? [{ message: error, rowIndex: -1 }] : [];
  }, [bump, savePaste, validateEdit]);

  const doInsertRow = useCallback((tableId: string, row: Row): ValidationError[] => {
    const schema = schemasRef.current.get(tableId);
    const rows = rowsRef.current.get(tableId);
    if (!schema || !rows) return [{ message: 'Table not found', rowIndex: -1 }];

    const newRowIndex = rows.length;

    // Validate types
    for (const col of schema.columns) {
      const value = row[col.name] ?? '';
      const typeErrors = validateType(col.type, value, newRowIndex, col.name);
      if (typeErrors.length > 0) return typeErrors;

      const insertRefTable = referencedTable(col);
      if (insertRefTable && value !== '' && missingReference(col, value, rowsRef.current.get(insertRefTable))) {
        return [{ message: `Referenced row not found in "${insertRefTable}"`, rowIndex: newRowIndex }];
      }
    }

    // Validate unique key
    if (schema.uniqueKeys.length > 0) {
      const keyValues: Record<string, string> = {};
      for (const keyCol of schema.uniqueKeys) keyValues[keyCol] = row[keyCol] ?? '';
      const errors = validateUniqueKey(rows, schema, keyValues, -1);
      if (errors.length > 0) return errors;
    }

    // Sequential integer _rowId (max existing + 1)
    const completeRow: Row = {};
    const maxId = rows.reduce((max, row) => Math.max(max, Number(row[INTERNAL_ROW_ID]) || 0), 0);
    const rowId = String(maxId + 1);
    completeRow[INTERNAL_ROW_ID] = rowId;
    for (const col of schema.columns) {
      completeRow[col.name] = row[col.name] ?? '';
    }

    rows.push(completeRow);
    const entry: UndoEntry = { type: 'insert', tableId, rowId, row: { ...completeRow } };
    const undoStack = undoStackRef.current;
    undoStack.push(entry);
    log('insertRow:', tableId, rowId);

    // Async server write
    if (activeBookId) {
      const bookId = activeBookId;
      api.insertRow(bookId, tableId, completeRow).catch(err => {
        console.error('Server insert failed, removing row:', err);
        const currentRows = rowsRef.current.get(tableId);
        if (currentRows) {
          const idx = currentRows.indexOf(completeRow);
          if (idx >= 0) {
            currentRows.splice(idx, 1);
            const undoIndex = undoStack.indexOf(entry);
            if (undoIndex >= 0) undoStack.splice(undoIndex, 1);
            bump();
          }
        }
      });
    }

    bump();
    return [];
  }, [activeBookId, bump]);

  const doDeleteRows = useCallback(async (tableId: string, rowIndices: number[]): Promise<ValidationError[]> => {
    const rows = rowsRef.current.get(tableId);
    if (!schemasRef.current.has(tableId) || !rows) return [{ message: 'Table not found', rowIndex: 0 }];
    const rowsByTable = rowsRef.current;
    const selected = [...new Set(rowIndices)].map(index => ({ index, row: rows[index] }));
    const references = [...schemasRef.current].flatMap(([name, schema]) =>
      schema.columns.filter(col => referencedTable(col) === tableId).map(column => ({ name, column })),
    );
    try {
      if (activeBookId && references.length) await loadRows([...new Set(references.map(ref => ref.name))]);
    } catch (error) {
      const message = error instanceof Error ? error.message : 'Failed to load reference rows';
      return selected.map(({ index }) => ({ message, rowIndex: index }));
    }

    const errors: ValidationError[] = [];
    const valid: { index: number; row: Row }[] = [];
    const presentRows = new Set(rowsByTable.get(tableId));
    for (const { index, row } of selected) {
      if (!row || !presentRows.has(row)) {
        errors.push({ message: 'Row not found', rowIndex: index });
        continue;
      }
      const rowId = row[INTERNAL_ROW_ID];
      const reference = references.find(({ name, column }) =>
        rowsByTable.get(name)?.some(other => columnReferencesRow(column, other[column.name], rowId)),
      );
      if (reference) {
        errors.push({ message: `Cannot delete: row referenced by "${reference.name}"`, rowIndex: index });
      } else {
        valid.push({ index, row });
      }
    }

    if (valid.length === 0) return errors;
    const rowIds = new Set(valid.map(({ row }) => row[INTERNAL_ROW_ID]));
    try {
      if (activeBookId) {
        if (rowIds.size === 1) await api.deleteRow(activeBookId, tableId, [...rowIds][0]);
        else await api.deleteRows(activeBookId, tableId, [...rowIds]);
      }
    } catch (error) {
      const message = error instanceof Error ? error.message : 'Delete failed';
      return [...errors, ...valid.map(({ index }) => ({ message, rowIndex: index }))];
    }

    const currentRows = rowsByTable.get(tableId);
    if (rowsRef.current === rowsByTable && currentRows) {
      for (let i = currentRows.length - 1; i >= 0; i--) {
        const row = currentRows[i];
        if (rowIds.has(row[INTERNAL_ROW_ID])) {
          currentRows.splice(i, 1);
          undoStackRef.current.push({ type: 'delete', tableId, rowId: row[INTERNAL_ROW_ID], row: { ...row } });
        }
      }
      bump();
    }
    return errors;
  }, [activeBookId, bump, loadRows]);

  const doDeleteRow = useCallback((tableId: string, rowIndex: number) =>
    doDeleteRows(tableId, [rowIndex]), [doDeleteRows]);

  const latestUndo = undoStackRef.current.at(-1);
  const canUndo = Boolean(latestUndo && (latestUndo.type !== 'paste' || !latestUndo.pending));

  const doUndo = useCallback((): ValidationError[] => {
    const entry = undoStackRef.current.at(-1);
    if (!entry) return [];
    if (entry.type === 'paste' && entry.pending) {
      return [{ message: 'Wait for the paste to finish saving before undoing it.', rowIndex: -1 }];
    }
    undoStackRef.current.pop();

    const rows = rowsRef.current.get(entry.tableId);
    if (!rows) return [];

    if (entry.type === 'update' && entry.column && entry.oldValue !== undefined) {
      const row = rows.find(r => r[INTERNAL_ROW_ID] === entry.rowId);
      if (row) {
        const previous = row[entry.column] ?? '';
        row[entry.column] = entry.oldValue;
        void persistUpdates(entry.tableId, [{
          row, entry: { ...entry, column: entry.column, oldValue: previous, newValue: entry.oldValue },
        }]);
      }
    } else if (entry.type === 'paste') {
      const rowsById = new Map(rows.map(row => [row[INTERNAL_ROW_ID], row]));
      const updates = entry.updates.flatMap(update => {
        const row = rowsById.get(update.rowId);
        if (!row) return [];
        const previous = row[update.column] ?? '';
        row[update.column] = update.oldValue;
        return [{ row, entry: { ...update, oldValue: previous, newValue: update.oldValue } }];
      });
      void savePaste(entry.tableId, updates, []);
    } else if (entry.type === 'insert') {
      const idx = rows.findIndex(r => r[INTERNAL_ROW_ID] === entry.rowId);
      if (idx >= 0) {
        rows.splice(idx, 1);
        if (activeBookId) {
          api.deleteRow(activeBookId, entry.tableId, entry.rowId).catch(console.error);
        }
      }
    } else if (entry.type === 'delete' && entry.row) {
      rows.push(entry.row);
      if (activeBookId) {
        api.insertRow(activeBookId, entry.tableId, entry.row).catch(console.error);
      }
    }

    bump();
    return [];
  }, [activeBookId, bump, persistUpdates, savePaste]);

  // ---- Chart sheets ----
  const getChartSheet = useCallback((id: string) => chartSheetsRef.current.get(id), []);

  const doCreateChartSheet = useCallback(async (name: string) => {
    if (!activeBookId) return;
    await api.createChart(activeBookId, name);
    chartSheetsRef.current.set(name, { name, charts: [], layout: [] });
    setChartSheetOrder(prev => [...prev, name]);
    bump();
  }, [activeBookId, bump]);

  const doDeleteChartSheet = useCallback(async (name: string) => {
    if (!activeBookId) return;
    await api.deleteChart(activeBookId, name);
    chartSheetsRef.current.delete(name);
    setChartSheetOrder(prev => prev.filter(id => id !== name));
    bump();
  }, [activeBookId, bump]);

  const doRenameChartSheet = useCallback(async (oldName: string, newName: string) => {
    if (!activeBookId) return;
    await api.updateChart(activeBookId, oldName, { name: newName });
    const chart = chartSheetsRef.current.get(oldName);
    if (chart) {
      chart.name = newName;
      chartSheetsRef.current.delete(oldName);
      chartSheetsRef.current.set(newName, chart);
    }
    setChartSheetOrder(prev => prev.map(id => id === oldName ? newName : id));
    bump();
  }, [activeBookId, bump]);

  const doUpdateChartSheet = useCallback(async (name: string, charts: ChartConfig[], layout: ChartLayoutItem[]) => {
    if (!activeBookId) return;
    const sheet = chartSheetsRef.current.get(name);
    if (sheet) { sheet.charts = charts; sheet.layout = layout; }
    await api.updateChart(activeBookId, name, { charts: { charts, layout } });
  }, [activeBookId]);

  // ---- View sheets ----
  const getViewSheet = useCallback((id: string) => viewSheetsRef.current.get(id), []);

  const doCreateViewSheet = useCallback(async (
    name: string,
    tableName: string,
    viewType: ViewSheet['viewType'],
    dateColumn?: string,
  ) => {
    if (!activeBookId) return;
    await api.createView(activeBookId, name, tableName, viewType, dateColumn);
    viewSheetsRef.current.set(name, { name, tableName, viewType, dateColumn });
    setViewSheetOrder(prev => [...prev, name]);
    bump();
  }, [activeBookId, bump]);

  const doDeleteViewSheet = useCallback(async (name: string) => {
    if (!activeBookId) return;
    await api.deleteView(activeBookId, name);
    viewSheetsRef.current.delete(name);
    setViewSheetOrder(prev => prev.filter(id => id !== name));
    bump();
  }, [activeBookId, bump]);

  const doRenameViewSheet = useCallback(async (oldName: string, newName: string) => {
    if (!activeBookId) return;
    await api.updateView(activeBookId, oldName, { name: newName });
    const view = viewSheetsRef.current.get(oldName);
    if (view) {
      view.name = newName;
      viewSheetsRef.current.delete(oldName);
      viewSheetsRef.current.set(newName, view);
    }
    setViewSheetOrder(prev => prev.map(id => id === oldName ? newName : id));
    bump();
  }, [activeBookId, bump]);

  const doUpdateViewSheet = useCallback(async (
    name: string,
    updates: Partial<Pick<ViewSheet, 'name' | 'tableName' | 'viewType' | 'dateColumn' | 'hideSourceTableTab'>>,
  ) => {
    if (!activeBookId) return;
    const view = viewSheetsRef.current.get(name);
    if (view) Object.assign(view, updates);
    await api.updateView(activeBookId, name, {
      ...(updates.name !== undefined ? { name: updates.name } : {}),
      ...(updates.tableName !== undefined ? { tableName: updates.tableName } : {}),
      ...(updates.viewType !== undefined ? { viewType: updates.viewType } : {}),
      ...('dateColumn' in updates ? { dateColumn: updates.dateColumn ?? null } : {}),
      ...('hideSourceTableTab' in updates ? { hideSourceTableTab: updates.hideSourceTableTab ?? false } : {}),
    });
    bump();
  }, [activeBookId, bump]);

  return {
    user,
    isLoading,
    booksLoading,
    rememberedAccount,
    signIn,
    signOut,

    books,
    activeBookId,
    activeBookName,
    activeBookRole,
    switchBook,
    refreshBooks,
    createBook,
    renameBook,
    deleteBook: doDeleteBook,

    bookReady,
    bookLoadError,
    reloadBookData,
    getRequiredTables,
    hasRows,
    loadRows,
    tableIds: bookReady ? tableOrder : [],
    activeTableId,
    setActiveTableId,
    getSchema,
    getRows,
    setRows: (tableId: string, rows: Row[]) => { rowsRef.current.set(tableId, rows); bump(); },
    createTable: doCreateTable,
    deleteTable: doDeleteTable,
    renameTable: doRenameTable,
    renameColumn: doRenameColumn,
    reorderTables: doReorderTables,
    reorderCharts: doReorderCharts,
    reorderViews: doReorderViews,
    reorderTablesTo: doReorderTablesTo,
    reorderChartsTo: doReorderChartsTo,
    reorderViewsTo: doReorderViewsTo,
    sortedSheets,
    reorderAllSheetsTo: doReorderAllSheetsTo,
    updateSchema: doUpdateSchema,

    applyEdit,
    applyPaste,
    insertRow: doInsertRow,
    deleteRow: doDeleteRow,
    deleteRows: doDeleteRows,

    undo: doUndo,
    canUndo,

    chartSheetIds: chartSheetOrder,
    getChartSheet,
    createChartSheet: doCreateChartSheet,
    deleteChartSheet: doDeleteChartSheet,
    renameChartSheet: doRenameChartSheet,
    updateChartSheet: doUpdateChartSheet,

  viewSheetIds: viewSheetOrder,
  getViewSheet,
  createViewSheet: doCreateViewSheet,
  deleteViewSheet: doDeleteViewSheet,
  renameViewSheet: doRenameViewSheet,
  updateViewSheet: doUpdateViewSheet,

    reportSheets: reportSheets ?? [],
    updateReportTab,
    removeReportTab,

    getReferencedRow,
    getReferenceRows,
    resolveColumnPath,
    resolveCalculatedValue,
    resolveColumnPathLabel,
    resolveColumnPathLeafLabel,
    getColumnPaths,

    revision,
  };
}

function rewritePath(path: string, oldName: string, newName: string): string {
  return path.split('.').map(p => p === oldName ? newName : p).join('.');
}

// Rewrites a column expression that may include a date feature suffix, e.g. "col:year" or "ref.col:month"
function rewriteColumnExpr(expr: string, oldName: string, newName: string): string {
  const colonIdx = expr.indexOf(':');
  if (colonIdx === -1) return rewritePath(expr, oldName, newName);
  return rewritePath(expr.slice(0, colonIdx), oldName, newName) + expr.slice(colonIdx);
}
