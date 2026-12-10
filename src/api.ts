import type { ReportAssetPage, ReportDefinition, ReportSheet, ReportSummary, SheetOrderEntry } from '../shared/reportTypes';
import type { BackupPayload } from '../shared/backupTypes';
import type { SessionUser, BookInfo, BookMember, BookInvite, TableSchema, Row, ChartSheet, ViewSheet } from './types';

const BASE = '/api';

async function request<T>(path: string, init?: RequestInit): Promise<T> {
  const res = await fetch(`${BASE}${path}`, {
    ...init,
    headers: {
      'Content-Type': 'application/json',
      ...init?.headers,
    },
  });
  if (!res.ok) {
    const body = await res.json().catch(() => ({ error: res.statusText })) as { error?: string };
    throw new Error(body.error ?? `HTTP ${res.status}`);
  }
  return res.json() as Promise<T>;
}

// ---- Auth ----

export function loginUrl(loginHint?: string): string {
  const path = `${BASE}/auth/login`;
  return loginHint ? `${path}?${new URLSearchParams({ login_hint: loginHint })}` : path;
}

export async function getMe(): Promise<SessionUser> {
  return request('/auth/me');
}

export async function logout(): Promise<void> {
  await request('/auth/logout', { method: 'POST' });
}

// ---- Books ----

export async function listBooks(): Promise<BookInfo[]> {
  return request('/books');
}

export async function createBook(name: string): Promise<{ id: string; name: string }> {
  return request('/books', { method: 'POST', body: JSON.stringify({ name }) });
}

export async function renameBook(bookId: string, name: string): Promise<void> {
  await request(`/books/${bookId}`, { method: 'PATCH', body: JSON.stringify({ name }) });
}

export async function deleteBook(bookId: string): Promise<void> {
  await request(`/books/${bookId}`, { method: 'DELETE' });
}

export async function reorderSheets(bookId: string, tableOrder?: string[], chartOrder?: string[]): Promise<void> {
  await request(`/books/${bookId}`, {
    method: 'PATCH',
    body: JSON.stringify({ tableOrder, chartOrder }),
  });
}

export async function reorderAllSheets(bookId: string, sheetOrder: SheetOrderEntry[]): Promise<void> {
  await request(`/books/${bookId}`, {
    method: 'PATCH',
    body: JSON.stringify({ sheetOrder }),
  });
}

// ---- Members ----

export async function listMembers(bookId: string): Promise<{ members: BookMember[]; invites: BookInvite[] }> {
  return request(`/books/${bookId}/members`);
}

export async function addMember(bookId: string, email: string, role: string): Promise<{ ok: boolean; invited?: boolean }> {
  return request(`/books/${bookId}/members`, { method: 'POST', body: JSON.stringify({ email, role }) });
}

export async function removeMember(bookId: string, userId: string): Promise<void> {
  await request(`/books/${bookId}/members/${userId}`, { method: 'DELETE' });
}

export async function cancelInvite(bookId: string, email: string): Promise<void> {
  await request(`/books/${bookId}/invites/${encodeURIComponent(email)}`, { method: 'DELETE' });
}

export async function getInviteStatus(bookId: string): Promise<{ bookName: string; status: string; role?: string }> {
  return request(`/books/${bookId}/invite`);
}

export async function acceptInvite(bookId: string): Promise<{ ok: boolean; role: string }> {
  return request(`/books/${bookId}/invite`, { method: 'POST' });
}

// ---- Tables ----

interface ApiTable {
  name: string;
  displayOrder: number;
  uniqueKeys: string[];
  defaultSort?: { column: string; direction: 'asc' | 'desc' }[];
  draftRowPosition: string;
  /** Legacy: migrated to columns with type='calculated' on load */
  calculatedColumns?: { name: string; expression: string; showInGrid?: boolean }[];
  columns: {
    name: string;
    displayName?: string;
    type: string;
    refTable?: string;
    refDisplayColumns?: string[];
    refSearchColumns?: string[];
    expression?: string;
    showInGrid?: boolean;
    listOf?: string;
    defaultValue?: string;
    displayFormat?: string;
  }[];
}

export async function listTables(bookId: string): Promise<TableSchema[]> {
  const tables = await request<ApiTable[]>(`/books/${bookId}/tables`);
  return tables.map(t => {
    const baseCols = t.columns.map(c => ({
      name: c.name,
      displayName: c.displayName,
      type: c.type as TableSchema['columns'][0]['type'],
      refTable: c.refTable,
      refDisplayColumns: c.refDisplayColumns,
      refSearchColumns: c.refSearchColumns,
      expression: c.expression,
      showInGrid: c.showInGrid,
      listOf: c.listOf as import('./types').ListItemType | undefined,
      defaultValue: c.defaultValue,
      displayFormat: c.displayFormat,
    }));
    // Migrate legacy calculatedColumns into the columns array
    const legacyCalcCols = (t.calculatedColumns ?? []).map(calc => ({
      name: calc.name,
      type: 'calculated' as const,
      expression: calc.expression,
      showInGrid: calc.showInGrid,
    }));
    const calcNames = new Set(legacyCalcCols.map(c => c.name));
    const columns = [
      ...baseCols.filter(c => !calcNames.has(c.name)),
      ...legacyCalcCols,
    ];
    return {
      name: t.name,
      columns,
      uniqueKeys: t.uniqueKeys,
      defaultSort: t.defaultSort,
      draftRowPosition: t.draftRowPosition as 'top' | 'bottom',
    };
  });
}

export async function createTable(bookId: string, schema: TableSchema, rows?: Row[]): Promise<void> {
  await request(`/books/${bookId}/tables`, {
    method: 'POST',
    body: JSON.stringify({
      name: schema.name,
      columns: schema.columns.map(c => ({
        name: c.name,
        displayName: c.displayName,
        type: c.type,
        width: c.width,
        refTable: c.refTable,
        refDisplayColumns: c.refDisplayColumns,
        refSearchColumns: c.refSearchColumns,
        expression: c.expression,
        showInGrid: c.showInGrid,
        listOf: c.listOf,
        defaultValue: c.defaultValue,
        displayFormat: c.displayFormat,
      })),
      uniqueKeys: schema.uniqueKeys,
      defaultSort: schema.defaultSort,
      draftRowPosition: schema.draftRowPosition,
    }),
  });

  // Insert rows in bulk if provided
  if (rows?.length) {
    const operations = rows.map((row, i) => ({
      type: 'insert' as const,
      rowId: row._rowId || String(i + 1),
      data: Object.fromEntries(
        Object.entries(row).filter(([k]) => k !== '_rowId').map(([k, v]) => [k, String(v ?? '')])
      ),
    }));
    await bulkRowOps(bookId, schema.name, operations);
  }
}

export async function renameTable(bookId: string, oldName: string, newName: string): Promise<void> {
  await request(`/books/${bookId}/tables/${encodeURIComponent(oldName)}`, {
    method: 'PATCH',
    body: JSON.stringify({ name: newName }),
  });
}

export async function deleteTable(bookId: string, name: string): Promise<void> {
  await request(`/books/${bookId}/tables/${encodeURIComponent(name)}`, { method: 'DELETE' });
}

export interface ColumnValueMigration {
  columnName: string;
  rows: { rowId: string; value: string }[];
}

export async function updateTableSchema(bookId: string, name: string, schema: TableSchema, migration?: ColumnValueMigration): Promise<void> {
  await request(`/books/${bookId}/tables/${encodeURIComponent(name)}/schema`, {
    method: 'PUT',
    body: JSON.stringify({
      columns: schema.columns.map(c => ({
        name: c.name,
        displayName: c.displayName,
        type: c.type,
        width: c.width,
        refTable: c.refTable,
        refDisplayColumns: c.refDisplayColumns,
        refSearchColumns: c.refSearchColumns,
        expression: c.expression,
        showInGrid: c.showInGrid,
        listOf: c.listOf,
        defaultValue: c.defaultValue,
        displayFormat: c.displayFormat,
      })),
      uniqueKeys: schema.uniqueKeys,
      defaultSort: schema.defaultSort,
      draftRowPosition: schema.draftRowPosition,
      calculatedColumns: undefined,
      ...(migration ? { columnValueMigration: migration } : {}),
    }),
  });
}

// ---- Rows ----

export async function listRows(bookId: string, tableName: string): Promise<Row[]> {
  return request(`/books/${bookId}/tables/${encodeURIComponent(tableName)}/rows`);
}

export async function insertRow(bookId: string, tableName: string, row: Row): Promise<void> {
  await request(`/books/${bookId}/tables/${encodeURIComponent(tableName)}/rows`, {
    method: 'POST',
    body: JSON.stringify(row),
  });
}

export async function updateRow(bookId: string, tableName: string, rowId: string, data: Record<string, string>): Promise<void> {
  await request(`/books/${bookId}/tables/${encodeURIComponent(tableName)}/rows/${encodeURIComponent(rowId)}`, {
    method: 'PUT',
    body: JSON.stringify(data),
  });
}

export async function deleteRow(bookId: string, tableName: string, rowId: string): Promise<void> {
  await request(`/books/${bookId}/tables/${encodeURIComponent(tableName)}/rows/${encodeURIComponent(rowId)}`, {
    method: 'DELETE',
  });
}

export async function deleteRows(bookId: string, tableName: string, rowIds: string[]): Promise<void> {
  const operations = rowIds.map(rowId => ({ type: 'delete' as const, rowId }));
  await bulkRowOps(bookId, tableName, operations);
}

export async function bulkRowOps(
  bookId: string,
  tableName: string,
  operations: Array<{ type: 'insert' | 'update' | 'delete'; rowId: string; data?: Record<string, string> }>,
): Promise<void> {
  await request(`/books/${bookId}/tables/${encodeURIComponent(tableName)}/rows/bulk`, {
    method: 'POST',
    body: JSON.stringify({ operations }),
  });
}

// ---- Charts ----

export async function listCharts(bookId: string): Promise<ChartSheet[]> {
  return request(`/books/${bookId}/charts`);
}

export async function createChart(bookId: string, name: string, tableName?: string): Promise<void> {
  await request(`/books/${bookId}/charts`, {
    method: 'POST',
    body: JSON.stringify({ name, tableName }),
  });
}

export async function updateChart(
  bookId: string,
  name: string,
  updates: Partial<{ name: string; tableName: string; mode: string; charts: unknown; displayOrder: number }>,
): Promise<void> {
  await request(`/books/${bookId}/charts/${encodeURIComponent(name)}`, {
    method: 'PATCH',
    body: JSON.stringify(updates),
  });
}

export async function deleteChart(bookId: string, name: string): Promise<void> {
  await request(`/books/${bookId}/charts/${encodeURIComponent(name)}`, { method: 'DELETE' });
}

// ---- View sheets ----

export async function listViews(bookId: string): Promise<ViewSheet[]> {
  return request(`/books/${bookId}/views`);
}

export async function createView(
  bookId: string,
  name: string,
  tableName: string,
  viewType: ViewSheet['viewType'],
  dateColumn?: string,
): Promise<void> {
  await request(`/books/${bookId}/views`, {
    method: 'POST',
    body: JSON.stringify({ name, tableName, viewType, dateColumn }),
  });
}

export async function updateView(
  bookId: string,
  name: string,
  updates: Partial<{ name: string; tableName: string; viewType: string; dateColumn: string | null; hideSourceTableTab: boolean; displayOrder: number }>,
): Promise<void> {
  await request(`/books/${bookId}/views/${encodeURIComponent(name)}`, {
    method: 'PATCH',
    body: JSON.stringify(updates),
  });
}

export async function deleteView(bookId: string, name: string): Promise<void> {
  await request(`/books/${bookId}/views/${encodeURIComponent(name)}`, { method: 'DELETE' });
}

// ---- Reports ----

export function listReports(bookId: string): Promise<ReportSummary[]> {
  return request(`/books/${bookId}/reports`);
}

export function getReport(bookId: string, id: string): Promise<ReportSheet> {
  return request(`/books/${bookId}/reports/${encodeURIComponent(id)}`);
}

export function createReport(bookId: string, name: string, definition: ReportDefinition): Promise<ReportSheet> {
  return request(`/books/${bookId}/reports`, { method: 'POST', body: JSON.stringify({ name, definition }) });
}

export function updateReport(bookId: string, report: ReportSheet): Promise<ReportSheet> {
  return request(`/books/${bookId}/reports/${encodeURIComponent(report.id)}`, { method: 'PATCH', body: JSON.stringify(report) });
}

export async function deleteReport(bookId: string, id: string): Promise<void> {
  await request(`/books/${bookId}/reports/${encodeURIComponent(id)}`, { method: 'DELETE' });
}

// ---- Images ----

export function listReportAssets(bookId: string, cursor?: string): Promise<ReportAssetPage> {
  return request(`/books/${bookId}/images${cursor ? `?cursor=${encodeURIComponent(cursor)}` : ''}`);
}

export async function getUploadUrl(bookId: string, filename: string): Promise<{ key: string; uploadUrl: string }> {
  return request(`/books/${bookId}/images/upload-url`, {
    method: 'POST',
    body: JSON.stringify({ filename }),
  });
}

export async function uploadImage(uploadUrl: string, file: File): Promise<void> {
  const res = await fetch(uploadUrl, {
    method: 'PUT',
    headers: { 'Content-Type': file.type },
    body: file,
  });
  if (!res.ok) throw new Error('Image upload failed');
  try {
    const thumb = await createThumbnail(file);
    if (thumb) await uploadThumbnail(uploadUrl, thumb);
  } catch { /* thumbnails are backfilled lazily */ }
}

const THUMB_MAX_SIZE = 192;

export async function createThumbnail(source: Blob): Promise<Blob | null> {
  const bitmap = await createImageBitmap(source);
  try {
    const scale = Math.min(1, THUMB_MAX_SIZE / Math.max(bitmap.width, bitmap.height));
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.round(bitmap.width * scale));
    canvas.height = Math.max(1, Math.round(bitmap.height * scale));
    canvas.getContext('2d')?.drawImage(bitmap, 0, 0, canvas.width, canvas.height);
    return await new Promise<Blob | null>(resolve => canvas.toBlob(resolve, 'image/webp', 0.8));
  } finally {
    bitmap.close();
  }
}

export async function uploadThumbnail(imageUploadUrl: string, thumb: Blob): Promise<boolean> {
  const res = await fetch(`${imageUploadUrl}?thumb=1`, {
    method: 'PUT',
    headers: { 'Content-Type': thumb.type || 'image/webp' },
    body: thumb,
  });
  return res.ok;
}

export function imageUrl(bookId: string, key: string): string {
  return `${BASE}/books/${bookId}/images/${encodeURIComponent(key)}`;
}

export function thumbnailUrl(bookId: string, key: string): string {
  return `${imageUrl(bookId, key)}?thumb=1`;
}

// ---- Export / Backup ----

export type { BackupPayload as ExportPayload };

export async function exportBook(bookId: string): Promise<BackupPayload> {
  return request(`/books/${bookId}/export`);
}

export async function importBook(data: BackupPayload): Promise<{ bookId: string; bookName: string; tableCount: number; rowCount: number; viewCount: number; chartCount: number }> {
  return request('/backup/restore', { method: 'POST', body: JSON.stringify(data) });
}

// ---- Snapshots ----

export interface SnapshotMeta {
  id: string;
  bookId: string;
  label: string | null;
  createdAt: string;
  tableCount: number;
  rowCount: number;
  viewCount: number;
  chartCount: number;
}

export interface SnapshotDetail extends SnapshotMeta {
  data: BackupPayload;
}

export async function listSnapshots(bookId: string): Promise<SnapshotMeta[]> {
  return request(`/books/${bookId}/snapshots`);
}

export async function createSnapshot(bookId: string, label?: string): Promise<SnapshotMeta> {
  return request(`/books/${bookId}/snapshots`, {
    method: 'POST',
    body: JSON.stringify({ label }),
  });
}

export async function getSnapshot(bookId: string, snapshotId: string): Promise<SnapshotDetail> {
  return request(`/books/${bookId}/snapshots/${encodeURIComponent(snapshotId)}`);
}

export async function deleteSnapshot(bookId: string, snapshotId: string): Promise<void> {
  await request(`/books/${bookId}/snapshots/${encodeURIComponent(snapshotId)}`, { method: 'DELETE' });
}

export async function restoreSnapshot(bookId: string, snapshotId: string): Promise<{ bookId: string; bookName: string; tableCount: number; rowCount: number; viewCount: number; chartCount: number }> {
  return request(`/books/${bookId}/snapshots/${encodeURIComponent(snapshotId)}/restore`, { method: 'POST' });
}

export async function restoreSnapshotTable(bookId: string, snapshotId: string, tableName: string, replace?: boolean): Promise<{ tableName: string; rowCount: number; replaced?: boolean }> {
  return request(`/books/${bookId}/snapshots/${encodeURIComponent(snapshotId)}/restore-table`, {
    method: 'POST',
    body: JSON.stringify({ tableName, replace }),
  });
}

export async function swapRestoredTable(bookId: string, restoredName: string): Promise<{ originalName: string; newName: string; oldName: string }> {
  return request(`/books/${bookId}/swap-restored`, {
    method: 'POST',
    body: JSON.stringify({ restoredName }),
  });
}

// ---- Snapshot Schedule ----

export interface SnapshotSchedule {
  enabled: boolean;
  intervalDays: number;
  nextRunAt: string | null;
  updatedAt: string | null;
}

export async function getSnapshotSchedule(bookId: string): Promise<SnapshotSchedule> {
  return request(`/books/${bookId}/snapshot-schedule`);
}

export async function updateSnapshotSchedule(bookId: string, updates: Partial<SnapshotSchedule>): Promise<SnapshotSchedule> {
  return request(`/books/${bookId}/snapshot-schedule`, {
    method: 'PUT',
    body: JSON.stringify(updates),
  });
}

// ---- Import ----

export async function importCsv(bookId: string, tableName: string, csvText: string): Promise<{ name: string; rowCount: number }> {
  return request(`/books/${bookId}/import/csv`, {
    method: 'POST',
    body: JSON.stringify({ tableName, csvText }),
  });
}

export async function fetchGoogleSheetList(bookId: string, spreadsheetId: string): Promise<{ title: string; sheets: { sheetId: number; title: string; index: number }[] }> {
  return request(`/books/${bookId}/import/google-sheet?spreadsheetId=${encodeURIComponent(spreadsheetId)}`);
}

export async function fetchGoogleSheet(bookId: string, spreadsheetId: string, gid?: number): Promise<{ csvText: string }> {
  return request(`/books/${bookId}/import/google-sheet`, {
    method: 'POST',
    body: JSON.stringify({ spreadsheetId, gid }),
  });
}

export async function fetchCsvFromUrl(bookId: string, url: string): Promise<{ csvText: string }> {
  return request(`/books/${bookId}/import/fetch-url`, {
    method: 'POST',
    body: JSON.stringify({ url }),
  });
}
