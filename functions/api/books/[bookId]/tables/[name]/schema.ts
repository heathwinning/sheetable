import type { Env, RequestData } from '../../../../../lib';
import { json, error, requireUser, requireEditor } from '../../../../../lib';

interface ColumnInput {
  name: string;
  displayName?: string;
  type: string;
  width?: number;
  refTable?: string;
  refDisplayColumns?: string[];
  refSearchColumns?: string[];
  expression?: string;
  showInGrid?: boolean;
  listOf?: string;
  defaultValue?: string;
  displayFormat?: string;
}

interface SchemaBody {
  columns?: ColumnInput[];
  uniqueKeys?: string[];
  defaultSort?: { column: string; direction: string }[];
  draftRowPosition?: string;
  calculatedColumns?: { name: string; displayName?: string; expression: string }[];
  columnValueMigration?: {
    columnName: string;
    rows: { rowId: string; value: string }[];
  };
}

const VALID_TYPES = new Set(['text', 'integer', 'decimal', 'date', 'datetime', 'bool', 'reference', 'image', 'calculated', 'list']);

/**
 * Validate a column name for safe interpolation into DDL.
 * Allows letters, digits, spaces, hyphens, underscores, and parentheses.
 * Rejects embedded double-quotes (which would break identifier quoting) and
 * names that are empty or over 64 chars.
 */
function isValidColumnName(name: string): boolean {
  if (!name || name.length > 64) return false;
  if (name.includes('"')) return false;
  return true;
}

// PUT /api/books/:bookId/tables/:name/schema → update column definitions and table settings
export const onRequestPut: PagesFunction<Env, 'bookId' | 'name', RequestData> = async (context) => {
  requireUser(context.data);
  requireEditor(context.data);

  const bookId = context.params.bookId as string;
  const name = decodeURIComponent(context.params.name as string);
  const body = await context.request.json() as SchemaBody;

  const table = await context.env.DB.prepare(
    'SELECT id FROM _tables WHERE book_id = ? AND name = ? AND restore_pending = 0'
  ).bind(bookId, name).first<{ id: number }>();

  if (!table) return error('Table not found', 404);

  const stmts: D1PreparedStatement[] = [];
  const columnValueMigration = body.columnValueMigration;
  if (columnValueMigration && !body.columns) {
    return error('column value migration requires a schema update');
  }

  // Update table-level settings
  stmts.push(
    context.env.DB.prepare(
      'UPDATE _tables SET unique_keys = ?, default_sort = ?, draft_position = ?, calculated_columns = ? WHERE id = ?'
    ).bind(
      JSON.stringify(body.uniqueKeys ?? []),
      body.defaultSort ? JSON.stringify(body.defaultSort) : null,
      body.draftRowPosition ?? 'bottom',
      body.calculatedColumns ? JSON.stringify(body.calculatedColumns) : null,
      table.id,
    )
  );

  if (body.columns) {
    // Validate
    for (const col of body.columns) {
      if (!col.name?.trim()) return error('column name is required');
      if (!isValidColumnName(col.name.trim())) return error(`invalid column name: "${col.name.trim()}"`);
      if (!VALID_TYPES.has(col.type)) return error(`invalid column type: ${col.type}`);
    }

    // Get existing columns
    const { results: existing } = await context.env.DB.prepare(
      `PRAGMA table_info(t_${table.id})`
    ).all<{ name: string }>();
    const existingNames = new Set(existing.map(c => c.name).filter(name => name.toLowerCase() !== '_rowid'));
    const newNames = new Set(body.columns.map(c => c.name.trim()));

    if (columnValueMigration) {
      if (typeof columnValueMigration.columnName !== 'string') return error('invalid migration column');
      const columnName = columnValueMigration.columnName.trim();
      const target = body.columns.find(col => col.name.trim().toLowerCase() === columnName?.toLowerCase());
      const existingActual = Array.from(existingNames).find(name => name.toLowerCase() === columnName?.toLowerCase());
      if (!columnName || !target || (target.type !== 'date' && target.type !== 'datetime') || !existingActual) {
        return error('column value migration must target an existing date or datetime column');
      }
      if (!Array.isArray(columnValueMigration.rows) || columnValueMigration.rows.some(row =>
        !row || typeof row.rowId !== 'string' || !/^\d+$/.test(row.rowId) || typeof row.value !== 'string'
      )) {
        return error('invalid column value migration rows');
      }
      const rowIds = columnValueMigration.rows.map(row => row.rowId);
      if (new Set(rowIds).size !== rowIds.length) return error('duplicate row in column value migration');
      columnValueMigration.columnName = target.name.trim();
    }

    // Delete removed columns
    stmts.push(
      context.env.DB.prepare('DELETE FROM _columns WHERE table_id = ?').bind(table.id)
    );

    // Insert all columns fresh (simpler than diffing)
    for (let i = 0; i < body.columns.length; i++) {
      const col = body.columns[i];
      stmts.push(
        context.env.DB.prepare(
          `INSERT INTO _columns (table_id, name, display_name, type, display_order, width, ref_table, ref_display, ref_search, expression, show_in_grid, list_of, default_value, display_format)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
        ).bind(
          table.id,
          col.name.trim(),
          col.displayName || null,
          col.type,
          i,
          col.width ?? null,
          col.refTable || null,
          col.refDisplayColumns ? JSON.stringify(col.refDisplayColumns) : null,
          col.refSearchColumns ? JSON.stringify(col.refSearchColumns) : null,
          col.expression || null,
          col.showInGrid ? 1 : 0,
          col.listOf || null,
          col.defaultValue || null,
          col.displayFormat || null,
        )
      );
    }

    // ALTER physical table: rename, add, or drop columns as needed
    // Build a case-insensitive map of existing column names for rename detection
    const existingLower = new Map<string, string>(); // lowercase → actual name
    for (const n of existingNames) existingLower.set(n.toLowerCase(), n);

    for (const col of body.columns) {
      const colName = col.name.trim();
      if (col.type === 'calculated') continue; // virtual — no physical column needed
      const existingActual = existingLower.get(colName.toLowerCase());
      if (!existingNames.has(colName)) {
        if (existingActual && existingActual !== colName) {
          // Case-only rename — use RENAME COLUMN to preserve data
          stmts.push(
            context.env.DB.prepare(`ALTER TABLE t_${table.id} RENAME COLUMN "${existingActual}" TO "${colName}"`)
          );
        } else if (!existingActual) {
          // Genuinely new column
          stmts.push(
            context.env.DB.prepare(`ALTER TABLE t_${table.id} ADD COLUMN "${colName}" TEXT NOT NULL DEFAULT ''`)
          );
        }
      }
    }

    // Build a case-insensitive map of new names for drop detection (exclude calculated)
    const newLower = new Set(body.columns.filter(c => c.type !== 'calculated').map(c => c.name.trim().toLowerCase()));

    for (const existingName of existingNames) {
      if (!newNames.has(existingName) && !newLower.has(existingName.toLowerCase())) {
        // Column truly removed (not just case-renamed)
        stmts.push(
          context.env.DB.prepare(`ALTER TABLE t_${table.id} DROP COLUMN "${existingName}"`)
        );
      }
    }

    if (columnValueMigration?.rows.length) {
      // Keep converted values in the same D1 batch as the schema metadata update.
      stmts.push(context.env.DB.prepare(
        `UPDATE t_${table.id} AS target
         SET "${columnValueMigration.columnName}" = json_extract(updates.value, '$.value')
         FROM json_each(?) AS updates
         WHERE target."_rowId" = CAST(json_extract(updates.value, '$.rowId') AS INTEGER)`
      ).bind(JSON.stringify(columnValueMigration.rows)));
    }
  }

  await context.env.DB.batch(stmts);

  return json({ ok: true });
};
