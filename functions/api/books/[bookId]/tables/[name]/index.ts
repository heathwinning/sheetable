import type { Env, RequestData } from '../../../../../lib';
import { json, error, requireUser, requireEditor } from '../../../../../lib';

// Helper to resolve table name → _tables.id
async function resolveTable(db: D1Database, bookId: string, name: string) {
  return db.prepare(
    'SELECT id FROM _tables WHERE book_id = ? AND name = ? AND restore_pending = 0'
  ).bind(bookId, name).first<{ id: number }>();
}

// PATCH /api/books/:bookId/tables/:name → rename table or reorder
export const onRequestPatch: PagesFunction<Env, 'bookId' | 'name', RequestData> = async (context) => {
  requireUser(context.data);
  requireEditor(context.data);

  const bookId = context.params.bookId as string;
  const name = decodeURIComponent(context.params.name as string);
  const body = await context.request.json() as { name?: string; displayOrder?: number };

  const table = await resolveTable(context.env.DB, bookId, name);
  if (!table) return error('Table not found', 404);

  const stmts: D1PreparedStatement[] = [];

  const newName = body.name?.trim();
  if (newName && newName !== name) {
    stmts.push(
      context.env.DB.prepare('UPDATE _tables SET name = ? WHERE id = ?').bind(newName, table.id),
      context.env.DB.prepare(
        `WITH RECURSIVE reports AS (
           SELECT id, definition FROM _report_sheets WHERE book_id = ?
         ), candidates AS (
           SELECT reports.id AS report_id, root.value AS block,
                  '$.data.content[' || root.key || ']' AS path
           FROM reports JOIN json_each(reports.definition, '$.data.content') AS root
           UNION ALL
           SELECT reports.id AS report_id, child.value AS block,
                  '$.data.content[' || root.key || '].props.' || slot.key || '[' || child.key || ']' AS path
           FROM reports
           JOIN json_each(reports.definition, '$.data.content') AS root
           JOIN json_each(root.value, '$.props') AS slot
           JOIN json_each(CASE WHEN slot.type = 'array' THEN slot.value ELSE '[]' END) AS child
           WHERE json_extract(root.value, '$.type') = 'Grid'
             AND slot.key GLOB 'cell_[0-5]_[0-5]'
         ), matches AS (
           SELECT report_id, path,
                  row_number() OVER (PARTITION BY report_id ORDER BY path) AS step,
                  count(*) OVER (PARTITION BY report_id) AS total
           FROM candidates
           WHERE json_extract(block, '$.type') = 'Table'
             AND json_extract(block, '$.props.table') = ?
         ), rewrite(report_id, step, total, definition) AS (
           SELECT matches.report_id, matches.step, matches.total,
                  json_set(reports.definition, matches.path || '.props.table', ?)
           FROM matches JOIN reports ON reports.id = matches.report_id
           WHERE matches.step = 1
           UNION ALL
           SELECT rewrite.report_id, matches.step, matches.total,
                  json_set(rewrite.definition, matches.path || '.props.table', ?)
           FROM rewrite JOIN matches
             ON matches.report_id = rewrite.report_id AND matches.step = rewrite.step + 1
         ), final AS (
           SELECT report_id, definition FROM rewrite WHERE step = total
         )
         UPDATE _report_sheets
         SET definition = final.definition, revision = revision + 1
         FROM final WHERE _report_sheets.id = final.report_id`
      ).bind(bookId, name, newName, newName),
    );
  }

  if (body.displayOrder !== undefined) {
    stmts.push(
      context.env.DB.prepare('UPDATE _tables SET display_order = ? WHERE id = ?')
        .bind(body.displayOrder, table.id)
    );
  }

  if (stmts.length > 0) {
    await context.env.DB.batch(stmts);
  }

  return json({ ok: true });
};

// DELETE /api/books/:bookId/tables/:name → drop table
export const onRequestDelete: PagesFunction<Env, 'bookId' | 'name', RequestData> = async (context) => {
  requireUser(context.data);
  requireEditor(context.data);

  const bookId = context.params.bookId as string;
  const name = decodeURIComponent(context.params.name as string);

  const table = await resolveTable(context.env.DB, bookId, name);
  if (!table) return error('Table not found', 404);

  await context.env.DB.batch([
    context.env.DB.prepare(`DROP TABLE IF EXISTS t_${table.id}`),
    context.env.DB.prepare('DELETE FROM _columns WHERE table_id = ?').bind(table.id),
    context.env.DB.prepare('DELETE FROM _tables WHERE id = ?').bind(table.id),
  ]);

  return json({ ok: true });
};
