import { after, test } from 'node:test';
import assert from 'node:assert/strict';
import { createServer } from 'vite';

const server = await createServer({
  configFile: false, server: { middlewareMode: true, hmr: false, ws: false, watch: null },
  optimizeDeps: { noDiscovery: true }, appType: 'custom',
});
after(() => server.close());

test('workbook chart sheets retain saved legend order', async () => {
  const { onRequestPatch } = await server.ssrLoadModule('/functions/api/books/[bookId]/charts/[name].ts');
  const { onRequestGet } = await server.ssrLoadModule('/functions/api/books/[bookId]/charts/index.ts');
  const chart = {
    id: 'sales', title: 'Sales', type: 'bar', table: 'Orders', xColumn: 'Date',
    yColumn: 'Amount', aggregate: 'sum', groupBy: 'Region',
  };
  const sheet = {
    charts: [chart, ...['plot', 'reverse', 'desc'].map(legendOrder => ({ ...chart, id: legendOrder, legendOrder }))],
    layout: [],
  };
  let savedCharts;
  const DB = {
    prepare: () => ({
      bind: (...values) => ({
        run: async () => { [savedCharts] = values; },
        all: async () => ({ results: [{ name: 'Dashboard', charts: savedCharts }] }),
      }),
    }),
  };
  const context = {
    params: { bookId: 'book', name: 'Dashboard' },
    env: { DB },
    data: { user: { id: 'user' }, bookRole: 'editor' },
  };
  const updated = await onRequestPatch({ ...context, request: new Request('https://sheetable.test', {
    method: 'PATCH', body: JSON.stringify({ charts: sheet }),
  }) });
  assert.equal(updated.ok, true);
  const listed = await onRequestGet(context);
  const [saved] = await listed.json();
  assert.deepEqual(saved.charts, sheet);
});
