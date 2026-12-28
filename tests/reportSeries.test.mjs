import { after, test } from 'node:test';
import assert from 'node:assert/strict';
import { createServer } from 'vite';

const server = await createServer({
  configFile: false, server: { middlewareMode: true, hmr: false, watch: null },
  optimizeDeps: { noDiscovery: true }, appType: 'custom',
});
after(() => server.close());
const { buildPlotData, getReportColorIndices } = await server.ssrLoadModule('/src/chartData.ts');
const resolve = (_table, row, path) => row[path] ?? '';
const config = { id: 'chart', title: '', type: 'bar', table: 'events',
  xColumn: 'category', yColumn: 'value', aggregate: 'sum', groupBy: 'group' };
const rows = [
  { category: 'Z', group: 'West', value: '1', date: '2024-01-02' },
  { category: 'A', group: 'East', value: '2', date: '2022-05-02' },
  { category: 'B', group: 'North', value: '3', date: '2023-07-01' },
];
function plotColors(chart, source, filtered) {
  const plot = buildPlotData(chart, filtered, resolve, { getColumnPaths: () => [] });
  const colors = getReportColorIndices(chart, source, plot.data, plot.seriesKeys, resolve);
  return { plot, colors };
}

for (const type of ['bar', 'line', 'area']) {
  test(`${type} report series retain full-domain colors across filtering and row reordering`, () => {
    const chart = { ...config, type };
    const initial = plotColors(chart, rows, rows);
    assert.deepEqual(initial.plot.seriesKeys, ['West', 'East', 'North']);
    assert.deepEqual(initial.colors, { indices: [2, 0, 1], count: 3 });
    const filtered = plotColors(chart, [...rows].reverse(), [rows[2], rows[0]]);
    assert.deepEqual(filtered.plot.seriesKeys, ['North', 'West']);
    assert.deepEqual(filtered.colors, { indices: [1, 2], count: 3 });
  });
}

test('pie slice colors use the full X domain and retain plotted order', () => {
  const chart = { ...config, type: 'pie', groupBy: undefined };
  const result = plotColors(chart, [...rows].reverse(), [rows[0], rows[2]]);
  assert.deepEqual(result.plot.data.map(point => point.x), ['Z', 'B']);
  assert.deepEqual(result.colors, { indices: [2, 1], count: 3 });
});

test('date expressions use the same extraction as aggregation', () => {
  const chart = { ...config, groupBy: 'date:year' };
  const result = plotColors(chart, rows, [rows[0], rows[2]]);
  assert.deepEqual(result.plot.seriesKeys, ['2024', '2023']);
  assert.deepEqual(result.colors, { indices: [2, 1], count: 3 });
  const pie = plotColors({ ...chart, type: 'pie', xColumn: 'date:year', groupBy: undefined }, rows, [rows[2], rows[0]]);
  assert.deepEqual(pie.colors, { indices: [1, 2], count: 3 });
});

test('ungrouped reports use a single color', () => {
  const result = plotColors({ ...config, groupBy: undefined }, rows, rows);
  assert.deepEqual(result.colors, { indices: [0], count: 1 });
});
