import { after, test } from 'node:test';
import assert from 'node:assert/strict';
import { createServer } from 'vite';

const server = await createServer({
  configFile: false, server: { middlewareMode: true, hmr: false, watch: null },
  optimizeDeps: { noDiscovery: true }, appType: 'custom',
});
after(() => server.close());
const { buildPlotData, getReportColorIndices, splitPieData } = await server.ssrLoadModule('/src/chartData.ts');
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

test('split pies keep repeated and sparse subcategories under their parent slices', () => {
  const source = [...rows, { ...rows[1], group: 'West' }, rows[0]];
  const { plot } = plotColors({ ...config, type: 'pie' }, source, source);
  assert.deepEqual(plot.seriesKeys, ['West', 'East', 'North']);
  assert.deepEqual(splitPieData(plot.data), {
    inner: [2, 4, 3],
    parentOrder: [1, 2, 0],
    outer: [
      { parent: 1, series: 0, value: 2, rank: 0, count: 2 },
      { parent: 1, series: 1, value: 2, rank: 1, count: 2 },
      { parent: 2, series: 2, value: 3, rank: 0, count: 1 },
      { parent: 0, series: 0, value: 2, rank: 0, count: 1 },
    ],
  });
});

test('split pie subcategories sort by total within each parent slice', () => {
  assert.deepEqual(splitPieData([
    { x: 'A', values: [8, 2] },
    { x: 'B', values: [7, 3] },
    { x: 'C', values: [8, 4, 5] },
  ]), {
    inner: [10, 10, 17],
    parentOrder: [2, 0, 1],
    outer: [
      { parent: 2, series: 0, value: 8, rank: 0, count: 3 },
      { parent: 2, series: 2, value: 5, rank: 1, count: 3 },
      { parent: 2, series: 1, value: 4, rank: 2, count: 3 },
      { parent: 0, series: 0, value: 8, rank: 0, count: 2 },
      { parent: 0, series: 1, value: 2, rank: 1, count: 2 },
      { parent: 1, series: 0, value: 7, rank: 0, count: 2 },
      { parent: 1, series: 1, value: 3, rank: 1, count: 2 },
    ],
  });
});

test('split pie totals include only drawable segments and preserve parent indices', () => {
  assert.deepEqual(splitPieData([{ x: 'A', values: [0, null] }, { x: 'B', values: [-2, 5] }]), {
    inner: [0, 5], parentOrder: [1, 0],
    outer: [{ parent: 1, series: 1, value: 5, rank: 0, count: 1 }],
  });
});
