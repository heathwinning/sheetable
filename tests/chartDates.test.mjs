import { after, test } from 'node:test';
import assert from 'node:assert/strict';
import { createServer } from 'vite';

const server = await createServer({
  configFile: false,
  server: { middlewareMode: true, hmr: false, watch: null },
  optimizeDeps: { noDiscovery: true },
  appType: 'custom',
});
after(() => server.close());
const { formatMonthDay } = await server.ssrLoadModule('/src/columnExpressions.ts');
const { buildPlotData } = await server.ssrLoadModule('/src/chartData.ts');
const { getInitialChartFilterValues, getChartFilters, applyChartFilters } = await server.ssrLoadModule('/src/chartFilters.ts');
const resolve = (_table, row, path) => row[path] ?? '';
const chart = (overrides = {}) => ({
  id: 'chart', title: '', type: 'line', table: 'events',
  xColumn: 'date:monthday', yColumn: 'value', aggregate: 'sum', ...overrides,
});
const rows = (...entries) => entries.map(([date, value]) => ({ date, value: String(value) }));
const columns = (type = 'date') => [{ path: 'date', label: 'Date', type }];
const plot = (config, data, type = 'date') => buildPlotData(config, data, resolve, { getColumnPaths: () => columns(type) });

test('short month labels sort in calendar order across years', () => {
  const data = rows(['2023-12-01', 2], ['2024-08-01', 3], ['2024-01-01', 4], ['2023-01-02', 5]);
  const format = new Intl.DateTimeFormat(undefined, { month: 'short' });
  assert.deepEqual(plot(chart({ xColumn: 'date:monthshort' }), data).data, [
    { x: format.format(new Date(2024, 0, 1)), values: [9] },
    { x: format.format(new Date(2024, 7, 1)), values: [3] },
    { x: format.format(new Date(2024, 11, 1)), values: [2] },
  ]);
});

for (const type of ['date', 'datetime']) {
  test(`${type} month/day combines years and sorts on a leap-year calendar`, () => {
    const suffix = type === 'datetime' ? 'T12:00:00' : '';
    const data = rows(['2023-03-01', 3], ['2024-02-29', 2], ['2024-03-01', 4], ['2023-02-28', 1])
      .map(row => ({ ...row, date: row.date + suffix }));
    assert.deepEqual(plot(chart(), data, type).data, [
      { x: Date.UTC(2000, 1, 28), values: [1] }, { x: Date.UTC(2000, 1, 29), values: [2] }, { x: Date.UTC(2000, 2, 1), values: [7] },
    ]);
    const grouped = plot(chart({ groupBy: 'date:year' }), data, type);
    assert.deepEqual(grouped.seriesKeys, ['2023', '2024']);
    assert.deepEqual(grouped.data.map(point => point.values), [[1, 0], [null, 2], [3, 4]]);
  });
}

test('month/day labels use the local date format without a year and skip missing dates', () => {
  const data = rows(['2025-12-31', 2], ['', 4], ['invalid', 8], ['2024-01-01', 1]);
  const points = plot(chart(), data).data;
  const format = new Intl.DateTimeFormat(undefined, { month: 'short', day: 'numeric' });
  assert.deepEqual(points.map(point => formatMonthDay(point.x)), [
    format.format(new Date(2024, 0, 1)), format.format(new Date(2025, 11, 31)),
  ]);
  assert.deepEqual(plot(chart({ xColumn: 'date:dayofyear' }), data).data.map(point => point.x), [1, 365]);
});

test('centered day-of-year buckets stay numeric when filling gaps', () => {
  const config = chart({
    xColumn: 'date:dayofyear', groupBy: 'date:year', yTransform: 'rolling',
    rollingWindow: { size: 3, unit: 'day', weighting: 'centered' },
  });
  const result = plot(config, rows(['2024-01-09', 4], ['2024-01-11', 4]));
  assert.deepEqual(result.data.map(point => point.x), [9, 10, 11]);
});

test('month/day rates use each series year across February', () => {
  const result = plot(chart({ groupBy: 'date:year', yTransform: 'rate' }), rows(
    ['2023-02-28', 10], ['2023-03-01', 14], ['2024-02-28', 10], ['2024-03-01', 14],
  ));
  assert.deepEqual(result.seriesKeys, ['2023', '2024']);
  assert.deepEqual(result.data, [
    { x: Date.UTC(2000, 1, 28), values: [null, null] }, { x: Date.UTC(2000, 2, 1), values: [4, 2] },
  ]);
});

test('centered month/day rolling fills calendar gaps and excludes nonleap February 29', () => {
  const result = plot(chart({ groupBy: 'date:year', yTransform: 'rolling', rollingWindow: { size: 3, unit: 'day', weighting: 'centered' } }), rows(
    ['2023-02-27', 4], ['2023-03-02', 4], ['2024-02-27', 4], ['2024-03-02', 4],
  ));
  assert.deepEqual(result.data, [
    { x: Date.UTC(2000, 1, 27), values: [null, null] },
    { x: Date.UTC(2000, 1, 28), values: [1, 1] },
    { x: Date.UTC(2000, 1, 29), values: [null, 0] },
    { x: Date.UTC(2000, 2, 1), values: [1, 1] },
    { x: Date.UTC(2000, 2, 2), values: [null, null] },
  ]);
});

for (const [feature, entries, expected, saved] of [
  ['year', ['2024-01-01', '2023-01-01'], [2023, 2024], '2023'],
  ['monthnum', ['2024-10-01', '2024-02-01'], [2, 10], '02'],
  ['week', ['2024-03-10', '2024-01-07'], [2, 11], '02'],
  ['weekofmonth', ['2024-01-28', '2024-01-01'], [1, 5], '01'],
  ['day', ['2024-01-10', '2024-01-02'], [2, 10], '02'],
  ['dayofyear', ['2024-04-09', '2024-01-02'], [2, 100], '002'],
]) {
  test(`${feature} has unpadded numeric order and restores a saved filter`, () => {
    const data = rows(...entries.map(date => [date, 1]));
    const config = chart({ xColumn: `date:${feature}`, filterColumn: `date:${feature}`, filterValue: saved });
    assert.deepEqual(plot(config, data).data.map(point => point.x), expected);
    const filters = getChartFilters(config, columns());
    const selections = getInitialChartFilterValues([config])[config.id];
    assert.deepEqual(selections[filters[0].key], { values: [String(Number(saved))] });
    assert.deepEqual(applyChartFilters(data, filters, selections, resolve, config.table), [data[1]]);
  });
}
