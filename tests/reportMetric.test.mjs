import { after, test } from 'node:test';
import assert from 'node:assert/strict';
import { createServer } from 'vite';

const server = await createServer({
  configFile: false, server: { middlewareMode: true, hmr: false, watch: null },
  optimizeDeps: { noDiscovery: true }, appType: 'custom',
});
after(() => server.close());
const { isReportDefinition, metricAggregates } = await server.ssrLoadModule('/shared/reportTypes.ts');
const { metricValue } = await server.ssrLoadModule('/src/reportMetric.ts');
const { getChartFilters } = await server.ssrLoadModule('/src/chartFilters.ts');
const definition = content => ({ version: 1, data: { root: { props: {} }, content } });
const metric = props => ({ type: 'Metric', props: { id: 'metric', title: 'Revenue', table: 'Orders', column: 'Amount', aggregate: 'sum', ...props } });

test('metrics accept each aggregate at the top level and in grids', () => {
  assert.deepEqual(metricAggregates, ['count', 'sum', 'avg', 'min', 'max']);
  for (const aggregate of metricAggregates) {
    const block = metric({ aggregate });
    assert.ok(isReportDefinition(definition([block])));
    const grid = { type: 'Grid', props: {
      id: 'grid', layout: { rows: 1, columns: 1, gap: 0, merges: [] }, cell_0_0: [block],
    } };
    assert.ok(isReportDefinition(definition([grid])));
  }
});

test('metrics require bounded string fields and a supported aggregate', () => {
  for (const field of ['title', 'table', 'column', 'aggregate']) {
    for (const value of [undefined, null, 1, {}, 'x'.repeat(20_001)]) {
      assert.equal(isReportDefinition(definition([metric({ [field]: value })])), false);
    }
  }
  assert.equal(isReportDefinition(definition([metric({ aggregate: 'median' })])), false);
  assert.ok(isReportDefinition(definition([metric({ title: '', table: '', column: '', aggregate: 'count' })])));
});

const state = {
  getRows: () => ['10', '', '  ', 'invalid', '-4', '0'].map(Amount => ({ Amount })),
  resolveCalculatedValue: (_table, row) => Number(row.Amount) * 2,
};
const column = { name: 'Amount', type: 'decimal' };

test('counts every row and computes numeric metrics with blanks excluded and zeros included', () => {
  assert.equal(metricValue(state, { table: 'Orders', aggregate: 'count' }), '6');
  for (const [aggregate, expected] of Object.entries({ sum: '6', avg: '2', min: '-4', max: '10' })) {
    assert.equal(metricValue(state, { table: 'Orders', aggregate }, column), expected);
  }
  assert.equal(metricValue(state, { table: 'Orders', aggregate: 'sum' }, { ...column, type: 'calculated', displayFormat: 'usd' }), '12.00 USD');
});

test('empty metrics distinguish zero totals from missing observations', () => {
  const empty = { getRows: () => [] };
  for (const aggregate of metricAggregates) {
    assert.equal(metricValue(empty, { table: 'Orders', aggregate }, column), ['count', 'sum'].includes(aggregate) ? '0' : '—');
  }
});

const orders = {
  getRows: () => [
    { Amount: '100', Region: 'East', Date: '2025-01-01' },
    { Amount: '200', Region: 'West', Date: '2025-01-02' },
    { Amount: '300', Region: 'East', Date: '2025-01-03' },
    { Amount: '400', Region: 'East', Date: '2024-01-03' },
  ],
  getColumnPaths: () => [
    { path: 'Amount', label: 'Amount', type: 'decimal' },
    { path: 'Region', label: 'Region', type: 'text' },
    { path: 'Date', label: 'Date', type: 'date' },
  ],
  resolveColumnPath: (_table, row, path) => row[path],
};

function settings(...entries) {
  const filters = entries.map(([column, type]) => ({ column, type }));
  const resolved = getChartFilters({ table: 'Orders', filters }, orders.getColumnPaths());
  return { filters, reportFilters: Object.fromEntries(resolved.map(({ key }, i) => [key, entries[i][2]])) };
}

test('card filters combine before aggregation and custom formats override column formats', () => {
  const filtering = settings(['Region', 'single', { values: ['East'] }],
    ['Date', 'range', { from: '2025-01-01', through: '2025-01-03' }]);
  const props = { table: 'Orders', aggregate: 'sum', filtering, valueFormat: '{value/1000:.2f} kg' };
  assert.equal(metricValue(orders, props, { ...column, displayFormat: 'usd' }), '0.40 kg');
  assert.equal(metricValue(orders, { ...props, aggregate: 'count', valueFormat: '{value} orders' }), '2 orders');
  assert.equal(metricValue(orders, { ...props, aggregate: 'avg', valueFormat: '' }, column), '200');
  assert.ok(isReportDefinition(definition([metric(props)])));
});

test('numeric ranges and date features work with multi-select, including empty matches', () => {
  const filtering = settings(['Amount', 'range', { from: '200', through: '300' }],
    ['Region', 'multi', { values: ['East', 'West'] }], ['Date:year', 'multi', { values: ['2025'] }]);
  const props = { table: 'Orders', aggregate: 'sum', filtering };
  assert.equal(metricValue(orders, props, column), '500');
  const none = settings(['Region', 'multi', { values: ['North'] }]);
  assert.equal(metricValue(orders, { ...props, filtering: none, aggregate: 'count' }), '0');
  assert.equal(metricValue(orders, { ...props, filtering: none, aggregate: 'max' }, column), '—');
});

test('card validation rejects malformed filter settings and formats', () => {
  for (const filtering of [null, [], { filters: [{ column: 'Amount', type: 'other' }] },
    { reportFilters: { key: { values: [1] } } }, { reportFilters: { key: { from: '1' } } }]) {
    assert.equal(isReportDefinition(definition([metric({ filtering })])), false);
  }
  assert.equal(isReportDefinition(definition([metric({ valueFormat: 4 })])), false);
});
