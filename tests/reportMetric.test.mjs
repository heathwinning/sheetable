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
  assert.equal(metricValue(state, 'Orders', 'count'), '6');
  for (const [aggregate, expected] of Object.entries({ sum: '6', avg: '2', min: '-4', max: '10' })) {
    assert.equal(metricValue(state, 'Orders', aggregate, column), expected);
  }
  assert.equal(metricValue(state, 'Orders', 'sum', { ...column, type: 'calculated', displayFormat: 'usd' }), '12.00 USD');
});

test('empty metrics distinguish zero totals from missing observations', () => {
  const empty = { getRows: () => [] };
  for (const aggregate of metricAggregates) {
    assert.equal(metricValue(empty, 'Orders', aggregate, column), ['count', 'sum'].includes(aggregate) ? '0' : '—');
  }
});
