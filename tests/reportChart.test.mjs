import { after, test } from 'node:test';
import assert from 'node:assert/strict';
import { createServer } from 'vite';

const server = await createServer({
  configFile: false, server: { middlewareMode: true, hmr: false, watch: null },
  optimizeDeps: { noDiscovery: true }, appType: 'custom',
});
after(() => server.close());
const { encodeReportChart, decodeReportChart } = await server.ssrLoadModule('/shared/reportChart.ts');
const { isReportDefinition } = await server.ssrLoadModule('/shared/reportTypes.ts');
const chart = {
  id: 'chart', title: 'Sales', type: 'table', table: 'Orders', xColumn: 'Date:year',
  yColumn: 'Amount', aggregate: 'sum', tableRows: ['Region'], tableColumns: ['Date:year'],
  tablePercentChange: true, tableTotalPosition: 'none',
  filters: [{ column: 'Region', type: 'multi' }], reportPalette: 'Prism',
  reportPercentScale: 'zero', reportFilters: { region: { values: ['East'] }, date: { from: '2024-01-01', through: '' } },
};
const definition = content => ({ version: 1, data: { root: { props: {} }, content } });
const block = chart => ({ type: 'Chart', props: { id: 'chart-block', title: '', chart } });

test('embedded charts round trip with report settings and retain all chart properties', () => {
  assert.deepEqual(decodeReportChart(encodeReportChart(chart)), chart);
  assert.equal(isReportDefinition(definition([block(encodeReportChart(chart))])), true);
});

test('legacy links and empty selections remain valid', () => {
  for (const link of ['', JSON.stringify(['Dashboard', 'chart'])]) {
    assert.equal(decodeReportChart(link), undefined);
    assert.equal(isReportDefinition(definition([block(link)])), true);
  }
});

test('legend order round trips through report validation', () => {
  const groupedChart = { ...chart, type: 'bar', groupBy: 'Region' };
  for (const config of [groupedChart, ...['plot', 'reverse', 'desc'].map(legendOrder => ({ ...groupedChart, legendOrder }))]) {
    const encoded = encodeReportChart(config);
    assert.deepEqual(decodeReportChart(encoded), config);
    assert.equal(isReportDefinition(definition([block(encoded)])), true);
  }
  for (const legendOrder of ['default', null, 1]) {
    const encoded = encodeReportChart({ ...groupedChart, legendOrder });
    assert.equal(decodeReportChart(encoded), undefined);
    assert.equal(isReportDefinition(definition([block(encoded)])), false);
  }
});

test('pie labels survive report validation and accept only booleans', () => {
  for (const setting of ['showPieValue', 'showPiePercentage']) {
    for (const value of [true, false]) {
      const config = { ...chart, type: 'pie', [setting]: value };
      const encoded = encodeReportChart(config);
      assert.deepEqual(decodeReportChart(encoded), config);
      assert.ok(isReportDefinition(definition([block(encoded)])));
    }
    for (const value of ['true', 1, null, {}]) {
      const encoded = encodeReportChart({ ...chart, type: 'pie', [setting]: value });
      assert.equal(decodeReportChart(encoded), undefined);
      assert.equal(isReportDefinition(definition([block(encoded)])), false);
    }
  }
});

test('legacy ranking properties do not invalidate embedded charts', () => {
  for (const tableChangeRanking of [{ order: 'magnitude', limit: 5 }, { order: 'unknown' }]) {
    const encoded = encodeReportChart({ ...chart, tableChangeRanking });
    assert.ok(decodeReportChart(encoded));
    assert.ok(isReportDefinition(definition([block(encoded)])));
  }
});

test('malformed embedded charts cannot reach chart rendering', () => {
  for (const value of ['{', '{}', '{"type":"line"}',
    JSON.stringify({ ...chart, filters: [null] }),
    JSON.stringify({ ...chart, tableRows: 'Region' }),
    JSON.stringify({ ...chart, tableTotalPosition: 'unknown' }),
    JSON.stringify({ ...chart, reportPalette: 'unknown' }),
    JSON.stringify({ ...chart, reportFilters: { region: { values: [1] } } }),
    JSON.stringify({ ...chart, reportFilters: { region: { values: 'East', from: '', through: '' } } }),
    JSON.stringify({ ...chart, rollingWindow: { size: '3' } }),
  ]) {
    assert.equal(decodeReportChart(value), undefined);
    assert.equal(isReportDefinition(definition([block(value)])), false);
  }
});

test('large embedded charts use the report limit and work inside grids', () => {
  const large = encodeReportChart({ ...chart, tableRows: ['x'.repeat(30_000)] });
  const grid = { type: 'Grid', props: {
    id: 'grid', layout: { rows: 1, columns: 1, gap: 0, merges: [] }, cell_0_0: [block(large)],
  } };
  assert.equal(isReportDefinition(definition([grid])), true);
  assert.equal(isReportDefinition(definition([block(encodeReportChart({ ...chart, title: 'x'.repeat(250_000) }))])), false);
});

test('table and pivot colour settings survive validation and reject unsupported modes', () => {
  const pivot = { ...chart, reportValueScale: 'range', reportPercentScale: 'zero', reportScaleTotals: false };
  const table = { type: 'Table', props: { id: 'details', table: 'Orders', valueScale: 'range', scaleColumn: 'Amount' } };
  assert.deepEqual(decodeReportChart(encodeReportChart(pivot)), pivot);
  assert.ok(isReportDefinition(definition([table, block(encodeReportChart(pivot))])));
  assert.equal(isReportDefinition(definition([{ ...table, props: { ...table.props, valueScale: 'missing' } }])), false);
  assert.equal(decodeReportChart(encodeReportChart({ ...pivot, reportPercentScale: 'missing' })), undefined);
});

test('only published palette identifiers are accepted for reports and chart overrides', async () => {
  const { reportPalettes } = await server.ssrLoadModule('/shared/reportPalettes.ts');
  const { makeReportDefinition } = await server.ssrLoadModule('/src/reportTemplates.ts');
  const report = makeReportDefinition('Annual report', 'blank');
  assert.equal(report.data.root.props.chartPalette, 'Prism');
  for (const group of Object.values(reportPalettes)) {
    for (const chartPalette of Object.keys(group)) {
      report.data.root.props.chartPalette = chartPalette;
      report.data.content = [block(encodeReportChart({ ...chart, reportPalette: chartPalette }))];
      assert.ok(isReportDefinition(report));
    }
  }
  for (const invalid of ['theme', 'studio', 'classic', 'constructor', 'unknown']) {
    report.data.root.props.chartPalette = invalid;
    assert.equal(isReportDefinition(report), false);
    assert.equal(decodeReportChart(encodeReportChart({ ...chart, reportPalette: invalid })), undefined);
  }
});

test('palette settings persist at both levels and validate steps', () => {
  const config = { ...chart, reportPalette: 'BluYl', reportDirection: 'normal',
    reportPaletteStep: 3, reportValueScale: 'range-reversed', reportPercentScale: 'zero-reversed' };
  const report = definition([block(encodeReportChart(config))]);
  report.data.root.props.chartDirection = 'reverse';
  assert.ok(isReportDefinition(report));
  assert.deepEqual(decodeReportChart(encodeReportChart(config)), config);
  report.data.root.props.chartDirection = 'invalid';
  assert.equal(isReportDefinition(report), false);
  assert.equal(decodeReportChart(encodeReportChart({ ...config, reportDirection: 'invalid' })), undefined);
  for (const step of [0, 1.5, 12]) {
    assert.equal(decodeReportChart(encodeReportChart({ ...config, reportPaletteStep: step })), undefined);
  }
  const { reportPaletteStep: _step, ...legacyConfig } = config;
  const legacy = { ...legacyConfig, reportPaletteSpacing: 'spaced' };
  assert.deepEqual(decodeReportChart(encodeReportChart(legacy)), legacy);
});

test('value calculation and format survive report validation', () => {
  const config = { ...chart, valueCalc: 'value / 1000', valueFormat: '{value:,.2f} km' };
  const encoded = encodeReportChart(config);
  assert.deepEqual(decodeReportChart(encoded), config);
  assert.ok(isReportDefinition(definition([block(encoded)])));
  for (const valueCalc of [42, {}, null]) {
    const invalid = encodeReportChart({ ...config, valueCalc });
    assert.equal(decodeReportChart(invalid), undefined);
    assert.equal(isReportDefinition(definition([block(invalid)])), false);
  }
});

test('optional pivot footer setting survives validation and accepts only booleans', () => {
  for (const tableTotalRow of [true, false]) {
    const config = { ...chart, tableTotalRow };
    const encoded = encodeReportChart(config);
    assert.deepEqual(decodeReportChart(encoded), config);
    assert.ok(isReportDefinition(definition([block(encoded)])));
  }
  for (const tableTotalRow of ['true', 1, null, {}]) {
    const encoded = encodeReportChart({ ...chart, tableTotalRow });
    assert.equal(decodeReportChart(encoded), undefined);
    assert.equal(isReportDefinition(definition([block(encoded)])), false);
  }
  const legacy = encodeReportChart(chart);
  assert.deepEqual(decodeReportChart(legacy), chart);
  assert.ok(isReportDefinition(definition([block(legacy)])));
});

test('cumulative percentage setting survives validation and accepts only booleans', () => {
  for (const tableCumulativePercent of [true, false]) {
    const config = { ...chart, tableCumulativePercent };
    const encoded = encodeReportChart(config);
    assert.deepEqual(decodeReportChart(encoded), config);
    assert.ok(isReportDefinition(definition([block(encoded)])));
  }
  for (const tableCumulativePercent of ['true', 1, null, {}]) {
    const encoded = encodeReportChart({ ...chart, tableCumulativePercent });
    assert.equal(decodeReportChart(encoded), undefined);
    assert.equal(isReportDefinition(definition([block(encoded)])), false);
  }
});

test('distinct count aggregation survives report validation', () => {
  const config = { ...chart, aggregate: 'countDistinct' };
  const encoded = encodeReportChart(config);
  assert.deepEqual(decodeReportChart(encoded), config);
  assert.ok(isReportDefinition(definition([block(encoded)])));
  const invalid = encodeReportChart({ ...config, aggregate: 'distinctUnknown' });
  assert.equal(decodeReportChart(invalid), undefined);
  assert.equal(isReportDefinition(definition([block(invalid)])), false);
});
