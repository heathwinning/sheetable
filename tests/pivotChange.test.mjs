import { after, test } from 'node:test';
import assert from 'node:assert/strict';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { createServer } from 'vite';

const server = await createServer({
  configFile: false,
  server: { middlewareMode: true, hmr: false, ws: false, watch: null },
  optimizeDeps: { noDiscovery: true },
  appType: 'custom',
});
after(() => server.close());
const { ReportChart } = await server.ssrLoadModule('/src/ChartSheetPage.tsx');

const columns = [
  { path: 'item', label: 'Item', type: 'text' },
  { path: 'year', label: 'Year', type: 'text' },
  { path: 'region', label: 'Region', type: 'text' },
  { path: 'amount', label: 'Amount', type: 'decimal' },
];
const resolveColumnPath = (_table, row, path) => row[path] == null ? '' : String(row[path]);
const stateFor = rows => ({
  getRows: () => rows,
  getColumnPaths: () => columns,
  resolveColumnPath,
  revision: 1,
});
const chart = (overrides = {}) => ({
  id: 'pivot', title: 'Pivot', type: 'table', table: 'sales',
  xColumn: 'item', yColumn: 'amount', aggregate: 'sum',
  tableRows: ['item'], tableColumns: ['year'], ...overrides,
});
const render = (rows, overrides = {}) => renderToStaticMarkup(
  React.createElement(ReportChart, { config: chart(overrides), state: stateFor(rows) }),
);
const bodyRows = html => {
  const body = html.match(/<tbody>([\s\S]*?)<\/tbody>/)?.[1] ?? '';
  return [...body.matchAll(/<tr(?:\s[^>]*)?>([\s\S]*?)<\/tr>/g)].map(([, row]) =>
    [...row.matchAll(/<(?:th|td)(?:\s[^>]*)?>([\s\S]*?)<\/(?:th|td)>/g)].map(([, cell]) => cell),
  );
};

const formatPercent = value => new Intl.NumberFormat(undefined, {
  style: 'percent', signDisplay: 'exceptZero', minimumFractionDigits: 1, maximumFractionDigits: 1,
}).format(value);

test('percentage change compares chronological columns independent of displayed order and totals aggregate rows', () => {
  // Deliberately unordered input, and descending display order: the percentage must
  // still compare 2023 to 2024, while the rendered cells follow the configured order.
  const html = render([
    { item: 'Alpha', year: '2024', amount: '30' },
    { item: 'Beta', year: '2023', amount: '5' },
    { item: 'Alpha', year: '2022', amount: '10' },
    { item: 'Beta', year: '2024', amount: '10' },
    { item: 'Alpha', year: '2023', amount: '20' },
    { item: 'Beta', year: '2022', amount: '10' },
  ], { tablePercentChange: true, colOrder: 'label-desc' });
  assert.match(html, /% change/);
  assert.match(html, /Total/);
  assert.equal((html.match(/% change/g) ?? []).length, 2);
  const rows = bodyRows(html);
  assert.deepEqual(rows, [
    ['Alpha', '30', formatPercent(0.5), '20', formatPercent(1), '10', '60'],
    ['Beta', '10', formatPercent(1), '5', formatPercent(-0.5), '10', '25'],
    ['Total', '40', formatPercent(0.6), '25', formatPercent(0.25), '20', '85'],
  ]);
});

test('single column dimension uses Total as its group total and missing or zero previous values show a dash', () => {
  const html = render([
    { item: 'Alpha', year: '2024', amount: '8' },
    { item: 'Beta', year: '2023', amount: '0' },
    { item: 'Beta', year: '2024', amount: '1' },
    { item: 'Gamma', year: '2023', amount: '4' },
    { item: 'Gamma', year: '2024', amount: '6' },
  ], { tablePercentChange: true });
  assert.match(html, /Total/);
  assert.match(html, /% change/);
  const rows = bodyRows(html);
  assert.equal(rows[0][3], '—');
  assert.equal(rows[1][3], '—');
  assert.ok(rows[2].includes(formatPercent(0.5)));
  assert.ok(rows.at(-1).includes(formatPercent(2.75)));
});

test('nested column dimensions retain Subtotal labels alongside percent change columns', () => {
  const html = render([
    { item: 'A', year: '2023', region: 'East', amount: '10' },
    { item: 'A', year: '2024', region: 'East', amount: '12' },
    { item: 'A', year: '2023', region: 'West', amount: '20' },
    { item: 'A', year: '2024', region: 'West', amount: '30' },
  ], { tableColumns: ['year', 'region'], tablePercentChange: true });
  assert.match(html, /Subtotal/);
  assert.match(html, /% change/);
  const expected = ['10', '20', '30', '12', '30', '42', formatPercent(0.4), '72'];
  assert.deepEqual(bodyRows(html), [['A', ...expected], ['Total', ...expected]]);
});

test('legacy change ranking leaves all rows in their configured order', () => {
  const rows = [
    { item: 'Small rise', year: '2022', amount: '1' },
    { item: 'Large rise', year: '2022', amount: '10' },
    { item: 'Small rise', year: '2023', amount: '10' }, { item: 'Small rise', year: '2024', amount: '11' },
    { item: 'Large rise', year: '2023', amount: '10' }, { item: 'Large rise', year: '2024', amount: '30' },
    { item: 'Fall', year: '2023', amount: '20' }, { item: 'Fall', year: '2024', amount: '10' },
    { item: 'No baseline', year: '2024', amount: '99' },
  ];
  const html = render(rows, { tablePercentChange: true, tableChangeRanking: { order: 'highest', limit: 1 } });
  const values = bodyRows(html);
  assert.deepEqual(values.map(row => row[0]), ['Small rise', 'Large rise', 'Fall', 'No baseline', 'Total']);
  assert.deepEqual(values.at(-1).slice(-3), ['150', formatPercent(2.75), '201']);
});

test('percentage display defaults off and valueFormat stays independent', () => {
  const rows = [
    { item: 'Up', year: '2023', amount: '10' }, { item: 'Up', year: '2024', amount: '12' },
    { item: 'Down', year: '2023', amount: '10' }, { item: 'Down', year: '2024', amount: '5' },
  ];
  const plain = render(rows);
  assert.doesNotMatch(plain, /% change/);
  assert.doesNotMatch(plain, /%/);
  const formatted = render(rows, { tablePercentChange: true, valueFormat: '{value:,.2f} kg' });
  assert.match(formatted, /12\.00 kg/);
  assert.match(formatted, /% change/);
  assert.equal(bodyRows(formatted)[0][3], formatPercent(0.2));
});

test('date groups work with nested details and subtotals at the start', () => {
  const html = render([
    { item: 'A', date: '2025-01-01', region: 'North', amount: '0' },
    { item: 'A', date: '2024-03-01', region: 'West', amount: '30' },
    { item: 'A', date: '2024-01-01', region: 'West', amount: '10' },
    { item: 'B', date: '2024-03-01', region: 'West', amount: '5' },
  ], { tableColumns: ['date:year', 'region'], tablePercentChange: true, tableTotalPosition: 'start' });
  const rows = bodyRows(html);
  assert.deepEqual(rows[0], ['A', '40', '40', '40', '0', formatPercent(-1), '0']);
  assert.deepEqual(rows[1], ['B', '5', '5', '5', '', '—', '']);
});


test('hidden totals leave nested data and percent changes visible', () => {
  const html = render([
    { item: 'A', year: '2023', region: 'East', amount: '10' },
    { item: 'A', year: '2024', region: 'East', amount: '12' },
    { item: 'A', year: '2023', region: 'West', amount: '20' },
    { item: 'A', year: '2024', region: 'West', amount: '30' },
  ], { tableColumns: ['year', 'region'], tablePercentChange: true, tableTotalPosition: 'none' });
  assert.doesNotMatch(html, /Total|Subtotal|report-pivot-total/);
  assert.match(html, /% change/);
  assert.deepEqual(bodyRows(html), [['A', '10', '20', '12', '30', formatPercent(0.4)]]);
});

test('hidden totals preserve the values with one or no column dimensions', () => {
  const rows = [
    { item: 'A', year: '2023', amount: '10' },
    { item: 'A', year: '2024', amount: '12' },
  ];
  const comparison = render(rows, { tablePercentChange: true, tableTotalPosition: 'none' });
  assert.doesNotMatch(comparison, />Total<|report-pivot-total/);
  assert.deepEqual(bodyRows(comparison), [['A', '10', '12', formatPercent(0.2)]]);
  const noColumns = render(rows, { tableColumns: [], tableTotalPosition: 'none' });
  assert.doesNotMatch(noColumns, /Total|report-pivot-total/);
  assert.deepEqual(bodyRows(noColumns), [['A', '22']]);
});

const { TableContext } = await server.ssrLoadModule('/src/reportTableView.ts');
function renderOrdered(rows, overrides, keys, columnLabels) {
  const config = chart({ tablePercentChange: true, ...overrides });
  const source = JSON.stringify([config.id, config.table, config.tableRows, config.tableColumns]);
  const view = { source, filters: {}, columnOrder: keys.map(key => JSON.stringify(key)), columnLabels };
  return renderToStaticMarkup(React.createElement(TableContext.Provider, { value: { view } },
    React.createElement(ReportChart, { config, state: stateFor(rows) })));
}

test('custom labels follow reordered change and total columns without changing values', () => {
  const rows = [
    { item: 'A', year: '2023', amount: '10' },
    { item: 'A', year: '2024', amount: '15' },
    { item: 'B', year: '2023', amount: '20' },
    { item: 'B', year: '2024', amount: '25' },
  ];
  const keys = [['_dim_0', 'Item'], ['_total', 'Total'], ['_change', '2024', '% change'],
    ['_col', '2024'], ['_col', '2023']];
  const labels = {
    [JSON.stringify(['_total', 'Total'])]: 'All years',
    [JSON.stringify(['_change', '2024', '% change'])]: 'Yearly growth',
  };
  const original = renderOrdered(rows, {}, keys);
  const renamed = renderOrdered(rows, {}, keys, labels);
  assert.match(renamed, />All years</);
  assert.match(renamed, />Yearly growth</);
  assert.deepEqual(bodyRows(renamed), bodyRows(original));
  assert.deepEqual(bodyRows(renamed), [
    ['A', '25', formatPercent(0.5), '15', '10'],
    ['B', '45', formatPercent(0.25), '25', '20'],
    ['Total', '70', formatPercent(1 / 3), '40', '30'],
  ]);
});

test('manual order moves changes independently and keeps years, comparisons and footer aligned', () => {
  const html = renderOrdered([
    { item: 'A', year: '2022', amount: '10' },
    { item: 'A', year: '2023', amount: '20' },
    { item: 'A', year: '2024', amount: '30' },
  ], {}, [
    ['_dim_0', 'Item'], ['_col', '2024'], ['_col', '2023'], ['_col', '2022'],
    ['_change', '2024', '% change'], ['_change', '2023', '% change'],
  ]);
  assert.match(html, /2024 · % change.*2023 · % change/);
  const expected = ['30', '20', '10', formatPercent(0.5), formatPercent(1), '60'];
  assert.deepEqual(bodyRows(html), [['A', ...expected], ['Total', ...expected]]);
});

test('manual order repeats split group headings and appends newly available columns', () => {
  const html = renderOrdered([
    { item: 'A', year: '2023', region: 'East', amount: '10' },
    { item: 'A', year: '2024', region: 'East', amount: '12' },
    { item: 'A', year: '2023', region: 'West', amount: '20' },
  ], { tableColumns: ['year', 'region'], tableTotalPosition: 'none' }, [
    ['_dim_0', 'Item'], ['_col', '2023', 'East'], ['_col', '2024', 'East'], ['_col', '2023', 'West'],
  ]);
  assert.match(html, /2023<.*2024<.*2023<.*2024</);
  assert.deepEqual(bodyRows(html), [['A', '10', '12', '20', formatPercent(-0.6)]]);
});

test('footer and total columns can be controlled independently', () => {
  const rows = [
    { item: 'A', year: '2023', amount: '10' },
    { item: 'A', year: '2024', amount: '20' },
    { item: 'B', year: '2023', amount: '5' },
    { item: 'B', year: '2024', amount: '7' },
  ];
  const footerOnly = render(rows, { tableTotalPosition: 'none', tableTotalRow: true });
  assert.deepEqual(bodyRows(footerOnly), [
    ['A', '10', '20'], ['B', '5', '7'], ['Total', '15', '27'],
  ]);
  assert.match(footerOnly, /report-pivot-total/);
  const columnsOnly = render(rows, { tableTotalPosition: 'end', tableTotalRow: false });
  assert.deepEqual(bodyRows(columnsOnly), [
    ['A', '10', '20', '30'], ['B', '5', '7', '12'],
  ]);
  assert.doesNotMatch(columnsOnly, /report-pivot-total/);
  assert.match(columnsOnly, />Total</);
});

test('limited reports retain totals for all pivot rows', () => {
  const config = chart({ tableTotalPosition: 'none', tableTotalRow: true });
  const source = JSON.stringify([config.id, config.table, config.tableRows, config.tableColumns]);
  const rows = [
    { item: 'A', year: '2023', amount: '10' },
    { item: 'A', year: '2024', amount: '20' },
    { item: 'B', year: '2023', amount: '5' },
    { item: 'B', year: '2024', amount: '7' },
  ];
  const html = renderToStaticMarkup(React.createElement(TableContext.Provider, {
    value: { rowLimit: 1, view: { source, filters: {} } },
  }, React.createElement(ReportChart, { config, state: stateFor(rows) })));
  assert.deepEqual(bodyRows(html), [['A', '10', '20'], ['Total (all)', '15', '27']]);
});

test('distinct counts deduplicate text across nested columns, rows and totals', () => {
  const html = render([
    { item: 'A', year: '2023', region: 'East', amount: 'red' },
    { item: 'A', year: '2023', region: 'East', amount: 'red' },
    { item: 'A', year: '2023', region: 'West', amount: 'red' },
    { item: 'A', year: '2023', region: 'West', amount: 'blue' },
    { item: 'A', year: '2024', region: 'East', amount: 'blue' },
    { item: 'B', year: '2023', region: 'East', amount: 'red' },
    { item: 'B', year: '2023', region: 'West', amount: 'green' },
    { item: 'B', year: '2024', region: 'East', amount: '' },
  ], { aggregate: 'countDistinct', tableColumns: ['year', 'region'] });
  // Each subtotal and total counts the union of values in its scope.
  assert.deepEqual(bodyRows(html), [
    ['A', '1', '2', '2', '1', '1', '2'],
    ['B', '1', '1', '2', '0', '0', '2'],
    ['Total', '1', '3', '3', '1', '1', '3'],
  ]);
});

test('limited distinct counts retain the full union in the footer without total columns', () => {
  const config = chart({ aggregate: 'countDistinct', tableTotalPosition: 'none', tableTotalRow: true });
  const source = JSON.stringify([config.id, config.table, config.tableRows, config.tableColumns]);
  const rows = [
    { item: 'A', year: '2023', amount: 'red' },
    { item: 'A', year: '2024', amount: 'red' },
    { item: 'B', year: '2023', amount: 'red' },
    { item: 'B', year: '2023', amount: 'blue' },
    { item: 'B', year: '2024', amount: '' },
  ];
  const html = renderToStaticMarkup(React.createElement(TableContext.Provider, {
    value: { rowLimit: 1, view: { source, filters: {} } },
  }, React.createElement(ReportChart, { config, state: stateFor(rows) })));
  assert.deepEqual(bodyRows(html), [['A', '1', '1'], ['Total (all)', '2', '1']]);
});

const share = new Intl.NumberFormat(undefined, { style: 'percent', minimumFractionDigits: 1 }).format;

test('cumulative shares follow displayed row order separately for each column and total', () => {
  const html = render([
    { item: 'A', year: '2023', amount: '30' },
    { item: 'B', year: '2024', amount: '60' },
    { item: 'C', year: '2023', amount: '10' },
  ], { tableCumulativePercent: true, rowOrder: 'label-desc' });
  assert.equal((html.match(/Cumulative %/g) ?? []).length, 3);
  assert.doesNotMatch(html, /% change/);
  assert.deepEqual(bodyRows(html), [
    ['C', '10', share(.25), '', share(0), '10', share(.1)],
    ['B', '', share(.25), '60', share(1), '60', share(.7)],
    ['A', '30', share(1), '', share(1), '30', share(1)],
    ['Total', '40', share(1), '60', share(1), '100', share(1)],
  ]);
});

test('cumulative shares include rows beyond the report limit after sorting and filtering without column groups', () => {
  const config = chart({ tableColumns: [], tableCumulativePercent: true, tableTotalPosition: 'none', tableTotalRow: true });
  const source = JSON.stringify([config.id, config.table, config.tableRows, config.tableColumns]);
  const rows = ['10', '20', '30', '40'].map((amount, i) => ({ item: 'ABCD'[i], amount }));
  const sorted = dir => {
    const view = { source, sort: { key: JSON.stringify(['_val', 'Amount']), dir },
      filters: { [JSON.stringify(['_dim_0', 'Item'])]: ['A', 'B', 'C'] } };
    return bodyRows(renderToStaticMarkup(React.createElement(TableContext.Provider, { value: { view, rowLimit: 2 } },
      React.createElement(ReportChart, { config, state: stateFor(rows) }))));
  };
  assert.deepEqual(sorted('asc'), [
    ['A', '10', share(1 / 6)], ['B', '20', share(.5)], ['Total (all)', '100', share(1)],
  ]);
  assert.deepEqual(sorted('desc'), [
    ['C', '30', share(.5)], ['B', '20', share(5 / 6)], ['Total (all)', '100', share(1)],
  ]);
});

test('nested cumulative percentages handle zero columns and coexist with % change', () => {
  const html = render([
    { item: 'A', year: '2023', region: 'East', amount: '10' },
    { item: 'A', year: '2024', region: 'East', amount: '0' },
    { item: 'B', year: '2023', region: 'East', amount: '30' },
  ], { tableColumns: ['year', 'region'], tableCumulativePercent: true, tablePercentChange: true,
    tableTotalPosition: 'none', valueFormat: '{value} kg' });
  assert.deepEqual(bodyRows(html), [
    ['A', '10 kg', share(.25), '0 kg', '—', formatPercent(-1)],
    ['B', '30 kg', share(1), '', '—', '—'],
  ]);
});
