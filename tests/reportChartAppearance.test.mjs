import * as chromatic from 'd3-scale-chromatic';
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
const { getReportChartColors, getTableScale, reportPaletteOptions } =
  await server.ssrLoadModule('/src/reportChartColors.ts');
const { ReportChart } = await server.ssrLoadModule('/src/ChartSheetPage.tsx');

test('the report catalogue exposes all D3 discrete schemes in provider order', () => {
  assert.deepEqual(getReportChartColors(), chromatic.schemeTableau10);
  assert.deepEqual(reportPaletteOptions.map(option => 'scheme' + option.value).sort(),
    Object.keys(chromatic).filter(key => key.startsWith('scheme')).sort());
  for (const { value } of reportPaletteOptions) {
    const source = chromatic['scheme' + value];
    for (const count of [1, 2, 3, 5, 8, 9, 11, 12]) {
      const colors = getReportChartColors(value, count);
      if (typeof source[0] === 'string') assert.deepEqual(colors, source);
      else if (count < 3) assert.deepEqual(colors, source[3].slice(-count));
      else assert.deepEqual(colors, source[Math.min(count, source.length - 1)]);
    }
  }
});

test('change scale is symmetric, bounded and ignores missing and nonfinite values', () => {
  const scale = getTableScale([{ a: -0.5, b: 0.25 }, { a: null, b: Infinity }, { a: NaN, b: 1 }], ['a', 'b'], 'zero');
  assert.equal(scale(0).backgroundColor, 'rgb(255, 255, 255)');
  assert.equal(scale(-1).backgroundColor, 'rgb(239, 126, 126)');
  assert.equal(scale(1).backgroundColor, 'rgb(107, 190, 134)');
  assert.notEqual(scale(0.25).backgroundColor, scale(0.5).backgroundColor);
  assert.equal(scale(null), undefined);
  assert.equal(scale(Infinity), undefined);
});

test('report filters apply to pivot totals and change cells alone receive color', async () => {
  const columns = [
    { path: 'item', label: 'Item', type: 'text' },
    { path: 'year', label: 'Year', type: 'text' },
    { path: 'region', label: 'Region', type: 'text' },
    { path: 'amount', label: 'Amount', type: 'decimal' },
  ];
  const rows = [
    { item: 'A', year: '2023', region: 'North', amount: 10 },
    { item: 'A', year: '2024', region: 'North', amount: 20 },
    { item: 'B', year: '2023', region: 'South', amount: 20 },
    { item: 'B', year: '2024', region: 'South', amount: 10 },
  ];
  const { getChartFilters } = await server.ssrLoadModule('/src/chartFilters.ts');
  const config = {
    id: 'pivot', title: 'Pivot', type: 'table', table: 'sales',
    xColumn: 'item', yColumn: 'amount', aggregate: 'sum',
    tableRows: ['item'], tableColumns: ['year'], tablePercentChange: true,
    reportPercentScale: 'zero', reportScaleTotals: true, filters: [{ column: 'region', type: 'single' }],
  };
  const [filter] = getChartFilters(config, columns);
  config.reportFilters = { [filter.key]: { values: ['North'] } };
  const state = {
    getRows: () => rows, getColumnPaths: () => columns, revision: 1,
    resolveColumnPath: (_table, row, path) => String(row[path] ?? ''),
  };
  const html = renderToStaticMarkup(React.createElement(ReportChart, { config, state }));
  assert.match(html, /rgb\(107, 190, 134\)/);
  assert.doesNotMatch(html, /scope="row">B</);
  assert.equal((html.match(/background-color:/g) ?? []).length, 2);
  const plain = renderToStaticMarkup(React.createElement(ReportChart, { config: { ...config, reportPercentScale: 'off' }, state }));
  assert.doesNotMatch(plain, /background-color:/);
});

test('saved report date range includes the last day and intersects with selected regions', async () => {
  const { getChartFilters } = await server.ssrLoadModule('/src/chartFilters.ts');
  const { encodeReportChart, decodeReportChart } = await server.ssrLoadModule('/shared/reportChart.ts');
  const columns = [
    { path: 'date', label: 'Date', type: 'datetime' },
    { path: 'region', label: 'Region', type: 'text' },
    { path: 'amount', label: 'Amount', type: 'decimal' },
  ];
  const config = {
    id: 'year', title: 'Sales', type: 'table', table: 'sales', xColumn: 'region', yColumn: 'amount',
    aggregate: 'sum', tableRows: ['region'], filters: [{ column: 'date', type: 'range' }, { column: 'region' }],
  };
  const [date, region] = getChartFilters(config, columns);
  config.reportFilters = {
    [date.key]: { from: '2025-01-01', through: '2025-12-31' },
    [region.key]: { values: ['East'] },
  };
  const state = {
    getRows: () => [
      { region: 'East', date: '2024-12-31T23:59', amount: 100 },
      { region: 'East', date: '2025-01-01T00:00', amount: 10 },
      { region: 'East', date: '2025-12-31T23:59', amount: 15 },
      { region: 'West', date: '2025-12-31T23:59', amount: 30 },
      { region: 'East', date: '2026-01-01T00:00', amount: 40 },
    ],
    getColumnPaths: () => columns, revision: 1,
    resolveColumnPath: (_table, row, path) => String(row[path] ?? ''),
  };
  const saved = decodeReportChart(encodeReportChart(config));
  const html = renderToStaticMarkup(React.createElement(ReportChart, { config: saved, state }));
  assert.match(html, />East</);
  assert.doesNotMatch(html, />West<|<input|<button/);
  const amounts = [...html.matchAll(/<td[^>]*>([^<]*)<\/td>/g)].map(match => match[1]);
  assert.ok(amounts.length > 0);
  assert.deepEqual([...new Set(amounts)], ['25']);
});

function renderScalePivot(overrides = {}, rows = [
  { item: 'A', year: '2023', amount: 10 },
  { item: 'A', year: '2024', amount: 20 },
  { item: 'B', year: '2023', amount: 30 },
  { item: 'B', year: '2024', amount: 40 },
]) {
  const columns = [
    { path: 'item', label: 'Item', type: 'text' },
    { path: 'year', label: 'Year', type: 'text' },
    { path: 'amount', label: 'Amount', type: 'decimal' },
  ];
  const config = {
    id: 'pivot', title: 'Pivot', type: 'table', table: 'sales',
    xColumn: 'item', yColumn: 'amount', aggregate: 'sum',
    tableRows: ['item'], tableColumns: ['year'], tablePercentChange: true,
    ...overrides,
  };
  const state = {
    getRows: () => rows, getColumnPaths: () => columns, revision: 1,
    resolveColumnPath: (_table, row, path) => String(row[path] ?? ''),
  };
  const html = renderToStaticMarkup(React.createElement(ReportChart, { config, state }));
  const body = html.match(/<tbody>([\s\S]*?)<\/tbody>/)?.[1];
  assert.ok(body);
  return [...body.matchAll(/<tr[^>]*>([\s\S]*?)<\/tr>/g)].map(row =>
    [...row[1].matchAll(/<td([^>]*)>([^<]*)<\/td>/g)].map(cell => ({
      value: cell[2],
      color: cell[1].match(/background-color:([^;" ]+(?: [^;" ]+)*)/)?.[1],
    }))
  );
}

test('report pivot scales are off by default and value and percent scales are independent', () => {
  const plain = renderScalePivot();
  assert.ok(plain.flat().every(cell => !cell.color));
  const values = renderScalePivot({ reportValueScale: 'range' });
  const valueCells = values.flat().filter(cell => cell.color);
  assert.equal(valueCells.length, 4);
  assert.equal(valueCells.find(cell => cell.value === '10')?.color, 'rgb(239, 126, 126)');
  assert.equal(valueCells.find(cell => cell.value === '40')?.color, 'rgb(107, 190, 134)');
  const percents = renderScalePivot({ reportPercentScale: 'range' });
  assert.equal(percents.flat().filter(cell => cell.color).length, 2);
  assert.ok(percents.flat().filter(cell => cell.color).every(cell => cell.value.includes('%')));
  const both = renderScalePivot({ reportValueScale: 'range', reportPercentScale: 'range' });
  assert.equal(both.flat().filter(cell => cell.color).length, 6);
  assert.deepEqual(both.flat().filter(cell => cell.color && cell.value.includes('%')),
    percents.flat().filter(cell => cell.color));
  const noComparison = renderScalePivot({ reportPercentScale: 'range', tablePercentChange: false });
  assert.ok(noComparison.flat().every(cell => !cell.color));
});

test('report pivot totals only participate when opted in', () => {
  const excluded = renderScalePivot({ reportValueScale: 'range', reportPercentScale: 'range' });
  assert.ok(excluded.at(-1).every(cell => !cell.color));
  const included = renderScalePivot({
    reportValueScale: 'range', reportPercentScale: 'range', reportScaleTotals: true,
  });
  assert.ok(included.at(-1).some(cell => cell.color));
  assert.ok(included.flat().filter(cell => cell.color).length > excluded.flat().filter(cell => cell.color).length);
  assert.notEqual(included.flat().find(cell => cell.value === '40')?.color,
    excluded.flat().find(cell => cell.value === '40')?.color);
});

test('zero scales center mixed signs and constant values stay neutral', () => {
  const rows = [
    { item: 'A', year: '2023', amount: -10 },
    { item: 'A', year: '2024', amount: 0 },
    { item: 'B', year: '2023', amount: 20 },
  ];
  const symmetric = renderScalePivot({ reportValueScale: 'zero', tablePercentChange: false }, rows).flat();
  assert.equal(symmetric.find(cell => cell.value === '-10')?.color, 'rgb(247, 191, 191)');
  const mixed = renderScalePivot({ reportValueScale: 'range', tablePercentChange: false }, rows).flat();
  assert.equal(mixed.find(cell => cell.value === '-10')?.color, 'rgb(239, 126, 126)');
  assert.equal(mixed.find(cell => cell.value === '0')?.color, 'rgb(255, 255, 255)');
  assert.equal(mixed.find(cell => cell.value === '20')?.color, 'rgb(107, 190, 134)');
  const constant = renderScalePivot({ reportValueScale: 'range', tablePercentChange: false }, [
    { item: 'A', year: '2023', amount: 5 },
    { item: 'B', year: '2023', amount: 5 },
  ]).flat();
  assert.ok(constant.some(cell => cell.color));
  assert.ok(constant.filter(cell => cell.color).every(cell => cell.color === 'rgb(255, 255, 255)'));
});

test('range scale uses the halfway point for one-sided values', () => {
  const cells = renderScalePivot({ reportValueScale: 'range', tablePercentChange: false }, [
    { item: 'A', year: '2023', amount: 10 },
    { item: 'A', year: '2024', amount: 20 },
    { item: 'B', year: '2023', amount: 30 },
  ]).flat();
  assert.equal(cells.find(cell => cell.value === '20')?.color, 'rgb(255, 255, 255)');
});
