import tinycolor from 'tinycolor2';
import * as carto from 'cartocolor';
import { interpolateRgb, piecewise } from 'd3-interpolate';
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

const tableRamp = piecewise(interpolateRgb, carto.Temps[7]);
const tableColor = position => tableRamp((1 - position) / 2);
const lowColor = tableColor(-1);
const neutralColor = tableColor(0);
const highColor = tableColor(1);

test('the report catalogue contains all CARTO schemes and reverses colours without mutations', () => {
  const keys = new Set(reportPaletteOptions.map(option => option.value));
  const schemes = Object.keys(carto).filter(key => !key.startsWith('cb_'));
  assert.equal(schemes.length, 34);
  assert.deepEqual([...keys].sort(), schemes.sort());
  assert.equal(getReportChartColors()[0].toLowerCase(), carto.Prism[11][0].toLowerCase());
  for (const { value } of reportPaletteOptions) {
    for (const count of [1, 2, 3, 5, 8, 9, 11, 12]) {
      const colors = [...getReportChartColors(value, count)];
      assert.ok(colors.length && colors.every(color => /^#[a-f0-9]{6}$/i.test(color)), value);
      for (const paper of ['#faf7ee', '#f3f1fa', '#fff8ec']) {
        for (const color of colors) assert.ok(tinycolor.readability(paper, color) >= 3, value + ' ' + color);
      }
      assert.deepEqual(getReportChartColors(value, count, true), [...colors].reverse(), value);
      assert.deepEqual(getReportChartColors(value, count), colors);
    }
  }
});

test('qualitative schemes exclude the unclassified grey and cap the number of colours', () => {
  for (const key of Object.keys(carto).filter(key => carto[key]?.tags?.includes('qualitative') && !key.startsWith('cb_'))) {
    const colors = getReportChartColors(key, 100);
    assert.equal(colors.length, carto[key][11].length - 1, key);
    assert.ok(colors.every(color => color.toLowerCase() !== '#666666'), key);
  }
});

test('continuous schemes interpolate and provide distinct colours', () => {
  for (const key of Object.keys(carto).filter(key => !key.startsWith('cb_') && !carto[key]?.tags?.includes('qualitative'))) {
    assert.equal(new Set(getReportChartColors(key, 9)).size, 9, key);
  }
});

test('reversed table scales swap colours while preserving neutral and missing values', () => {
  for (const mode of ['range', 'zero']) {
    const rows = [{ x: -2 }, { x: 0 }, { x: 8 }];
    const reversed = getTableScale(rows, ['x'], mode + '-reversed');
    assert.equal(reversed(8).backgroundColor, lowColor);
    assert.equal(reversed(0).backgroundColor, neutralColor);
    assert.equal(reversed(-2).backgroundColor, mode === 'range' ? highColor : tableColor(0.25));
    assert.equal(reversed(null), undefined);
  }
});

test('change scale is symmetric, bounded and ignores missing and nonfinite values', () => {
  const scale = getTableScale([{ a: -0.5, b: 0.25 }, { a: null, b: Infinity }, { a: NaN, b: 1 }], ['a', 'b'], 'zero');
  for (let i = -100; i <= 100; i++) {
    const { color, backgroundColor } = scale(i / 100);
    assert.ok(tinycolor.readability(backgroundColor, color) >= 4.5);
  }
  assert.equal(scale(0).backgroundColor, neutralColor);
  assert.equal(scale(-1).backgroundColor, lowColor);
  assert.equal(scale(1).backgroundColor, highColor);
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
  assert.ok(html.includes(highColor));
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
  assert.equal(valueCells.find(cell => cell.value === '10')?.color, lowColor);
  assert.equal(valueCells.find(cell => cell.value === '40')?.color, highColor);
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
  assert.equal(symmetric.find(cell => cell.value === '-10')?.color, tableColor(-0.5));
  const mixed = renderScalePivot({ reportValueScale: 'range', tablePercentChange: false }, rows).flat();
  assert.equal(mixed.find(cell => cell.value === '-10')?.color, lowColor);
  assert.equal(mixed.find(cell => cell.value === '0')?.color, neutralColor);
  assert.equal(mixed.find(cell => cell.value === '20')?.color, highColor);
  const constant = renderScalePivot({ reportValueScale: 'range', tablePercentChange: false }, [
    { item: 'A', year: '2023', amount: 5 },
    { item: 'B', year: '2023', amount: 5 },
  ]).flat();
  assert.ok(constant.some(cell => cell.color));
  assert.ok(constant.filter(cell => cell.color).every(cell => cell.color === neutralColor));
});

test('range scale uses the halfway point for one-sided values', () => {
  const cells = renderScalePivot({ reportValueScale: 'range', tablePercentChange: false }, [
    { item: 'A', year: '2023', amount: 10 },
    { item: 'A', year: '2024', amount: 20 },
    { item: 'B', year: '2023', amount: 30 },
  ]).flat();
  assert.equal(cells.find(cell => cell.value === '20')?.color, neutralColor);
});
