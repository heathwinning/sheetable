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
const { applyChartValueFormat, chartFormatForEditing, previewChartValueFormat } = await server.ssrLoadModule('/src/chartFormat.ts');
const { getColumnDisplayFormat } = await server.ssrLoadModule('/src/columnDisplayFormat.ts');

const format = (value, valueFormat) => applyChartValueFormat(value, { valueFormat });

test('calculations use expr-eval before applying a separate display template', () => {
  assert.equal(applyChartValueFormat(1234567, { valueCalc: 'value / 1000', valueFormat: '{value:,.2f} km' }), '1,234.57 km');
  assert.equal(applyChartValueFormat(12, { valueCalc: '({value} + 4) * 3 / 2', valueFormat: '{value:.1f}' }), '24.0');
  assert.equal(applyChartValueFormat(12, { valueCalc: 'sqrt(value) + round(2.4)', valueFormat: '{value:.2f}' }), '5.46');
  assert.equal(applyChartValueFormat(12, { valueCalc: 'value * 2' }), '24');
});

test('nonfinite calculations display an em dash', () => {
  assert.equal(applyChartValueFormat(12, { valueCalc: 'value / 0', valueFormat: '{value:.2f}' }), '—');
});

test('existing formats and literal suffixes remain supported', () => {
  assert.equal(format(1234.567, '{value:,.2f} km'), '1,234.57 km');
  assert.equal(format(12, '{value} / day'), '12 / day');
  assert.equal(format(0.125, '{value:.1%}'), '12.5%');
});

test('inline expressions calculate independently for each placeholder', () => {
  assert.equal(format(1234567, '{value/1000:.2f} km'), '1234.57 km');
  assert.equal(format(12, '{value*3:.1f} units'), '36.0 units');
  assert.equal(format(-12, '{abs(value):.2f}'), '12.00');
  assert.equal(format(1500, '{value/1000:.2f} km / {value*3:,.0f} m'), '1.50 km / 4,500 m');
});

test('invalid and nonfinite inline expressions display an em dash', () => {
  assert.equal(format(12, '{value/0:.2f}'), '—');
  assert.equal(format(12, '{value + : .2f}'), '—');
  assert.equal(format(Infinity, '{value:.2f}'), '—');
  assert.equal(format(NaN, '{value:.2f}'), '—');
});

test('preview evaluates the template on its sample', () => {
  assert.equal(previewChartValueFormat('{value/1000:.2f} km'), '1.23 km');
  assert.equal(previewChartValueFormat('{value:,.2f}'), '1,234.57');
  assert.equal(previewChartValueFormat('{value:.1%}'), '12.5%');
});

test('ordinary column formatting retains its existing template behavior', () => {
  const number = getColumnDisplayFormat('decimal', '{value:,.2f} USD');
  assert.equal(number('1234.567'), '1,234.57 USD');
  assert.equal(number('invalid'), 'invalid');
  const text = getColumnDisplayFormat('text', '{upper}');
  assert.equal(text('Hello'), 'HELLO');
  const bool = getColumnDisplayFormat('bool', '{yesNo}');
  assert.equal(bool('true'), 'Yes');
  assert.equal(bool('false'), 'No');
  assert.equal(bool('unknown'), 'unknown');
  const date = getColumnDisplayFormat('date', '{date:%d/%m/%Y}');
  assert.equal(date('2026/04/03'), '03/04/2026');
  assert.equal(date('invalid'), 'invalid');
});

test('editing a saved calculation shows the expression in each value placeholder', () => {
  const config = { valueCalc: '{value} / 1000', valueFormat: '{value:.2f} km ({value:.3f})' };
  const template = chartFormatForEditing(config);
  assert.equal(template, '{value / 1000:.2f} km ({value / 1000:.3f})');
  assert.equal(format(1234, template), applyChartValueFormat(1234, config));
  assert.equal(chartFormatForEditing({ valueCalc: 'value * 2' }), '{value * 2}');
});
