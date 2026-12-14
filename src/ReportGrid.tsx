import { useState } from 'react';
import type { CSSProperties, ReactNode } from 'react';
import { REPORT_GRID_LIMIT, reportGridCell } from '../shared/reportGrid';
import type { ReportGridCell, ReportGridLayout, ReportGridMerge } from '../shared/reportGrid';

type CellPosition = Pick<ReportGridMerge, 'row' | 'column'>;
type Selection = { first: CellPosition; last?: CellPosition };

const dimensionOptions = Array.from({ length: REPORT_GRID_LIMIT }, (_, index) => index + 1);

function includesCell(region: ReportGridMerge, { row, column }: CellPosition) {
  return row >= region.row && row < region.row + region.rowSpan
    && column >= region.column && column < region.column + region.columnSpan;
}

function getRegions(layout: ReportGridLayout) {
  const regions: ReportGridMerge[] = [];
  for (let row = 0; row < layout.rows; row++) {
    for (let column = 0; column < layout.columns; column++) {
      const merge = layout.merges.find(region => includesCell(region, { row, column }));
      if (!merge) regions.push({ row, column, rowSpan: 1, columnSpan: 1 });
      else if (merge.row === row && merge.column === column) regions.push(merge);
    }
  }
  return regions;
}

function getSelection({ first, last }: Selection): ReportGridMerge {
  const end = last ?? first;
  return {
    row: Math.min(first.row, end.row),
    column: Math.min(first.column, end.column),
    rowSpan: Math.abs(first.row - end.row) + 1,
    columnSpan: Math.abs(first.column - end.column) + 1,
  };
}

function intersects(a: ReportGridMerge, b: ReportGridMerge) {
  return a.row < b.row + b.rowSpan && b.row < a.row + a.rowSpan
    && a.column < b.column + b.columnSpan && b.column < a.column + a.columnSpan;
}

function gridPosition(region: ReportGridMerge): CSSProperties {
  return {
    gridRow: `${region.row + 1} / span ${region.rowSpan}`,
    gridColumn: `${region.column + 1} / span ${region.columnSpan}`,
  };
}

function cellLabel({ row, column }: CellPosition) {
  return `${String.fromCharCode(65 + column)}${row + 1}`;
}

function regionLabel(region: ReportGridMerge) {
  const start = cellLabel(region);
  if (region.rowSpan === 1 && region.columnSpan === 1) return start;
  return `${start}–${cellLabel({
    row: region.row + region.rowSpan - 1,
    column: region.column + region.columnSpan - 1,
  })}`;
}

export function ReportGridSettings({ layout, onChange, occupied }: {
  layout: ReportGridLayout;
  onChange: (layout: ReportGridLayout) => void;
  occupied: ReadonlySet<ReportGridCell>;
}) {
  const [selection, select] = useState<Selection>();
  const [error, setError] = useState('');
  const regions = getRegions(layout);
  const active = selection &&
    selection.first.row < layout.rows && selection.first.column < layout.columns &&
    (!selection.last || (selection.last.row < layout.rows && selection.last.column < layout.columns))
    ? selection : undefined;
  const split = active && !active.last
    ? layout.merges.find(merge => includesCell(merge, active.first))
    : undefined;
  const selected = split ?? (active && getSelection(active));
  const merge = active?.last && selected;
  const overlapsMerge = merge && layout.merges.some(region => intersects(region, merge));
  const coversContent = merge && regions.some(region =>
    includesCell(merge, region) && (region.row !== merge.row || region.column !== merge.column)
    && occupied.has(reportGridCell(region.row, region.column))
  );

  function resize(rows: number, columns: number) {
    if (layout.merges.some(region => region.row + region.rowSpan > rows || region.column + region.columnSpan > columns)) {
      setError('Split any merged cells outside the new grid size first.');
      return;
    }
    if (regions.some(region => (region.row >= rows || region.column >= columns)
      && occupied.has(reportGridCell(region.row, region.column)))) {
      setError('Move the blocks out of the cells you want to remove first.');
      return;
    }
    select(undefined);
    setError('');
    onChange({ ...layout, rows, columns });
  }

  function chooseCell(position: CellPosition) {
    setError('');
    select(active && !active.last && !split &&
      (active.first.row !== position.row || active.first.column !== position.column) &&
      !layout.merges.some(region => includesCell(region, position))
      ? { first: active.first, last: position }
      : { first: position });
  }

  return (
    <div className="report-grid-settings">
      <div className="report-grid-dimensions">
        <label>Rows
          <select value={layout.rows} onChange={event => resize(Number(event.target.value), layout.columns)}>
            {dimensionOptions.map(size => <option key={size}>{size}</option>)}
          </select>
        </label>
        <label>Columns
          <select value={layout.columns} onChange={event => resize(layout.rows, Number(event.target.value))}>
            {dimensionOptions.map(size => <option key={size}>{size}</option>)}
          </select>
        </label>
      </div>
      <label className="report-grid-gap">
        Gap <span>{layout.gap} px</span>
        <input type="range" aria-label="Grid gap" min={0} max={32} value={layout.gap}
          onChange={event => onChange({ ...layout, gap: Number(event.target.value) })} />
      </label>
      <div className="report-grid-map" role="group" aria-label="Grid cells"
        style={{ gridTemplateColumns: `repeat(${layout.columns}, minmax(0, 1fr))` }}>
        {regions.map(region => {
          const cell = reportGridCell(region.row, region.column);
          const merged = region.rowSpan > 1 || region.columnSpan > 1;
          const content = occupied.has(cell);
          const label = regionLabel(region);
          return (
            <button type="button" key={cell} style={gridPosition(region)}
              aria-label={`${merged ? 'Merged cell' : 'Cell'} ${label}${content ? ', contains blocks' : ''}`}
              aria-pressed={Boolean(selected && intersects(selected, region))}
              data-occupied={content} onClick={() => chooseCell(region)}>
              {merged ? cellLabel(region) + '+' : label}
            </button>
          );
        })}
      </div>
      <div className="report-grid-controls">
        <button type="button" disabled={!merge || Boolean(overlapsMerge || coversContent)} onClick={() => {
          if (!merge || overlapsMerge || coversContent) return;
          onChange({ ...layout, merges: [...layout.merges, merge] });
          select({ first: merge });
        }}>Merge cells</button>
        <button type="button" disabled={!split} onClick={() => {
          if (!split) return;
          onChange({ ...layout, merges: layout.merges.filter(region => region !== split) });
          select({ first: split });
        }}>Split cell</button>
      </div>
      {error ? <p role="alert">{error}</p> : (
        <p aria-live="polite">{overlapsMerge
          ? 'Split the existing merged cells first.'
          : coversContent
            ? 'Move blocks into the top-left cell before merging.'
            : selected && (merge || split)
              ? `Selected ${regionLabel(selected)}.`
              : 'Select two opposite corners to merge a range.'}</p>
      )}
    </div>
  );
}

export function ReportGrid({ layout, editing, renderCell }: {
  layout: ReportGridLayout;
  editing: boolean;
  renderCell: (key: ReportGridCell) => ReactNode;
}) {
  return (
    <div className="report-grid" data-editing={editing}
      style={{
        '--report-grid-columns': layout.columns,
        '--report-grid-rows': layout.rows,
        gap: layout.gap,
      } as CSSProperties}>
      {getRegions(layout).map(region => {
        const key = reportGridCell(region.row, region.column);
        return (
          <div className="report-grid-cell" key={key} data-cell={cellLabel(region)} style={gridPosition(region)}>
            {renderCell(key)}
          </div>
        );
      })}
    </div>
  );
}
