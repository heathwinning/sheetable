import React, { useMemo, useState, useRef, useEffect } from 'react';
import type { TableSchema, ColumnDef, Row, ValidationError } from './types';
import { INTERNAL_ROW_ID } from './types';
import { parseTemporalUnknown } from './dateFormat';
import { endOfDay } from 'date-fns/endOfDay';
import { format } from 'date-fns/format';
import { parseISO } from 'date-fns/parseISO';
import { CalendarScrollView, AgendaView } from './CalendarScrollView';
import { AgendaFilterDialog, type AgendaFilters } from './AgendaFilterDialog';
import { RecordCard } from './RecordCard';
import { resolveRefLabel } from './RefListEditor';
import { parseListItems } from './listValue';
import { useHistoryOverlay } from './useHistoryOverlay';

const DEFAULT_RESOLVE = (_row: Row, _path: string): string => '';

// Simplified event type (no BigCalendar dependency)
interface CalEvent {
  id: string;
  title: string;
  start: Date;
  allDay: boolean;
  resource: Row;
}

interface CalendarViewProps {
  schema: TableSchema;
  rows: Row[];
  dateColumn: string;
  onDateColumnChange: (col: string) => void;
  resolveColumnPath?: (row: Row, path: string) => string;
  onCreateRow?: (row: Row) => ValidationError[];
  onUpdateField?: (rowIndex: number, column: string, value: string) => ValidationError[];
  getReferenceRows?: (refTable: string) => Row[];
  resolveReferencePath?: (tableName: string, row: Row, path: string) => string;
  readOnly?: boolean;
  bookId?: string | null;
  /** Stable key for persisting column config (e.g. bookId + tableId) */
  configKey?: string;
  /** Controlled event text column selection (used by ViewSheet config modal). */
  displayColumnNames?: string[];
  onDisplayColumnNamesChange?: (cols: string[]) => void;
  /** Hide inline configure button when configuration is managed externally. */
  showInlineConfig?: boolean;
}

const isImageColumn = (c: ColumnDef) => c.type === 'image' || (c.type === 'list' && c.listOf === 'image');

type CalendarEntry = { rowId: string } | { date: string };

export const CalendarView: React.FC<CalendarViewProps> = ({
  schema, rows, dateColumn, onDateColumnChange,
  resolveColumnPath = DEFAULT_RESOLVE,
  onCreateRow, onUpdateField, getReferenceRows, resolveReferencePath,
  readOnly = false,
  bookId,
  configKey,
  displayColumnNames: controlledDisplayColumnNames,
  onDisplayColumnNamesChange,
  showInlineConfig = true,
}) => {
  const scope = JSON.stringify([bookId, schema.name]);
  const { value: entryOverlay, open: pushEntry, close: closeEntry } = useHistoryOverlay<{ scope: string; entry: CalendarEntry }>('calendarEntry');
  const { value: dayOverlay, open: pushDay, close: closeDay } = useHistoryOverlay<{ scope: string; date: string }>('calendarDay');
  const entry = entryOverlay?.scope === scope ? entryOverlay.entry : undefined;
  const selectedDay = dayOverlay?.scope === scope ? dayOverlay.date : undefined;
  const agendaDateFilter = selectedDay ? parseISO(selectedDay) : null;
  const rowIndex = entry && 'rowId' in entry
    ? rows.findIndex(row => row[INTERNAL_ROW_ID] === entry.rowId)
    : -1;
  const entryRow = rows[rowIndex];
  const newEntryDate = entry && 'date' in entry && !readOnly && onCreateRow ? entry.date : undefined;

  const [preferredMode, setPreferredMode] = useState<'calendar' | 'agenda'>(() => {
    if (!configKey) return 'calendar';
    const saved = localStorage.getItem(`sheetable-cal-mode-${configKey}`);
    return saved === 'agenda' ? 'agenda' : 'calendar';
  });
  const viewMode = agendaDateFilter ? 'agenda' : preferredMode;
  const [colPickerOpen, setColPickerOpen] = useState(false);
  const colPickerRef = useRef<HTMLDivElement>(null);
  const [agendaFilters, setAgendaFilters] = useState<AgendaFilters>({ search: '', from: '', through: '' });
  const [agendaFiltersOpen, setAgendaFiltersOpen] = useState<{ day: string | undefined } | false>(false);
  if (agendaFiltersOpen && agendaFiltersOpen.day !== selectedDay) setAgendaFiltersOpen(false);

  const setViewMode = (mode: 'calendar' | 'agenda') => {
    setPreferredMode(mode);
    if (configKey) localStorage.setItem(`sheetable-cal-mode-${configKey}`, mode);
    setAgendaFiltersOpen(false);
    if (agendaDateFilter) closeDay();
  };

  // Columns available for display on event chips (all non-date, non-internal)
  const displayableColumns = useMemo(
    () => schema.columns.filter(c => c.name !== INTERNAL_ROW_ID && c.type !== 'date' && c.type !== 'datetime' && !isImageColumn(c)),
    [schema.columns],
  );

  // Persist chosen display columns per table
  const colStorageKey = configKey ? `sheetable-cal-cols-${configKey}` : null;
  const [displayColumnNames, setDisplayColumnNames] = useState<string[]>(() => {
    if (!colStorageKey) return [];
    try {
      const saved = localStorage.getItem(colStorageKey);
      if (saved) return JSON.parse(saved) as string[];
    } catch { /* ignore */ }
    return [];
  });
  const selectedDisplayColumns = controlledDisplayColumnNames ?? displayColumnNames;

  // Default: first non-reference text column, else first displayable
  const effectiveDisplayColumns = useMemo(() => {
    const valid = selectedDisplayColumns.filter(n => displayableColumns.some(c => c.name === n));
    if (valid.length > 0) return valid;
    const first = displayableColumns.find(c => c.type !== 'reference') ?? displayableColumns[0];
    return first ? [first.name] : [];
  }, [selectedDisplayColumns, displayableColumns]);

  const toggleDisplayColumn = (name: string) => {
    const source = controlledDisplayColumnNames ?? displayColumnNames;
    const next = source.includes(name) ? source.filter(n => n !== name) : [...source, name];
    if (controlledDisplayColumnNames) {
      onDisplayColumnNamesChange?.(next);
      return;
    }
    setDisplayColumnNames(next);
    if (colStorageKey) localStorage.setItem(colStorageKey, JSON.stringify(next));
  };

  // Close col picker on outside click
  useEffect(() => {
    if (!colPickerOpen) return;
    const handler = (e: MouseEvent) => {
      if (colPickerRef.current && !colPickerRef.current.contains(e.target as Node)) {
        setColPickerOpen(false);
      }
    };
    document.addEventListener('mousedown', handler);
    return () => document.removeEventListener('mousedown', handler);
  }, [colPickerOpen]);

  const dateColumns = useMemo(
    () => schema.columns.filter(c => c.type === 'date' || c.type === 'datetime'),
    [schema.columns],
  );

  const availableYears = useMemo(() => {
    const years = new Set<number>();
    for (const row of rows) {
      const d = parseTemporalUnknown(row[dateColumn]);
      if (d) years.add(d.getFullYear());
    }
    const currentYear = new Date().getFullYear();
    years.add(currentYear);
    return [...years].sort((a, b) => a - b);
  }, [rows, dateColumn]);

  const yearStorageKey = configKey ? `sheetable-cal-year-${configKey}` : null;
  const [selectedYear, setSelectedYearRaw] = useState<number>(() => {
    const currentYear = new Date().getFullYear();
    if (!yearStorageKey) return currentYear;
    const raw = localStorage.getItem(yearStorageKey);
    if (!raw) return currentYear;
    const saved = Number(raw);
    return Number.isFinite(saved) && saved >= 1970 ? saved : currentYear;
  });
  const setSelectedYear = (year: number) => {
    setSelectedYearRaw(year);
    if (yearStorageKey) localStorage.setItem(yearStorageKey, String(year));
  };

  useEffect(() => {
    if (!availableYears.includes(selectedYear)) {
      setSelectedYear(availableYears[availableYears.length - 1]);
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [availableYears]);

  // Whether the active date column is date-only
  const isDateOnly = useMemo(
    () => schema.columns.find(c => c.name === dateColumn)?.type === 'date',
    [schema.columns, dateColumn],
  );

  const events = useMemo(() => rows.map((row, rowIndex) => {
    const raw = row[dateColumn];
    const date = parseTemporalUnknown(raw);
    if (!date) return null;
    // Build title from configured display columns
    const parts = effectiveDisplayColumns.map(name => {
      const col = schema.columns.find(c => c.name === name);
      if (!col) return '';
      if (col.type === 'reference') return resolveColumnPath(row, name);
      if (col.type === 'list') {
        const items = parseListItems(row[name]);
        if (col.listOf === 'reference' && col.refTable && resolveReferencePath && getReferenceRows) {
          const refRows = getReferenceRows(col.refTable);
          return items.map(id => resolveRefLabel(id, refRows, col.refTable!, resolveReferencePath, col.refDisplayColumns ?? [], col.refSearchColumns ?? [])).join(', ');
        }
        return items.join(', ');
      }
      return row[name] ?? '';
    }).filter(Boolean);
    const title = parts.join(' · ') || format(date, 'd MMM yyyy');
    return {
      id: row[INTERNAL_ROW_ID] ?? `row-${rowIndex}`,
      title,
      start: date,
      end: date,
      allDay: isDateOnly,
      resource: row,
    };
  }).filter(Boolean) as CalEvent[], [rows, dateColumn, effectiveDisplayColumns, schema.columns, isDateOnly, resolveColumnPath, resolveReferencePath, getReferenceRows]);

  const agendaFilterCount = Number(Boolean(agendaFilters.search)) + Number(Boolean(agendaFilters.from || agendaFilters.through));
  const agendaEvents = useMemo(() => {
    if (!agendaFilterCount) return events;
    const search = agendaFilters.search.toLowerCase();
    const from = agendaFilters.from ? parseISO(agendaFilters.from) : null;
    const through = agendaFilters.through ? endOfDay(parseISO(agendaFilters.through)) : null;
    return events.filter(event =>
      (!search || event.title.toLowerCase().includes(search)) &&
      (!from || event.start >= from) &&
      (!through || event.start <= through)
    );
  }, [events, agendaFilters, agendaFilterCount]);

  const hasPicker = dateColumns.length > 1;

  const handleSelectSlot = (date: Date) => {
    pushDay({ scope, date: format(date, 'yyyy-MM-dd') });
  };

  const handleCreateEntry = (date: Date) => {
    if (readOnly || !onCreateRow) return;
    pushEntry({ scope, entry: { date: format(date, 'yyyy-MM-dd') } });
  };

  const handleSelectEvent = (ev: CalEvent) => {
    const rowId = ev.resource?.[INTERNAL_ROW_ID];
    if (rowId) pushEntry({ scope, entry: { rowId } });
  };

  const initialValues = entryRow ?? (newEntryDate ? Object.fromEntries(
    schema.columns.filter(col => col.name !== INTERNAL_ROW_ID).map(col => [
      col.name,
      col.name === dateColumn ? (isDateOnly ? newEntryDate : `${newEntryDate}T00:00`) : '',
    ]),
  ) : undefined);

  const handleDialogSave = (values: Row): ValidationError[] => {
    if (entryRow && onUpdateField) {
      // Edit mode: apply each changed field
      let errs: ValidationError[] = [];
      for (const col of schema.columns) {
        if (col.name === INTERNAL_ROW_ID) continue;
        const newVal = values[col.name] ?? '';
        const oldVal = entryRow[col.name] ?? '';
        if (newVal !== oldVal) {
          errs = onUpdateField(rowIndex, col.name, newVal);
          if (errs.length > 0) return errs;
        }
      }
      closeEntry();
      return [];
    } else if (newEntryDate && onCreateRow) {
      const errs = onCreateRow(values);
      if (errs.length === 0) closeEntry();
      return errs;
    }
    return [];
  };

  return (
    <div style={{ display: 'flex', flexDirection: 'column', height: '100%', background: 'var(--color-surface)' }}>
      {/* Toolbar row */}
      <div className="calendar-toolbar">
        <div className="calendar-toolbar-group">
          {agendaDateFilter ? (
            <button
              className="calendar-toolbar-btn"
              onClick={() => {
                setPreferredMode('calendar');
                setAgendaFiltersOpen(false);
                closeDay();
              }}
              title="Return to calendar view"
            >
              {`Back to calendar (${format(agendaDateFilter, 'MMM d')})`}
            </button>
          ) : (
            <select
              className="calendar-toolbar-select"
              value={selectedYear}
              onChange={(e) => setSelectedYear(Number(e.target.value))}
              title="Year"
              aria-label="Year"
            >
              {availableYears.map((year) => (
                <option key={year} value={year}>{year}</option>
              ))}
            </select>
          )}

          {showInlineConfig && (
            <div ref={colPickerRef} style={{ position: 'relative', marginLeft: 4 }}>
              <button
                onClick={() => setColPickerOpen(o => !o)}
                title="Configure view and event text"
                className={`calendar-toolbar-btn ${colPickerOpen ? 'active' : ''}`}
              >Configure</button>
              {colPickerOpen && (
                <div style={{
                  position: 'absolute',
                  top: 'calc(100% + 4px)',
                  right: 0,
                  background: 'var(--color-surface)',
                  border: '1px solid var(--color-border)',
                  borderRadius: 8,
                  boxShadow: '0 4px 16px rgba(0,0,0,0.15)',
                  padding: '10px 14px',
                  minWidth: 200,
                  zIndex: 500,
                }}>
                  <div style={{ fontSize: 11, fontWeight: 700, color: 'var(--color-text-muted)', textTransform: 'uppercase', letterSpacing: '0.05em', marginBottom: 8 }}>
                    View
                  </div>
                  {hasPicker && (
                    <label style={{ display: 'flex', flexDirection: 'column', gap: 6, marginBottom: 12, fontSize: 13, color: 'var(--color-text)' }}>
                      <span>Date field</span>
                      <select
                        value={dateColumn}
                        onChange={e => onDateColumnChange(e.target.value)}
                        style={{ fontSize: 13, padding: '4px 8px', borderRadius: 6, border: '1px solid var(--color-border)', background: 'var(--color-surface)', color: 'var(--color-text)' }}
                      >
                        {dateColumns.map(c => (
                          <option key={c.name} value={c.name}>{c.displayName ?? c.name}</option>
                        ))}
                      </select>
                    </label>
                  )}

                  <div style={{ fontSize: 11, fontWeight: 700, color: 'var(--color-text-muted)', textTransform: 'uppercase', letterSpacing: '0.05em', marginBottom: 8 }}>
                    Event text
                  </div>
                  {displayableColumns.length === 0 ? (
                    <div style={{ fontSize: 13, color: 'var(--color-text-muted)' }}>No columns available</div>
                  ) : displayableColumns.map(col => {
                    const checked = effectiveDisplayColumns.includes(col.name);
                    return (
                      <label key={col.name} style={{ display: 'flex', alignItems: 'center', gap: 8, padding: '4px 0', cursor: 'pointer', fontSize: 13, color: 'var(--color-text)' }}>
                        <input
                          type="checkbox"
                          checked={checked}
                          onChange={() => toggleDisplayColumn(col.name)}
                          style={{ accentColor: 'var(--color-primary)', width: 15, height: 15 }}
                        />
                        {col.displayName ?? col.name}
                        <span style={{ fontSize: 11, color: 'var(--color-text-muted)', marginLeft: 'auto' }}>{col.type}</span>
                      </label>
                    );
                  })}
                </div>
              )}
            </div>
          )}
        </div>

        <div className="calendar-toolbar-group calendar-toolbar-group-right">
          {viewMode === 'agenda' && (
            <button
              type="button"
              className={`calendar-toolbar-btn ${agendaFilterCount ? 'active' : ''}`}
              aria-haspopup="dialog"
              onClick={() => setAgendaFiltersOpen({ day: selectedDay })}
            >
              {agendaFilterCount ? `Filters (${agendaFilterCount})` : 'Filters'}
            </button>
          )}
          {!readOnly && onCreateRow && (
            <button type="button" className="calendar-toolbar-btn" aria-label="New entry" title="New entry" onClick={() => handleCreateEntry(agendaDateFilter ?? new Date())}>
              +
            </button>
          )}
          <div className="calendar-toolbar-segmented" role="group" aria-label="View mode">
            <button
              className={`calendar-toolbar-btn calendar-toolbar-segment-btn ${viewMode === 'calendar' ? 'active' : ''}`}
              onClick={() => setViewMode('calendar')}
            >
              Calendar
            </button>
            <button
              className={`calendar-toolbar-btn calendar-toolbar-segment-btn ${viewMode === 'agenda' ? 'active' : ''}`}
              onClick={() => setViewMode('agenda')}
            >
              Agenda
            </button>
          </div>
        </div>
      </div>

      {preferredMode === 'calendar' && (
        <div style={{ display: agendaDateFilter ? 'none' : 'flex', flex: 1, minHeight: 0 }}>
          <CalendarScrollView
            events={events}
            year={selectedYear}
            onSelectDateNumber={handleSelectSlot}
            onSelectEvent={(scrollEv) => handleSelectEvent(scrollEv as CalEvent)}
          />
        </div>
      )}
      {viewMode === 'agenda' && (
        <div style={{ flex: 1, minHeight: 0, overflowY: 'auto', padding: '12px 16px 24px', maxWidth: 720, margin: '0 auto', width: '100%', boxSizing: 'border-box', color: 'var(--color-text)' }}>
          <AgendaView
            events={agendaEvents}
            year={selectedYear}
            selectedDate={agendaDateFilter}
            filtersActive={agendaFilterCount > 0}
            todayRef={{ current: null }}
            onSelectEvent={(scrollEv) => handleSelectEvent(scrollEv as CalEvent)}
            imageColumns={schema.columns.filter(isImageColumn)}
            bookId={bookId}
          />
        </div>
      )}
      {viewMode === 'agenda' && agendaFiltersOpen && (
        <AgendaFilterDialog
          filters={agendaFilters}
          onApply={filters => {
            setAgendaFilters(filters);
            setAgendaFiltersOpen(false);
          }}
          onClose={() => setAgendaFiltersOpen(false)}
        />
      )}
      {initialValues && (
        <RecordCard
          key={JSON.stringify(entry)}
          schema={schema}
          title={entryRow ? 'Edit Entry' : 'New Entry'}
          initialValues={initialValues}
          onSave={handleDialogSave}
          onClose={closeEntry}
          getReferenceRows={getReferenceRows ?? (() => [])}
          resolveColumnPath={resolveReferencePath}
          bookId={bookId}
          readOnly={readOnly || (entryRow ? !onUpdateField : !onCreateRow)}
        />
      )}
    </div>
  );
};
