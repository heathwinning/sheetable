import React, { useState, useRef, useEffect, useCallback, useMemo } from 'react';
import { createPortal } from 'react-dom';
import type { Row } from './types';
import { INTERNAL_ROW_ID } from './types';
import { log } from './DebugLogger';

interface RefCellEditorProps {
  value: string;
  onValueChange: (value: string | null) => void;
  stopEditing: () => void;
  refRows: Row[];
  refTable: string;
  resolveColumnPath: (tableName: string, row: Row, path: string) => string;
  searchColumns: string[];
  displayColumns: string[];
  onCreateRecord?: (refTable: string, seedText: string) => Promise<string | null>;
  /** Multi-select mode: options toggle in `selectedIds` and the dropdown stays open. */
  multiple?: boolean;
  selectedIds?: string[];
  onSelectedIdsChange?: (ids: string[]) => void;
  /** Style overrides for the search input, e.g. to render it as a bordered dialog field. */
  inputClassName?: string;
  inputStyle?: React.CSSProperties;
  placeholder?: string;
  /** Focus and open on mount (default true; disable when embedded in a form). */
  autoFocus?: boolean;
}

export default function RefCellEditor(props: RefCellEditorProps) {
  const { refRows, refTable, resolveColumnPath, searchColumns, displayColumns, onValueChange, stopEditing, onCreateRecord, multiple, selectedIds, onSelectedIdsChange } = props;
  const [open, setOpen] = useState(props.autoFocus !== false);
  const [search, setSearch] = useState('');
  const [selectedIndex, setSelectedIndex] = useState(-1);
  const [isCreating, setIsCreating] = useState(false);
  const inputRef = useRef<HTMLInputElement>(null);
  const listRef = useRef<HTMLDivElement>(null);
  const blurStopTimer = useRef<ReturnType<typeof setTimeout> | null>(null);
  const cancelBlurStop = useCallback(() => {
    if (blurStopTimer.current !== null) {
      clearTimeout(blurStopTimer.current);
      blurStopTimer.current = null;
    }
  }, []);
  useEffect(() => cancelBlurStop, [cancelBlurStop]);

  // Dropdown position (portal-rendered, anchored to the cell input).
  // Shows below the cell unless there isn't enough room, then shows above.
  const [dropdownStyle, setDropdownStyle] = useState<React.CSSProperties>({});
  const [dropdownAbove, setDropdownAbove] = useState(false);
  const updateDropdownPos = useCallback(() => {
    const el = inputRef.current;
    if (!el) return;
    const rect = el.getBoundingClientRect();
    const vv = window.visualViewport;
    const viewportPadding = 8;
    const viewTop = vv?.offsetTop ?? 0;
    const viewBottom = vv ? vv.offsetTop + vv.height : window.innerHeight;
    const viewLeft = vv?.offsetLeft ?? 0;
    const viewWidth = vv?.width ?? document.documentElement.clientWidth;
    const horizontalPadding = Math.min(viewportPadding, viewWidth / 2);
    const rightEdge = viewLeft + viewWidth - horizontalPadding;
    const minWidth = Math.min(Math.max(rect.width, 200), viewWidth - 2 * horizontalPadding);
    const left = Math.max(viewLeft + horizontalPadding, Math.min(rect.left, rightEdge - minWidth));
    const maxDropdownH = 240; // matches .ref-editor-list max-h-60
    const belowRoom = viewBottom - rect.bottom;
    const aboveRoom = rect.top - viewTop;
    const showAbove = belowRoom < maxDropdownH + 16 && aboveRoom > belowRoom;
    const availableHeight = Math.max(0, (showAbove ? aboveRoom : belowRoom) - viewportPadding);
    const maxHeight = Math.min(maxDropdownH, availableHeight);
    const dropdownHeight = Math.min(maxHeight, listRef.current?.scrollHeight ?? maxHeight);

    setDropdownAbove(showAbove);
    setDropdownStyle({
      position: 'fixed',
      left,
      top: showAbove ? rect.top - dropdownHeight : rect.bottom,
      minWidth,
      maxWidth: rightEdge - left,
      maxHeight,
      zIndex: 9999,
    });
  }, []);

  // Pre-resolve display and search text for all rows (handles nested references)
  const resolvedRows = useMemo(() => {
    const dCols = displayColumns.length > 0 ? displayColumns : searchColumns;
    const sCols = searchColumns.length > 0 ? searchColumns : displayColumns;
    return refRows.map(row => {
      const firstKey = Object.keys(row).find(key => key !== INTERNAL_ROW_ID);
      const resolve = (cols: string[]) => (cols.length > 0 ? cols : firstKey ? [firstKey] : [])
        .map(c => resolveColumnPath(refTable, row, c));
      return {
        row,
        displayText: resolve(dCols).filter(Boolean).join(' · '),
        searchText: resolve(sCols).join(' ').toLowerCase(),
      };
    }).sort((left, right) => left.displayText.localeCompare(right.displayText, undefined, { numeric: true, sensitivity: 'base' }));
  }, [refRows, refTable, resolveColumnPath, displayColumns, searchColumns]);

  const filtered = useMemo(() =>
    search
      ? resolvedRows.filter(r => r.searchText.includes(search.toLowerCase()))
      : resolvedRows,
    [resolvedRows, search]
  );

  useEffect(() => {
    if (props.autoFocus !== false) inputRef.current?.focus();
    updateDropdownPos();
    // Reposition on any scroll (grid viewport, window) or resize
    const onScroll = () => updateDropdownPos();
    const vp = document.querySelector('.ag-body-viewport');
    const vv = window.visualViewport;
    vp?.addEventListener('scroll', onScroll);
    window.addEventListener('scroll', onScroll, true);
    window.addEventListener('resize', onScroll);
    vv?.addEventListener('resize', onScroll);
    vv?.addEventListener('scroll', onScroll);
    return () => {
      vp?.removeEventListener('scroll', onScroll);
      window.removeEventListener('scroll', onScroll, true);
      window.removeEventListener('resize', onScroll);
      vv?.removeEventListener('resize', onScroll);
      vv?.removeEventListener('scroll', onScroll);
    };
  }, [updateDropdownPos]); // eslint-disable-line react-hooks/exhaustive-deps

  useEffect(() => {
    updateDropdownPos();
  }, [filtered, open, updateDropdownPos]);

  useEffect(() => {
    if (selectedIndex >= 0 && listRef.current) {
      const item = listRef.current.querySelector(`[data-select-index="${selectedIndex}"]`) as HTMLElement | null;
      item?.scrollIntoView({ block: 'nearest' });
    }
  }, [selectedIndex]);

  const selectValue = useCallback((rowId: string) => {
    log('RefCellEditor selectValue:', rowId);
    if (multiple) {
      const current = selectedIds ?? [];
      if (!rowId) onSelectedIdsChange?.([]);
      else onSelectedIdsChange?.(current.includes(rowId) ? current.filter(id => id !== rowId) : [...current, rowId]);
      setSearch('');
      setSelectedIndex(-1);
      return;
    }
    onValueChange(rowId || null);
    setSearch('');
    setTimeout(() => stopEditing(), 0);
  }, [onValueChange, stopEditing, multiple, selectedIds, onSelectedIdsChange]);

  const showCreateOption = !!onCreateRecord && search.trim().length > 0;
  const createOptionIndex = filtered.length + 1;

  const handleCreateRecord = useCallback(async () => {
    if (!onCreateRecord || isCreating) return;
    setIsCreating(true);
    try {
      const createdRowId = await onCreateRecord(refTable, search.trim());
      if (createdRowId) {
        selectValue(createdRowId);
      }
    } finally {
      setIsCreating(false);
    }
  }, [onCreateRecord, isCreating, refTable, search, selectValue]);

  const handleKeyDown = (e: React.KeyboardEvent) => {
    const totalItems = filtered.length + 1 + (showCreateOption ? 1 : 0);
    if (e.key === 'ArrowDown') {
      e.preventDefault();
      setSelectedIndex(prev => Math.min(prev + 1, totalItems - 1));
    } else if (e.key === 'ArrowUp') {
      e.preventDefault();
      setSelectedIndex(prev => Math.max(prev - 1, -1));
    } else if (e.key === 'Enter') {
      e.preventDefault();
      if (selectedIndex === 0) {
        selectValue('');
      } else if (selectedIndex > 0 && selectedIndex <= filtered.length) {
        selectValue(filtered[selectedIndex - 1].row[INTERNAL_ROW_ID]);
      } else if (showCreateOption && selectedIndex === createOptionIndex) {
        void handleCreateRecord();
      }
    } else if (e.key === 'Escape') {
      setOpen(false);
      stopEditing();
    } else if (e.key === 'Tab') {
      // Allow Tab to move to next cell
      return;
    }
  };

  const dropdown = (
    <div
      className={`ref-editor-dropdown${dropdownAbove ? ' ref-editor-dropdown-above' : ''}`}
      style={dropdownStyle}
      onMouseDown={(e) => { e.preventDefault(); }}
    >
      <div className="ref-editor-list" ref={listRef}>
      <div
        className={`ref-editor-option ref-editor-clear ${selectedIndex === 0 ? 'selected' : ''}`}
        data-select-index={0}
        onClick={() => selectValue('')}
      >
        <em>{multiple ? 'Clear all' : 'Clear'}</em>
      </div>
      {filtered.map((r, i) => (
        <div
          key={r.row[INTERNAL_ROW_ID]}
          className={`ref-editor-option ${selectedIndex === i + 1 ? 'selected' : ''} ${(multiple ? (selectedIds ?? []).includes(r.row[INTERNAL_ROW_ID]) : r.row[INTERNAL_ROW_ID] === props.value) ? 'current' : ''}`}
          data-select-index={i + 1}
          onClick={() => selectValue(r.row[INTERNAL_ROW_ID])}
        >
          {r.displayText || <span style={{ opacity: 0.5 }}>Row {r.row[INTERNAL_ROW_ID]}</span>}
        </div>
      ))}
      {showCreateOption && (
        <div
          className={`ref-editor-option ref-editor-create ${selectedIndex === createOptionIndex ? 'selected' : ''}`}
          data-select-index={createOptionIndex}
          onClick={() => { void handleCreateRecord(); }}
        >
          {isCreating ? 'Creating…' : `+ Add new record in ${refTable}`}
        </div>
      )}
      {filtered.length === 0 && (
        <div className="ref-editor-option" style={{ opacity: 0.5, cursor: 'default' }}>No matches</div>
      )}
      </div>
    </div>
  );

  return (
    <div className="ref-editor-inline" style={{ width: '100%', height: '100%', display: 'flex', alignItems: 'center' }}>
      <input
        ref={inputRef}
        type="text"
        value={search}
        onChange={e => { setSearch(e.target.value); setSelectedIndex(-1); }}
        onKeyDown={handleKeyDown}
        onFocus={() => { cancelBlurStop(); setOpen(true); }}
        onBlur={() => {
          // Delay to allow dropdown click to register
          cancelBlurStop();
          blurStopTimer.current = setTimeout(() => {
            blurStopTimer.current = null;
            setOpen(false);
            stopEditing();
          }, 150);
        }}
        placeholder={props.placeholder ?? 'Search…'}
        className={props.inputClassName ?? 'ref-editor-search-inline'}
        style={props.inputStyle ?? {
          width: '100%',
          height: '100%',
          border: 'none',
          outline: 'none',
          background: 'transparent',
          fontSize: 'inherit',
          fontFamily: 'inherit',
          padding: '0 4px',
          boxSizing: 'border-box',
        }}
      />
      {open && createPortal(dropdown, document.body)}
    </div>
  );
}
