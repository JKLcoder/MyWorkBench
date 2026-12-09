import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import { AgGridReact } from 'ag-grid-react';
import type { CellValueChangedEvent, ColDef, IHeaderParams } from 'ag-grid-community';
import 'ag-grid-community/styles/ag-grid.css';
import 'ag-grid-community/styles/ag-theme-quartz.css';
import type { CellValue, ConditionalRule, OptionColumn } from '../types';

export type DisplayRow = { sourceIndex: number; values: CellValue[] };

export type GroupingState = {
  groupBy: string | null;
  selectedCategories: string[] | null;
  sortByGroup: boolean;
};

type Props = {
  columns: string[];
  rows: CellValue[][];
  displayRows: DisplayRow[];
  rules: ConditionalRule[];
  optionColumns: OptionColumn[];
  grouping: GroupingState;
  onGroupingChange: (next: GroupingState) => void;
  onCellChanged: (sourceIndex: number, colIndex: number, value: unknown) => void;
};

type HeaderExtras = {
  isOption?: boolean;
  isActive?: boolean;
  onOpenMenu?: (column: string, element: HTMLElement) => void;
};

type ColumnHeaderProps = IHeaderParams & HeaderExtras;

type MenuState = { column: string; top: number; left: number };

function ColumnHeader(params: ColumnHeaderProps) {
  const name = params.displayName || '';
  if (!params.isOption || !params.onOpenMenu) {
    return <span className="column-header-title" title={name}>{name}</span>;
  }
  return (
    <div className="column-header">
      <span className="column-header-title" title={name}>{name}</span>
      <button
        type="button"
        className={`column-header-menu${params.isActive ? ' active' : ''}`}
        title="分类"
        onClick={(event) => {
          event.stopPropagation();
          params.onOpenMenu?.(name, event.currentTarget);
        }}
      >
        ▾
      </button>
    </div>
  );
}

function categoryLabel(value: CellValue): string {
  if (value === null || value === undefined || value === '') return '（空）';
  return String(value);
}

function matchesRule(value: string, rule: ConditionalRule): boolean {
  const target = rule.value.trim();
  if (!target) return false;
  switch (rule.op) {
    case 'eq':
      return value === target;
    case 'neq':
      return value !== target;
    case 'contains':
      return value.includes(target);
    case 'gt':
      return Number(value) > Number(target) && !Number.isNaN(Number(value));
    case 'lt':
      return Number(value) < Number(target) && !Number.isNaN(Number(value));
    default:
      return false;
  }
}

function tint(hex: string): string {
  const value = hex.replace('#', '');
  if (value.length !== 6) return hex;
  const r = parseInt(value.slice(0, 2), 16);
  const g = parseInt(value.slice(2, 4), 16);
  const b = parseInt(value.slice(4, 6), 16);
  return `rgba(${r}, ${g}, ${b}, 0.24)`;
}

export default function GridPanel({
  columns,
  rows,
  displayRows,
  rules,
  optionColumns,
  grouping,
  onGroupingChange,
  onCellChanged,
}: Props) {
  const [menu, setMenu] = useState<MenuState | null>(null);
  const hostRef = useRef<HTMLDivElement | null>(null);
  const menuRef = useRef<HTMLDivElement | null>(null);

  const closeMenu = useCallback(() => setMenu(null), []);

  useEffect(() => {
    if (!menu) return;
    const onMouseDown = (event: MouseEvent) => {
      if (menuRef.current?.contains(event.target as Node)) return;
      closeMenu();
    };
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') closeMenu();
    };
    document.addEventListener('mousedown', onMouseDown);
    document.addEventListener('keydown', onKeyDown);
    window.addEventListener('resize', closeMenu);
    hostRef.current?.addEventListener('scroll', closeMenu, true);
    return () => {
      document.removeEventListener('mousedown', onMouseDown);
      document.removeEventListener('keydown', onKeyDown);
      window.removeEventListener('resize', closeMenu);
      hostRef.current?.removeEventListener('scroll', closeMenu, true);
    };
  }, [menu, closeMenu]);

  useEffect(() => {
    closeMenu();
  }, [columns, closeMenu]);

  const optionNames = useMemo(
    () => new Set(optionColumns.map((item) => item.column)),
    [optionColumns],
  );

  const openMenu = useCallback((column: string, element: HTMLElement) => {
    const rect = element.getBoundingClientRect();
    setMenu({
      column,
      top: Math.min(rect.bottom + 6, Math.max(8, window.innerHeight - 380)),
      left: Math.max(8, Math.min(rect.left - 8, window.innerWidth - 276)),
    });
  }, []);

  const categoryLabels = useCallback(
    (column: string): Array<[string, number]> => {
      const index = columns.indexOf(column);
      const counts = new Map<string, number>();
      if (index >= 0) {
        for (const row of rows) {
          const label = categoryLabel(row[index]);
          counts.set(label, (counts.get(label) || 0) + 1);
        }
      }
      const activeOption = optionColumns.find((item) => item.column === column);
      const labels = activeOption
        ? [...new Set([...activeOption.options, ...Array.from(counts.keys())])]
        : Array.from(counts.keys());
      return labels
        .map((label) => [label, counts.get(label) || 0] as [string, number])
        .sort((a, b) => a[0].localeCompare(b[0], 'zh-CN', { numeric: true }));
    },
    [columns, rows, optionColumns],
  );

  const menuCategories = useMemo(
    () => (menu ? categoryLabels(menu.column) : []),
    [menu, categoryLabels],
  );

  const applyGrouping = useCallback(
    (column: string | null, selectedCategories: string[] | null) => {
      onGroupingChange({
        groupBy: column,
        selectedCategories,
        sortByGroup: grouping.sortByGroup,
      });
    },
    [onGroupingChange, grouping.sortByGroup],
  );

  const columnDefs = useMemo<ColDef[]>(
    () => [
      {
        field: '__excelRow',
        headerName: '行',
        width: 64,
        minWidth: 64,
        editable: false,
        pinned: 'left',
        cellClass: 'row-number',
      },
      ...columns.map((name, index) => ({
        field: `c${index}`,
        headerName: name,
        headerComponent: ColumnHeader,
        headerComponentParams: {
          isOption: optionNames.has(name),
          isActive: grouping.groupBy === name,
          onOpenMenu: openMenu,
        },
        editable: true,
        sortable: true,
        filter: true,
        resizable: true,
        minWidth: 120,
        flex: 1,
      })),
    ],
    [columns, optionNames, grouping.groupBy, openMenu],
  );

  const rowData = useMemo(
    () =>
      displayRows.map((row) => {
        const item: Record<string, CellValue> = { __excelRow: row.sourceIndex + 2 };
        columns.forEach((_column, index) => {
          item[`c${index}`] = row.values[index] ?? '';
        });
        return item;
      }),
    [displayRows, columns],
  );

  const getRowStyle = useMemo(
    () => (params: { data?: Record<string, CellValue> }) => {
      if (!params.data) return undefined;
      for (const rule of rules) {
        const index = columns.indexOf(rule.column);
        if (index < 0) continue;
        const value = String(params.data[`c${index}`] ?? '');
        if (matchesRule(value, rule)) {
          return { backgroundColor: tint(rule.color) };
        }
      }
      return undefined;
    },
    [rules, columns],
  );

  const handleCellValueChanged = (event: CellValueChangedEvent) => {
    const field = event.colDef.field;
    if (!field || !field.startsWith('c')) return;
    const colIndex = Number(field.slice(1));
    const excelRow = Number(event.data?.__excelRow);
    if (Number.isNaN(colIndex) || Number.isNaN(excelRow)) return;
    onCellChanged(excelRow - 2, colIndex, event.newValue);
  };

  const toggleCategory = (label: string) => {
    if (!menu) return;
    const all = menuCategories.map(([value]) => value);
    const current =
      grouping.groupBy === menu.column ? grouping.selectedCategories ?? all : all;
    const next = current.includes(label)
      ? current.filter((item) => item !== label)
      : [...current, label];
    applyGrouping(menu.column, next);
  };

  const toggleSort = () => {
    if (!menu) return;
    onGroupingChange({
      groupBy: menu.column,
      selectedCategories:
        grouping.groupBy === menu.column ? grouping.selectedCategories : null,
      sortByGroup: !grouping.sortByGroup,
    });
  };

  if (!columns.length) {
    return <div className="grid-empty">这个工作表还没有数据。</div>;
  }

  const selected = menu && grouping.groupBy === menu.column ? grouping.selectedCategories : null;

  return (
    <>
      <div ref={hostRef} className="ag-theme-quartz grid-host">
        <AgGridReact
          rowData={rowData}
          columnDefs={columnDefs}
          defaultColDef={{ sortable: true, filter: true, resizable: true }}
          getRowStyle={getRowStyle}
          onCellValueChanged={handleCellValueChanged}
          animateRows={false}
          suppressDragLeaveHidesColumns
        />
      </div>

      {menu &&
        createPortal(
          <div ref={menuRef} className="column-menu" style={{ top: menu.top, left: menu.left }}>
            <div className="column-menu-title">{menu.column}</div>
            <div className="column-menu-actions">
              <button
                className="link-button"
                disabled={grouping.groupBy === menu.column}
                onClick={() => applyGrouping(menu.column, null)}
              >
                {grouping.groupBy === menu.column ? '已按此列分类' : '按此列分类'}
              </button>
              <label className="mini-check">
                <input type="checkbox" checked={grouping.sortByGroup} onChange={toggleSort} />
                按分类排序
              </label>
            </div>
            <div className="column-menu-list">
              {menuCategories.length ? (
                menuCategories.map(([label, count]) => (
                  <label key={label} className="category-item">
                    <input
                      type="checkbox"
                      checked={!selected || selected.includes(label)}
                      onChange={() => toggleCategory(label)}
                    />
                    <span className="category-name" title={label}>{label}</span>
                    <span className="category-count">{count}</span>
                  </label>
                ))
              ) : (
                <div className="column-menu-empty">当前列没有可分类的值。</div>
              )}
            </div>
            <div className="column-menu-footer">
              <button className="link-button" onClick={() => applyGrouping(menu.column, null)}>
                全选
              </button>
              <button className="link-button" onClick={() => applyGrouping(null, null)}>
                不分类
              </button>
            </div>
          </div>,
          document.body,
        )}
    </>
  );
}
