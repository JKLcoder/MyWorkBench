import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import { AgGridReact } from 'ag-grid-react';
import type {
  CellEditingStartedEvent,
  CellValueChangedEvent,
  ColDef,
  ColSpanParams,
  ColumnResizedEvent,
  EditableCallbackParams,
  ICellEditorParams,
  ICellRendererParams,
  IHeaderParams,
  RowHeightParams,
} from 'ag-grid-community';
import 'ag-grid-community/styles/ag-grid.css';
import 'ag-grid-community/styles/ag-theme-quartz.css';
import type { CellValue, ConditionalRule, OptionColumn } from '../types';
import UrlCellRenderer from './UrlCellRenderer';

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
  columnWidths: Record<string, number>;
  onColumnWidthsChange: (widths: Record<string, number>) => void;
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

// 分组标题行：参考飞书多维表格，每个分类一块，标题上带折叠箭头和记录条数。
// 这一行本身不是 Excel 数据行（__excelRow 为 null），不能被编辑，也不参与条件格式。
function GroupHeaderCell(params: ICellRendererParams & { onToggle?: (label: string) => void }) {
  const label = String(params.data?.__groupLabel ?? '');
  if (!params.data?.__isGroupHeader) return null;
  const collapsed = Boolean(params.data?.__collapsed);
  const count = Number(params.data?.__groupCount ?? 0);
  return (
    <div
      className="group-header"
      title={collapsed ? '展开这一组' : '收起这一组'}
      onMouseDown={(event) => event.stopPropagation()}
      onClick={(event) => {
        event.stopPropagation();
        params.onToggle?.(label);
      }}
    >
      <span className="group-caret">{collapsed ? '▸' : '▾'}</span>
      <span className="group-label">{label}</span>
      <span className="group-count">{count} 条记录</span>
    </div>
  );
}

// AG Grid 在 wrapText + autoHeight 模式下渲染单元格文本里的 \n 时会多算出行高，
// 导致两个换行内容之间出现空白行（数据本身并没有空行）。这里在显示层把所有换行
// 统一压成单个空格，让文本纯靠列宽自动折行，从根本上消除行内空白行。
// 原始数据 rows 不改动，写回 Excel 仍按 sourceIndex/colIndex 定位，不受影响。
function cleanForDisplay(value: CellValue): CellValue {
  if (typeof value !== 'string') return value;
  return value
    .replace(/\r\n?/g, '\n')
    .replace(/\n+/g, ' ')
    .replace(/[ \t]{2,}/g, ' ')
    .trim();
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

const DEFAULT_COLUMN_WIDTH = 120;
const MIN_COLUMN_WIDTH = 70;
// 行号列：默认更窄，且允许拖窄（此前 minWidth 等于默认宽 64，往里拖会被卡住，看起来像“拖不动”）。
const ROW_NUMBER_WIDTH = 44;
const ROW_NUMBER_MIN_WIDTH = 30;
// 稳定的引用：内联对象会让 AG Grid 在每次渲染时重新处理列宽，导致拖拽后被拉回默认宽度。
const DEFAULT_COL_DEF: ColDef = { sortable: true, filter: true, resizable: true };

function savedWidth(
  widths: Record<string, number>,
  colId: string,
  fallback: number = DEFAULT_COLUMN_WIDTH,
  min: number = MIN_COLUMN_WIDTH,
): number {
  const value = widths[colId];
  return typeof value === 'number' && Number.isFinite(value) && value >= min ? value : fallback;
}

export default function GridPanel({
  columns,
  rows,
  displayRows,
  rules,
  optionColumns,
  grouping,
  columnWidths,
  onColumnWidthsChange,
  onGroupingChange,
  onCellChanged,
}: Props) {
  const [menu, setMenu] = useState<MenuState | null>(null);
  // 被收起的分组（按分组标签记录）。切换分组列时清空，避免把上一列的标签带过来。
  const [collapsedGroups, setCollapsedGroups] = useState<string[]>([]);
  const hostRef = useRef<HTMLDivElement | null>(null);
  const menuRef = useRef<HTMLDivElement | null>(null);

  // 用户拖动列边界结束时，把当前所有数据列宽回传保存。
  // 过滤 api 来源，避免我们在恢复/重建列定义时再次触发回写造成循环。
  const handleColumnResized = useCallback(
    (event: ColumnResizedEvent) => {
      if (!event.finished || event.source === 'api') return;
      const widths: Record<string, number> = {};
      for (const item of event.api.getColumnState()) {
        const isDataCol = /^c\d+$/.test(item.colId);
        const isRowNumberCol = item.colId === '__excelRow';
        if ((isDataCol || isRowNumberCol) && typeof item.width === 'number') {
          widths[item.colId] = item.width;
        }
      }
      onColumnWidthsChange(widths);
    },
    [onColumnWidthsChange],
  );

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

  useEffect(() => {
    setCollapsedGroups([]);
  }, [grouping.groupBy]);

  const optionNames = useMemo(
    () => new Set(optionColumns.map((item) => item.column)),
    [optionColumns],
  );

  // 数据验证（Excel 下拉）列的选项表：列名 -> 可选值。
  const optionValues = useMemo(() => {
    const map = new Map<string, string[]>();
    for (const item of optionColumns) {
      if (Array.isArray(item.options) && item.options.length) {
        map.set(item.column, item.options);
      }
    }
    return map;
  }, [optionColumns]);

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

  // 分组渲染：groupBy 指向一个真实存在的列时，把数据按该列拆成若干块，
  // 每块前面插入一行分组标题（列名 + 记录数 + 折叠箭头），效果对齐飞书多维表格。
  const groupColumnIndex = grouping.groupBy ? columns.indexOf(grouping.groupBy) : -1;
  const groupingActive = Boolean(grouping.groupBy) && groupColumnIndex >= 0;

  const toggleGroup = useCallback((label: string) => {
    setCollapsedGroups((prev) =>
      prev.includes(label) ? prev.filter((item) => item !== label) : [...prev, label],
    );
  }, []);

  // 只有包含网址的列才启用链接渲染器，其余列继续走 AG Grid 默认渲染，
  // 避免为每一格都实例化 React 组件带来的开销。
  const linkColumnIndexes = useMemo(() => {
    const result = new Set<number>();
    for (const row of displayRows) {
      for (let index = 0; index < columns.length; index += 1) {
        if (result.has(index)) continue;
        const value = row.values[index];
        if (typeof value === 'string' && /https?:\/\/|www\./i.test(value)) result.add(index);
      }
    }
    return result;
  }, [displayRows, columns]);

  const columnDefs = useMemo<ColDef[]>(
    () => [
      {
        field: '__excelRow',
        headerName: '行',
        width: savedWidth(columnWidths, '__excelRow', ROW_NUMBER_WIDTH, ROW_NUMBER_MIN_WIDTH),
        minWidth: ROW_NUMBER_MIN_WIDTH,
        maxWidth: 160,
        editable: false,
        pinned: 'left',
        resizable: true,
        cellClass: 'row-number',
      },
      ...columns.map((name, index) => {
        const options = optionValues.get(name);
        return {
          field: `c${index}`,
          headerName: name,
          headerComponent: ColumnHeader,
          headerComponentParams: {
            isOption: optionNames.has(name),
            isActive: grouping.groupBy === name,
            onOpenMenu: openMenu,
          },
          editable: (params: EditableCallbackParams) => !params.data?.__isGroupHeader,
          // 分组模式下禁用 AG Grid 自带排序：它会把同一类的行重新打散，分组块就不再完整。
          sortable: !groupingActive,
          filter: true,
          resizable: true,
          wrapText: true,
          autoHeight: true,
          // 数据验证（下拉）列用下拉编辑器，与 Excel 的体验一致：只能从选项里选。
          // 其余列用多行 textarea 弹窗编辑器（默认 agTextCellEditor 是单行 input，
          // 长文本进入编辑后会被压成一行、行高塌缩，且换行结构容易丢失）。
          cellEditor: options ? 'agSelectCellEditor' : 'agLargeTextCellEditor',
          cellEditorPopup: !options,
          cellEditorParams: options
            ? (params: ICellEditorParams) => {
                const values = [...options];
                // 单元格当前值可能不在验证列表里（历史数据或被手工改过），
                // 把它临时并入选项，避免打开下拉后当前值丢失、一保存就被清空。
                const current = typeof params.value === 'string' ? params.value.trim() : '';
                if (current && !values.includes(current)) values.unshift(current);
                return { values };
              }
            : { rows: 10, cols: 60, maxLength: 100000 },
          minWidth: MIN_COLUMN_WIDTH,
          width: savedWidth(columnWidths, `c${index}`),
          // 分组标题行只挂在第 1 个数据列上：横跨所有数据列撑满整行，
          // 同时按行切换渲染器（数据行仍可能回落到链接渲染器）。
          ...(index === 0
            ? {
                colSpan: (params: ColSpanParams) =>
                  params.data?.__isGroupHeader ? columns.length : 1,
                cellRendererSelector: (params: ICellRendererParams) =>
                  params.data?.__isGroupHeader
                    ? { component: GroupHeaderCell, params: { onToggle: toggleGroup } }
                    : undefined,
              }
            : {}),
          ...(linkColumnIndexes.has(index) ? { cellRenderer: UrlCellRenderer } : {}),
        };
      }),
    ],
    [columns, optionNames, optionValues, grouping.groupBy, groupingActive, toggleGroup, openMenu, columnWidths, linkColumnIndexes],
  );

  const rowData = useMemo(() => {
    const toGridRow = (row: DisplayRow): Record<string, CellValue> => {
      const item: Record<string, CellValue> = {
        __id: `r${row.sourceIndex}`,
        __excelRow: row.sourceIndex + 2,
      };
      columns.forEach((_column, index) => {
        item[`c${index}`] = cleanForDisplay(row.values[index] ?? '');
      });
      return item;
    };

    if (!groupingActive) return displayRows.map(toGridRow);

    // 用 Map 聚合（保持首次出现顺序），因此不依赖 displayRows 是否连续，
    // 也不会重复生成同名分组导致 getRowId 冲突。
    const buckets = new Map<string, DisplayRow[]>();
    for (const row of displayRows) {
      const label = categoryLabel(row.values[groupColumnIndex]);
      const list = buckets.get(label);
      if (list) list.push(row);
      else buckets.set(label, [row]);
    }
    // 勾选「按分类排序」时：优先按该列数据验证（下拉）的选项顺序，这样分组顺序
    // 与业务流转顺序一致（待定 → 选中 → 已完成）；没有验证列表时才退回按名称排序。
    // 不勾选则按数据里首次出现的顺序。
    const labels = Array.from(buckets.keys());
    if (grouping.sortByGroup) {
      const optionOrder = optionValues.get(grouping.groupBy || '');
      if (optionOrder && optionOrder.length) {
        const rank = new Map(optionOrder.map((value, order) => [value, order]));
        labels.sort((a, b) => {
          const ra = rank.has(a) ? (rank.get(a) as number) : Number.MAX_SAFE_INTEGER;
          const rb = rank.has(b) ? (rank.get(b) as number) : Number.MAX_SAFE_INTEGER;
          return ra - rb || a.localeCompare(b, 'zh-CN', { numeric: true });
        });
      } else {
        labels.sort((a, b) => a.localeCompare(b, 'zh-CN', { numeric: true }));
      }
    }

    const result: Array<Record<string, CellValue>> = [];
    for (const label of labels) {
      const groupRows = buckets.get(label) || [];
      const collapsed = collapsedGroups.includes(label);
      result.push({
        __id: `g:${label}`,
        __excelRow: null,
        __isGroupHeader: true,
        __groupLabel: label,
        __groupCount: groupRows.length,
        __collapsed: collapsed,
      });
      if (!collapsed) result.push(...groupRows.map(toGridRow));
    }
    return result;
  }, [
    displayRows,
    columns,
    groupingActive,
    groupColumnIndex,
    grouping.sortByGroup,
    grouping.groupBy,
    optionValues,
    collapsedGroups,
  ]);

  const getRowStyle = useMemo(
    () => (params: { data?: Record<string, CellValue> }) => {
      if (!params.data || params.data.__isGroupHeader) return undefined;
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

  // 下拉列进入编辑时自动展开选项列表，省去再点一次箭头。
  // AG Grid 的下拉编辑器是自定义 combobox（非原生 select），只能通过模拟
  // mousedown 触发展开；找不到对应元素时静默跳过，退化为手动点箭头。
  const handleCellEditingStarted = (event: CellEditingStartedEvent) => {
    const field = event.colDef.field;
    if (!field || !field.startsWith('c')) return;
    const name = columns[Number(field.slice(1))];
    if (!name || !optionValues.has(name)) return;
    setTimeout(() => {
      const wrapper = document.querySelector<HTMLElement>(
        '.ag-cell-inline-editing .ag-picker-field-wrapper',
      );
      if (!wrapper) return;
      for (const type of ['mousedown', 'mouseup', 'click']) {
        wrapper.dispatchEvent(new MouseEvent(type, { bubbles: true, cancelable: true, button: 0 }));
      }
    }, 50);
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
          defaultColDef={DEFAULT_COL_DEF}
          getRowId={(params) => String(params.data?.__id ?? '')}
          getRowHeight={(params: RowHeightParams) =>
            params.data?.__isGroupHeader ? 34 : undefined
          }
          getRowClass={(params) => (params.data?.__isGroupHeader ? 'group-header-row' : '')}
          headerHeight={32}
          getRowStyle={getRowStyle}
          onCellValueChanged={handleCellValueChanged}
          onCellEditingStarted={handleCellEditingStarted}
          onColumnResized={handleColumnResized}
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
