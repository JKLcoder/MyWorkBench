import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import { AgGridReact } from 'ag-grid-react';
import type {
  CellEditingStartedEvent,
  CellValueChangedEvent,
  ColDef,
  ColumnResizedEvent,
  ICellEditorParams,
  IHeaderParams,
  ICellRendererParams,
  IsFullWidthRowParams,
  GetRowIdParams,
  PostProcessPopupParams,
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
  groupView: boolean;
};

// 分组标题行：飞书式分组的可视分隔行。它不是 Excel 数据，不参与编辑/写回，
// 通过 __groupHeader 标记让 AG Grid 用全宽行渲染。
type GroupHeaderRow = {
  __groupHeader: true;
  __groupLabel: string;
  __groupCount: number;
};

type GridRow = Record<string, CellValue> | GroupHeaderRow;

function isGroupHeader(row: GridRow): row is GroupHeaderRow {
  return (row as GroupHeaderRow).__groupHeader === true;
}

// 全宽行渲染器：显示分组名与记录数，如飞书「AI工具  10 条记录」。
function GroupHeaderRenderer(params: ICellRendererParams) {
  const row = params.data as GroupHeaderRow | undefined;
  if (!row) return null;
  return (
    <div className="group-header-row">
      <span className="group-header-name" title={row.__groupLabel}>{row.__groupLabel}</span>
      <span className="group-header-count">{row.__groupCount} 条记录</span>
    </div>
  );
}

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

// Stable row identity: use the real Excel row number so AG Grid reuses rows on
// data refresh instead of tearing down and rebuilding them. Without this, any
// rowData replacement (cell write-back, external refresh, manual refresh) resets
// the scroll position to the top and the user has to scroll back every edit.
function getRowId(params: GetRowIdParams<GridRow>): string {
  const row = params.data;
  if (isGroupHeader(row)) return `group:${row.__groupLabel}`;
  return String((row as Record<string, CellValue>).__excelRow);
}

// Excel 单元格里的手动换行（Alt+Enter）由 COM 读成 \n，需要原样保留，
// 让软件里的换行位置与 Excel 一致。只做轻量清理：统一换行符、压缩行内连续空格。
// 行首/行尾空格也清掉，避免 pre-wrap 把它们显示成多余缩进。
// 原始数据 rows 不改动，写回 Excel 仍按 sourceIndex/colIndex 定位，不受影响。
function cleanForDisplay(value: CellValue): CellValue {
  if (typeof value !== 'string') return value;
  return value
    .replace(/\r\n?/g, '\n')
    .split('\n')
    .map((line) => line.replace(/[ \t]+/g, ' ').trim())
    .join('\n')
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

// 规则颜色按 60% 不透明度铺到行背景：既比最初 24% 更接近色块原色，
// 又不会像纯色那样完全盖住文字对比度。
function tint(hex: string): string {
  const value = hex.replace('#', '');
  if (value.length !== 6) return hex;
  const r = parseInt(value.slice(0, 2), 16);
  const g = parseInt(value.slice(2, 4), 16);
  const b = parseInt(value.slice(4, 6), 16);
  return `rgba(${r}, ${g}, ${b}, 0.6)`;
}

const DEFAULT_COLUMN_WIDTH = 120;
const MIN_COLUMN_WIDTH = 70;
// 行号列：默认更窄，且允许拖窄（此前 minWidth 等于默认宽 64，往里拖会被卡住，看起来像“拖不动”）。
const ROW_NUMBER_WIDTH = 44;
const ROW_NUMBER_MIN_WIDTH = 30;
// 稳定的引用：内联对象会让 AG Grid 在每次渲染时重新处理列宽，导致拖拽后被拉回默认宽度。
// 禁止 AG Grid 按首行值推断整列数据类型：同一日期列里可能同时有文本日期和
// 真正的日期值，自动推断会把整列按数字格式化，把文本日期显示成 Invalid Number。
const DEFAULT_COL_DEF: ColDef = {
  sortable: true,
  filter: true,
  resizable: true,
  cellDataType: false,
};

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
        // 切换分组列时保留分组视图开关；取消分类时一并关闭分组视图。
        groupView: column ? grouping.groupView : false,
      });
    },
    [onGroupingChange, grouping.sortByGroup, grouping.groupView],
  );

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
          editable: true,
          sortable: true,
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
            : { rows: 3, cols: 20, maxLength: 100000 },
          minWidth: MIN_COLUMN_WIDTH,
          width: savedWidth(columnWidths, `c${index}`),
          ...(linkColumnIndexes.has(index) ? { cellRenderer: UrlCellRenderer } : {}),
        };
      }),
    ],
    [columns, optionNames, optionValues, grouping.groupBy, openMenu, columnWidths, linkColumnIndexes],
  );

  const rowData = useMemo<GridRow[]>(() => {
    const dataRows: GridRow[] = displayRows.map((row) => {
      const item: Record<string, CellValue> = { __excelRow: row.sourceIndex + 2 };
      columns.forEach((_column, index) => {
        item[`c${index}`] = cleanForDisplay(row.values[index] ?? '');
      });
      return item;
    });

    // 分组视图：在每组第一行前插入一条全宽标题行（组名 + 记录数）。
    // 数据已在 App.tsx 按分组列排序，同一组连续，遇到分组值变化即插入标题。
    if (!grouping.groupView || !grouping.groupBy) return dataRows;
    const groupIndex = columns.indexOf(grouping.groupBy);
    if (groupIndex < 0) return dataRows;

    // 先统计每组记录数，标题行要显示「N 条记录」。
    const counts = new Map<string, number>();
    for (const row of dataRows) {
      const record = row as Record<string, CellValue>;
      const label = categoryLabel(record[`c${groupIndex}`]);
      counts.set(label, (counts.get(label) ?? 0) + 1);
    }

    const result: GridRow[] = [];
    let currentLabel: string | null = null;
    for (const row of dataRows) {
      const record = row as Record<string, CellValue>;
      const label = categoryLabel(record[`c${groupIndex}`]);
      if (label !== currentLabel) {
        currentLabel = label;
        result.push({
          __groupHeader: true,
          __groupLabel: label,
          __groupCount: counts.get(label) ?? 0,
        });
      }
      result.push(row);
    }
    return result;
  }, [displayRows, columns, grouping.groupView, grouping.groupBy]);

  const getRowStyle = useMemo(
    () => (params: { data?: GridRow }) => {
      if (!params.data || isGroupHeader(params.data)) return undefined;
      const data = params.data as Record<string, CellValue>;
      for (const rule of rules) {
        const index = columns.indexOf(rule.column);
        if (index < 0) continue;
        const value = String(data[`c${index}`] ?? '');
        if (matchesRule(value, rule)) {
          return { backgroundColor: tint(rule.color) };
        }
      }
      return undefined;
    },
    [rules, columns],
  );

  // 分组标题行用全宽行渲染：横跨所有列，不被列宽切分。
  const isFullWidthRow = useCallback(
    (params: IsFullWidthRowParams<GridRow>) => isGroupHeader(params.rowNode.data as GridRow),
    [],
  );

  // agLargeTextCellEditor 的弹窗尺寸由 rows/cols 决定（默认 10×60），
  // 会撑成横跨好几列的大文本框，与当前单元格宽高完全脱钩。
  // 弹窗出现后把宽度收敛到当前列宽，高度按内容行数自适应（3~8 行），
  // 让它看起来仍是"这一格"的编辑框，同时保留多行与换行编辑能力。
  const handlePostProcessPopup = useCallback((params: PostProcessPopupParams) => {
    if (params.type !== 'popupCellEditor') return;
    const width = params.column?.getActualWidth();
    if (!width) return;

    const popup = params.ePopup;
    popup.style.width = `${width}px`;
    popup.style.minWidth = `${width}px`;

    const wrapper = popup.querySelector<HTMLElement>('.ag-large-text-input');
    if (wrapper) {
      wrapper.style.width = '100%';
      wrapper.style.boxSizing = 'border-box';
      wrapper.style.padding = '2px';
    }

    const textarea = popup.querySelector<HTMLTextAreaElement>('textarea');
    if (!textarea) return;
    textarea.style.width = '100%';
    textarea.style.maxWidth = '100%';
    textarea.style.boxSizing = 'border-box';
    textarea.style.overflowY = 'auto';

    const resizeToContent = () => {
      const lines = (textarea.value || '').split('\n').length;
      const visible = Math.min(Math.max(lines + 1, 3), 8);
      textarea.style.height = `${visible * 20 + 10}px`;
    };
    resizeToContent();
    if (!textarea.dataset.workbenchAutosize) {
      textarea.dataset.workbenchAutosize = '1';
      textarea.addEventListener('input', resizeToContent);
    }
  }, []);

  const handleCellValueChanged = (event: CellValueChangedEvent) => {
    if (isGroupHeader(event.data as GridRow)) return;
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
      groupView: grouping.groupView,
    });
  };

  // 分组显示开关：仅对下拉验证列生效。首次开启时把该列设为分组列，
  // 这样数据会按它排序聚合成组；关闭时只关视图，保留分类状态。
  const toggleGroupView = () => {
    if (!menu) return;
    const active = grouping.groupView && grouping.groupBy === menu.column;
    onGroupingChange({
      groupBy: menu.column,
      selectedCategories:
        grouping.groupBy === menu.column ? grouping.selectedCategories : null,
      sortByGroup: grouping.sortByGroup,
      groupView: !active,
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
          getRowId={getRowId}
          columnDefs={columnDefs}
          defaultColDef={DEFAULT_COL_DEF}
          headerHeight={32}
          getRowStyle={getRowStyle}
          isFullWidthRow={isFullWidthRow}
          fullWidthCellRenderer={GroupHeaderRenderer}
          onCellValueChanged={handleCellValueChanged}
          postProcessPopup={handlePostProcessPopup}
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
            <div className="column-menu-actions">
              <label className="mini-check">
                <input
                  type="checkbox"
                  checked={grouping.groupView && grouping.groupBy === menu.column}
                  onChange={toggleGroupView}
                />
                分组显示（按取值分成子表格）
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
