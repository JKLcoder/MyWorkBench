export type CellValue = string | number | boolean | null;

/** 启动时的会话恢复进度，用于把「正在加载」和「没有绑定 Excel」区分开。 */
export type RestoreState = {
  phase: 'idle' | 'loading' | 'done';
  total: number;
  done: number;
  current: string;
  failed: string[];
};

export type ConditionalRule = {
  id: string;
  column: string;
  op: 'eq' | 'neq' | 'contains' | 'gt' | 'lt';
  value: string;
  color: string;
};

export type ViewConfig = {
  id: string;
  name: string;
  groupBy: string | null;
  selectedCategories: string[] | null;
  sortByGroup: boolean;
  /** 是否以分组标题行的方式展示（飞书式分组）；仅对下拉验证列生效 */
  groupView?: boolean;
  conditionalFormats: ConditionalRule[];
};

export type WorkbenchConfig = {
  views: ViewConfig[];
  activeViewId: string | null;
  /** 每个工作表的数据列宽：{ [工作表名]: { [列字段名]: 像素宽度 } } */
  columnWidths?: Record<string, Record<string, number>>;
};

export type WorkbookInfo = {
  id: string;
  name: string;
  path: string;
  sheets: string[];
  activeSheet: string;
};

export type SheetData = {
  columns: string[];
  rows: CellValue[][];
  sheet: string;
};

export type OptionColumn = {
  column: string;
  options: string[];
};

export type TabState = WorkbookInfo &
  SheetData & {
    config: WorkbenchConfig;
    optionColumns: OptionColumn[];
    loading: boolean;
    error?: string;
  };
