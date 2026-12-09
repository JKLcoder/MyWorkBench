export type CellValue = string | number | boolean | null;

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
