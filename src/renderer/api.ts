import type { OptionColumn, SheetData, WorkbenchConfig, WorkbookInfo } from './types';

type WorkbenchAPI = {
  openWorkbookDialog: () => Promise<string[]>;
  openWorkbook: (filePath: string, visible: boolean) => Promise<WorkbookInfo>;
  closeWorkbook: (id: string) => Promise<{ closed: boolean }>;
  readWorkbook: (id: string, sheet: string, maxRows?: number) => Promise<SheetData>;
  listOptionColumns: (id: string, sheet: string) => Promise<{ sheet: string; columns: OptionColumn[] }>;
  setCell: (id: string, sheet: string, row: number, col: number, value: unknown) => Promise<unknown>;
  saveWorkbook: (id: string) => Promise<{ saved: boolean }>;
  setExcelVisible: (id: string, visible: boolean) => Promise<{ visible: boolean }>;
  loadConfig: (filePath: string) => Promise<WorkbenchConfig>;
  saveConfig: (filePath: string, config: WorkbenchConfig) => Promise<string>;
  loadSession: () => Promise<{ files: string[]; missing: number }>;
  saveSession: (files: string[]) => Promise<boolean>;
  windowMinimize: () => Promise<boolean>;
  windowToggleMaximize: () => Promise<boolean>;
  windowClose: () => Promise<boolean>;
  openExternal: (url: string) => Promise<{ opened: boolean; reason?: string }>;
  copyText: (text: string) => Promise<{ ok: boolean; reason?: string }>;
  onWorkbookChanged: (
    callback: (payload: { id: string; sheet: string; address: string; external?: boolean }) => void,
  ) => () => void;
};

declare global {
  interface Window {
    workbench: WorkbenchAPI;
  }
}

export const api = window.workbench;
