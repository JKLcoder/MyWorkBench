import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { api } from './api';
import WorkbookNav from './components/WorkbookNav';
import GridPanel, { type DisplayRow } from './components/GridPanel';
import type {
  CellValue,
  ConditionalRule,
  TabState,
  ViewConfig,
  WorkbenchConfig,
} from './types';

const emptyConfig = (): WorkbenchConfig => ({ views: [], activeViewId: null });

const defaultView = (): ViewConfig => ({
  id: `view-${Date.now()}`,
  name: '默认视图',
  groupBy: null,
  selectedCategories: null,
  sortByGroup: false,
  conditionalFormats: [],
});

function getActiveView(tab: TabState | undefined): ViewConfig | null {
  if (!tab) return null;
  return tab.config.views.find((view) => view.id === tab.config.activeViewId) || null;
}

export default function App() {
  const [tabs, setTabs] = useState<TabState[]>([]);
  const [activeId, setActiveId] = useState<string | null>(null);
  const [status, setStatus] = useState('就绪');
  const [newRule, setNewRule] = useState({
    column: '',
    op: 'eq' as ConditionalRule['op'],
    value: '',
    color: '#ffd8a8',
  });
  const [ruleDialogOpen, setRuleDialogOpen] = useState(false);

  const tabsRef = useRef(tabs);
  useEffect(() => {
    tabsRef.current = tabs;
  }, [tabs]);
  const refreshTimers = useRef<Record<string, number>>({});
  const sessionReady = useRef(false);

  const active = tabs.find((tab) => tab.id === activeId);
  const view = getActiveView(active);

  const refreshById = useCallback(async (id: string, sheet?: string) => {
    const tab = tabsRef.current.find((item) => item.id === id);
    if (!tab) return;
    setTabs((prev) => prev.map((item) => (item.id === id ? { ...item, loading: true } : item)));
    try {
      const targetSheet = sheet || tab.activeSheet;
      const [data, optionResult] = await Promise.all([
        api.readWorkbook(id, targetSheet),
        api.listOptionColumns(id, targetSheet).catch(() => ({ sheet: targetSheet, columns: [] })),
      ]);
      setTabs((prev) =>
        prev.map((item) =>
          item.id === id
            ? {
                ...item,
                ...data,
                activeSheet: data.sheet,
                optionColumns: optionResult.columns,
                loading: false,
                error: undefined,
              }
            : item,
        ),
      );
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      setTabs((prev) =>
        prev.map((item) => (item.id === id ? { ...item, loading: false, error: message } : item)),
      );
    }
  }, []);

  useEffect(() => {
    return api.onWorkbookChanged((payload) => {
      const tab = tabsRef.current.find((item) => item.id === payload.id);
      if (!tab) return;
      if (payload.sheet && payload.sheet !== tab.activeSheet) return;
      window.clearTimeout(refreshTimers.current[payload.id]);
      refreshTimers.current[payload.id] = window.setTimeout(() => {
        void refreshById(payload.id);
      }, 250);
    });
  }, [refreshById]);

  const addFiles = useCallback(
    async (paths: string[]) => {
      for (const filePath of paths) {
        try {
          setStatus(`正在打开 ${filePath}`);
          const info = await api.openWorkbook(filePath, false);
          const [data, optionResult, loadedConfig] = await Promise.all([
            api.readWorkbook(info.id, info.activeSheet),
            api.listOptionColumns(info.id, info.activeSheet).catch(() => ({ sheet: info.activeSheet, columns: [] })),
            api.loadConfig(filePath),
          ]);
          let config = loadedConfig && Array.isArray(loadedConfig.views) ? loadedConfig : emptyConfig();
          if (!config.views.length) {
            const created = defaultView();
            config = { views: [created], activeViewId: created.id };
            await api.saveConfig(filePath, config);
          }
          if (!config.views.some((item) => item.id === config.activeViewId)) {
            config.activeViewId = config.views[0].id;
          }
          const optionNames = optionResult.columns.map((item) => item.column);
          // 只有在确实读到验证列信息时才做「该列已不存在」的清理。
          // 读取失败（Excel 未就绪、桥启动慢、文件被独占）时 columns 为空，
          // 若此时照旧清理，会把用户的分组配置静默抹掉且写回磁盘。
          config = {
            ...config,
            views: config.views.map((item) =>
              item.groupBy && optionNames.length > 0 && !optionNames.includes(item.groupBy)
                ? { ...item, groupBy: null, selectedCategories: null }
                : item,
            ),
          };
          setTabs((prev) => [
            ...prev.filter((item) => item.id !== info.id),
            { ...info, ...data, config, optionColumns: optionResult.columns, loading: false },
          ]);
          setActiveId(info.id);
          setStatus(`已打开 ${info.name}`);
        } catch (error) {
          setStatus(`打开失败：${error instanceof Error ? error.message : String(error)}`);
        }
      }
    },
    [],
  );

  // Persist the current workbook list so it can be restored next launch.
  useEffect(() => {
    if (!sessionReady.current) return;
    void api.saveSession(tabs.map((item) => item.path));
  }, [tabs]);

  // Restore the previous session on first mount.
  useEffect(() => {
    let cancelled = false;
    void (async () => {
      let files: string[] = [];
      let missing = 0;
      try {
        const session = await api.loadSession();
        files = session.files;
        missing = session.missing;
      } catch {
        files = [];
      }
      if (cancelled) return;
      if (files.length) {
        setStatus(`正在恢复 ${files.length} 个工作簿…`);
        await addFiles(files);
      }
      sessionReady.current = true;
      void api.saveSession(files);
      if (files.length || missing) {
        setStatus(
          missing
            ? `已恢复 ${files.length} 个工作簿，${missing} 个文件未找到已跳过`
            : `已恢复 ${files.length} 个工作簿`,
        );
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [addFiles]);

  const handleAddTab = async () => {
    const paths = await api.openWorkbookDialog();
    if (paths.length) await addFiles(paths);
  };

  const handleCloseTab = async (id: string) => {
    try {
      await api.closeWorkbook(id);
    } catch (error) {
      setStatus(`关闭失败：${error instanceof Error ? error.message : String(error)}`);
    }
    setTabs((prev) => {
      const next = prev.filter((item) => item.id !== id);
      if (id === activeId) setActiveId(next.length ? next[next.length - 1].id : null);
      return next;
    });
  };

  const patchActiveView = (updater: (current: ViewConfig) => ViewConfig) => {
    if (!active || !view) return;
    const config: WorkbenchConfig = {
      ...active.config,
      views: active.config.views.map((item) => (item.id === view.id ? updater(item) : item)),
    };
    setTabs((prev) => prev.map((item) => (item.id === active.id ? { ...item, config } : item)));
    void api.saveConfig(active.path, config).catch((error) => {
      setStatus(`配置保存失败：${error instanceof Error ? error.message : String(error)}`);
    });
  };

  const patchConfig = (updater: (current: WorkbenchConfig) => WorkbenchConfig) => {
    if (!active) return;
    const config = updater(active.config);
    setTabs((prev) => prev.map((item) => (item.id === active.id ? { ...item, config } : item)));
    void api.saveConfig(active.path, config).catch((error) => {
      setStatus(`配置保存失败：${error instanceof Error ? error.message : String(error)}`);
    });
  };

  const handleCellChanged = async (sourceIndex: number, colIndex: number, value: unknown) => {
    if (!active) return;
    const cellValue: CellValue = typeof value === 'string' || typeof value === 'number' ? value : String(value ?? '');
    setTabs((prev) =>
      prev.map((item) =>
        item.id === active.id
          ? {
              ...item,
              rows: item.rows.map((row, rowIndex) =>
                rowIndex === sourceIndex
                  ? row.map((cell, columnIndex) => (columnIndex === colIndex ? cellValue : cell))
                  : row,
              ),
            }
          : item,
      ),
    );
    try {
      await api.setCell(active.id, active.activeSheet, sourceIndex + 2, colIndex + 1, value);
      setStatus('已写回 Excel（写入后立即释放文件锁）');
    } catch (error) {
      const raw = error instanceof Error ? error.message : String(error);
      const message = raw.replace(/^RuntimeError:\s*/, '').replace(/^Error:\s*/, '');
      setStatus(`写回失败：${message}`);
      await refreshById(active.id);
    }
  };

  const handleSheetChange = async (sheet: string) => {
    if (!active) return;
    await refreshById(active.id, sheet);
  };

  const handleSave = async () => {
    if (!active) return;
    try {
      await api.saveWorkbook(active.id);
      setStatus('Excel 已保存');
    } catch (error) {
      setStatus(`保存失败：${error instanceof Error ? error.message : String(error)}`);
    }
  };

  const displayRows = useMemo<DisplayRow[]>(() => {
    if (!active) return [];
    let rows = active.rows.map((values, sourceIndex) => ({ sourceIndex, values }));
    const groupIndex = view?.groupBy ? active.columns.indexOf(view.groupBy) : -1;
    if (view && groupIndex >= 0) {
      const selected = view.selectedCategories;
      if (selected) {
        rows = rows.filter((row) => {
          const label = String(row.values[groupIndex] ?? '') || '（空）';
          return selected.includes(label);
        });
      }
      if (view.sortByGroup) {
        rows = [...rows].sort((a, b) =>
          String(a.values[groupIndex] ?? '').localeCompare(
            String(b.values[groupIndex] ?? ''),
            'zh-CN',
            { numeric: true },
          ),
        );
      }
    }
    // 倒序展示：最新录入的记录（Excel 中行号最大）始终排在最上方。
    // 这里只反转显示顺序，每行的 sourceIndex 保持原始值，
    // 因此编辑写回仍按 Excel 真实行定位，不影响数据一致性。
    return [...rows].reverse();
  }, [active, view]);

  const handleAddRule = () => {
    if (!active || !view) return;
    const column = newRule.column || active.columns[0];
    if (!column) return;
    const rule: ConditionalRule = {
      id: `rule-${Date.now()}`,
      column,
      op: newRule.op,
      value: newRule.value,
      color: newRule.color,
    };
    patchActiveView((item) => ({
      ...item,
      conditionalFormats: [...item.conditionalFormats, rule],
    }));
    setNewRule({ ...newRule, value: '' });
    setRuleDialogOpen(false);
  };

  return (
    <div className="app">
      <div className="workspace">
        <WorkbookNav
          tabs={tabs}
          activeId={activeId}
          onSelect={setActiveId}
          onClose={handleCloseTab}
          onAdd={handleAddTab}
        />

        <main className="main">
          {!active ? (
            <div className="welcome">
              <div className="welcome-title">把多个 Excel 放在一起看</div>
              <p>在左侧绑定一个工作簿，点击导航按钮即可切换上下文。</p>
              <button className="primary" onClick={handleAddTab}>绑定 Excel 文件</button>
              <p className="welcome-note">编辑会直接写回 Excel；在 Excel 里改动，这里会自动刷新。</p>
            </div>
          ) : (
            <>
              <div className="toolbar">
              <div className="toolbar-row">
                <button className="button" onClick={() => setRuleDialogOpen(true)}>添加规则</button>
                <div className="toolbar-spacer" />
                <button className="button" onClick={() => void refreshById(active.id)}>刷新</button>
                <button className="primary" onClick={() => void handleSave()}>保存 Excel</button>
                <div className="window-controls">
                  <button
                    className="window-button"
                    title="最小化"
                    onClick={() => void api.windowMinimize()}
                  >
                    ─
                  </button>
                  <button
                    className="window-button"
                    title="最大化 / 还原"
                    onClick={() => void api.windowToggleMaximize()}
                  >
                    □
                  </button>
                  <button
                    className="window-button close"
                    title="关闭"
                    onClick={() => void api.windowClose()}
                  >
                    ×
                  </button>
                </div>
              </div>

              {(view?.conditionalFormats || []).length > 0 && (
                <div className="toolbar-row toolbar-secondary">
                  <span className="toolbar-label">条件格式</span>
                  <div className="rule-list">
                  {(view?.conditionalFormats || []).map((rule) => (
                    <span key={rule.id} className="rule-chip">
                      <i style={{ backgroundColor: rule.color }} />
                      {rule.column} {rule.op} {rule.value}
                      <button
                        onClick={() =>
                          patchActiveView((item) => ({
                            ...item,
                            conditionalFormats: item.conditionalFormats.filter((r) => r.id !== rule.id),
                          }))
                        }
                        title="删除规则"
                      >
                        ×
                      </button>
                    </span>
                  ))}
                  </div>
                </div>
              )}
            </div>

            {ruleDialogOpen && (
              <div className="modal-mask" onClick={() => setRuleDialogOpen(false)}>
                <div className="modal" onClick={(event) => event.stopPropagation()}>
                  <div className="modal-title">添加条件格式规则</div>
                  <div className="modal-body">
                    <label className="modal-field">
                      <span>列</span>
                      <select
                        className="select"
                        value={newRule.column || active.columns[0] || ''}
                        onChange={(event) => setNewRule({ ...newRule, column: event.target.value })}
                      >
                        {active.columns.map((column) => (
                          <option key={column} value={column}>{column}</option>
                        ))}
                      </select>
                    </label>
                    <label className="modal-field">
                      <span>条件</span>
                      <select
                        className="select"
                        value={newRule.op}
                        onChange={(event) =>
                          setNewRule({ ...newRule, op: event.target.value as ConditionalRule['op'] })
                        }
                      >
                        <option value="eq">等于</option>
                        <option value="neq">不等于</option>
                        <option value="contains">包含</option>
                        <option value="gt">大于</option>
                        <option value="lt">小于</option>
                      </select>
                    </label>
                    <label className="modal-field">
                      <span>值</span>
                      <input
                        className="input"
                        placeholder="要匹配的值"
                        value={newRule.value}
                        autoFocus
                        onChange={(event) => setNewRule({ ...newRule, value: event.target.value })}
                        onKeyDown={(event) => {
                          if (event.key === 'Enter') handleAddRule();
                        }}
                      />
                    </label>
                    <label className="modal-field">
                      <span>行背景色</span>
                      <input
                        className="color-input"
                        type="color"
                        value={newRule.color}
                        onChange={(event) => setNewRule({ ...newRule, color: event.target.value })}
                      />
                    </label>
                  </div>
                  <div className="modal-footer">
                    <button className="button" onClick={() => setRuleDialogOpen(false)}>取消</button>
                    <button className="primary" onClick={handleAddRule}>添加</button>
                  </div>
                </div>
              </div>
            )}

            <div className="grid-wrap">
              <GridPanel
                key={`${active.id}::${active.activeSheet}`}
                columns={active.columns}
                rows={active.rows}
                displayRows={displayRows}
                rules={view?.conditionalFormats || []}
                optionColumns={active.optionColumns || []}
                grouping={{
                  groupBy: view?.groupBy || null,
                  selectedCategories: view?.selectedCategories || null,
                  sortByGroup: view?.sortByGroup || false,
                }}
                columnWidths={active.config.columnWidths?.[active.activeSheet] || {}}
                onColumnWidthsChange={(widths) =>
                  patchConfig((config) => ({
                    ...config,
                    columnWidths: {
                      ...(config.columnWidths || {}),
                      [active.activeSheet]: widths,
                    },
                  }))
                }
                onGroupingChange={(next) =>
                  patchActiveView((item) => ({ ...item, ...next }))
                }
                onCellChanged={handleCellChanged}
              />
            </div>

            <div className="statusbar">
              {active.sheets.length > 1 && (
                <select
                  className="select statusbar-sheet"
                  value={active.activeSheet}
                  onChange={(event) => void handleSheetChange(event.target.value)}
                  title="切换工作表"
                >
                  {active.sheets.map((sheet) => (
                    <option key={sheet} value={sheet}>{sheet}</option>
                  ))}
                </select>
              )}
              <span>{status}</span>
              <span className="status-sep">·</span>
              <span>{active.rows.length} 行 / {active.columns.length} 列</span>
              {view?.groupBy && active.columns.includes(view.groupBy) && (
                <>
                  <span className="status-sep">·</span>
                  <span>按 {view.groupBy} 分类</span>
                </>
              )}
              {active.loading && <span className="status-loading">读取中…</span>}
              {active.error && <span className="status-error">{active.error}</span>}
            </div>
            </>
          )}
        </main>
      </div>
    </div>
  );
}
