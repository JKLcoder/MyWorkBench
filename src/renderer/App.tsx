import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { api } from './api';
import WorkbookNav from './components/WorkbookNav';
import GridPanel, { type DisplayRow } from './components/GridPanel';
import type {
  CellValue,
  ConditionalRule,
  RestoreState,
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
  groupView: false,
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
  // 启动恢复进度。phase=loading 时左侧导航与主区都显示明确的加载态，
  // 让用户能区分「正在恢复 Excel」和「确实没有绑定任何 Excel」。
  const [restore, setRestore] = useState<RestoreState>({
    phase: 'idle',
    total: 0,
    done: 0,
    current: '',
    failed: [],
  });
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
    async (
      paths: string[],
      options?: {
        selectFirst?: boolean;
        onProgress?: (current: string, done: number, total: number) => void;
      },
    ) => {
      const total = paths.length;
      let selected = false;
      for (let i = 0; i < paths.length; i += 1) {
        const filePath = paths[i];
        const shortName = filePath.split(/[\\/]/).pop() || filePath;
        options?.onProgress?.(shortName, i, total);
        try {
          setStatus(`正在打开 ${shortName}`);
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
                ? { ...item, groupBy: null, selectedCategories: null, groupView: false }
                : item,
            ),
          };
          setTabs((prev) => [
            ...prev.filter((item) => item.id !== info.id),
            { ...info, ...data, config, optionColumns: optionResult.columns, loading: false },
          ]);
          // 恢复会话时统一选中第一个工作簿；手动添加仍选中刚打开的这个。
          if (!options?.selectFirst || !selected) {
            setActiveId(info.id);
            selected = true;
          }
          setStatus(`已打开 ${info.name}`);
          options?.onProgress?.(shortName, i + 1, total);
        } catch (error) {
          setStatus(`打开失败：${error instanceof Error ? error.message : String(error)}`);
          options?.onProgress?.(shortName, i + 1, total);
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
  // 从组件挂载的第一帧就进入 loading 态，直到恢复结束才回到 idle，
  // 这样「正在恢复」和「没有绑定 Excel」在任何时刻都有明确区分。
  useEffect(() => {
    let cancelled = false;
    setRestore({ phase: 'loading', total: 0, done: 0, current: '正在读取上次打开的会话…', failed: [] });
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
        setRestore((prev) => ({ ...prev, total: files.length, current: files[0].split(/[\\/]/).pop() || files[0] }));
        await addFiles(files, {
          selectFirst: true,
          onProgress: (current, done, total) => {
            if (cancelled) return;
            setRestore((prev) => ({
              ...prev,
              phase: 'loading',
              total,
              done,
              current: done >= total ? '' : current,
            }));
          },
        });
      }
      if (cancelled) return;
      setRestore((prev) => ({ ...prev, phase: 'done', done: prev.total, current: '' }));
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
      // 分组视图必须按分组列排序，才能让同一组的数据连续聚在一起，
      // 否则 GridPanel 无法确定在哪里插入分组标题行。
      if (view.sortByGroup || view.groupView) {
        rows = [...rows].sort((a, b) =>
          String(a.values[groupIndex] ?? '').localeCompare(
            String(b.values[groupIndex] ?? ''),
            'zh-CN',
            { numeric: true },
          ),
        );
      }
    }
    // 分组视图保持升序（飞书式：按分组值从 A 到 Z 排列，每组内部保持原有顺序）；
    // 普通视图才倒序展示，让最新录入的记录（行号最大）排在最上方。
    // 这里只调整显示顺序，sourceIndex 保持原值，写回仍按 Excel 真实行定位。
    if (view?.groupView && groupIndex >= 0) return rows;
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
          restore={restore}
          onSelect={setActiveId}
          onClose={handleCloseTab}
          onAdd={handleAddTab}
        />

        <main className="main">
          {!active ? (
            restore.phase === 'loading' ? (
              <div className="restore-screen">
                <div className="restore-card">
                  <div className="restore-spinner" />
                  <div className="restore-title">正在恢复上次打开的工作簿…</div>
                  <div className="restore-current">{restore.current || '正在连接 Excel…'}</div>
                  <div className={"restore-progress" + (restore.total === 0 ? ' indeterminate' : '')}>
                    <div
                      className="restore-progress-fill"
                      style={restore.total > 0 ? { width: `${(restore.done / restore.total) * 100}%` } : undefined}
                    />
                  </div>
                  <div className="restore-count">
                    {restore.total > 0 ? `${restore.done} / ${restore.total} 个已就绪` : '正在读取会话记录…'}
                  </div>
                  <div className="restore-note">首次打开需启动 Excel 桥接并读取整张表，通常需要几秒钟。</div>
                </div>
              </div>
            ) : (
              <div className="welcome">
                <div className="welcome-title">把多个 Excel 放在一起看</div>
                <p>在左侧绑定一个工作簿，点击导航按钮即可切换上下文。</p>
                <button className="primary" onClick={handleAddTab}>绑定 Excel 文件</button>
                <p className="welcome-note">编辑会直接写回 Excel；在 Excel 里改动，这里会自动刷新。</p>
              </div>
            )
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
                  groupView: view?.groupView || false,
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
