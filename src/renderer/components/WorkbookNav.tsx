import { useCallback, useEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import { api } from '../api';
import type { RestoreState, TabState } from '../types';

type Props = {
  tabs: TabState[];
  activeId: string | null;
  restore: RestoreState;
  onSelect: (id: string) => void;
  onClose: (id: string) => void;
  onAdd: () => void;
};

type ContextMenuState = {
  tabId: string;
  path: string;
  top: number;
  left: number;
};

const MENU_WIDTH = 184;
const MENU_HEIGHT = 40;

export default function WorkbookNav({ tabs, activeId, restore, onSelect, onClose, onAdd }: Props) {
  const [menu, setMenu] = useState<ContextMenuState | null>(null);
  const [copyState, setCopyState] = useState<'idle' | 'done' | 'fail'>('idle');
  const menuRef = useRef<HTMLDivElement | null>(null);
  const closeTimer = useRef<number | null>(null);

  const clearCloseTimer = useCallback(() => {
    if (closeTimer.current !== null) {
      window.clearTimeout(closeTimer.current);
      closeTimer.current = null;
    }
  }, []);

  const openMenu = useCallback(
    (event: React.MouseEvent, tab: TabState) => {
      event.preventDefault();
      event.stopPropagation();
      clearCloseTimer();
      setCopyState('idle');
      setMenu({
        tabId: tab.id,
        path: tab.path,
        // 菜单贴着鼠标出现，但不超出窗口边界
        top: Math.min(event.clientY, Math.max(8, window.innerHeight - MENU_HEIGHT - 8)),
        left: Math.min(event.clientX, Math.max(8, window.innerWidth - MENU_WIDTH - 8)),
      });
    },
    [clearCloseTimer],
  );

  const closeMenu = useCallback(() => {
    clearCloseTimer();
    setMenu(null);
    setCopyState('idle');
  }, [clearCloseTimer]);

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
    return () => {
      document.removeEventListener('mousedown', onMouseDown);
      document.removeEventListener('keydown', onKeyDown);
      window.removeEventListener('resize', closeMenu);
    };
  }, [menu, closeMenu]);

  useEffect(() => () => clearCloseTimer(), [clearCloseTimer]);

  const handleCopyPath = async () => {
    if (!menu) return;
    const result = await api.copyText(menu.path);
    setCopyState(result.ok ? 'done' : 'fail');
    // 先把结果反馈在菜单项上，再自动收起
    clearCloseTimer();
    closeTimer.current = window.setTimeout(() => {
      setMenu(null);
      setCopyState('idle');
    }, 600);
  };

  const restoring = restore.phase === 'loading';
  // 恢复期间：已就绪的工作簿照常显示，剩余位置用骨架项占位，
  // 让用户一眼看出「还有 Excel 正在打开」，而不是「没有绑定任何 Excel」。
  const remaining = restoring ? Math.max(0, (restore.total || 1) - tabs.length) : 0;

  return (
    <aside className="workbook-nav">
      <div
        className="nav-header drag-region"
        title="拖动窗口 / 双击最大化或还原"
        onDoubleClick={() => void api.windowToggleMaximize()}
      >
        <span className="nav-title">工作簿</span>
        <button
          type="button"
          className="nav-add no-drag"
          onClick={onAdd}
          title="绑定 Excel 文件"
        >
          +
        </button>
      </div>

      <nav className="nav-list">
        {tabs.length === 0 && !restoring && (
          <p className="nav-empty">还没有绑定 Excel。点击右上角 + 添加。</p>
        )}

        {tabs.map((tab) => (
          <div
            key={tab.id}
            className={`nav-item${tab.id === activeId ? ' active' : ''}`}
            title={`${tab.name}\n${tab.path}`}
            onClick={() => onSelect(tab.id)}
            onContextMenu={(event) => openMenu(event, tab)}
            role="button"
            tabIndex={0}
            onKeyDown={(event) => {
              if (event.key === 'Enter' || event.key === ' ') onSelect(tab.id);
            }}
          >
            <span className="nav-item-icon">▤</span>
            <span className="nav-item-text">
              <span className="nav-item-name">{tab.name}</span>
              <span className="nav-item-path">{tab.path}</span>
            </span>
            <button
              type="button"
              className="nav-close no-drag"
              title="关闭这个工作簿"
              onClick={(event) => {
                event.stopPropagation();
                onClose(tab.id);
              }}
              onContextMenu={(event) => event.stopPropagation()}
            >
              ×
            </button>
          </div>
        ))}

        {Array.from({ length: remaining }, (_, index) => (
          <div key={`restoring-${index}`} className="nav-item nav-restoring" title="正在打开 Excel…">
            <span className="nav-item-icon">
              <span className="nav-spinner" />
            </span>
            <span className="nav-item-text">
              <span className="nav-item-name">正在打开工作簿…</span>
              <span className="nav-item-path">
                {index === 0 && restore.current ? restore.current : '准备中…'}
              </span>
            </span>
          </div>
        ))}
      </nav>

      <div className="nav-foot">
        {restoring
          ? restore.total > 0
            ? `已就绪 ${restore.done} / ${restore.total}`
            : '正在恢复…'
          : 'MyWorkBench'}
      </div>

      {menu &&
        createPortal(
          <div
            ref={menuRef}
            className="context-menu"
            style={{ top: menu.top, left: menu.left }}
            role="menu"
          >
            <button
              type="button"
              className="context-menu-item"
              role="menuitem"
              onClick={() => void handleCopyPath()}
            >
              <span className="context-menu-icon">{copyState === 'done' ? '✓' : '⧉'}</span>
              {copyState === 'done'
                ? '已复制路径'
                : copyState === 'fail'
                  ? '复制失败'
                  : '复制文件路径'}
            </button>
          </div>,
          document.body,
        )}
    </aside>
  );
}
