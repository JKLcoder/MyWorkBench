import { api } from '../api';
import type { TabState } from '../types';

type Props = {
  tabs: TabState[];
  activeId: string | null;
  onSelect: (id: string) => void;
  onClose: (id: string) => void;
  onAdd: () => void;
};

export default function WorkbookNav({ tabs, activeId, onSelect, onClose, onAdd }: Props) {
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
        {tabs.length === 0 ? (
          <p className="nav-empty">还没有绑定 Excel。点击右上角 + 添加。</p>
        ) : (
          tabs.map((tab) => (
            <div
              key={tab.id}
              className={`nav-item${tab.id === activeId ? ' active' : ''}`}
              title={`${tab.name}\n${tab.path}`}
              onClick={() => onSelect(tab.id)}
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
              >
                ×
              </button>
            </div>
          ))
        )}
      </nav>

      <div className="nav-foot">MyWorkBench</div>
    </aside>
  );
}
