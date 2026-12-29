import React from 'react';
import { FilePlus2, FileText, X } from 'lucide-react';
import type { TabSummary } from '../../electron/main.js';

interface TabBarProps {
  tabs: TabSummary[];
  activeTabId: string | null;
  onSwitchTab: (tabId: string) => void;
  onCloseTab: (tabId: string) => void;
  onNewBlank: () => void;
}

export const TabBar: React.FC<TabBarProps> = ({
  tabs,
  activeTabId,
  onSwitchTab,
  onCloseTab,
  onNewBlank,
}) => {
  if (tabs.length === 0) return null;

  return (
    <div className="tab-strip">
      <div className="tab-list">
        {tabs.map((tab) => {
          const isActive = tab.tabId === activeTabId;
          return (
            <div
              key={tab.tabId}
              className={`doc-tab ${isActive ? 'active' : ''}`}
              onClick={() => onSwitchTab(tab.tabId)}
              title={tab.filePath ?? tab.fileName}
            >
              <FileText size={13} style={{ flexShrink: 0, opacity: isActive ? 1 : 0.6 }} />
              {tab.isDirty && <span className="tab-dirty-dot" title="有未保存改动" />}
              <span className="doc-tab-title">{tab.fileName}</span>
              <button
                className="doc-tab-close"
                title="关闭标签页 (⌘W)"
                onClick={(e) => {
                  e.stopPropagation();
                  onCloseTab(tab.tabId);
                }}
              >
                <X size={12} />
              </button>
            </div>
          );
        })}
      </div>

      <button className="tab-new-btn" title="新建空白文档 (⌘N)" onClick={onNewBlank}>
        <FilePlus2 size={14} />
        <span>新建</span>
      </button>
    </div>
  );
};
