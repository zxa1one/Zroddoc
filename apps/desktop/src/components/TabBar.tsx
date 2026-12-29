import React, { useEffect, useRef, useState } from 'react';
import { FilePlus2, FileText, FolderOpen, GraduationCap, Presentation, Sparkles, X } from 'lucide-react';
import type { DocxTemplateKind } from '@intact-office/core';
import type { TabSummary } from '../../electron/main.js';

interface TabBarProps {
  tabs: TabSummary[];
  activeTabId: string | null;
  onSwitchTab: (tabId: string) => void;
  onCloseTab: (tabId: string) => void;
  onNewTemplate: (tpl: DocxTemplateKind) => void;
  onOpenSample: () => void;
  onOpenDialog: () => void;
}

export const TabBar: React.FC<TabBarProps> = ({
  tabs,
  activeTabId,
  onSwitchTab,
  onCloseTab,
  onNewTemplate,
  onOpenSample,
  onOpenDialog,
}) => {
  const [menuOpen, setMenuOpen] = useState(false);
  const menuRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    const close = (e: MouseEvent) => {
      if (menuRef.current && !menuRef.current.contains(e.target as Node)) {
        setMenuOpen(false);
      }
    };
    window.addEventListener('mousedown', close);
    return () => window.removeEventListener('mousedown', close);
  }, []);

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

      <div ref={menuRef} className="tab-new-anchor">
        <button
          className="tab-new-btn"
          title="新建文档或打开新标签页 (⌘N)"
          onClick={() => setMenuOpen((v) => !v)}
        >
          <FilePlus2 size={14} />
          <span>新建</span>
        </button>

        {menuOpen && (
          <div className="tab-new-menu">
            <button
              onClick={() => {
                setMenuOpen(false);
                onNewTemplate('blank');
              }}
            >
              <FileText size={14} />
              <span>空白 A4 Word 文档</span>
            </button>
            <button
              onClick={() => {
                setMenuOpen(false);
                onNewTemplate('thesis');
              }}
            >
              <GraduationCap size={14} />
              <span>中文学术论文模板（含三线表/公式）</span>
            </button>
            <button
              onClick={() => {
                setMenuOpen(false);
                onNewTemplate('report');
              }}
            >
              <Presentation size={14} />
              <span>项目进展汇报模板</span>
            </button>
            <div className="menu-sep" />
            <button
              onClick={() => {
                setMenuOpen(false);
                onOpenSample();
              }}
            >
              <Sparkles size={14} />
              <span>打开内置示例文档</span>
            </button>
            <button
              onClick={() => {
                setMenuOpen(false);
                onOpenDialog();
              }}
            >
              <FolderOpen size={14} />
              <span>打开本地 .docx 文件…</span>
            </button>
          </div>
        )}
      </div>
    </div>
  );
};
