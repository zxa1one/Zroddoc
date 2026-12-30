import React from 'react';
import { FileText, FolderPlus, X } from 'lucide-react';
import type { DocxDocumentModel } from '@intact-office/core';
import type { RecentFileItem } from '../../electron/preload.js';

interface OutlineSidebarProps {
  document: DocxDocumentModel;
  pageCount?: number;
  currentFilePath: string | null;
  recentFiles: RecentFileItem[];
  onJumpToBlock: (blockId: string) => void;
  onSwitchFile: (filePath: string) => void;
  onOpenDialog: () => void;
  onClose?: () => void;
}

export const OutlineSidebar: React.FC<OutlineSidebarProps> = ({
  document,
  pageCount,
  currentFilePath,
  recentFiles,
  onJumpToBlock,
  onSwitchFile,
  onOpenDialog,
  onClose,
}) => {
  return (
    <aside className="sidebar-left">
      <div className="sidebar-section-header">
        <span>文档大纲</span>
        <span style={{ display: 'inline-flex', alignItems: 'center', gap: 6 }}>
          <span>{document.outline.length}</span>
          {onClose && (
            <button
              className="sidebar-close-btn"
              onClick={onClose}
              title="关闭大纲侧栏 (⌘\)"
              aria-label="关闭大纲侧栏"
            >
              <X size={13} />
            </button>
          )}
        </span>
      </div>

      <div className="outline-list">
        {document.outline.length === 0 ? (
          <div className="outline-empty">
            未检测到标题样式（Heading 1–6）。你可以在顶部工具栏把任意段落设为「标题 1/2/3」，大纲会自动生成。
          </div>
        ) : (
          document.outline.map((item) => (
            <button
              key={item.id}
              className={`outline-item level-${Math.min(item.level, 4)}`}
              style={{ paddingLeft: `${8 + (item.level - 1) * 14}px` }}
              onClick={() => onJumpToBlock(item.id)}
              title={item.text}
            >
              {item.text}
            </button>
          ))
        )}
      </div>

      {/* Quick document switcher */}
      <div className="sidebar-docs-section">
        <div className="sidebar-section-header" style={{ paddingTop: 10 }}>
          <span>快速切换文档</span>
          <button
            className="sidebar-mini-btn"
            onClick={onOpenDialog}
            title="打开其他 Word 文档"
          >
            <FolderPlus size={12} />
            <span>打开</span>
          </button>
        </div>
        <div className="sidebar-docs-list">
          {recentFiles.length === 0 ? (
            <div className="outline-empty" style={{ padding: '4px 14px 8px' }}>
              拖入或打开多个 Word 文档后可在此切换。
            </div>
          ) : (
            recentFiles.slice(0, 6).map((item) => {
              const isCurrent = item.path === currentFilePath;
              return (
                <button
                  key={item.path}
                  className={`sidebar-doc-item ${isCurrent ? 'active' : ''}`}
                  onClick={() => {
                    if (!isCurrent) onSwitchFile(item.path);
                  }}
                  title={item.path}
                >
                  <FileText size={13} style={{ flexShrink: 0 }} />
                  <span className="sidebar-doc-name">{item.name}</span>
                </button>
              );
            })
          )}
        </div>
      </div>

      <div className="stats-footer">
        <div>
          字数 <strong>{document.stats.words.toLocaleString()}</strong>
        </div>
        <div>
          段落 <strong>{document.stats.paragraphs.toLocaleString()}</strong>
        </div>
        <div>
          表格 <strong>{document.stats.tables}</strong>
        </div>
        <div>
          {pageCount ? `${pageCount} 页 · ` : '纸张 '}<strong>{document.pageSetup.orientation === 'landscape' ? '横向' : '纵向'}</strong>
        </div>
      </div>
    </aside>
  );
};
