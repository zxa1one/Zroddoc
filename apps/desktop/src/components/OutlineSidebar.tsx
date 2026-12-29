import React from 'react';
import type { DocxDocumentModel } from '@intact-office/core';

interface OutlineSidebarProps {
  document: DocxDocumentModel;
  onJumpToBlock: (blockId: string) => void;
}

export const OutlineSidebar: React.FC<OutlineSidebarProps> = ({ document, onJumpToBlock }) => {
  return (
    <aside className="sidebar-left">
      <div className="sidebar-section-header">
        <span>文档大纲</span>
        <span>{document.outline.length}</span>
      </div>

      <div className="outline-list">
        {document.outline.length === 0 ? (
          <div className="outline-empty">
            未检测到标题样式（Heading 1–6）。正文可直接点击任意段落或表格单元格编辑。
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
          纸张 <strong>{document.pageSetup.orientation === 'landscape' ? '横向' : '纵向'}</strong>
        </div>
      </div>
    </aside>
  );
};
