import React from 'react';
import {
  BookOpen,
  FileEdit,
  FolderOpen,
  PanelLeft,
  PanelRight,
  Redo2,
  Save,
  SaveAll,
  ScrollText,
  Search,
  Settings2,
  Undo2,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';

interface ToolbarProps {
  fileName: string | null;
  isDirty: boolean;
  canUndo: boolean;
  canRedo: boolean;
  trackChanges: boolean;
  pageView: boolean;
  zoom: number;
  showLeft: boolean;
  showRight: boolean;
  showFind: boolean;
  onSettings: () => void;
  onOpen: () => void;
  onSave: () => void;
  onSaveAs: () => void;
  onUndo: () => void;
  onRedo: () => void;
  onToggleTrackChanges: () => void;
  onTogglePageView: () => void;
  onZoomIn: () => void;
  onZoomOut: () => void;
  onZoomReset: () => void;
  onToggleLeft: () => void;
  onToggleRight: () => void;
  onToggleFind: () => void;
}

export const Toolbar: React.FC<ToolbarProps> = ({
  fileName,
  isDirty,
  canUndo,
  canRedo,
  trackChanges,
  pageView,
  zoom,
  showLeft,
  showRight,
  showFind,
  onSettings,
  onOpen,
  onSave,
  onSaveAs,
  onUndo,
  onRedo,
  onToggleTrackChanges,
  onTogglePageView,
  onZoomIn,
  onZoomOut,
  onZoomReset,
  onToggleLeft,
  onToggleRight,
  onToggleFind,
}) => {
  const hasDoc = Boolean(fileName);

  return (
    <header className="toolbar">
      <div className="toolbar-group">
        {hasDoc && (
          <button
            className={`icon-btn ${showLeft ? 'active' : ''}`}
            onClick={onToggleLeft}
            title="切换大纲侧栏 (⌘\)"
          >
            <PanelLeft size={15} />
          </button>
        )}
        <button className="icon-btn" onClick={onOpen} title="打开 Word 文档 (⌘O)">
          <FolderOpen size={15} />
          <span>打开</span>
        </button>
        {hasDoc && (
          <>
            <div className="toolbar-divider" />
            <button className="icon-btn" onClick={onUndo} disabled={!canUndo} title="撤销 (⌘Z)">
              <Undo2 size={15} />
            </button>
            <button className="icon-btn" onClick={onRedo} disabled={!canRedo} title="重做 (⌘⇧Z)">
              <Redo2 size={15} />
            </button>
            <div className="toolbar-divider" />
            <button
              className={`track-toggle ${trackChanges ? 'on' : ''}`}
              onClick={onToggleTrackChanges}
              title="开启后所有文字修改均写入微软 Word 原生红线修订标签 (<w:del>/<w:ins>)"
            >
              <FileEdit size={13} />
              <span>{trackChanges ? '修订模式: 开' : '修订模式: 关'}</span>
            </button>
          </>
        )}
      </div>

      <div className="toolbar-center">
        {fileName ? (
          <div className="doc-title-pill" title={fileName}>
            {isDirty && <span className="dirty-dot" title="有未保存的无损修改" />}
            <span>{fileName}</span>
          </div>
        ) : (
          <div className="doc-title-pill">Zroddoc</div>
        )}
      </div>

      <div className="toolbar-group">
        {hasDoc && (
          <>
            <button
              className={`icon-btn ${pageView ? 'active' : ''}`}
              onClick={onTogglePageView}
              title={pageView ? '当前：分页视图（点击切为连续卷轴）' : '当前：连续卷轴视图（点击切为分页纸张）'}
            >
              {pageView ? <BookOpen size={14} /> : <ScrollText size={14} />}
              <span>{pageView ? '分页' : '连续'}</span>
            </button>
            <button
              className={`icon-btn ${showFind ? 'active' : ''}`}
              onClick={onToggleFind}
              title="查找与替换 (⌘F)"
            >
              <Search size={14} />
            </button>
            <button className="icon-btn" onClick={onZoomOut} title="缩小 (⌘-)">
              <ZoomOut size={14} />
            </button>
            <button className="icon-btn zoom-label" onClick={onZoomReset} title="重置缩放 (⌘0) · 也支持触控板双指捏合缩放">
              {Math.round(zoom * 100)}%
            </button>
            <button className="icon-btn" onClick={onZoomIn} title="放大 (⌘+)">
              <ZoomIn size={14} />
            </button>
            <div className="toolbar-divider" />
            <button className="icon-btn" onClick={onSaveAs} title="另存为新副本（可自定义路径与名称，⌘⇧S）">
              <SaveAll size={14} />
              <span>另存副本</span>
            </button>
            <button
              className="icon-btn primary"
              onClick={onSave}
              title="自定义保存路径与文件名称（⌘S 快速原位保存）"
            >
              <Save size={14} />
              <span>保存</span>
            </button>
            <button className="icon-btn" onClick={onSettings} title="设置 (⌘,)" aria-label="设置">
              <Settings2 size={15} />
            </button>
            <button
              className={`icon-btn ${showRight ? 'active' : ''}`}
              onClick={onToggleRight}
              title="切换右侧体检 / 批注 / Diff 面板 (⌘⇧\)"
            >
              <PanelRight size={15} />
            </button>
          </>
        )}
      </div>
    </header>
  );
};
