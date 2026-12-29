import React from 'react';
import { Eye, Maximize2, Minus, Plus, X } from 'lucide-react';

interface StatusBarProps {
  readingMode: boolean;
  pageView: boolean;
  pageCount: number;
  wordCount: number;
  filePath: string | null;
  isSample: boolean;
  zoom: number;
  onZoomChange: (nextZoom: number) => void;
  onZoomReset: () => void;
  onFitWidth: () => void;
  onToggleReadingMode: () => void;
}

export const StatusBar: React.FC<StatusBarProps> = ({
  readingMode,
  pageView,
  pageCount,
  wordCount,
  filePath,
  isSample,
  zoom,
  onZoomChange,
  onZoomReset,
  onFitWidth,
  onToggleReadingMode,
}) => {
  const pct = Math.round(zoom * 100);
  const stepOut = () => onZoomChange(Math.max(0.5, Math.round((zoom - 0.1) * 10) / 10));
  const stepIn = () => onZoomChange(Math.min(2.5, Math.round((zoom + 0.1) * 10) / 10));

  if (readingMode) {
    return (
      <div className="reading-float-bar" role="toolbar" aria-label="专注阅读缩放控制">
        <span className="reading-mode-tag">只看内容 · 抄写阅读模式</span>
        <div className="reading-divider" />
        <button className="reading-btn" onClick={stepOut} title="缩小 (⌘-)">
          <Minus size={14} />
        </button>
        <input
          type="range"
          className="zoom-slider reading-slider"
          min={50}
          max={250}
          step={5}
          value={pct}
          aria-label="阅读缩放比例"
          onChange={(e) => onZoomChange(Number(e.target.value) / 100)}
        />
        <button className="reading-btn" onClick={stepIn} title="放大 (⌘+)">
          <Plus size={14} />
        </button>
        <button
          className="reading-pct-btn"
          onClick={onZoomReset}
          title="点击恢复 100% 实际大小"
        >
          {pct}%
        </button>
        <button
          className="reading-btn text"
          onClick={onFitWidth}
          title="一键按窗口宽度大幅放大，方便对照抄写"
        >
          <Maximize2 size={13} />
          <span>适宽放大</span>
        </button>
        <div className="reading-divider" />
        <button
          className="reading-exit-btn"
          onClick={onToggleReadingMode}
          title="退出只看内容模式 (Esc / ⌘⇧F)"
        >
          <X size={13} />
          <span>退出只看内容</span>
        </button>
      </div>
    );
  }

  const locationHint =
    filePath && !isSample
      ? filePath.replace(/^\/Users\/[^/]+/, '~')
      : '未保存到自定义路径 · 点「保存」可自选文件夹并命名';

  return (
    <footer className="status-bar" aria-label="底部状态与只看内容控制栏">
      <div className="status-bar-left">
        <span className="status-item">{pageView ? `共 ${pageCount} 页` : '连续卷轴'}</span>
        <span className="status-sep">·</span>
        <span className="status-item">字数 {wordCount}</span>
        <span className="status-sep">·</span>
        <span className="status-path" title={filePath ?? locationHint}>
          {locationHint}
        </span>
      </div>

      <div className="status-bar-right">
        <button
          className="status-reading-btn"
          onClick={onToggleReadingMode}
          title="隐藏全部工具栏，只展示文档正文并可大幅放大，方便边看边抄写 (⌘⇧F)"
        >
          <Eye size={13} />
          <span>只看内容</span>
        </button>

        <div className="status-zoom-group">
          <button className="status-zoom-btn" onClick={stepOut} title="缩小">
            <Minus size={12} />
          </button>
          <input
            type="range"
            className="zoom-slider"
            min={50}
            max={250}
            step={5}
            value={pct}
            aria-label="视图缩放比例"
            onChange={(e) => onZoomChange(Number(e.target.value) / 100)}
          />
          <button className="status-zoom-btn" onClick={stepIn} title="放大">
            <Plus size={12} />
          </button>
          <button
            className="status-pct-btn"
            onClick={onZoomReset}
            title="点击重置为 100%（支持 50%–250% 放大）"
          >
            {pct}%
          </button>
        </div>
      </div>
    </footer>
  );
};
