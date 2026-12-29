import React, { useEffect, useRef } from 'react';
import { Replace, X } from 'lucide-react';

interface FindReplaceBarProps {
  query: string;
  replaceText: string;
  caseSensitive: boolean;
  matchCount: number;
  trackChanges: boolean;
  onQueryChange: (val: string) => void;
  onReplaceTextChange: (val: string) => void;
  onToggleCaseSensitive: () => void;
  onReplaceAll: () => void;
  onClose: () => void;
}

export const FindReplaceBar: React.FC<FindReplaceBarProps> = ({
  query,
  replaceText,
  caseSensitive,
  matchCount,
  trackChanges,
  onQueryChange,
  onReplaceTextChange,
  onToggleCaseSensitive,
  onReplaceAll,
  onClose,
}) => {
  const inputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    inputRef.current?.focus();
    inputRef.current?.select();
  }, []);

  return (
    <div className="find-bar">
      <div className="find-row">
        <input
          ref={inputRef}
          className="find-input"
          placeholder="查找文字…"
          value={query}
          onChange={(e) => onQueryChange(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === 'Escape') onClose();
          }}
        />
        <span style={{ fontSize: 11.5, color: '#6b7280', minWidth: 46, textAlign: 'center' }}>
          {query ? `${matchCount} 处` : ''}
        </span>
        <button
          className={`small-btn ${caseSensitive ? 'active' : ''}`}
          style={
            caseSensitive
              ? { background: '#eff6ff', borderColor: '#2563eb', color: '#2563eb' }
              : undefined
          }
          onClick={onToggleCaseSensitive}
          title="区分大小写"
        >
          Aa
        </button>
        <button className="small-btn" onClick={onClose} title="关闭 (Esc)">
          <X size={13} />
        </button>
      </div>

      <div className="find-row">
        <input
          className="find-input"
          placeholder={trackChanges ? '替换为（将以红线修订写入）…' : '无损替换为…'}
          value={replaceText}
          onChange={(e) => onReplaceTextChange(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === 'Enter' && query) onReplaceAll();
            if (e.key === 'Escape') onClose();
          }}
        />
        <button
          className="small-btn"
          style={{
            background: query && matchCount > 0 ? '#2563eb' : undefined,
            color: query && matchCount > 0 ? '#ffffff' : undefined,
            borderColor: query && matchCount > 0 ? '#2563eb' : undefined,
          }}
          disabled={!query || matchCount === 0}
          onClick={onReplaceAll}
        >
          <Replace size={12} />
          <span>全部替换</span>
        </button>
      </div>
    </div>
  );
};
