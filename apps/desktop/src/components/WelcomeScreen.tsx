import React, { useState } from 'react';
import { FilePlus2, FileText, Folder, FolderOpen, Search, SearchX, Settings, Monitor, Files, Download, ArrowUpRight } from 'lucide-react';
import icon from '../../build/icon.png';
import { CoverStage, type useAppearance } from './Appearance';
import type { RecentFileItem, OpenPlace } from '../../electron/preload.js';

interface WelcomeScreenProps {
  recentFiles: RecentFileItem[];
  controls: ReturnType<typeof useAppearance>;
  onOpenDialog: (place?: OpenPlace) => void;
  onNewBlank: () => void;
  onOpenRecent: (filePath: string) => void;
}

function formatOpenedAt(iso: string) {
  const date = new Date(iso);
  const today = new Date();
  const yesterday = new Date(today);
  yesterday.setDate(today.getDate() - 1);
  const time = date.toTimeString().slice(0, 5);
  if (date.toDateString() === today.toDateString()) return '今天 ' + time;
  if (date.toDateString() === yesterday.toDateString()) return '昨天 ' + time;
  return date.toLocaleDateString('zh-CN');
}

export const WelcomeScreen: React.FC<WelcomeScreenProps> = ({
  recentFiles,
  controls,
  onOpenDialog,
  onNewBlank,
  onOpenRecent,
}) => {
  const [query, setQuery] = useState('');
  const term = query.trim().toLowerCase();
  const results = recentFiles.filter(item => item.path.toLowerCase().includes(term));
  const hasHistory = recentFiles.length > 0;

  return (
    <main className="welcome-screen">
      <div className="launch-panel">
        <section className="welcome-actions">
          <h1><img src={icon} alt="" draggable={false} />Zroddoc</h1>
          <button className="welcome-open" onClick={() => onOpenDialog()}>
            <FolderOpen size={18} />打开文档<kbd>⌘O</kbd>
          </button>
          <button onClick={onNewBlank}>
            <FilePlus2 size={18} />新建空白文档<kbd>⌘N</kbd>
          </button>
        </section>
        {hasHistory ? (
          <section className="recent-panel" aria-label="最近打开">
            <header>
              <h2>最近打开</h2>
              <label className="recent-search">
                <Search size={16} />
                <input
                  id="recent-search"
                  type="search"
                  placeholder="搜索文件名或路径"
                  aria-label="搜索最近打开的文档"
                  value={query}
                  onChange={event => setQuery(event.target.value)}
                  onKeyDown={event => {
                    if (event.nativeEvent.isComposing) return;
                    if (event.key === 'Escape') setQuery('');
                    if (event.key === 'Enter' && results.length) onOpenRecent(results[0].path);
                  }}
                />
              </label>
            </header>
            {results.length === 0 ? (
              <div className="recent-empty" role="status">
                <SearchX size={32} strokeWidth={1.5} />
                没有匹配的最近文档
                <button onClick={() => setQuery('')}>清除搜索</button>
              </div>
            ) : (
              <ul className="recent-list">
                {results.map(item => {
                  const folder = item.path.slice(0, -item.name.length).replace(/\/$/, '') || '/';
                  return (
                    <li key={item.path}>
                      <button className="recent-open" title={item.path} onClick={() => onOpenRecent(item.path)}>
                        <FileText className={/\.docm$/i.test(item.name) ? 'macro-file' : ''} size={34} strokeWidth={1.5} />
                        <span className="recent-details">
                          <strong>{item.name}</strong>
                          <span dir="rtl"><bdi>{folder}</bdi></span>
                        </span>
                        <time dateTime={item.openedAt}>{formatOpenedAt(item.openedAt)}</time>
                      </button>
                      <button
                        className="recent-reveal"
                        title="在访达中显示"
                        aria-label={'在访达中显示 ' + item.name}
                        onClick={() => void window.intactApi.revealInFinder(item.path)}
                      >
                        <Folder size={17} />
                      </button>
                    </li>
                  );
                })}
              </ul>
            )}
          </section>
        ) : (
          <section className="places">
            <h2>常用位置</h2>
            <button onClick={() => onOpenDialog('desktop')}><Monitor size={17}/>桌面<ArrowUpRight size={14}/></button>
            <button onClick={() => onOpenDialog('documents')}><Files size={17}/>文稿<ArrowUpRight size={14}/></button>
            <button onClick={() => onOpenDialog('downloads')}><Download size={17}/>下载<ArrowUpRight size={14}/></button>
          </section>
        )}
        <div className="launch-footer">
          <button className="launch-settings" onClick={() => controls.showSettings(true)}>
            <Settings size={17}/>设置<kbd>⌘,</kbd>
          </button>
          <span>支持拖入 .docx 和 .docm</span>
        </div>
      </div>
      <CoverStage controls={controls} />
    </main>
  );
};
