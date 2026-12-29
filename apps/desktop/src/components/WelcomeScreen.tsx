import React from 'react';
import { FileText, FolderOpen, ShieldCheck, Sparkles } from 'lucide-react';
import type { RecentFileItem } from '../../electron/preload.js';

interface WelcomeScreenProps {
  recentFiles: RecentFileItem[];
  onOpenDialog: () => void;
  onOpenSample: () => void;
  onOpenRecent: (filePath: string) => void;
}

export const WelcomeScreen: React.FC<WelcomeScreenProps> = ({
  recentFiles,
  onOpenDialog,
  onOpenSample,
  onOpenRecent,
}) => {
  return (
    <div className="welcome-screen">
      <div className="welcome-card">
        <div className="welcome-badge">
          <ShieldCheck size={14} />
          <span>开源 MIT · Surgical OOXML v0.1</span>
        </div>

        <h1 className="welcome-title">IntactOffice</h1>
        <p className="welcome-sub">
          专为 macOS 打造的高帧率无损 Word（<code>.docx</code>）编辑器。采用字节级外科手术补丁机制：只改你动过的文字和表格，原文档样式、页眉页脚、数学公式、图表与宏
          <strong>一字节不动</strong>，改完发给 Windows 微软 Word 绝不跑版。
        </p>

        <div className="welcome-actions">
          <button className="btn-hero primary" onClick={onOpenDialog}>
            <FolderOpen size={16} />
            <span>打开 .docx 文档</span>
          </button>
          <button className="btn-hero secondary" onClick={onOpenSample}>
            <Sparkles size={16} />
            <span>打开内置示例文档体验</span>
          </button>
        </div>

        <div className="welcome-pillars">
          <div className="pillar">
            <h4>60 / 120 FPS 原生丝滑</h4>
            <p>告别套壳 Canvas 锁帧卡顿，macOS 触控板惯性滚动原生跟手。</p>
          </div>
          <div className="pillar">
            <h4>SHA-256 无损保证</h4>
            <p>保存自动校验 XML 与未改组件哈希，原样式/公式/宏 0 破坏。</p>
          </div>
          <div className="pillar">
            <h4>原生 Word 红线修订</h4>
            <p>一键写入标准 Track Changes，发回 Windows Word 可直接审阅接受。</p>
          </div>
        </div>

        <div style={{ fontSize: 12, color: '#6b7280', marginBottom: recentFiles.length > 0 ? 16 : 0 }}>
          💡 提示：也可以直接把任意 <code>.docx</code> 文件拖进当前窗口打开。
        </div>

        {recentFiles.length > 0 && (
          <div className="recent-list">
            <div style={{ fontSize: 11.5, fontWeight: 600, color: '#6b7280', marginBottom: 6 }}>
              最近打开的文档
            </div>
            {recentFiles.map((item) => (
              <button
                key={item.path}
                className="recent-item"
                onClick={() => onOpenRecent(item.path)}
              >
                <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
                  <FileText size={15} color="#2563eb" />
                  <span className="recent-name">{item.name}</span>
                </div>
                <span className="recent-path" title={item.path}>
                  {item.path}
                </span>
              </button>
            ))}
          </div>
        )}
      </div>
    </div>
  );
};
