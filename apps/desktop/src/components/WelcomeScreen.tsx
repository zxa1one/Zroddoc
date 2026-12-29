import React from 'react';
import {
  FilePlus2,
  FileText,
  FolderOpen,
  GraduationCap,
  Presentation,
  ShieldCheck,
  Sparkles,
} from 'lucide-react';
import type { DocxTemplateKind } from '@intact-office/core';
import type { RecentFileItem } from '../../electron/preload.js';

interface WelcomeScreenProps {
  recentFiles: RecentFileItem[];
  onOpenDialog: () => void;
  onOpenSample: () => void;
  onNewTemplate: (tpl: DocxTemplateKind) => void;
  onOpenRecent: (filePath: string) => void;
}

export const WelcomeScreen: React.FC<WelcomeScreenProps> = ({
  recentFiles,
  onOpenDialog,
  onOpenSample,
  onNewTemplate,
  onOpenRecent,
}) => {
  return (
    <div className="welcome-screen">
      <div className="welcome-card">
        <div className="welcome-badge">
          <ShieldCheck size={14} />
          <span>开源 MIT · Surgical OOXML Word 专精版</span>
        </div>

        <h1 className="welcome-title">IntactOffice</h1>
        <p className="welcome-sub">
          专为 macOS 打造的高帧率无损 Word（<code>.docx</code>）编辑器。采用字节级外科手术补丁机制：只改你动过的文字、表格与批注，原文档样式、页眉页脚、数学公式、图表与 VBA 宏
          <strong>一字节不动</strong>，改完发给 Windows 微软 Word 绝不跑版。
        </p>

        <div className="welcome-actions">
          <button className="btn-hero primary" onClick={onOpenDialog}>
            <FolderOpen size={16} />
            <span>打开 .docx 文档</span>
          </button>
          <button className="btn-hero secondary" onClick={() => onNewTemplate('blank')}>
            <FilePlus2 size={16} />
            <span>新建空白文档</span>
          </button>
          <button className="btn-hero secondary" onClick={onOpenSample}>
            <Sparkles size={16} />
            <span>示例评审报告</span>
          </button>
        </div>

        <div className="template-grid">
          <button className="template-card" onClick={() => onNewTemplate('thesis')}>
            <GraduationCap size={18} color="#2563eb" />
            <div>
              <strong>中文学术论文模板</strong>
              <span>含标准三线表、OMML 数学公式渲染、导师批注</span>
            </div>
          </button>
          <button className="template-card" onClick={() => onNewTemplate('report')}>
            <Presentation size={18} color="#059669" />
            <div>
              <strong>项目阶段汇报模板</strong>
              <span>含结构化标题大纲与商务进度表格</span>
            </div>
          </button>
        </div>

        <div className="welcome-pillars">
          <div className="pillar">
            <h4>60 / 120 FPS 真 Word 手感</h4>
            <p>支持 Enter 分段、Backspace 合并、表格 Tab 跳格、触控板捏合缩放与分页视图。</p>
          </div>
          <div className="pillar">
            <h4>SHA-256 无损保证</h4>
            <p>保存自动校验 XML 与未改组件哈希，原样式/公式/宏 0 破坏，关闭防误丢提醒。</p>
          </div>
          <div className="pillar">
            <h4>原生修订 + 批注 + 公式</h4>
            <p>支持微软红线修订、Word 原生批注卡片、三线表与 OMML 数学公式漂亮渲染。</p>
          </div>
        </div>

        <div style={{ fontSize: 12, color: '#6b7280', marginBottom: recentFiles.length > 0 ? 14 : 0 }}>
          💡 提示：直接把任意 <code>.docx</code> / <code>.docm</code> 文件拖进窗口，支持多标签页同时打开。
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
