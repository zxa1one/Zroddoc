import React, { useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  ExternalLink,
  FolderSearch,
  GitCompare,
  RotateCcw,
  ShieldCheck,
} from 'lucide-react';
import type {
  ChangeRecord,
  DocxDocumentModel,
  SaveVerificationReport,
} from '@intact-office/core';

interface InspectorPanelProps {
  document: DocxDocumentModel;
  changes: ChangeRecord[];
  lastSaveReport: SaveVerificationReport | null;
  lastSavedPath: string | null;
  hasOnlyOffice: boolean;
  onJumpToBlock: (blockId: string) => void;
  onResetAll: () => void;
  onRevealInFinder: () => void;
  onOpenInOnlyOffice: () => void;
}

export const InspectorPanel: React.FC<InspectorPanelProps> = ({
  document,
  changes,
  lastSaveReport,
  lastSavedPath,
  hasOnlyOffice,
  onJumpToBlock,
  onResetAll,
  onRevealInFinder,
  onOpenInOnlyOffice,
}) => {
  const [tab, setTab] = useState<'compat' | 'changes'>('compat');
  const { compatibility } = document;

  return (
    <aside className="sidebar-right">
      <div className="inspector-tabs">
        <button
          className={`inspector-tab ${tab === 'compat' ? 'active' : ''}`}
          onClick={() => setTab('compat')}
        >
          <ShieldCheck size={14} />
          <span>无损体检</span>
        </button>
        <button
          className={`inspector-tab ${tab === 'changes' ? 'active' : ''}`}
          onClick={() => setTab('changes')}
        >
          <GitCompare size={14} />
          <span>改动 Diff ({changes.length})</span>
        </button>
      </div>

      <div className="inspector-body">
        {tab === 'compat' ? (
          <>
            {lastSaveReport && (
              <div className="verify-banner">
                <div style={{ display: 'flex', alignItems: 'center', gap: 6, fontWeight: 700, marginBottom: 4 }}>
                  <CheckCircle2 size={15} />
                  <span>无损保存校验通过</span>
                </div>
                <div>
                  共 <strong>{lastSaveReport.totalEntries}</strong> 个 OOXML 内部组件：
                  <strong>{lastSaveReport.untouchedEntries}</strong> 个未改组件 SHA-256 逐字节一致，仅外科手术更新了{' '}
                  <strong>{lastSaveReport.modifiedEntries.length}</strong> 个 XML。
                </div>
                {lastSavedPath && (
                  <div className="verify-banner-actions">
                    <button className="small-btn" onClick={onRevealInFinder}>
                      <FolderSearch size={12} />
                      <span>在访达中显示</span>
                    </button>
                    {hasOnlyOffice && (
                      <button className="small-btn" onClick={onOpenInOnlyOffice}>
                        <ExternalLink size={12} />
                        <span>用 ONLYOFFICE 核对</span>
                      </button>
                    )}
                  </div>
                )}
              </div>
            )}

            <div className="card">
              <h3 className="card-title">
                <span>原样锁定保护组件</span>
                <span className="pill-ok">0 破坏</span>
              </h3>
              <p style={{ margin: '0 0 8px', fontSize: 11.5, color: '#6b7280', lineHeight: 1.5 }}>
                {compatibility.summary}
              </p>
              {compatibility.protectedFeatures.map((item) => (
                <div key={item.key} className="feature-row">
                  <span>{item.label}</span>
                  <span className="pill-ok">原样保留 ({item.count})</span>
                </div>
              ))}
            </div>

            <div className="card">
              <h3 className="card-title">
                <span>Windows 字体体检</span>
                {compatibility.missingWindowsFonts.length > 0 ? (
                  <span className="pill-warn">缺 {compatibility.missingWindowsFonts.length} 款</span>
                ) : (
                  <span className="pill-ok">齐全</span>
                )}
              </h3>

              {compatibility.missingWindowsFonts.length > 0 && (
                <div
                  style={{
                    fontSize: 11.5,
                    background: '#fffbeb',
                    border: '1px solid #fde68a',
                    color: '#92400e',
                    padding: '7px 8px',
                    borderRadius: 7,
                    marginBottom: 8,
                    lineHeight: 1.5,
                    display: 'flex',
                    gap: 6,
                  }}
                >
                  <AlertTriangle size={14} style={{ flexShrink: 0, marginTop: 2 }} />
                  <span>
                    本机 Mac 未安装以下 Windows 字体，仅影响 Mac 预览外观；<strong>保存时会原封不动保留原字体定义</strong>，发回 Windows 绝不跑版。
                  </span>
                </div>
              )}

              {compatibility.fonts.length === 0 ? (
                <div style={{ fontSize: 12, color: '#6b7280' }}>未检测到显式字体声明。</div>
              ) : (
                compatibility.fonts.slice(0, 18).map((font) => (
                  <div key={font.name} className="feature-row">
                    <div>
                      <div style={{ fontWeight: 500 }}>{font.name}</div>
                      {font.isWindowsStandard && font.installedOnSystem === false && font.fallbackSuggestion && (
                        <div style={{ fontSize: 10.5, color: '#9ca3af' }}>预览回退: {font.fallbackSuggestion}</div>
                      )}
                    </div>
                    {font.installedOnSystem === true ? (
                      <span className="pill-ok">已安装</span>
                    ) : font.isWindowsStandard ? (
                      <span className="pill-warn">Mac 缺失</span>
                    ) : (
                      <span className="pill-neutral">已保留</span>
                    )}
                  </div>
                ))
              )}
            </div>
          </>
        ) : (
          <>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <span style={{ fontSize: 12, color: '#6b7280' }}>
                {changes.length > 0 ? `本次会话共 ${changes.length} 处无损改动` : '尚未进行任何修改'}
              </span>
              {changes.length > 0 && (
                <button className="small-btn" onClick={onResetAll}>
                  <RotateCcw size={12} />
                  <span>全部还原</span>
                </button>
              )}
            </div>

            {changes.length === 0 ? (
              <div className="card" style={{ fontSize: 12, color: '#6b7280', lineHeight: 1.6 }}>
                点击文档里的任意段落、表格单元格、页眉或页脚即可直接修改。每次改动都会在这里实时记录改前/改后对比。
              </div>
            ) : (
              [...changes].reverse().map((chg) => (
                <div
                  key={chg.id}
                  className="change-card"
                  onClick={() => {
                    if (chg.targetId !== 'document:all') onJumpToBlock(chg.targetId);
                  }}
                >
                  <div className="change-meta">
                    <span>{chg.targetLabel}</span>
                    {chg.trackChanges && <span className="pill-warn">修订红线</span>}
                  </div>
                  {chg.before && <div className="diff-before">{chg.before.slice(0, 140)}</div>}
                  {chg.after && <div className="diff-after">{chg.after.slice(0, 140)}</div>}
                </div>
              ))
            )}
          </>
        )}
      </div>
    </aside>
  );
};
