import React, { useMemo, useState } from 'react';
import {
  Import,
  RefreshCw,
  Check,
  CheckCheck,
  CheckCircle2,
  ExternalLink,
  FileEdit,
  FolderSearch,
  GitCompare,
  MessageSquare,
  Reply,
  RotateCcw,
  Send,
  ShieldCheck,
  Trash2,
  X,
  XCircle,
} from 'lucide-react';
import type {
  ChangeRecord,
  DocxComment,
  DocxDocumentModel,
  SaveVerificationReport,
} from '@intact-office/core';
import { bundledPreview } from '../../fonts.js';

interface InspectorPanelProps {
  onImportFonts: () => void;
  onRefreshFonts: () => void;
  fontsReady: boolean;
  document: DocxDocumentModel;
  changes: ChangeRecord[];
  activeParagraphId: string | null;
  author: string;
  lastSaveReport: SaveVerificationReport | null;
  lastSavedPath: string | null;
  hasOnlyOffice: boolean;
  onJumpToBlock: (blockId: string) => void;
  onAddComment: (targetId: string, text: string) => Promise<boolean>;
  onReplyComment: (parentCommentId: string, text: string) => Promise<boolean>;
  onToggleCommentResolved: (commentId: string, resolved: boolean) => Promise<void>;
  onDeleteComment: (commentId: string) => Promise<void>;
  onResolveRevision: (revisionId: string, partPath: string, action: 'accept' | 'reject') => Promise<void>;
  onResolveAllRevisions: (action: 'accept' | 'reject') => Promise<void>;
  onResetAll: () => void;
  onRevealInFinder: () => void;
  onOpenInOnlyOffice: () => void;
  onClose?: () => void;
}

export const InspectorPanel: React.FC<InspectorPanelProps> = ({
  document,
  onImportFonts,
  onRefreshFonts,
  fontsReady,
  changes,
  activeParagraphId,
  author,
  lastSaveReport,
  lastSavedPath,
  hasOnlyOffice,
  onJumpToBlock,
  onAddComment,
  onReplyComment,
  onToggleCommentResolved,
  onDeleteComment,
  onResolveRevision,
  onResolveAllRevisions,
  onResetAll,
  onRevealInFinder,
  onOpenInOnlyOffice,
  onClose,
}) => {
  const [tab, setTab] = useState<'compat' | 'comments' | 'revisions' | 'changes'>('compat');
  const [commentDraft, setCommentDraft] = useState('');
  const [replyingToId, setReplyingToId] = useState<string | null>(null);
  const [replyDraft, setReplyDraft] = useState('');
  const { compatibility, comments, revisions } = document;
  const isBundled = (name: string) => bundledPreview(name) === name;
  const substitutes = compatibility.fonts.filter(f => f.installedOnSystem === false && !isBundled(f.name));

  // Group top-level comments and their threaded replies
  const commentThreads = useMemo(() => {
    const byId = new Map(comments.map((c) => [c.id, c]));
    const repliesByParent = new Map<string, DocxComment[]>();
    const roots: DocxComment[] = [];
    for (const c of comments) {
      if (c.parentId && byId.has(c.parentId)) {
        const list = repliesByParent.get(c.parentId) ?? [];
        list.push(c);
        repliesByParent.set(c.parentId, list);
      } else {
        roots.push(c);
      }
    }
    return roots.map((root) => ({ root, replies: repliesByParent.get(root.id) ?? [] }));
  }, [comments]);

  const submitComment = async () => {
    const clean = commentDraft.trim();
    if (!clean || !activeParagraphId) return;
    if (!await onAddComment(activeParagraphId, clean)) return;
    setCommentDraft('');
  };

  const submitReply = async (parentId: string) => {
    const clean = replyDraft.trim();
    if (!clean) return;
    if (!await onReplyComment(parentId, clean)) return;
    setReplyDraft('');
    setReplyingToId(null);
  };

  return (
    <aside className="sidebar-right">
      <div className="inspector-tabs">
        <button
          className={`inspector-tab ${tab === 'compat' ? 'active' : ''}`}
          onClick={() => setTab('compat')}
          title="无损保护组件与 Windows 字体体检"
        >
          <ShieldCheck size={12} />
          <span>体检</span>
        </button>
        <button
          className={`inspector-tab ${tab === 'comments' ? 'active' : ''}`}
          onClick={() => setTab('comments')}
          title="Word 原生批注与楼中楼回复"
        >
          <MessageSquare size={12} />
          <span>批注{comments.length > 0 ? `(${comments.length})` : ''}</span>
        </button>
        <button
          className={`inspector-tab ${tab === 'revisions' ? 'active' : ''}`}
          onClick={() => setTab('revisions')}
          title="逐条接受或拒绝 Word 修订红线"
        >
          <FileEdit size={12} />
          <span>审阅{revisions.length > 0 ? `(${revisions.length})` : ''}</span>
        </button>
        <button
          className={`inspector-tab ${tab === 'changes' ? 'active' : ''}`}
          onClick={() => setTab('changes')}
          title="本次未保存改动的 XML 级 Diff"
        >
          <GitCompare size={12} />
          <span>Diff{changes.length > 0 ? `(${changes.length})` : ''}</span>
        </button>
        {onClose && (
          <button
            className="inspector-close-btn"
            onClick={onClose}
            title="关闭右侧栏 (⌘⇧\)"
            aria-label="关闭右侧栏"
          >
            <X size={14} />
          </button>
        )}
      </div>

      <div className="inspector-body">
        {tab === 'compat' && (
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
                  <strong>{lastSaveReport.modifiedEntries.length}</strong> 个条目。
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
              <p style={{ margin: '0 0 8px', fontSize: 11.5, color: 'var(--text-muted)', lineHeight: 1.5 }}>
                {compatibility.summary}
              </p>
              {compatibility.protectedFeatures.map((item) => (
                <div key={item.key} className="feature-row">
                  <span>{item.label}</span>
                  <span className="pill-ok">原样保留 ({item.count})</span>
                </div>
              ))}
            </div>

            <div className="card font-manager">
              <h3 className="card-title">
                <span>文档字体</span>
                {compatibility.fonts.length > 0 && fontsReady && (
                  substitutes.length ? <span className="pill-neutral">{substitutes.length} 款替代预览</span>
                    : <span className="pill-ok">可用</span>
                )}
              </h3>
              {!compatibility.fonts.length ? (
                <p>输入文字后，这里会显示实际使用的字体。</p>
              ) : !fontsReady ? (
                <p>本机字体尚未检测完成。</p>
              ) : (
                compatibility.fonts.map(font => {
                  const preview = bundledPreview(font.name);
                  return (
                    <div key={font.name} className="feature-row">
                      <span>{font.name}</span>
                      {font.installedOnSystem ? <span className="pill-ok">已安装</span> : (
                        <span className="pill-neutral">{isBundled(font.name) ? '内置' : preview ? preview + ' 预览' : '系统替代'}</span>
                      )}
                    </div>
                  );
                })
              )}
              {substitutes.length > 0 && (
                <p>替代字体只用于预览，换行和分页可能变化。保存时保留原字体名称。</p>
              )}
              <div className="font-actions">
                <button onClick={onImportFonts}><Import size={14} />导入字体</button>
                <button onClick={onRefreshFonts}><RefreshCw size={13} />重新检测</button>
              </div>
              <details>
                <summary>内置字体与安装说明</summary>
                <p>Calibri 使用 Carlito，宋体使用思源宋体，微软雅黑和黑体使用思源黑体。安装原版后优先使用原版。</p>
                <p>可多选有授权的 TTF、TTC、OTF 或 OTC 文件，在字体册中确认安装。返回后自动检测。</p>
              </details>
            </div>
          </>
        )}

        {tab === 'comments' && (
          <>
            <div className="card">
              <h3 className="card-title">
                <span>新增 Word 原生批注</span>
                <span className="pill-neutral">{author}</span>
              </h3>
              {activeParagraphId?.startsWith('body:') ? (
                <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
                  <textarea
                    className="comment-compose"
                    rows={2}
                    placeholder="为当前段落添加批注…"
                    value={commentDraft}
                    onChange={(e) => setCommentDraft(e.target.value)}
                    onKeyDown={(e) => {
                      if ((e.metaKey || e.ctrlKey) && e.key === 'Enter') {
                        e.preventDefault();
                        void submitComment();
                      }
                    }}
                  />
                  <div style={{ display: 'flex', justifyContent: 'flex-end' }}>
                    <button
                      className="small-btn"
                      style={{
                        background: commentDraft.trim() ? '#2563eb' : undefined,
                        color: commentDraft.trim() ? '#ffffff' : undefined,
                        borderColor: commentDraft.trim() ? '#2563eb' : undefined,
                      }}
                      disabled={!commentDraft.trim()}
                      onClick={() => void submitComment()}
                    >
                      <Send size={12} />
                      <span>写入批注</span>
                    </button>
                  </div>
                </div>
              ) : (
                <div style={{ fontSize: 12, color: 'var(--text-muted)' }}>
                  先点击正文或表格里的任意一段，即可为该段添加原生 Word 批注。
                </div>
              )}
            </div>

            {commentThreads.length === 0 ? (
              <div className="card" style={{ fontSize: 12, color: 'var(--text-muted)', lineHeight: 1.6 }}>
                当前文档没有 Word 批注。收到别人发来的带批注文档时，所有批注和楼中楼回复都会在这里完整展示。
              </div>
            ) : (
              commentThreads.map(({ root: c, replies }) => (
                <div
                  key={c.id}
                  className={`change-card ${c.resolved ? 'comment-resolved' : ''}`}
                  onClick={() => {
                    if (c.targetParagraphId) onJumpToBlock(c.targetParagraphId);
                  }}
                >
                  <div className="change-meta">
                    <span style={{ display: 'inline-flex', alignItems: 'center', gap: 5 }}>
                      <span>💬 {c.author}</span>
                      <span style={{ color: 'var(--text-muted)', fontWeight: 400 }}>#{c.id}</span>
                      {c.resolved && <span className="pill-ok">已解决</span>}
                    </span>
                    <div style={{ display: 'inline-flex', alignItems: 'center', gap: 2 }}>
                      <button
                        className="small-btn"
                        style={{ height: 22, padding: '0 5px', border: 'none' }}
                        disabled={!c.targetParagraphId?.startsWith('body:')}
                        title={c.targetParagraphId?.startsWith('body:') ? '回复此批注' : '此批注没有有效的正文锚点'}
                        onClick={(e) => {
                          e.stopPropagation();
                          setReplyingToId((cur) => (cur === c.id ? null : c.id));
                          setReplyDraft('');
                        }}
                      >
                        <Reply size={12} color="#2563eb" />
                      </button>
                      <button
                        className="small-btn"
                        style={{ height: 22, padding: '0 5px', border: 'none' }}
                        title={c.resolved ? '重新打开此批注' : '标记为已解决'}
                        onClick={(e) => {
                          e.stopPropagation();
                          void onToggleCommentResolved(c.id, !c.resolved);
                        }}
                      >
                        <CheckCircle2 size={12} color={c.resolved ? '#16a34a' : '#64748b'} />
                      </button>
                      <button
                        className="small-btn"
                        style={{ height: 22, padding: '0 5px', border: 'none' }}
                        title="删除此批注"
                        onClick={(e) => {
                          e.stopPropagation();
                          void onDeleteComment(c.id);
                        }}
                      >
                        <Trash2 size={12} color="#9ca3af" />
                      </button>
                    </div>
                  </div>
                  <div style={{ fontSize: 12.5, color: 'var(--text-primary)', lineHeight: 1.55 }}>{c.text}</div>
                  {c.date && (
                    <div style={{ fontSize: 10.5, color: 'var(--text-muted)', marginTop: 4 }}>
                      {c.date.replace('T', ' ').replace('Z', '')}
                    </div>
                  )}

                  {replies.length > 0 && (
                    <div className="comment-replies">
                      {replies.map((r) => (
                        <div key={r.id} className="comment-reply-item">
                          <div className="change-meta" style={{ marginBottom: 2 }}>
                            <span style={{ fontSize: 11.5 }}>↳ {r.author}</span>
                            <button
                              className="small-btn"
                              style={{ height: 18, padding: '0 4px', border: 'none' }}
                              title="删除此回复"
                              onClick={(e) => {
                                e.stopPropagation();
                                void onDeleteComment(r.id);
                              }}
                            >
                              <Trash2 size={11} color="#9ca3af" />
                            </button>
                          </div>
                          <div style={{ fontSize: 12, color: 'var(--text-secondary)', lineHeight: 1.5 }}>{r.text}</div>
                        </div>
                      ))}
                    </div>
                  )}

                  {replyingToId === c.id && (
                    <div
                      className="comment-reply-box"
                      onClick={(e) => e.stopPropagation()}
                    >
                      <input
                        className="font-search-input"
                        placeholder={`以「${author}」身份回复…`}
                        value={replyDraft}
                        onChange={(e) => setReplyDraft(e.target.value)}
                        onKeyDown={(e) => {
                          if (e.nativeEvent.isComposing) return;
                          if (e.key === 'Enter') {
                            e.preventDefault();
                            void submitReply(c.id);
                          } else if (e.key === 'Escape') {
                            setReplyingToId(null);
                          }
                        }}
                      />
                      <button
                        className="small-btn"
                        disabled={!replyDraft.trim()}
                        style={{
                          background: replyDraft.trim() ? '#2563eb' : undefined,
                          color: replyDraft.trim() ? '#ffffff' : undefined,
                          borderColor: replyDraft.trim() ? '#2563eb' : undefined,
                        }}
                        onClick={() => void submitReply(c.id)}
                      >
                        回复
                      </button>
                    </div>
                  )}
                </div>
              ))
            )}
          </>
        )}

        {tab === 'revisions' && (
          <>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 6 }}>
              <span style={{ fontSize: 12, color: 'var(--text-muted)' }}>
                {revisions.length > 0 ? `待审阅修订共 ${revisions.length} 条` : '当前无修订红线'}
              </span>
              {revisions.length > 0 && (
                <div style={{ display: 'flex', gap: 4 }}>
                  <button
                    className="small-btn"
                    title="接受全部修订"
                    onClick={() => void onResolveAllRevisions('accept')}
                  >
                    <CheckCheck size={12} color="#059669" />
                    <span>全接</span>
                  </button>
                  <button
                    className="small-btn"
                    title="拒绝全部修订"
                    onClick={() => void onResolveAllRevisions('reject')}
                  >
                    <XCircle size={12} color="#dc2626" />
                    <span>全拒</span>
                  </button>
                </div>
              )}
            </div>

            {revisions.length === 0 ? (
              <div className="card" style={{ fontSize: 12, color: 'var(--text-muted)', lineHeight: 1.6 }}>
                当前文档中没有待处理的 Word 修订标记。开启顶部「修订模式」进行改稿，或打开他人带红线修订的 `.docx` 后，可在此逐条定位并选择接受或拒绝。
              </div>
            ) : (
              revisions.map((rev) => (
                <div
                  key={`${rev.partPath}-${rev.id}-${rev.type}`}
                  className="change-card"
                  onClick={() => onJumpToBlock(rev.targetParagraphId)}
                >
                  <div className="change-meta">
                    <span style={{ display: 'inline-flex', alignItems: 'center', gap: 5 }}>
                      <span className={rev.type === 'ins' ? 'pill-ok' : 'pill-warn'}>
                        {rev.type === 'ins' ? '新增' : '删除'}
                      </span>
                      <span>{rev.author || '审阅者'}</span>
                    </span>
                    <div style={{ display: 'inline-flex', gap: 4 }}>
                      <button
                        className="small-btn rev-accept-btn"
                        title="接受此条修订"
                        onClick={(e) => {
                          e.stopPropagation();
                          void onResolveRevision(rev.id, rev.partPath, 'accept');
                        }}
                      >
                        <Check size={12} />
                        <span>接受</span>
                      </button>
                      <button
                        className="small-btn rev-reject-btn"
                        title="拒绝此条修订"
                        onClick={(e) => {
                          e.stopPropagation();
                          void onResolveRevision(rev.id, rev.partPath, 'reject');
                        }}
                      >
                        <X size={12} />
                        <span>拒绝</span>
                      </button>
                    </div>
                  </div>
                  <div className={rev.type === 'ins' ? 'diff-after' : 'diff-before'}>
                    {rev.text || '（格式或空白修订）'}
                  </div>
                  {rev.date && (
                    <div style={{ fontSize: 10.5, color: 'var(--text-muted)', marginTop: 4 }}>
                      {rev.date.replace('T', ' ').replace('Z', '')}
                    </div>
                  )}
                </div>
              ))
            )}
          </>
        )}

        {tab === 'changes' && (
          <>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <span style={{ fontSize: 12, color: 'var(--text-muted)' }}>
                {changes.length > 0 ? `${changes.length} 处未保存的改动` : '暂无编辑差异'}
              </span>
              {changes.length > 0 && (
                <button className="small-btn" onClick={onResetAll}>
                  <RotateCcw size={12} />
                  <span>全部还原</span>
                </button>
              )}
            </div>

            {changes.length === 0 ? (
              <div className="card" style={{ fontSize: 12, color: 'var(--text-muted)', lineHeight: 1.6 }}>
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
