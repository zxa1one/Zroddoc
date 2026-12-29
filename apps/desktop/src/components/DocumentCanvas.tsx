import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { CopyPlus, Lock, MessageSquare, Trash2 } from 'lucide-react';
import type {
  DocBlock,
  DocxDocumentModel,
  EditOperation,
  ParagraphBlock,
  RunFormat,
  TableBlock,
} from '@intact-office/core';
import type { ParagraphDraft } from '../../electron/recovery.js';
import type { ActiveSelectionContext } from './FormatBar';

interface DocumentCanvasProps {
  document: DocxDocumentModel;
  zoom: number;
  pageView: boolean;
  trackChanges: boolean;
  author: string;
  searchQuery: string;
  caseSensitive: boolean;
  activeHighlightId: string | null;
  activeTargetId: string | null;
  pendingCursor: { targetId: string; offset: number } | null;
  onConsumePendingCursor: () => void;
  onActiveChange: (ctx: ActiveSelectionContext | null) => void;
  historyVersion: number;
  onRecoveryDraft: (draft: ParagraphDraft | null) => void;
  onRegisterCommitDraft: (fn: (() => Promise<void>) | null) => void;
  onZoomWheel: (nextZoom: number) => void;
  onOpenExternalUrl: (url: string) => void;
  onEdit: (op: EditOperation) => Promise<{ focusTargetId?: string; focusOffset?: number } | void>;
}

const PT_TO_PX = 96 / 72;

function buildFontStack(fmt: RunFormat): string {
  const parts: string[] = [];
  if (fmt.fontFamily) parts.push(`"${fmt.fontFamily}"`);
  if (fmt.eastAsiaFont && fmt.eastAsiaFont !== fmt.fontFamily) {
    parts.push(`"${fmt.eastAsiaFont}"`);
  }
  const lower = `${fmt.fontFamily ?? ''} ${fmt.eastAsiaFont ?? ''}`.toLowerCase();
  if (lower.includes('宋体') || lower.includes('simsun') || lower.includes('仿宋') || lower.includes('fangsong')) {
    parts.push('"Songti SC"', '"STSong"', 'serif');
  } else if (lower.includes('楷体') || lower.includes('kaiti')) {
    parts.push('"Kaiti SC"', '"STKaiti"', 'serif');
  } else if (lower.includes('times') || lower.includes('cambria') || lower.includes('georgia')) {
    parts.push('"Times New Roman"', '"Songti SC"', 'serif');
  } else if (lower.includes('consolas') || lower.includes('courier')) {
    parts.push('"SF Mono"', 'Menlo', 'monospace');
  } else {
    parts.push('-apple-system', '"PingFang SC"', '"Hiragino Sans GB"', '"Helvetica Neue"', 'sans-serif');
  }
  return parts.join(', ');
}

function runFormatToCss(fmt: RunFormat): React.CSSProperties {
  const deco: string[] = [];
  if (fmt.underline) deco.push('underline');
  if (fmt.strike) deco.push('line-through');

  return {
    fontFamily: buildFontStack(fmt),
    fontSize: fmt.fontSizePt ? `${Math.round(fmt.fontSizePt * PT_TO_PX * 10) / 10}px` : undefined,
    fontWeight: fmt.bold ? 700 : undefined,
    fontStyle: fmt.italic ? 'italic' : undefined,
    textDecoration: deco.length > 0 ? deco.join(' ') : undefined,
    color: fmt.color,
    backgroundColor: fmt.highlight,
    verticalAlign: fmt.superscript ? 'super' : fmt.subscript ? 'sub' : undefined,
  };
}

function paragraphStyleToCss(p: ParagraphBlock): React.CSSProperties {
  const baseFmt = runFormatToCss(p.defaultFormat);
  return {
    ...baseFmt,
    textAlign: p.align ?? 'left',
    textIndent: p.indentFirstLinePt ? `${p.indentFirstLinePt * PT_TO_PX}px` : undefined,
    paddingLeft: p.indentLeftPt ? `${p.indentLeftPt * PT_TO_PX}px` : undefined,
    marginTop: p.spaceBeforePt ? `${p.spaceBeforePt * PT_TO_PX}px` : undefined,
    marginBottom: p.spaceAfterPt !== undefined ? `${p.spaceAfterPt * PT_TO_PX}px` : '8px',
    lineHeight: p.lineHeight ?? 1.5,
  };
}

function highlightQueryMatches(text: string, query: string, caseSensitive: boolean): React.ReactNode {
  if (!query) return text;
  const escaped = query.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const re = new RegExp(`(${escaped})`, caseSensitive ? 'g' : 'gi');
  const parts = text.split(re);
  if (parts.length <= 1) return text;
  return parts.map((part, idx) =>
    idx % 2 === 1 ? (
      <mark key={idx} style={{ background: '#fde047', color: '#111827', borderRadius: 2, padding: '0 1px' }}>
        {part}
      </mark>
    ) : (
      <React.Fragment key={idx}>{part}</React.Fragment>
    ),
  );
}

interface EditableParagraphProps {
  p: ParagraphBlock;
  media: DocxDocumentModel['media'];
  isEditing: boolean;
  isHighlighted: boolean;
  inTableCell?: boolean;
  isHeaderFooter?: boolean;
  tableId?: string;
  rowIndex?: number;
  colIndex?: number;
  canDeleteRow?: boolean;
  trackChanges: boolean;
  author: string;
  searchQuery: string;
  caseSensitive: boolean;
  selectedImageKey: string | null;
  pendingCursorOffset: number | null;
  onConsumePendingCursor: () => void;
  onSelectImage: (key: string | null) => void;
  onActivate: (ctx: ActiveSelectionContext) => void;
  onDeactivate: () => void;
  onMoveFocus: (dir: 'prev' | 'next', fromId: string) => void;
  onTableTab: (tableId: string, rowIndex: number, colIndex: number, shift: boolean) => void;
  onSelectionRangeChange: (range: { start: number; end: number } | undefined) => void;
  historyVersion: number;
  onRecoveryDraft: (draft: ParagraphDraft | null) => void;
  onRegisterCommitDraft: (fn: (() => Promise<void>) | null) => void;
  onOpenExternalUrl: (url: string) => void;
  onEdit: (op: EditOperation) => Promise<{ focusTargetId?: string; focusOffset?: number } | void>;
}

const EditableParagraph: React.FC<EditableParagraphProps> = ({
  p,
  media,
  isEditing,
  isHighlighted,
  inTableCell = false,
  isHeaderFooter = false,
  tableId,
  rowIndex,
  colIndex,
  canDeleteRow,
  trackChanges,
  author,
  searchQuery,
  caseSensitive,
  selectedImageKey,
  pendingCursorOffset,
  onConsumePendingCursor,
  onSelectImage,
  onActivate,
  onDeactivate,
  onMoveFocus,
  onTableTab,
  onSelectionRangeChange,
  historyVersion,
  onRecoveryDraft,
  onRegisterCommitDraft,
  onOpenExternalUrl,
  onEdit,
}) => {
  const [draft, setDraft] = useState(p.plainText);
  const draftRef = useRef(draft);
  draftRef.current = draft;
  const textareaRef = useRef<HTMLTextAreaElement>(null);

  // Undo can commit and revert an in-progress draft in a single IPC call,
  // leaving plainText unchanged while the textarea still contains the draft.
  React.useLayoutEffect(() => {
    if (isEditing) setDraft(p.plainText);
  }, [p.plainText, isEditing, historyVersion]);

  useEffect(() => {
    if (isEditing && textareaRef.current) {
      const ta = textareaRef.current;
      if (document.activeElement !== ta) ta.focus();
      if (pendingCursorOffset !== null) {
        const clamped = Math.max(0, Math.min(ta.value.length, pendingCursorOffset));
        ta.setSelectionRange(clamped, clamped);
        onConsumePendingCursor();
      }
      ta.style.height = '0px';
      ta.style.height = `${Math.max(20, ta.scrollHeight)}px`;
    }
  }, [isEditing, draft, pendingCursorOffset, onConsumePendingCursor]);

  const commitTextOnly = useCallback(async () => {
    const latest = draftRef.current;
    if (latest !== p.plainText) {
      await onEdit({
        type: 'editParagraphText',
        targetId: p.id,
        newText: latest,
        trackChanges,
        author,
      });
    }
  }, [author, onEdit, p.id, p.plainText, trackChanges]);

  useEffect(() => {
    if (!isEditing) return;
    onRegisterCommitDraft(commitTextOnly);
    return () => onRegisterCommitDraft(null);
  }, [commitTextOnly, isEditing, onRegisterCommitDraft]);

  const commitAndExit = async () => {
    await commitTextOnly();
    onDeactivate();
  };

  const syncSelection = () => {
    const ta = textareaRef.current;
    if (!ta) return;
    if (ta.selectionStart !== ta.selectionEnd) {
      onSelectionRangeChange({ start: ta.selectionStart, end: ta.selectionEnd });
    } else {
      onSelectionRangeChange(undefined);
    }
  };

  const pStyle = paragraphStyleToCss(p);
  const nonTextVisualSegments = p.segments.filter((s) => s.kind === 'image' || (s.kind === 'protected' && s.category === 'equation'));
  const hasComment = Boolean(p.commentIds && p.commentIds.length > 0);

  const renderImageSegment = (
    seg: Extract<ParagraphBlock['segments'][number], { kind: 'image' }>,
    idx: number,
  ) => {
    const asset = seg.mediaPath ? media[seg.mediaPath] : undefined;
    const imgKey = `${p.id}::${seg.relId}`;
    const isImgSelected = selectedImageKey === imgKey;
    const curW = seg.widthPx ?? 320;
    const curH = seg.heightPx ?? Math.round(curW * 0.6);
    const ratio = curW > 0 ? curH / curW : 0.6;

    if (!asset) {
      return (
        <span key={idx} className="protected-chip">
          <Lock size={11} />
          <span>图片: {seg.alt ?? seg.relId}</span>
        </span>
      );
    }

    return (
      <span
        key={idx}
        className={`doc-image-box ${isImgSelected ? 'selected' : ''}`}
        onClick={(e) => {
          e.stopPropagation();
          onSelectImage(isImgSelected ? null : imgKey);
        }}
      >
        <img
          src={asset.dataUrl}
          alt={seg.alt ?? 'Embedded image'}
          className="doc-inline-image"
          style={{ width: `${Math.min(curW, 640)}px` }}
        />
        {isImgSelected && (
          <span
            className="image-mini-controls"
            onClick={(e) => e.stopPropagation()}
            onMouseDown={(e) => e.preventDefault()}
          >
            {[200, 320, 440, 560].map((w) => (
              <button
                key={w}
                onClick={() =>
                  void onEdit({
                    type: 'resizeImage',
                    targetId: p.id,
                    relId: seg.relId,
                    widthPx: w,
                    heightPx: Math.max(16, Math.round(w * ratio)),
                  })
                }
              >
                {w}px
              </button>
            ))}
            <button
              onClick={() =>
                void onEdit({
                  type: 'formatParagraphLayout',
                  targetId: p.id,
                  layout: { align: 'center' },
                })
              }
            >
              居中
            </button>
            <button
              className="danger"
              onClick={() => {
                onSelectImage(null);
                void onEdit({ type: 'deleteImage', targetId: p.id, relId: seg.relId });
              }}
            >
              删图
            </button>
          </span>
        )}
      </span>
    );
  };

  return (
    <div
      id={`block-${p.id}`}
      className={`doc-paragraph-wrap ${isEditing ? 'editing' : ''} ${isHighlighted ? 'highlighted' : ''} ${hasComment ? 'has-comment' : ''}`}
      onClick={(e) => {
        e.stopPropagation();
        onSelectImage(null);
        if (!isEditing) {
          onActivate({
            paragraph: p,
            inTableCell,
            isHeaderFooter,
            tableId,
            rowIndex,
            colIndex,
            canDeleteRow,
          });
        }
      }}
    >
      {hasComment && (
        <span className="comment-margin-badge" title={`本段有 ${p.commentIds!.length} 条 Word 批注`}>
          <MessageSquare size={11} />
        </span>
      )}

      {isEditing ? (
        <>
          <textarea
            ref={textareaRef}
            rows={1}
            className="inline-textarea"
            style={{
              ...pStyle,
              marginTop: 0,
              marginBottom: 0,
              textIndent: 0,
              paddingLeft: 0,
            }}
            value={draft}
            onChange={(e) => {
              const newText = e.currentTarget.value;
              draftRef.current = newText;
              setDraft(newText);
              onRecoveryDraft(newText === p.plainText ? null : {
                type: 'editParagraphText', targetId: p.id, newText, trackChanges, author,
              });
            }}
            onSelect={syncSelection}
            onKeyUp={syncSelection}
            onMouseUp={syncSelection}
            onBlur={(e) => {
              const nextEl = e.relatedTarget as HTMLElement | null;
              if (nextEl?.closest('[data-format-bar="true"]')) {
                void commitTextOnly();
                return;
              }
              void commitAndExit();
            }}
            onKeyDown={(e) => {
              const ta = textareaRef.current;
              if (e.key === 'Escape') {
                e.preventDefault();
                draftRef.current = p.plainText;
                onRecoveryDraft(null);
                setDraft(p.plainText);
                onDeactivate();
                return;
              }
              if ((e.metaKey || e.ctrlKey) && e.key === 'Enter') {
                e.preventDefault();
                void commitAndExit();
                return;
              }
              // True Word Enter = split paragraph (Shift+Enter inserts line break)
              if (e.key === 'Enter' && !e.shiftKey && !e.nativeEvent.isComposing && !isHeaderFooter) {
                e.preventDefault();
                const offset = ta ? ta.selectionStart : draftRef.current.length;
                void commitTextOnly().then(() =>
                  onEdit({ type: 'splitParagraph', targetId: p.id, offset }),
                );
                return;
              }
              // Backspace at very start of paragraph = merge into previous paragraph!
              if (
                e.key === 'Backspace' &&
                !isHeaderFooter &&
                ta &&
                ta.selectionStart === 0 &&
                ta.selectionEnd === 0
              ) {
                e.preventDefault();
                void commitTextOnly().then(() =>
                  onEdit({ type: 'mergeParagraphWithPrevious', targetId: p.id }),
                );
                return;
              }
              // Tab / Shift+Tab inside table cell = navigate cells (auto-clones row on last cell!)
              if (e.key === 'Tab' && inTableCell && tableId !== undefined && rowIndex !== undefined && colIndex !== undefined) {
                e.preventDefault();
                void commitTextOnly().then(() => onTableTab(tableId, rowIndex, colIndex, e.shiftKey));
                return;
              }
              // ArrowUp at offset 0 -> move to previous paragraph
              if (e.key === 'ArrowUp' && !e.shiftKey && ta && ta.selectionStart === 0) {
                e.preventDefault();
                void commitTextOnly().then(() => onMoveFocus('prev', p.id));
                return;
              }
              // ArrowDown at end -> move to next paragraph
              if (e.key === 'ArrowDown' && !e.shiftKey && ta && ta.selectionStart === ta.value.length) {
                e.preventDefault();
                void commitTextOnly().then(() => onMoveFocus('next', p.id));
                return;
              }
              // Cmd+B / Cmd+I / Cmd+U inline formatting
              if ((e.metaKey || e.ctrlKey) && ['b', 'i', 'u'].includes(e.key.toLowerCase())) {
                e.preventDefault();
                const range =
                  ta && ta.selectionStart !== ta.selectionEnd
                    ? { start: ta.selectionStart, end: ta.selectionEnd }
                    : undefined;
                const key = e.key.toLowerCase();
                const firstFmt = p.segments.find((s) => s.kind === 'text')?.format ?? p.defaultFormat;
                const format =
                  key === 'b'
                    ? { bold: !firstFmt.bold }
                    : key === 'i'
                      ? { italic: !firstFmt.italic }
                      : { underline: !firstFmt.underline };
                void commitTextOnly().then(() =>
                  onEdit({ type: 'formatParagraph', targetId: p.id, format, range }),
                );
              }
            }}
          />

          {/* Keep images & OMML math visibly rendered right below the cursor while editing */}
          {nonTextVisualSegments.length > 0 && (
            <div className="editing-preserved-strip">
              {nonTextVisualSegments.map((seg, idx) =>
                seg.kind === 'image' ? (
                  renderImageSegment(seg, idx)
                ) : seg.kind === 'protected' && seg.mathHtml ? (
                  <span
                    key={idx}
                    className="omml-locked-box"
                    title="受保护微软 OMML 数学公式（原 XML 锁定不变）"
                    dangerouslySetInnerHTML={{ __html: seg.mathHtml }}
                  />
                ) : null,
              )}
            </div>
          )}

          {p.hasProtectedNodes && (
            <div className="inline-protected-hint">
              <Lock size={11} />
              <span>受保护微软节点已锁定，修改文字绝不破坏原公式/图片/域代码</span>
            </div>
          )}
        </>
      ) : (
        <p className="doc-paragraph" style={pStyle}>
          {p.listMarker && <span className="list-marker">{p.listMarker} </span>}
          {p.segments.length === 0 ? (
            <span style={{ opacity: 0.22, fontSize: 12 }}>（空段落，点击输入）</span>
          ) : (
            p.segments.map((seg, idx) => {
              if (seg.kind === 'text') {
                const css = runFormatToCss(seg.format);
                const content = highlightQueryMatches(seg.text, searchQuery, caseSensitive);
                if (seg.trackChange?.type === 'del') {
                  return (
                    <del
                      key={idx}
                      className="seg-del"
                      style={css}
                      title={`删除修订 · ${seg.trackChange.author ?? '未知作者'} ${seg.trackChange.date ?? ''}`}
                    >
                      {content}
                    </del>
                  );
                }
                if (seg.trackChange?.type === 'ins') {
                  return (
                    <ins
                      key={idx}
                      className="seg-ins"
                      style={css}
                      title={`新增修订 · ${seg.trackChange.author ?? '未知作者'} ${seg.trackChange.date ?? ''}`}
                    >
                      {content}
                    </ins>
                  );
                }
                if (seg.hyperlink) {
                  return (
                    <span
                      key={idx}
                      style={{
                        ...css,
                        color: '#2563eb',
                        textDecoration: 'underline',
                        cursor: 'pointer',
                      }}
                      title={`⌘ + 点击打开链接：${seg.hyperlink}`}
                      onClick={(e) => {
                        if (e.metaKey || e.ctrlKey) {
                          e.stopPropagation();
                          onOpenExternalUrl(seg.hyperlink!);
                        }
                      }}
                    >
                      {content}
                    </span>
                  );
                }
                return (
                  <span key={idx} style={css}>
                    {content}
                  </span>
                );
              }
              if (seg.kind === 'image') {
                return renderImageSegment(seg, idx);
              }
              if (seg.kind === 'protected') {
                if (seg.category === 'equation' && seg.mathHtml) {
                  return (
                    <span
                      key={idx}
                      className="omml-locked-box"
                      title="微软 OMML 数学公式 · 原 XML 锁定 0 破坏"
                      dangerouslySetInnerHTML={{ __html: seg.mathHtml }}
                    />
                  );
                }
                if (seg.category === 'footnote') {
                  return (
                    <sup
                      key={idx}
                      className="footnote-ref-chip"
                      title={seg.detail ?? seg.label}
                    >
                      {seg.label}
                    </sup>
                  );
                }
                return (
                  <span key={idx} className="protected-chip" title={seg.detail ?? '受保护微软节点，保存时一字节不动'}>
                    <Lock size={11} />
                    <span>{seg.label}</span>
                  </span>
                );
              }
              if (seg.kind === 'break') {
                if (seg.breakType === 'page') {
                  return <span key={idx} className="page-break-line">分页符</span>;
                }
                if (seg.breakType === 'tab') {
                  return <span key={idx}>&emsp;&emsp;</span>;
                }
                return <br key={idx} />;
              }
              return null;
            })
          )}
        </p>
      )}
    </div>
  );
};

function hasExplicitPageBreak(block: DocBlock): boolean {
  if (block.type !== 'paragraph') return false;
  if (block.pageBreakBefore) return true;
  return block.segments.some((s) => s.kind === 'break' && s.breakType === 'page');
}

export const DocumentCanvas: React.FC<DocumentCanvasProps> = ({
  document,
  zoom,
  pageView,
  trackChanges,
  author,
  searchQuery,
  caseSensitive,
  activeHighlightId,
  activeTargetId,
  pendingCursor,
  onConsumePendingCursor,
  onActiveChange,
  historyVersion,
  onRecoveryDraft,
  onRegisterCommitDraft,
  onZoomWheel,
  onOpenExternalUrl,
  onEdit,
}) => {
  const [expandHeaders, setExpandHeaders] = useState(false);
  const [expandFooters, setExpandFooters] = useState(false);
  const [selectedImageKey, setSelectedImageKey] = useState<string | null>(null);
  const viewportRef = useRef<HTMLElement>(null);
  const activeCtxRef = useRef<ActiveSelectionContext | null>(null);
  const zoomRef = useRef(zoom);
  zoomRef.current = zoom;

  // Support macOS trackpad pinch-to-zoom (Ctrl + wheel in Chromium)
  useEffect(() => {
    const el = viewportRef.current;
    if (!el) return;
    const onWheel = (e: WheelEvent) => {
      if (!e.ctrlKey && !e.metaKey) return;
      e.preventDefault();
      const factor = -e.deltaY * 0.006;
      const next = Math.max(0.6, Math.min(1.8, Math.round((zoomRef.current + factor) * 100) / 100));
      onZoomWheel(next);
    };
    el.addEventListener('wheel', onWheel, { passive: false });
    return () => el.removeEventListener('wheel', onWheel);
  }, [onZoomWheel]);

  // Flat ordered index of all editable paragraphs for ArrowUp / ArrowDown navigation
  const orderedParagraphContexts = useMemo<ActiveSelectionContext[]>(() => {
    const list: ActiveSelectionContext[] = [];
    for (const b of document.blocks) {
      if (b.type === 'paragraph') {
        list.push({ paragraph: b, inTableCell: false, isHeaderFooter: false });
      } else {
        for (const row of b.rows) {
          const canDel = b.rows.length > 1 && !row.hasVerticalMerge;
          for (let cIdx = 0; cIdx < row.cells.length; cIdx++) {
            const cell = row.cells[cIdx];
            if (cell.vMergedContinuation) continue;
            for (const cp of cell.paragraphs) {
              list.push({
                paragraph: cp,
                inTableCell: true,
                isHeaderFooter: false,
                tableId: b.id,
                rowIndex: row.rowIndex,
                colIndex: cIdx,
                canDeleteRow: canDel,
              });
            }
          }
        }
      }
    }
    return list;
  }, [document.blocks]);

  const handleActivate = useCallback(
    (ctx: ActiveSelectionContext) => {
      activeCtxRef.current = ctx;
      onActiveChange(ctx);
    },
    [onActiveChange],
  );

  const handleDeactivate = useCallback(() => {
    activeCtxRef.current = null;
    setSelectedImageKey(null);
    onActiveChange(null);
  }, [onActiveChange]);

  const handleMoveFocus = useCallback(
    (dir: 'prev' | 'next', fromId: string) => {
      const idx = orderedParagraphContexts.findIndex((c) => c.paragraph.id === fromId);
      if (idx === -1) return;
      const target = orderedParagraphContexts[dir === 'prev' ? idx - 1 : idx + 1];
      if (target) handleActivate(target);
    },
    [handleActivate, orderedParagraphContexts],
  );

  const handleTableTab = useCallback(
    async (tableId: string, rowIndex: number, colIndex: number, shift: boolean) => {
      const tbl = document.blocks.find((b) => b.type === 'table' && b.id === tableId);
      if (!tbl || tbl.type !== 'table') return;
      const coords: Array<{ r: number; c: number; p: ParagraphBlock }> = [];
      for (const r of tbl.rows) {
        for (let ci = 0; ci < r.cells.length; ci++) {
          const cell = r.cells[ci];
          if (cell.vMergedContinuation || cell.paragraphs.length === 0) continue;
          coords.push({ r: r.rowIndex, c: ci, p: cell.paragraphs[0] });
        }
      }
      const curIdx = coords.findIndex((x) => x.r === rowIndex && x.c === colIndex);
      if (curIdx === -1) return;

      const nextIdx = shift ? curIdx - 1 : curIdx + 1;
      if (nextIdx >= 0 && nextIdx < coords.length) {
        const dest = coords[nextIdx];
        const rowModel = tbl.rows[dest.r];
        handleActivate({
          paragraph: dest.p,
          inTableCell: true,
          isHeaderFooter: false,
          tableId,
          rowIndex: dest.r,
          colIndex: dest.c,
          canDeleteRow: tbl.rows.length > 1 && !rowModel.hasVerticalMerge,
        });
      } else if (!shift && curIdx === coords.length - 1) {
        // Tab at very last cell clones a new row just like Microsoft Word!
        await onEdit({ type: 'cloneTableRow', tableId, afterRowIndex: rowIndex });
      }
    },
    [document.blocks, handleActivate, onEdit],
  );

  const handleSelectionRangeChange = useCallback(
    (range: { start: number; end: number } | undefined) => {
      if (!activeCtxRef.current) return;
      const updated = { ...activeCtxRef.current, selectionRange: range };
      activeCtxRef.current = updated;
      onActiveChange(updated);
    },
    [onActiveChange],
  );

  const visibleHeaders = expandHeaders ? document.headers : document.headers.slice(0, 1);
  const visibleFooters = expandFooters ? document.footers : document.footers.slice(0, 1);

  const paperWidthPx = Math.round(document.pageSetup.widthPt * PT_TO_PX);
  const paperHeightPx = Math.round(document.pageSetup.heightPt * PT_TO_PX);
  const padTop = Math.max(32, Math.round(document.pageSetup.marginTopPt * PT_TO_PX * 0.72));
  const padBottom = Math.max(36, Math.round(document.pageSetup.marginBottomPt * PT_TO_PX * 0.72));
  const padLeft = Math.max(36, Math.round(document.pageSetup.marginLeftPt * PT_TO_PX * 0.8));
  const padRight = Math.max(36, Math.round(document.pageSetup.marginRightPt * PT_TO_PX * 0.8));

  // Split blocks into visual A4 pages when in Paged View mode
  const blockPages = useMemo<DocBlock[][]>(() => {
    if (!pageView) return [document.blocks];
    const pages: DocBlock[][] = [[]];
    let estimatedPx = 0;
    const usablePagePx = Math.max(600, paperHeightPx - padTop - padBottom - 40);

    for (const b of document.blocks) {
      if (hasExplicitPageBreak(b) && pages[pages.length - 1].length > 0) {
        pages.push([]);
        estimatedPx = 0;
      }

      const estHeight =
        b.type === 'paragraph'
          ? Math.max(26, Math.ceil((b.plainText.length || 1) / 42) * 26 + 10)
          : Math.max(60, b.rows.length * 38 + 20);

      if (estimatedPx + estHeight > usablePagePx && pages[pages.length - 1].length > 0) {
        pages.push([]);
        estimatedPx = 0;
      }
      pages[pages.length - 1].push(b);
      estimatedPx += estHeight;
    }
    return pages;
  }, [document.blocks, padBottom, padTop, pageView, paperHeightPx]);

  const renderTable = (tbl: TableBlock) => {
    const b = tbl.borders;
    const tableStyle: React.CSSProperties = b
      ? {
          borderTop: b.top,
          borderBottom: b.bottom,
          borderLeft: b.left,
          borderRight: b.right,
        }
      : {};

    return (
      <div key={tbl.id} id={`block-${tbl.id}`} className="doc-table-wrap">
        <table className="doc-table" style={tableStyle}>
          <tbody>
            {tbl.rows.map((row, rIdx) => {
              const canDeleteRow = tbl.rows.length > 1 && !row.hasVerticalMerge;
              const isFirstRow = rIdx === 0;
              const isLastRow = rIdx === tbl.rows.length - 1;
              return (
                <tr key={row.id}>
                  {row.cells.map((cell, cIdx) => {
                    if (cell.vMergedContinuation) return null;
                    const isFirstCol = cIdx === 0;
                    const isLastCol = cIdx === row.cells.length - 1;
                    const cb = cell.cellBorders;

                    const borderTop = cb?.top ?? (isFirstRow ? b?.top : b?.insideH) ?? `1px solid ${cell.borderColor ?? tbl.borderColor ?? '#cbd5e1'}`;
                    const borderBottom = cb?.bottom ?? (isLastRow ? b?.bottom : b?.insideH) ?? `1px solid ${cell.borderColor ?? tbl.borderColor ?? '#cbd5e1'}`;
                    const borderLeft = cb?.left ?? (isFirstCol ? b?.left : b?.insideV) ?? `1px solid ${cell.borderColor ?? tbl.borderColor ?? '#cbd5e1'}`;
                    const borderRight = cb?.right ?? (isLastCol ? b?.right : b?.insideV) ?? `1px solid ${cell.borderColor ?? tbl.borderColor ?? '#cbd5e1'}`;

                    return (
                      <td
                        key={cell.id}
                        colSpan={cell.colSpan}
                        rowSpan={cell.rowSpan}
                        style={{
                          backgroundColor: cell.shadingColor,
                          borderTop,
                          borderBottom,
                          borderLeft,
                          borderRight,
                          verticalAlign: cell.verticalAlign === 'center' ? 'middle' : cell.verticalAlign,
                          minWidth: cell.widthPt ? `${Math.min(cell.widthPt * PT_TO_PX, 280)}px` : undefined,
                        }}
                      >
                        {cell.paragraphs.map((cp) => (
                          <EditableParagraph
                            key={cp.id}
                            p={cp}
                            media={document.media}
                            isEditing={activeTargetId === cp.id}
                            isHighlighted={activeHighlightId === cp.id}
                            inTableCell
                            tableId={tbl.id}
                            rowIndex={row.rowIndex}
                            colIndex={cIdx}
                            canDeleteRow={canDeleteRow}
                            trackChanges={trackChanges}
                            author={author}
                            searchQuery={searchQuery}
                            caseSensitive={caseSensitive}
                            selectedImageKey={selectedImageKey}
                            pendingCursorOffset={pendingCursor?.targetId === cp.id ? pendingCursor.offset : null}
                            onConsumePendingCursor={onConsumePendingCursor}
                            onSelectImage={setSelectedImageKey}
                            onActivate={handleActivate}
                            onDeactivate={handleDeactivate}
                            onMoveFocus={handleMoveFocus}
                            onTableTab={handleTableTab}
                            onSelectionRangeChange={handleSelectionRangeChange}
                            historyVersion={historyVersion}
                            onRecoveryDraft={onRecoveryDraft}
                            onRegisterCommitDraft={onRegisterCommitDraft}
                            onOpenExternalUrl={onOpenExternalUrl}
                            onEdit={onEdit}
                          />
                        ))}
                      </td>
                    );
                  })}
                  <td className="row-actions-cell">
                    <div className="row-actions">
                      <button
                        className="row-action-btn"
                        title="在下方克隆一行（100% 保留原列宽、边框与样式）"
                        onClick={() =>
                          void onEdit({
                            type: 'cloneTableRow',
                            tableId: tbl.id,
                            afterRowIndex: row.rowIndex,
                          })
                        }
                      >
                        <CopyPlus size={12} />
                      </button>
                      {canDeleteRow && (
                        <button
                          className="row-action-btn danger"
                          title="删除本行"
                          onClick={() =>
                            void onEdit({
                              type: 'deleteTableRow',
                              tableId: tbl.id,
                              rowIndex: row.rowIndex,
                            })
                          }
                        >
                          <Trash2 size={12} />
                        </button>
                      )}
                    </div>
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
    );
  };

  return (
    <main ref={viewportRef} className="canvas-viewport" onClick={handleDeactivate}>
      <div
        className="paper-wrapper"
        style={{
          transform: zoom === 1 ? undefined : `scale(${zoom})`,
          marginBottom: zoom > 1 ? `${(zoom - 1) * 900}px` : undefined,
        }}
      >
        {blockPages.map((pageBlocks, pageIdx) => (
          <article
            key={pageIdx}
            className={`paper-sheet ${pageView ? 'paged-sheet' : ''}`}
            style={{
              width: `${paperWidthPx}px`,
              minHeight: pageView ? `${paperHeightPx}px` : '920px',
              padding: `${padTop}px ${padRight}px ${padBottom}px ${padLeft}px`,
            }}
          >
            {pageIdx === 0 && document.headers.length > 0 && (
              <div className="hf-band">
                <div className="hf-tag" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                  <span>页眉 · 可点击无损修改{document.headers.length > 1 ? `（共 ${document.headers.length} 节）` : ''}</span>
                  {document.headers.length > 1 && (
                    <button
                      className="small-btn"
                      style={{ height: 20, fontSize: 10.5, padding: '0 6px' }}
                      onClick={(e) => {
                        e.stopPropagation();
                        setExpandHeaders((v) => !v);
                      }}
                    >
                      {expandHeaders ? '收起其余分节' : `展开其余 ${document.headers.length - 1} 个分节页眉`}
                    </button>
                  )}
                </div>
                {visibleHeaders.map((hf) =>
                  hf.paragraphs.map((hp) => (
                    <EditableParagraph
                      key={hp.id}
                      p={hp}
                      media={document.media}
                      isEditing={activeTargetId === hp.id}
                      isHighlighted={activeHighlightId === hp.id}
                      isHeaderFooter
                      trackChanges={trackChanges}
                      author={author}
                      searchQuery={searchQuery}
                      caseSensitive={caseSensitive}
                      selectedImageKey={selectedImageKey}
                      pendingCursorOffset={pendingCursor?.targetId === hp.id ? pendingCursor.offset : null}
                      onConsumePendingCursor={onConsumePendingCursor}
                      onSelectImage={setSelectedImageKey}
                      onActivate={handleActivate}
                      onDeactivate={handleDeactivate}
                      onMoveFocus={handleMoveFocus}
                      onTableTab={handleTableTab}
                      onSelectionRangeChange={handleSelectionRangeChange}
                      historyVersion={historyVersion}
                      onRecoveryDraft={onRecoveryDraft}
                      onRegisterCommitDraft={onRegisterCommitDraft}
                      onOpenExternalUrl={onOpenExternalUrl}
                      onEdit={onEdit}
                    />
                  )),
                )}
              </div>
            )}

            <div className="paper-body-content">
              {pageBlocks.map((block) =>
                block.type === 'paragraph' ? (
                  <EditableParagraph
                    key={block.id}
                    p={block}
                    media={document.media}
                    isEditing={activeTargetId === block.id}
                    isHighlighted={activeHighlightId === block.id}
                    trackChanges={trackChanges}
                    author={author}
                    searchQuery={searchQuery}
                    caseSensitive={caseSensitive}
                    selectedImageKey={selectedImageKey}
                    pendingCursorOffset={pendingCursor?.targetId === block.id ? pendingCursor.offset : null}
                    onConsumePendingCursor={onConsumePendingCursor}
                    onSelectImage={setSelectedImageKey}
                    onActivate={handleActivate}
                    onDeactivate={handleDeactivate}
                    onMoveFocus={handleMoveFocus}
                    onTableTab={handleTableTab}
                    onSelectionRangeChange={handleSelectionRangeChange}
                    historyVersion={historyVersion}
                    onRecoveryDraft={onRecoveryDraft}
                    onRegisterCommitDraft={onRegisterCommitDraft}
                    onOpenExternalUrl={onOpenExternalUrl}
                    onEdit={onEdit}
                  />
                ) : (
                  renderTable(block)
                ),
              )}
            </div>

            {pageIdx === blockPages.length - 1 && document.footers.length > 0 && (
              <div className="hf-band footer">
                <div className="hf-tag" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                  <span>页脚 · 可点击无损修改{document.footers.length > 1 ? `（共 ${document.footers.length} 节）` : ''}</span>
                  {document.footers.length > 1 && (
                    <button
                      className="small-btn"
                      style={{ height: 20, fontSize: 10.5, padding: '0 6px' }}
                      onClick={(e) => {
                        e.stopPropagation();
                        setExpandFooters((v) => !v);
                      }}
                    >
                      {expandFooters ? '收起其余分节' : `展开其余 ${document.footers.length - 1} 个分节页脚`}
                    </button>
                  )}
                </div>
                {visibleFooters.map((hf) =>
                  hf.paragraphs.map((fp) => (
                    <EditableParagraph
                      key={fp.id}
                      p={fp}
                      media={document.media}
                      isEditing={activeTargetId === fp.id}
                      isHighlighted={activeHighlightId === fp.id}
                      isHeaderFooter
                      trackChanges={trackChanges}
                      author={author}
                      searchQuery={searchQuery}
                      caseSensitive={caseSensitive}
                      selectedImageKey={selectedImageKey}
                      pendingCursorOffset={pendingCursor?.targetId === fp.id ? pendingCursor.offset : null}
                      onConsumePendingCursor={onConsumePendingCursor}
                      onSelectImage={setSelectedImageKey}
                      onActivate={handleActivate}
                      onDeactivate={handleDeactivate}
                      onMoveFocus={handleMoveFocus}
                      onTableTab={handleTableTab}
                      onSelectionRangeChange={handleSelectionRangeChange}
                      historyVersion={historyVersion}
                      onRecoveryDraft={onRecoveryDraft}
                      onRegisterCommitDraft={onRegisterCommitDraft}
                      onOpenExternalUrl={onOpenExternalUrl}
                      onEdit={onEdit}
                    />
                  )),
                )}
              </div>
            )}

            {pageView && (
              <div className="page-number-badge">
                第 {pageIdx + 1} / {blockPages.length} 页
              </div>
            )}
          </article>
        ))}
      </div>
    </main>
  );
};
