import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { CopyPlus, Lock, MessageSquare, Trash2 } from 'lucide-react';
import {
  formatPageNumberValue,
  type DocxDocumentModel,
  type EditOperation,
  type PageSetup,
  type ParagraphBlock,
  type TableBlock,
} from '@intact-office/core';
import type { ParagraphDraft } from '../../electron/recovery.js';
import { PageRuler, ptToCm } from './PageRuler';
import {
  resolveOrderedMultiSelection,
  type MultiParagraphSelection,
} from './multiSelection';
import { hasRichFormatting, parseHtmlToRichParagraphs } from './richPaste';
import {
  COLUMN_GAP,
  measureSectionPages,
  pageGeometry,
  resolveTableColumnWidths,
  rowGroups,
  sectionFlows,
  type Fragment,
  type MeasuredPage,
} from './pagination';
import {
  PT_TO_PX,
  ensureTrailingSentinel,
  extractPlainText,
  getFormatAtSelection,
  getSelectionOffsets,
  insertLineBreakAtSelection,
  insertPlainTextAtSelection,
  insertTabAtSelection,
  isCaretOnBoundaryLine,
  paragraphStyleToCss,
  renderRichParagraphInto,
  runFormatToCss,
  setSelectionOffsets,
  stepOverAdjacentProtected,
} from './richText';
import type { ActiveSelectionContext } from './FormatBar';

interface DocumentCanvasProps {
  document: DocxDocumentModel;
  zoom: number;
  pageView: boolean;
  showRuler: boolean;
  showFormattingMarks?: boolean;
  readOnly?: boolean;
  multiSelection: MultiParagraphSelection | null;
  onMultiSelectionChange: (sel: MultiParagraphSelection | null) => void;
  formatPainterActive: boolean;
  onApplyFormatPainter: (targetId: string, range?: { start: number; end: number }) => Promise<void>;
  onPageCount: (count: number) => void;
  onHeadingPageHints?: (hints: Record<string, number>) => void;
  trackChanges: boolean;
  author: string;
  searchQuery: string;
  caseSensitive: boolean;
  activeHighlightId: string | null;
  activeSelection: ActiveSelectionContext | null;
  activeTargetId: string | null;
  pendingCursor: { targetId: string; offset: number } | null;
  onConsumePendingCursor: () => void;
  onActiveChange: (ctx: ActiveSelectionContext | null) => void;
  onSelectionChange: (
    targetId: string,
    range: { start: number; end: number } | undefined,
    caretOffset?: number,
  ) => void;
  historyVersion: number;
  onRecoveryDraft: (draft: ParagraphDraft | null) => void;
  onRegisterCommitDraft: (fn: (() => Promise<void>) | null) => void;
  onZoomWheel: (nextZoom: number) => void;
  onOpenExternalUrl: (url: string) => void;
  onJumpToBookmark?: (bookmarkName: string) => void;
  onEdit: (op: EditOperation) => Promise<{ focusTargetId?: string; focusOffset?: number } | void>;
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
  omitId?: boolean;
  fragmentStart?: number;
  multiSelRange?: { start: number; end: number };
  livePageNumber?: string;
  liveTotalPages?: string;
  editorHeight?: number;
  initialOffset?: number;
  media: DocxDocumentModel['media'];
  isEditing: boolean;
  isHighlighted: boolean;
  showFormattingMarks?: boolean;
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
  formatPainterActive: boolean;
  onApplyFormatPainter: (targetId: string, range?: { start: number; end: number }) => Promise<void>;
  onActivate: (ctx: ActiveSelectionContext, event: React.MouseEvent<HTMLDivElement>) => void;
  onContextMenuOpen?: (ctx: ActiveSelectionContext, event: React.MouseEvent<HTMLDivElement>) => void;
  onDeactivate: (fromId?: string) => void;
  onMoveFocus: (dir: 'prev' | 'next', fromId: string) => void;
  onTableTab: (tableId: string, rowIndex: number, colIndex: number, shift: boolean) => void;
  onSelectionRangeChange: (
    targetId: string,
    range: { start: number; end: number } | undefined,
    caretOffset?: number,
  ) => void;
  historyVersion: number;
  onRecoveryDraft: (draft: ParagraphDraft | null) => void;
  onRegisterCommitDraft: (fn: (() => Promise<void>) | null) => void;
  onOpenExternalUrl: (url: string) => void;
  onJumpToBookmark?: (bookmarkName: string) => void;
  onEdit: (op: EditOperation) => Promise<{ focusTargetId?: string; focusOffset?: number } | void>;
}

const EditableParagraph: React.FC<EditableParagraphProps> = ({
  p,
  omitId,
  fragmentStart = 0,
  multiSelRange,
  livePageNumber,
  liveTotalPages,
  editorHeight,
  initialOffset,
  media,
  isEditing,
  isHighlighted,
  showFormattingMarks = false,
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
  formatPainterActive,
  onApplyFormatPainter,
  onActivate,
  onContextMenuOpen,
  onDeactivate,
  onMoveFocus,
  onTableTab,
  onSelectionRangeChange,
  historyVersion,
  onRecoveryDraft,
  onRegisterCommitDraft,
  onOpenExternalUrl,
  onJumpToBookmark,
  onEdit,
}) => {
  const editorRef = useRef<HTMLParagraphElement>(null);
  const draftRef = useRef(p.plainText);
  const lastCommittedRef = useRef(p.plainText);
  const isComposingRef = useRef(false);
  const wasEditingRef = useRef(false);
  const savedSelectionRef = useRef<{ start: number; end: number } | null>(null);
  const expectedProtectedCountRef = useRef(0);
  const clickedLocalOffsetRef = useRef<number | undefined>(undefined);
  const initialOffsetRef = useRef(initialOffset);
  initialOffsetRef.current = initialOffset;
  const pendingCursorOffsetRef = useRef(pendingCursorOffset);
  pendingCursorOffsetRef.current = pendingCursorOffset;
  const onConsumePendingCursorRef = useRef(onConsumePendingCursor);
  onConsumePendingCursorRef.current = onConsumePendingCursor;
  const onSelectionRangeChangeRef = useRef(onSelectionRangeChange);
  onSelectionRangeChangeRef.current = onSelectionRangeChange;

  const scrollCaretIntoView = useCallback((el: HTMLElement, range: Range | null) => {
    if (!range || el.scrollHeight <= el.clientHeight) return;
    let caretRect = range.getClientRects()[0] ?? range.getBoundingClientRect();
    if (caretRect.height === 0 && caretRect.width === 0) {
      const offsets = getSelectionOffsets(el);
      if (offsets && offsets.start > 0) {
        const probe = setSelectionOffsets(el, offsets.start - 1, offsets.start);
        if (probe) {
          caretRect = probe.getBoundingClientRect();
          setSelectionOffsets(el, offsets.start, offsets.end);
        }
      }
    }
    const elRect = el.getBoundingClientRect();
    if (caretRect.height > 0 && (caretRect.top < elRect.top || caretRect.bottom > elRect.bottom)) {
      el.scrollTop = Math.max(0, el.scrollTop + (caretRect.top - elRect.top) - el.clientHeight / 2);
    }
  }, []);

  // Project the paragraph's full styled runs, inline images, OMML math, and
  // tracked changes imperatively into the contentEditable host whenever the
  // model updates or edit mode starts (never fighting React reconciliation).
  React.useLayoutEffect(() => {
    const el = editorRef.current;
    if (!isEditing || !el) {
      wasEditingRef.current = false;
      return;
    }
    if (isComposingRef.current) return;

    const entering = !wasEditingRef.current;
    wasEditingRef.current = true;

    const hadFocus = document.activeElement === el;
    const liveSel = entering ? null : getSelectionOffsets(el);
    const pendingOff = pendingCursorOffsetRef.current;
    const entryOffset = pendingOff ?? initialOffsetRef.current ?? clickedLocalOffsetRef.current;
    clickedLocalOffsetRef.current = undefined;

    const desiredSel =
      pendingOff !== null
        ? { start: pendingOff, end: pendingOff }
        : entering && entryOffset !== undefined
          ? { start: entryOffset, end: entryOffset }
          : liveSel ?? savedSelectionRef.current ?? { start: p.plainText.length, end: p.plainText.length };

    expectedProtectedCountRef.current = renderRichParagraphInto(el, p, media);
    draftRef.current = p.plainText;
    lastCommittedRef.current = p.plainText;

    const activeEl = document.activeElement as HTMLElement | null;
    const focusInFormatBarInput = Boolean(
      activeEl?.closest('[data-format-bar="true"]') &&
        (activeEl.tagName === 'INPUT' || activeEl.tagName === 'TEXTAREA'),
    );

    if ((entering || hadFocus || !focusInFormatBarInput) && document.activeElement !== el) {
      el.focus({ preventScroll: entryOffset !== undefined });
    }

    const range = setSelectionOffsets(el, desiredSel.start, desiredSel.end);
    const restored = getSelectionOffsets(el) ?? {
      start: Math.max(0, Math.min(p.plainText.length, desiredSel.start)),
      end: Math.max(0, Math.min(p.plainText.length, desiredSel.end)),
    };
    savedSelectionRef.current = restored;
    onSelectionRangeChangeRef.current(
      p.id,
      restored.start !== restored.end ? restored : undefined,
      restored.start,
    );

    if (entering || pendingOff !== null) {
      scrollCaretIntoView(el, range);
    }
    if (pendingOff !== null) onConsumePendingCursorRef.current();
  }, [isEditing, p, media, historyVersion, scrollCaretIntoView]);

  // Apply a pending cursor jump even if the target paragraph was already editing.
  React.useLayoutEffect(() => {
    const el = editorRef.current;
    if (!isEditing || !el || pendingCursorOffset === null || isComposingRef.current) return;
    if (document.activeElement !== el) el.focus({ preventScroll: true });
    const range = setSelectionOffsets(el, pendingCursorOffset, pendingCursorOffset);
    const restored = getSelectionOffsets(el) ?? { start: pendingCursorOffset, end: pendingCursorOffset };
    savedSelectionRef.current = restored;
    onSelectionRangeChangeRef.current(p.id, undefined, restored.start);
    scrollCaretIntoView(el, range);
    onConsumePendingCursorRef.current();
  }, [isEditing, pendingCursorOffset, scrollCaretIntoView]);

  const commitTextOnly = useCallback(async () => {
    const latest = draftRef.current;
    if (latest !== lastCommittedRef.current) {
      lastCommittedRef.current = latest;
      try {
        await onEdit({
          type: 'editParagraphText',
          targetId: p.id,
          newText: latest,
          trackChanges,
          author,
        });
      } catch (err) {
        lastCommittedRef.current = p.plainText;
        throw err;
      }
    }
  }, [author, onEdit, p.id, p.plainText, trackChanges]);

  useEffect(() => {
    if (!isEditing) return;
    onRegisterCommitDraft(commitTextOnly);
    return () => onRegisterCommitDraft(null);
  }, [commitTextOnly, isEditing, onRegisterCommitDraft]);

  useEffect(() => {
    if (!isEditing) return;
    const handleSelectionChange = () => {
      const el = editorRef.current;
      if (!el || isComposingRef.current) return;
      const offsets = getSelectionOffsets(el);
      if (!offsets) return;
      savedSelectionRef.current = offsets;
      onSelectionRangeChange(
        p.id,
        offsets.start !== offsets.end ? offsets : undefined,
        offsets.start,
      );
    };
    document.addEventListener('selectionchange', handleSelectionChange);
    return () => document.removeEventListener('selectionchange', handleSelectionChange);
  }, [isEditing, onSelectionRangeChange, p.id]);

  const syncDraftFromDom = useCallback(() => {
    const el = editorRef.current;
    if (!el) return;
    ensureTrailingSentinel(el);
    const newText = extractPlainText(el);
    draftRef.current = newText;
    onRecoveryDraft(
      newText === p.plainText
        ? null
        : { type: 'editParagraphText', targetId: p.id, newText, trackChanges, author },
    );
    const offsets = getSelectionOffsets(el);
    if (offsets) {
      savedSelectionRef.current = offsets;
      onSelectionRangeChange(
        p.id,
        offsets.start !== offsets.end ? offsets : undefined,
        offsets.start,
      );
    }
    const currentProtected = el.querySelectorAll('[data-rich-noneditable="true"]').length;
    if (currentProtected < expectedProtectedCountRef.current) {
      void commitTextOnly();
    }
  }, [author, commitTextOnly, onRecoveryDraft, onSelectionRangeChange, p.id, p.plainText, trackChanges]);

  const commitAndExit = async () => {
    await commitTextOnly();
    onDeactivate(p.id);
  };

  const pStyle = paragraphStyleToCss(p, inTableCell);
  const hasComment = Boolean(p.commentIds && p.commentIds.length > 0);
  const [imgDrag, setImgDrag] = useState<{
    relId: string;
    corner: 'nw' | 'ne' | 'sw' | 'se' | 'e';
    startClientX: number;
    startClientY: number;
    startW: number;
    startH: number;
    curW: number;
    curH: number;
    scale: number;
  } | null>(null);
  const imgDragRef = useRef<typeof imgDrag>(null);

  const renderImageSegment = (
    seg: Extract<ParagraphBlock['segments'][number], { kind: 'image' }>,
    idx: number,
  ) => {
    const asset = seg.mediaPath ? media[seg.mediaPath] : undefined;
    const imgKey = `${p.id}::${seg.relId}`;
    const isImgSelected = selectedImageKey === imgKey;
    const baseW = seg.widthPx ?? 320;
    const baseH = seg.heightPx ?? Math.round(baseW * 0.6);
    const ratio = baseW > 0 ? baseH / baseW : 0.6;
    const activeDrag = imgDrag?.relId === seg.relId ? imgDrag : null;
    const curW = activeDrag ? activeDrag.curW : baseW;
    const curH = activeDrag ? activeDrag.curH : baseH;
    const wrapMode = seg.wrapMode ?? 'inline';
    const wrapClass = wrapMode !== 'inline' ? `wrap-${wrapMode}` : '';

    if (!asset) {
      return (
        <span key={idx} className="protected-chip">
          <Lock size={11} />
          <span>图片: {seg.alt ?? seg.relId}</span>
        </span>
      );
    }

    const startImgResize =
      (corner: 'nw' | 'ne' | 'sw' | 'se' | 'e') => (e: React.PointerEvent<HTMLSpanElement>) => {
        e.preventDefault();
        e.stopPropagation();
        try {
          e.currentTarget.setPointerCapture(e.pointerId);
        } catch {
          // Ignore synthetic PointerEvents without active browser pointer ID.
        }
        const imgEl = e.currentTarget.parentElement?.querySelector('img');
        const renderedW = imgEl?.getBoundingClientRect().width ?? baseW;
        const scale = baseW > 0 && renderedW > 0 ? renderedW / baseW : 1;
        const next = {
          relId: seg.relId,
          corner,
          startClientX: e.clientX,
          startClientY: e.clientY,
          startW: baseW,
          startH: baseH,
          curW: baseW,
          curH: baseH,
          scale,
        };
        imgDragRef.current = next;
        setImgDrag(next);
      };

    const moveImgResize = (e: React.PointerEvent<HTMLSpanElement>) => {
      const cur = imgDragRef.current;
      if (!cur || cur.relId !== seg.relId) return;
      e.preventDefault();
      e.stopPropagation();
      const dx = (e.clientX - cur.startClientX) / cur.scale;
      const dy = (e.clientY - cur.startClientY) / cur.scale;
      const signX = cur.corner === 'nw' || cur.corner === 'sw' ? -1 : 1;
      const signY = cur.corner === 'nw' || cur.corner === 'ne' ? -1 : 1;
      const nextW = Math.max(40, Math.min(640, Math.round(cur.startW + signX * dx)));
      const nextH =
        e.shiftKey && cur.corner !== 'e'
          ? Math.max(24, Math.min(800, Math.round(cur.startH + signY * dy)))
          : Math.max(16, Math.round(nextW * (cur.startH / Math.max(1, cur.startW))));
      if (nextW !== cur.curW || nextH !== cur.curH) {
        const next = { ...cur, curW: nextW, curH: nextH };
        imgDragRef.current = next;
        setImgDrag(next);
      }
    };

    const finishImgResize = (commit: boolean) => (e: React.PointerEvent<HTMLSpanElement>) => {
      const finalDrag = imgDragRef.current;
      if (!finalDrag || finalDrag.relId !== seg.relId) return;
      e.stopPropagation();
      imgDragRef.current = null;
      setImgDrag(null);
      if (
        !commit ||
        (Math.abs(finalDrag.curW - finalDrag.startW) < 2 &&
          Math.abs(finalDrag.curH - finalDrag.startH) < 2)
      ) {
        return;
      }
      void onEdit({
        type: 'resizeImage',
        targetId: p.id,
        relId: seg.relId,
        widthPx: finalDrag.curW,
        heightPx: finalDrag.curH,
      });
    };

    return (
      <span
        key={idx}
        className={`doc-image-box ${wrapClass} ${isImgSelected ? 'selected' : ''} ${activeDrag ? 'resizing' : ''}`}
        data-image-rel-id={seg.relId}
        data-image-wrap={wrapMode}
        onClick={(e) => {
          e.stopPropagation();
          onSelectImage(isImgSelected ? null : imgKey);
        }}
      >
        <img
          src={asset.dataUrl}
          alt={seg.alt ?? 'Embedded image'}
          className="doc-inline-image"
          style={{
            width: `${Math.min(curW, 640)}px`,
            height: activeDrag || seg.heightPx ? `${Math.min(curH, 800)}px` : undefined,
          }}
        />
        {activeDrag && (
          <span className="image-resize-badge">
            {activeDrag.curW} × {activeDrag.curH} px
          </span>
        )}
        {isImgSelected && (
          <>
            {(['nw', 'ne', 'sw', 'se', 'e'] as const).map((corner) => (
              <span
                key={corner}
                className={`image-resize-handle handle-${corner}`}
                data-image-resize-handle={`${seg.relId}:${corner}`}
                title="拖动缩放图片（按住 Shift 自由宽高比）"
                onMouseDown={(e) => e.preventDefault()}
                onClick={(e) => e.stopPropagation()}
                onPointerDown={startImgResize(corner)}
                onPointerMove={moveImgResize}
                onPointerUp={finishImgResize(true)}
                onPointerCancel={finishImgResize(false)}
              />
            ))}
            <span
              className="image-mini-controls"
              onClick={(e) => e.stopPropagation()}
              onMouseDown={(e) => e.preventDefault()}
            >
              {(
                [
                  ['inline', '嵌入'],
                  ['square-left', '左环绕'],
                  ['square-right', '右环绕'],
                  ['top-bottom', '上下居中'],
                ] as const
              ).map(([mode, label]) => (
                <button
                  key={mode}
                  className={wrapMode === mode ? 'active' : ''}
                  onClick={() =>
                    void onEdit({
                      type: 'setImageWrapMode',
                      targetId: p.id,
                      relId: seg.relId,
                      wrapMode: mode,
                    })
                  }
                >
                  {label}
                </button>
              ))}
              <span className="mini-ctrl-sep" />
              {[200, 320, 440].map((w) => (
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
                className="danger"
                onClick={() => {
                  onSelectImage(null);
                  void onEdit({ type: 'deleteImage', targetId: p.id, relId: seg.relId });
                }}
              >
                删图
              </button>
            </span>
          </>
        )}
      </span>
    );
  };

  const hasMultiSel = Boolean(!isEditing && multiSelRange);

  return (
    <div
      id={omitId ? undefined : `block-${p.id}`}
      data-para-id={!inTableCell && !isHeaderFooter && !omitId ? p.id : undefined}
      data-frag-start={!inTableCell && !isHeaderFooter && !omitId ? fragmentStart : undefined}
      className={`doc-paragraph-wrap ${isEditing ? 'editing' : ''} ${isHighlighted ? 'highlighted' : ''} ${hasComment ? 'has-comment' : ''} ${hasMultiSel ? 'multi-selected' : ''}`}
      style={
        !inTableCell && !isHeaderFooter && (p.keepNext || p.keepLines)
          ? {
              breakAfter: p.keepNext ? 'avoid' : undefined,
              breakInside: p.keepLines ? 'avoid' : undefined,
            }
          : undefined
      }
      onContextMenu={(e) => {
        if (!onContextMenuOpen) return;
        e.preventDefault();
        e.stopPropagation();
        onContextMenuOpen(
          {
            paragraph: p,
            inTableCell,
            isHeaderFooter,
            tableId,
            rowIndex,
            colIndex,
            canDeleteRow,
          },
          e,
        );
      }}
      onClick={(e) => {
        e.stopPropagation();
        onSelectImage(null);
        if (formatPainterActive) {
          if (isEditing && editorRef.current) {
            const sel = getSelectionOffsets(editorRef.current);
            if (sel && sel.end > sel.start) {
              void onApplyFormatPainter(p.id, sel);
              return;
            }
          }
          void onApplyFormatPainter(p.id);
          return;
        }
        if (!isEditing) {
          const node = e.currentTarget.querySelector('.doc-paragraph');
          const range = node?.ownerDocument.caretRangeFromPoint(e.clientX, e.clientY);
          if (node && range && node.contains(range.startContainer)) {
            range.setStart(node, 0);
            const prefix = range.cloneContents();
            prefix
              .querySelectorAll(
                '.list-marker, .empty-placeholder, del, .protected-chip, .omml-locked-box, .footnote-ref-chip, .doc-image-box, .page-break-line',
              )
              .forEach((el) => el.remove());
            prefix.querySelectorAll('br').forEach((br) => br.replaceWith('\n'));
            clickedLocalOffsetRef.current = (prefix.textContent ?? '').replaceAll('\u2003\u2003', '\t').length;
          } else {
            clickedLocalOffsetRef.current = undefined;
          }
          onActivate({
            paragraph: p,
            inTableCell,
            isHeaderFooter,
            tableId,
            rowIndex,
            colIndex,
            canDeleteRow,
          }, e);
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
          <p
            ref={editorRef}
            className="doc-paragraph rich-editor"
            contentEditable
            suppressContentEditableWarning
            spellCheck={false}
            style={{
              ...pStyle,
              maxHeight: editorHeight,
              overflowY: editorHeight ? 'auto' : undefined,
            }}
            onClick={(e) => {
              const target = e.target as HTMLElement | null;
              const imgBox = target?.closest('[data-image-rel-id]') as HTMLElement | null;
              if (imgBox) {
                e.stopPropagation();
                const relId = imgBox.getAttribute('data-image-rel-id');
                if (relId) {
                  void commitTextOnly().then(() => {
                    onDeactivate(p.id);
                    onSelectImage(`${p.id}::${relId}`);
                  });
                }
                return;
              }
              const linkEl = target?.closest('[data-hyperlink]') as HTMLElement | null;
              if (linkEl && (e.metaKey || e.ctrlKey)) {
                e.stopPropagation();
                const href = linkEl.getAttribute('data-hyperlink');
                if (href) onOpenExternalUrl(href);
              }
            }}
            onCompositionStart={() => {
              isComposingRef.current = true;
            }}
            onCompositionEnd={() => {
              isComposingRef.current = false;
              syncDraftFromDom();
            }}
            onBeforeInput={(e) => {
              const inputType = (e.nativeEvent as InputEvent).inputType;
              if (inputType === 'historyUndo' || inputType === 'historyRedo') {
                e.preventDefault();
                return;
              }
              if (inputType === 'formatBold' || inputType === 'formatItalic' || inputType === 'formatUnderline') {
                e.preventDefault();
                return;
              }
              if (inputType === 'insertParagraph' && !isComposingRef.current) {
                e.preventDefault();
              }
            }}
            onInput={() => {
              if (!isComposingRef.current) {
                syncDraftFromDom();
              }
            }}
            onPaste={(e) => {
              e.preventDefault();
              const el = editorRef.current;
              if (!el) return;
              const html = e.clipboardData.getData('text/html');
              const plain = e.clipboardData.getData('text/plain');
              if (html) {
                const parsed = parseHtmlToRichParagraphs(html);
                if (parsed.length > 0 && hasRichFormatting(parsed)) {
                  const sel = getSelectionOffsets(el) ?? {
                    start: draftRef.current.length,
                    end: draftRef.current.length,
                  };
                  void commitTextOnly().then(() =>
                    onEdit({
                      type: 'pasteRichContent',
                      targetId: p.id,
                      offset: sel.start,
                      endOffset: sel.end,
                      paragraphs: parsed,
                    }),
                  );
                  return;
                }
              }
              if (plain && insertPlainTextAtSelection(el, plain)) {
                syncDraftFromDom();
              }
            }}
            onBlur={(e) => {
              const nextEl = e.relatedTarget as HTMLElement | null;
              if (nextEl?.closest('[data-format-bar="true"], [data-context-menu="true"]')) {
                void commitTextOnly();
                return;
              }
              void commitAndExit();
            }}
            onKeyDown={(e) => {
              const el = editorRef.current;
              const composing = isComposingRef.current || e.nativeEvent.isComposing || e.keyCode === 229;
              if (composing) return;

              if (e.key === 'Escape') {
                e.preventDefault();
                draftRef.current = p.plainText;
                lastCommittedRef.current = p.plainText;
                onRecoveryDraft(null);
                onDeactivate(p.id);
                return;
              }
              if ((e.metaKey || e.ctrlKey) && e.key === 'Enter') {
                e.preventDefault();
                void commitAndExit();
                return;
              }
              // Shift+Enter (or Enter inside header/footer) inserts an inline Word line break (<w:br/>)
              if (e.key === 'Enter' && (e.shiftKey || isHeaderFooter)) {
                e.preventDefault();
                if (el && insertLineBreakAtSelection(el)) {
                  syncDraftFromDom();
                }
                return;
              }
              // True Word Enter = split paragraph preserving all inline run styles
              if (e.key === 'Enter' && !e.shiftKey && !isHeaderFooter) {
                e.preventDefault();
                const sel = el ? getSelectionOffsets(el) : null;
                const start = sel ? sel.start : draftRef.current.length;
                const end = sel ? sel.end : start;
                if (end > start) {
                  draftRef.current = draftRef.current.slice(0, start) + draftRef.current.slice(end);
                }
                void commitTextOnly().then(() =>
                  onEdit({ type: 'splitParagraph', targetId: p.id, offset: start }),
                );
                return;
              }
              // Backspace at very start of paragraph = safe merge with previous adjacent paragraph
              if (e.key === 'Backspace' && el) {
                const sel = getSelectionOffsets(el);
                if (!isHeaderFooter && sel && sel.start === 0 && sel.end === 0) {
                  e.preventDefault();
                  void commitTextOnly().then(() =>
                    onEdit({ type: 'mergeParagraphWithPrevious', targetId: p.id }),
                  );
                  return;
                }
                if (stepOverAdjacentProtected(el, 'backward')) {
                  e.preventDefault();
                  return;
                }
              }
              if (e.key === 'Delete' && el) {
                if (stepOverAdjacentProtected(el, 'forward')) {
                  e.preventDefault();
                  return;
                }
              }
              // Tab / Shift+Tab inside table cell = navigate cells (auto-clones row on last cell)
              if (e.key === 'Tab') {
                if (inTableCell && tableId !== undefined && rowIndex !== undefined && colIndex !== undefined) {
                  e.preventDefault();
                  void commitTextOnly().then(() => onTableTab(tableId, rowIndex, colIndex, e.shiftKey));
                  return;
                }
                if (!e.shiftKey && el) {
                  e.preventDefault();
                  if (insertTabAtSelection(el)) {
                    syncDraftFromDom();
                  }
                  return;
                }
              }
              // ArrowLeft at start / ArrowRight at end -> Word-like continuous navigation across paragraphs
              if (e.key === 'ArrowLeft' && !e.shiftKey && !e.metaKey && !e.ctrlKey && !e.altKey && el) {
                const sel = getSelectionOffsets(el);
                if (sel && sel.start === 0 && sel.end === 0) {
                  e.preventDefault();
                  void commitTextOnly().then(() => onMoveFocus('prev', p.id));
                  return;
                }
              }
              if (e.key === 'ArrowRight' && !e.shiftKey && !e.metaKey && !e.ctrlKey && !e.altKey && el) {
                const sel = getSelectionOffsets(el);
                if (sel && sel.start === sel.end && sel.end >= draftRef.current.length) {
                  e.preventDefault();
                  void commitTextOnly().then(() => onMoveFocus('next', p.id));
                  return;
                }
              }
              // ArrowUp on first visual line -> move to previous paragraph
              if (e.key === 'ArrowUp' && !e.shiftKey && !e.metaKey && !e.ctrlKey && el && isCaretOnBoundaryLine(el, 'first')) {
                e.preventDefault();
                void commitTextOnly().then(() => onMoveFocus('prev', p.id));
                return;
              }
              // ArrowDown on last visual line -> move to next paragraph
              if (e.key === 'ArrowDown' && !e.shiftKey && !e.metaKey && !e.ctrlKey && el && isCaretOnBoundaryLine(el, 'last')) {
                e.preventDefault();
                void commitTextOnly().then(() => onMoveFocus('next', p.id));
                return;
              }
              // Cmd+B / Cmd+I / Cmd+U inline WYSIWYG formatting reflecting exact selection style
              if ((e.metaKey || e.ctrlKey) && ['b', 'i', 'u'].includes(e.key.toLowerCase())) {
                e.preventDefault();
                const sel = el ? getSelectionOffsets(el) : savedSelectionRef.current;
                const range = sel && sel.start !== sel.end ? sel : undefined;
                const key = e.key.toLowerCase();
                const activeFmt = getFormatAtSelection(p, range, sel?.start);
                const format =
                  key === 'b'
                    ? { bold: !activeFmt.bold }
                    : key === 'i'
                      ? { italic: !activeFmt.italic }
                      : { underline: !activeFmt.underline };
                if (sel) savedSelectionRef.current = sel;
                void commitTextOnly().then(() =>
                  onEdit({ type: 'formatParagraph', targetId: p.id, format, range }),
                );
              }
            }}
          />

          {p.hasProtectedNodes && showFormattingMarks && (
            <div className="inline-protected-hint">
              <Lock size={11} />
              <span>受保护微软节点已行内锁定，所见即所得修改绝不破坏原公式/图片/域代码</span>
            </div>
          )}
          {p.hasSectionBreak && !omitId && showFormattingMarks && (
            <span className="section-break-badge" title="Word 原生分节符">
              {p.sectionBreakNextPage ? '分节符（下一页）' : '分节符（连续）'}
            </span>
          )}
        </>
      ) : (
        <p className="doc-paragraph" style={pStyle}>
          {p.listMarker && <span className="list-marker">{p.listMarker} </span>}
          {p.segments.length === 0 ? (
            p.hasSectionBreak && !omitId && showFormattingMarks ? (
              <span className="section-break-line" title="Word 原生分节符">
                <span>{p.sectionBreakNextPage ? '分节符（下一页）' : '分节符（连续）'}</span>
              </span>
            ) : (
              <span className={`empty-placeholder ${showFormattingMarks ? 'pilcrow-mark' : ''}`} aria-hidden="true">
                {showFormattingMarks ? '¶' : '\u200B'}
              </span>
            )
          ) : (
            (() => {
              let editableCursor = 0;
              const localSelStart = multiSelRange
                ? Math.max(0, multiSelRange.start - fragmentStart)
                : -1;
              const localSelEnd = multiSelRange
                ? Math.min(p.plainText.length, multiSelRange.end - fragmentStart)
                : -1;
              const renderHighlightedText = (
                rawText: string,
                segStart: number,
                segEnd: number,
              ): React.ReactNode => {
                if (
                  !multiSelRange ||
                  localSelEnd <= localSelStart ||
                  localSelEnd <= segStart ||
                  localSelStart >= segEnd
                ) {
                  return highlightQueryMatches(rawText, searchQuery, caseSensitive);
                }
                const from = Math.max(0, localSelStart - segStart);
                const to = Math.min(rawText.length, localSelEnd - segStart);
                const before = rawText.slice(0, from);
                const mid = rawText.slice(from, to);
                const after = rawText.slice(to);
                return (
                  <>
                    {before && highlightQueryMatches(before, searchQuery, caseSensitive)}
                    {mid && (
                      <mark className="multi-sel-mark">
                        {highlightQueryMatches(mid, searchQuery, caseSensitive)}
                      </mark>
                    )}
                    {after && highlightQueryMatches(after, searchQuery, caseSensitive)}
                  </>
                );
              };

              return p.segments.map((seg, idx) => {
                if (seg.kind === 'text') {
                  const css = runFormatToCss(seg.format);
                  if (seg.trackChange?.type === 'del') {
                    const content = highlightQueryMatches(seg.text, searchQuery, caseSensitive);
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
                  const segStart = editableCursor;
                  const segEnd = segStart + seg.text.length;
                  editableCursor = segEnd;
                  const content = renderHighlightedText(seg.text, segStart, segEnd);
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
                    const isInternal = seg.hyperlink.startsWith('#');
                    return (
                      <span
                        key={idx}
                        style={{
                          ...css,
                          color: '#2563eb',
                          textDecoration: isInternal ? 'none' : 'underline',
                          cursor: 'pointer',
                        }}
                        title={
                          isInternal
                            ? `点击跳转至文档位置：${seg.hyperlink.slice(1)}`
                            : `⌘ + 点击打开链接：${seg.hyperlink}`
                        }
                        onClick={(e) => {
                          if (isInternal && onJumpToBookmark) {
                            e.stopPropagation();
                            onJumpToBookmark(seg.hyperlink!.slice(1));
                          } else if (e.metaKey || e.ctrlKey) {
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
                if (seg.kind === 'field') {
                  const css = runFormatToCss(seg.format);
                  const val =
                    seg.fieldKind === 'page'
                      ? (livePageNumber ?? seg.fallbackText)
                      : (liveTotalPages ?? seg.fallbackText);
                  return (
                    <span
                      key={idx}
                      className="live-page-field"
                      style={css}
                      title={seg.fieldKind === 'page' ? 'Word 原生动态页码域 (PAGE)' : 'Word 原生总页数域 (NUMPAGES)'}
                    >
                      {val}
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
                    return showFormattingMarks ? <span key={idx} className="page-break-line">分页符</span> : null;
                  }
                  editableCursor += 1;
                  if (seg.breakType === 'tab') {
                    return <span key={idx}>&emsp;&emsp;</span>;
                  }
                  return <br key={idx} />;
                }
                return null;
              });
            })()
          )}
          {showFormattingMarks && p.segments.length > 0 && (
            <span className="pilcrow-mark" aria-hidden="true">¶</span>
          )}
        </p>
      )}
      {!isEditing && p.hasSectionBreak && p.segments.length > 0 && !omitId && showFormattingMarks && (
        <span className="section-break-badge" title="Word 原生分节符">
          {p.sectionBreakNextPage ? '分节符（下一页）' : '分节符（连续）'}
        </span>
      )}
    </div>
  );
};

export const DocumentCanvas: React.FC<DocumentCanvasProps> = ({
  document,
  zoom,
  pageView,
  showRuler,
  showFormattingMarks = false,
  readOnly = false,
  multiSelection,
  onMultiSelectionChange,
  formatPainterActive,
  onApplyFormatPainter,
  onPageCount,
  onHeadingPageHints,
  onJumpToBookmark,
  trackChanges,
  author,
  searchQuery,
  caseSensitive,
  activeHighlightId,
  activeSelection,
  activeTargetId,
  pendingCursor,
  onConsumePendingCursor,
  onActiveChange,
  onSelectionChange,
  historyVersion,
  onRecoveryDraft,
  onRegisterCommitDraft,
  onZoomWheel,
  onOpenExternalUrl,
  onEdit,
}) => {
  const [expandHeaders, setExpandHeaders] = useState(false);
  const [expandFooters, setExpandFooters] = useState(false);
  const [activeHfPage, setActiveHfPage] = useState(0);
  const [selectedImageKey, setSelectedImageKey] = useState<string | null>(null);
  const [contextMenu, setContextMenu] = useState<{
    x: number;
    y: number;
    ctx: ActiveSelectionContext;
  } | null>(null);
  const [colResize, setColResize] = useState<{
    tableId: string;
    boundaryIdx: number;
    startClientX: number;
    startWidthsPt: number[];
    currentWidthsPt: number[];
    tableWidthPx: number;
  } | null>(null);
  const colResizeRef = useRef<typeof colResize>(null);
  const viewportRef = useRef<HTMLElement>(null);
  const activeTargetIdRef = useRef<string | null>(activeTargetId);
  activeTargetIdRef.current = activeTargetId;
  const localCommitRef = useRef<(() => Promise<void>) | null>(null);
  const zoomRef = useRef(zoom);
  zoomRef.current = zoom;
  const crossDragRef = useRef<{
    anchorId: string;
    anchorOffset: number;
    active: boolean;
  } | null>(null);
  const suppressNextClickRef = useRef(false);

  const multiRangeByParaId = useMemo(() => {
    const map = new Map<string, { start: number; end: number }>();
    const resolved = resolveOrderedMultiSelection(document.blocks, multiSelection);
    if (resolved) {
      for (const slice of resolved.paragraphs) {
        map.set(slice.id, { start: slice.startOffset, end: slice.endOffset });
      }
    }
    return map;
  }, [document.blocks, multiSelection]);

  const computeOffsetInWrap = useCallback((wrapEl: HTMLElement, clientX: number, clientY: number): number => {
    const base = Number(wrapEl.getAttribute('data-frag-start') ?? '0') || 0;
    const node = wrapEl.querySelector('.doc-paragraph');
    const range = node?.ownerDocument.caretRangeFromPoint(clientX, clientY);
    if (node && range && node.contains(range.startContainer)) {
      range.setStart(node, 0);
      const prefix = range.cloneContents();
      prefix
        .querySelectorAll(
          '.list-marker, .empty-placeholder, del, .protected-chip, .omml-locked-box, .footnote-ref-chip, .doc-image-box, .page-break-line, .section-break-line',
        )
        .forEach((el) => el.remove());
      prefix.querySelectorAll('br').forEach((br) => br.replaceWith('\n'));
      return base + (prefix.textContent ?? '').replaceAll('\u2003\u2003', '\t').length;
    }
    return base;
  }, []);

  const registerCommitDraft = useCallback(
    (fn: (() => Promise<void>) | null) => {
      localCommitRef.current = fn;
      onRegisterCommitDraft(fn);
    },
    [onRegisterCommitDraft],
  );

  useEffect(() => {
    if (readOnly) {
      setSelectedImageKey(null);
      setContextMenu(null);
    }
  }, [readOnly]);

  useEffect(() => {
    if (!contextMenu) return;
    const dismiss = (e: MouseEvent) => {
      const target = e.target as HTMLElement | null;
      if (target?.closest('[data-context-menu="true"]')) return;
      setContextMenu(null);
    };
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setContextMenu(null);
    };
    const onScroll = () => setContextMenu(null);
    window.addEventListener('mousedown', dismiss);
    window.addEventListener('keydown', onKey);
    window.addEventListener('scroll', onScroll, true);
    return () => {
      window.removeEventListener('mousedown', dismiss);
      window.removeEventListener('keydown', onKey);
      window.removeEventListener('scroll', onScroll, true);
    };
  }, [contextMenu]);

  // Support macOS trackpad pinch-to-zoom (Ctrl + wheel in Chromium)
  useEffect(() => {
    const el = viewportRef.current;
    if (!el) return;
    const onWheel = (e: WheelEvent) => {
      if (!e.ctrlKey && !e.metaKey) return;
      e.preventDefault();
      const factor = -e.deltaY * 0.006;
      const next = Math.max(0.5, Math.min(2.5, Math.round((zoomRef.current + factor) * 100) / 100));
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
      if (
        activeTargetIdRef.current &&
        activeTargetIdRef.current !== ctx.paragraph.id &&
        localCommitRef.current
      ) {
        void localCommitRef.current();
      }
      if (ctx.inTableCell || ctx.isHeaderFooter) setClicked(null);
      activeTargetIdRef.current = ctx.paragraph.id;
      onActiveChange(ctx);
    },
    [onActiveChange],
  );

  const handleDeactivate = useCallback(
    (fromId?: string) => {
      if (fromId && activeTargetIdRef.current && activeTargetIdRef.current !== fromId) {
        return;
      }
      if (!fromId && activeTargetIdRef.current && localCommitRef.current) {
        void localCommitRef.current();
      }
      activeTargetIdRef.current = null;
      setClicked(null);
      setSelectedImageKey(null);
      onActiveChange(null);
    },
    [onActiveChange],
  );

  // Drag-select across multiple body paragraphs (word-style continuous cross-paragraph selection)
  useEffect(() => {
    if (readOnly) {
      crossDragRef.current = null;
      return;
    }
    const onPointerMove = (e: PointerEvent) => {
      const drag = crossDragRef.current;
      if (!drag) return;
      const el = window.document.elementFromPoint(e.clientX, e.clientY) as HTMLElement | null;
      const hoverWrap = el?.closest('[data-para-id]') as HTMLElement | null;
      if (!hoverWrap) return;
      const hoverId = hoverWrap.getAttribute('data-para-id');
      if (!hoverId) return;
      if (hoverId !== drag.anchorId || drag.active) {
        if (!drag.active) {
          drag.active = true;
          window.getSelection()?.removeAllRanges();
          handleDeactivate();
        }
        if (hoverId === drag.anchorId) {
          onMultiSelectionChange(null);
        } else {
          const hoverOffset = computeOffsetInWrap(hoverWrap, e.clientX, e.clientY);
          onMultiSelectionChange({
            anchorId: drag.anchorId,
            anchorOffset: drag.anchorOffset,
            focusId: hoverId,
            focusOffset: hoverOffset,
          });
        }
      }
    };
    const onPointerUp = () => {
      if (crossDragRef.current?.active) {
        suppressNextClickRef.current = true;
        window.setTimeout(() => {
          suppressNextClickRef.current = false;
        }, 40);
      }
      crossDragRef.current = null;
    };
    window.addEventListener('pointermove', onPointerMove);
    window.addEventListener('pointerup', onPointerUp);
    window.addEventListener('pointercancel', onPointerUp);
    return () => {
      window.removeEventListener('pointermove', onPointerMove);
      window.removeEventListener('pointerup', onPointerUp);
      window.removeEventListener('pointercancel', onPointerUp);
    };
  }, [computeOffsetInWrap, handleDeactivate, onMultiSelectionChange, readOnly]);

  const handleMoveFocus = useCallback(
    (dir: 'prev' | 'next', fromId: string) => {
      const idx = orderedParagraphContexts.findIndex((c) => c.paragraph.id === fromId);
      if (idx === -1) return;
      const target = orderedParagraphContexts[dir === 'prev' ? idx - 1 : idx + 1];
      if (target) {
        if (!target.inTableCell && !target.isHeaderFooter) {
          setClicked({
            id: target.paragraph.id,
            offset: dir === 'prev' ? target.paragraph.plainText.length : 0,
          });
        }
        handleActivate(target);
      }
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
    (targetId: string, range: { start: number; end: number } | undefined, caretOffset?: number) => {
      onSelectionChange(targetId, range, caretOffset);
    },
    [onSelectionChange],
  );

  const visibleHeaders = expandHeaders ? document.headers : document.headers.slice(0, 1);
  const visibleFooters = expandFooters ? document.footers : document.footers.slice(0, 1);

  const sections = document.sections;
  const activeSecIndex = useMemo(() => {
    if (!activeTargetId || sections.length <= 1) return Math.max(0, sections.length - 1);
    const idx = document.blocks.findIndex((b) =>
      b.id === activeTargetId || (b.type === 'table' && activeTargetId.startsWith(`${b.id}:`)),
    );
    if (idx === -1) return Math.max(0, sections.length - 1);
    const match = sections.find((s) => idx >= s.startBlockIndex && idx <= s.endBlockIndex);
    return match ? match.sectionIndex : Math.max(0, sections.length - 1);
  }, [activeTargetId, document.blocks, sections]);

  const activeSectionSetup = sections[activeSecIndex]?.pageSetup ?? document.pageSetup;
  const geometry = pageGeometry(activeSectionSetup);
  const { width, bodyHeight, columnWidth } = geometry;
  const flows = useMemo(
    () => (pageView ? sectionFlows(document.blocks, sections) : []),
    [pageView, document.blocks, sections],
  );
  const originals = useMemo(() => new Map(document.blocks.map(b => [b.id, b])), [document.blocks]);
  const measureRef = useRef<HTMLDivElement>(null);
  const [pages, setPages] = useState<MeasuredPage[]>([]);
  const [clicked, setClicked] = useState<{ id: string; offset: number } | null>(null);
  const sectionSig = sections
    .map(
      (s) =>
        `${s.sectionIndex}:${s.pageSetup.widthPt}:${s.pageSetup.heightPt}:${s.pageSetup.marginTopPt}:${s.pageSetup.marginRightPt}:${s.pageSetup.marginBottomPt}:${s.pageSetup.marginLeftPt}:${s.pageSetup.columnCount ?? 1}:${s.pageSetup.columnSpacePt ?? 0}`,
    )
    .join('|');

  React.useLayoutEffect(() => {
    const root = measureRef.current;
    if (!root || !pageView) return;
    let frame = 0;
    const measure = () => {
      const result = measureSectionPages(root, flows, sections, document.pageSetup);
      setPages(result);
      onPageCount(result.length);
      if (onHeadingPageHints) {
        const hints: Record<string, number> = {};
        result.forEach((pg, idx) => {
          for (const frag of pg.fragments) {
            if (frag.block.type === 'paragraph' && frag.block.outlineLevel !== undefined && !(frag.block.id in hints)) {
              hints[frag.block.id] = idx + 1;
            }
          }
        });
        onHeadingPageHints(hints);
      }
    };
    const schedule = () => {
      cancelAnimationFrame(frame);
      frame = requestAnimationFrame(measure);
    };
    measure();
    const fonts = root.ownerDocument.fonts;
    fonts.addEventListener('loadingdone', schedule);
    root.addEventListener('load', schedule, true);
    return () => {
      cancelAnimationFrame(frame);
      fonts.removeEventListener('loadingdone', schedule);
      root.removeEventListener('load', schedule, true);
    };
  }, [flows, sectionSig, pageView, onPageCount, document.pageSetup, sections]);

  const blockPages: MeasuredPage[] = pageView
    ? pages
    : [
        {
          sectionIndex: Math.max(0, sections.length - 1),
          fragments: document.blocks.map((block) => ({
            block,
            start: 0,
            first: true,
            top: 0,
            height: 0,
            colIndex: 0,
          })),
        },
      ];
  // A continued paragraph still has just one editor and one undo/recovery target.
  // Activate it on the clicked sheet using the offset in the original paragraph.
  const cursor = pendingCursor?.targetId === activeTargetId ? pendingCursor.offset
    : clicked?.id === activeTargetId ? clicked.offset : 0;
  let activePart: Fragment | undefined;
  let firstMatchingPart: Fragment | undefined;
  if (activeTargetId) {
    for (const page of blockPages) {
      for (const part of page.fragments) {
        if (part.block.id === activeTargetId) {
          if (!firstMatchingPart) firstMatchingPart = part;
          if (part.start <= cursor) activePart = part;
        }
      }
    }
    if (!activePart) activePart = firstMatchingPart;
  }
  const clampedHfPage = Math.min(activeHfPage, Math.max(0, blockPages.length - 1));

  // Compute logical page numbers per sheet respecting section pageNumberStart & format
  const pageNumberMeta = useMemo(() => {
    const out: Array<{ label: string; isFirstInSection: boolean; totalLabel: string }> = [];
    let counter = 0;
    let prevSection = -1;
    const totalCount = Math.max(1, blockPages.length);
    for (let i = 0; i < blockPages.length; i++) {
      const secIdx = blockPages[i].sectionIndex;
      const secSetup = sections[secIdx]?.pageSetup ?? document.pageSetup;
      const isFirstInSection = secIdx !== prevSection;
      if (isFirstInSection && secSetup.pageNumberStart !== undefined) {
        counter = secSetup.pageNumberStart;
      } else {
        counter += 1;
      }
      prevSection = secIdx;
      out.push({
        label: formatPageNumberValue(counter, secSetup.pageNumberFormat),
        isFirstInSection,
        totalLabel: formatPageNumberValue(totalCount, secSetup.pageNumberFormat),
      });
    }
    return out;
  }, [blockPages, document.pageSetup, sections]);

  const handleContextMenuOpen = useCallback(
    (ctx: ActiveSelectionContext, e: React.MouseEvent<HTMLDivElement>) => {
      if (readOnly) return;
      if (activeTargetIdRef.current !== ctx.paragraph.id) {
        handleActivate(ctx);
      }
      const menuW = 196;
      const menuH = ctx.inTableCell ? 330 : 210;
      const x = Math.min(e.clientX, Math.max(8, window.innerWidth - menuW - 12));
      const y = Math.min(e.clientY, Math.max(8, window.innerHeight - menuH - 12));
      setContextMenu({ x, y, ctx });
    },
    [handleActivate, readOnly],
  );

  const paragraph = (p: ParagraphBlock, measuring: boolean, props: Partial<EditableParagraphProps> = {}) => {
    const effectiveEditing = !readOnly && (props.isEditing ?? (!measuring && activeTargetId === p.id));
    const effectiveActivate = readOnly ? () => {} : (props.onActivate ?? handleActivate);
    const effectiveSelectImage = readOnly ? () => {} : (props.onSelectImage ?? setSelectedImageKey);
    return (
      <EditableParagraph
        key={effectiveEditing ? `editor-${p.id}` : p.id}
        p={p}
        media={document.media}
        isHighlighted={!measuring && activeHighlightId === p.id}
        showFormattingMarks={!measuring && !readOnly && showFormattingMarks}
        omitId={measuring}
        trackChanges={trackChanges}
        author={author}
        searchQuery={measuring ? '' : searchQuery}
        caseSensitive={caseSensitive}
        selectedImageKey={readOnly || measuring ? null : selectedImageKey}
        pendingCursorOffset={!readOnly && pendingCursor?.targetId === p.id ? pendingCursor.offset : null}
        onConsumePendingCursor={() => {
          if (pendingCursor) setClicked({ id: pendingCursor.targetId, offset: pendingCursor.offset });
          onConsumePendingCursor();
        }}
        formatPainterActive={!readOnly && formatPainterActive}
        onApplyFormatPainter={onApplyFormatPainter}
        onContextMenuOpen={readOnly || measuring ? undefined : handleContextMenuOpen}
        onDeactivate={handleDeactivate}
        onMoveFocus={handleMoveFocus}
        onTableTab={handleTableTab}
        onSelectionRangeChange={handleSelectionRangeChange}
        historyVersion={historyVersion}
        onRecoveryDraft={onRecoveryDraft}
        onRegisterCommitDraft={registerCommitDraft}
        onOpenExternalUrl={onOpenExternalUrl}
        onJumpToBookmark={onJumpToBookmark}
        onEdit={onEdit}
        {...props}
        isEditing={effectiveEditing}
        onSelectImage={effectiveSelectImage}
        onActivate={effectiveActivate}
      />
    );
  };

  const renderTable = (tbl: TableBlock, measuring: boolean, first: boolean) => {
    const source = originals.get(tbl.id) as TableBlock;
    const baseColumns = resolveTableColumnWidths(source);
    const activeResize = !measuring && colResize?.tableId === tbl.id ? colResize : null;
    const columns = activeResize ? activeResize.currentWidthsPt : baseColumns;
    const totalWidth = columns.reduce((a, b) => a + b, 0) || 1;
    const bodyWidthPt = Math.max(72, columnWidth / PT_TO_PX);

    const startColResize = (boundaryIdx: number) => (e: React.PointerEvent<HTMLSpanElement>) => {
      e.preventDefault();
      e.stopPropagation();
      try {
        e.currentTarget.setPointerCapture(e.pointerId);
      } catch {
        // Ignore synthetic PointerEvents without active browser pointer ID.
      }
      const tableEl = e.currentTarget.closest('table');
      const tableWidthPx = Math.max(72, (tableEl?.getBoundingClientRect().width ?? columnWidth * zoom));
      // Normalize pure-ratio fallback widths (e.g. [1,1,1]) to actual page-body points.
      const baseSum = baseColumns.reduce((a, b) => a + b, 0) || 1;
      const startWidthsPt =
        source.colWidthsPt && source.colWidthsPt.length === baseColumns.length
          ? [...source.colWidthsPt]
          : baseColumns.map((w) => Math.round(((w / baseSum) * bodyWidthPt) * 10) / 10);
      const next = {
        tableId: tbl.id,
        boundaryIdx,
        startClientX: e.clientX,
        startWidthsPt,
        currentWidthsPt: [...startWidthsPt],
        tableWidthPx,
      };
      colResizeRef.current = next;
      setColResize(next);
    };

    const moveColResize = (e: React.PointerEvent<HTMLSpanElement>) => {
      const cur = colResizeRef.current;
      if (!cur || cur.tableId !== tbl.id) return;
      e.preventDefault();
      e.stopPropagation();
      const totalPt = cur.startWidthsPt.reduce((a, b) => a + b, 0) || bodyWidthPt;
      const deltaPt = ((e.clientX - cur.startClientX) / cur.tableWidthPx) * totalPt;
      const i = cur.boundaryIdx;
      const minColPt = 24;
      const pairSum = cur.startWidthsPt[i] + cur.startWidthsPt[i + 1];
      const nextLeft = Math.max(minColPt, Math.min(pairSum - minColPt, cur.startWidthsPt[i] + deltaPt));
      const nextRight = pairSum - nextLeft;
      const updated = [...cur.startWidthsPt];
      updated[i] = Math.round(nextLeft * 10) / 10;
      updated[i + 1] = Math.round(nextRight * 10) / 10;
      const nextState = { ...cur, currentWidthsPt: updated };
      colResizeRef.current = nextState;
      setColResize(nextState);
    };

    const endColResize = (commit: boolean) => (e: React.PointerEvent<HTMLSpanElement>) => {
      const finalResize = colResizeRef.current;
      if (!finalResize || finalResize.tableId !== tbl.id) return;
      e.stopPropagation();
      colResizeRef.current = null;
      setColResize(null);
      if (!commit) return;
      const changed = finalResize.currentWidthsPt.some(
        (w, idx) => Math.abs(w - finalResize.startWidthsPt[idx]) >= 0.5,
      );
      if (!changed) return;
      const commitDraft = localCommitRef.current;
      const run = () =>
        void onEdit({
          type: 'resizeTableColumns',
          tableId: tbl.id,
          colWidthsPt: finalResize.currentWidthsPt,
        });
      if (commitDraft) void commitDraft().then(run);
      else run();
    };

    const b = tbl.borders;
    const hasExplicitWidths = Boolean(
      source.colWidthsPt &&
        source.colWidthsPt.length === columns.length &&
        source.widthType !== 'pct',
    );
    const naturalWidthPx = hasExplicitWidths ? Math.round(totalWidth * PT_TO_PX) : 0;
    const useNaturalWidth =
      naturalWidthPx > 0 && naturalWidthPx < columnWidth - 4 && pageView;
    const tableStyle: React.CSSProperties = useNaturalWidth
      ? {
          width: `${naturalWidthPx}px`,
          maxWidth: '100%',
          marginLeft: tbl.align === 'center' || tbl.align === 'right' ? 'auto' : undefined,
          marginRight: tbl.align === 'center' ? 'auto' : undefined,
        }
      : {};

    const activeResizeLeftPct = activeResize
      ? (activeResize.currentWidthsPt
          .slice(0, activeResize.boundaryIdx + 1)
          .reduce((a, c) => a + c, 0) *
          100) /
        totalWidth
      : null;

    return (
      <div
        key={tbl.id}
        id={measuring || !first ? undefined : `block-${tbl.id}`}
        className={`doc-table-wrap ${activeResize ? 'resizing-cols' : ''}`}
      >
        {activeResize && activeResizeLeftPct !== null && (
          <div className="table-col-resize-tooltip" style={{ left: `${activeResizeLeftPct}%` }}>
            左列 {ptToCm(activeResize.currentWidthsPt[activeResize.boundaryIdx]).toFixed(2)} cm · 右列{' '}
            {ptToCm(activeResize.currentWidthsPt[activeResize.boundaryIdx + 1]).toFixed(2)} cm
          </div>
        )}
        <table className="doc-table" style={tableStyle}>
          {columns.length > 0 && <colgroup>
            {columns.map((size, i) => <col key={i} style={{width: `${size * 100 / totalWidth}%`}} />)}
            <col style={{width: pageView ? 0 : 58}} />
          </colgroup>}
          {rowGroups(tbl.rows).map(group => (
          <tbody key={group[0].id} className={group.some(r => r.isHeader) ? 'table-header-group' : undefined}>
            {group.map(row => {
              const canDeleteRow = source.rows.length > 1 && !row.hasVerticalMerge;
              const isFirstRow = row === source.rows[0];
              const isLastRow = row === source.rows.at(-1);
              let gridColCursor = 0;
              const rowHeightStyle: React.CSSProperties | undefined = row.heightPt
                ? { height: `${Math.round(row.heightPt * PT_TO_PX)}px` }
                : undefined;
              return (
                <tr key={row.id} style={rowHeightStyle}>
                  {row.cells.map((cell, cIdx) => {
                    const cellGridStart = gridColCursor;
                    const cellGridEnd = cellGridStart + Math.max(1, cell.colSpan);
                    gridColCursor = cellGridEnd;
                    if (cell.vMergedContinuation) return null;
                    const isFirstCol = cIdx === 0;
                    const isLastCol = cIdx === row.cells.length - 1;
                    const cb = cell.cellBorders;
                    const fallbackBorder = b
                      ? 'none'
                      : showFormattingMarks
                        ? '1px dashed rgba(148, 163, 184, 0.5)'
                        : cell.borderColor || tbl.borderColor
                          ? `1px solid ${cell.borderColor ?? tbl.borderColor}`
                          : 'none';

                    const borderTop = cb?.top ?? (isFirstRow ? b?.top : b?.insideH) ?? fallbackBorder;
                    const borderBottom = cb?.bottom ?? (isLastRow ? b?.bottom : b?.insideH) ?? fallbackBorder;
                    const borderLeft = cb?.left ?? (isFirstCol ? b?.left : b?.insideV) ?? fallbackBorder;
                    const borderRight = cb?.right ?? (isLastCol ? b?.right : b?.insideV) ?? fallbackBorder;
                    const boundaryIdx = cellGridEnd - 1;
                    const canResizeRight = !readOnly && !measuring && boundaryIdx >= 0 && boundaryIdx < columns.length - 1;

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
                        }}
                      >
                        {cell.paragraphs.map(cp => paragraph(cp, measuring, {
                          inTableCell: true, tableId: tbl.id, rowIndex: row.rowIndex,
                          colIndex: cIdx, canDeleteRow,
                        }))}
                        {canResizeRight && (
                          <span
                            className={`table-col-resizer ${activeResize?.boundaryIdx === boundaryIdx ? 'dragging' : ''}`}
                            data-table-col-resizer={`${tbl.id}:${boundaryIdx}`}
                            title="左右拖动调整列宽（无损更新 Word <w:tblGrid>）"
                            onMouseDown={(e) => e.preventDefault()}
                            onClick={(e) => e.stopPropagation()}
                            onPointerDown={startColResize(boundaryIdx)}
                            onPointerMove={moveColResize}
                            onPointerUp={endColResize(true)}
                            onPointerCancel={endColResize(false)}
                          />
                        )}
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
          ))}
        </table>
      </div>
    );
  };

  const renderBlock = (part: Fragment, measuring = false) => {
    const block = part.block;
    if (!originals.has(block.id)) return null;
    if (block.type === 'table') return renderTable(block, measuring, part.first);
    const source = originals.get(block.id) as ParagraphBlock;
    const editing = !readOnly && !measuring && activePart === part;
    return paragraph(editing ? source : block, measuring, {
      omitId: measuring || !part.first,
      fragmentStart: part.start,
      multiSelRange: !measuring ? multiRangeByParaId.get(source.id) : undefined,
      isEditing: editing,
      editorHeight: pageView ? Math.max(72, bodyHeight - part.top) : undefined,
      initialOffset: clicked?.id === source.id ? clicked.offset : undefined,
      onActivate: (ctx, e) => {
        if (suppressNextClickRef.current) return;
        const offset = computeOffsetInWrap(e.currentTarget, e.clientX, e.clientY);
        if (e.shiftKey) {
          const anchorId =
            multiSelection?.anchorId ??
            (activeSelection && !activeSelection.inTableCell && !activeSelection.isHeaderFooter
              ? activeSelection.paragraph.id
              : null);
          const anchorOffset =
            multiSelection?.anchorOffset ?? activeSelection?.caretOffset ?? 0;
          if (anchorId && anchorId !== source.id) {
            handleDeactivate();
            onMultiSelectionChange({
              anchorId,
              anchorOffset,
              focusId: source.id,
              focusOffset: offset,
            });
            return;
          }
        }
        onMultiSelectionChange(null);
        setClicked({ id: source.id, offset });
        handleActivate({ ...ctx, paragraph: source });
      },
    });
  };

  const handleRulerPageSetup = useCallback(
    (patch: Partial<PageSetup>) => {
      const commit = localCommitRef.current;
      const run = () =>
        void onEdit({
          type: 'updatePageSetup',
          pageSetup: patch,
          sectionIndex: sections.length > 1 ? activeSecIndex : undefined,
        });
      if (commit) void commit().then(run);
      else run();
    },
    [activeSecIndex, onEdit, sections.length],
  );

  const handleRulerParagraphIndent = useCallback(
    (patch: { indentFirstLinePt?: number; indentLeftPt?: number; indentRightPt?: number }) => {
      const targetId = activeSelection?.paragraph.id;
      if (!targetId) return;
      const commit = localCommitRef.current;
      const run = () =>
        void onEdit({
          type: 'formatParagraphLayout',
          targetId,
          layout: patch,
        });
      if (commit) void commit().then(run);
      else run();
    },
    [activeSelection?.paragraph.id, onEdit],
  );

  return (
    <main
      ref={viewportRef}
      className={`canvas-viewport ${formatPainterActive && !readOnly ? 'format-painter-cursor' : ''} ${readOnly ? 'read-only-mode' : ''}`}
      onPointerDown={(e) => {
        if (readOnly || formatPainterActive || e.button !== 0 || e.shiftKey) return;
        const target = e.target as HTMLElement | null;
        if (target?.closest('button, input, select, .table-col-resizer, .image-resize-handle, .image-mini-controls')) {
          return;
        }
        const wrap = target?.closest('[data-para-id]') as HTMLElement | null;
        if (!wrap) return;
        const anchorId = wrap.getAttribute('data-para-id');
        if (!anchorId) return;
        const anchorOffset = computeOffsetInWrap(wrap, e.clientX, e.clientY);
        crossDragRef.current = { anchorId, anchorOffset, active: false };
      }}
      onClick={() => {
        if (suppressNextClickRef.current) return;
        if (!readOnly) {
          onMultiSelectionChange(null);
          handleDeactivate();
        }
      }}
    >
      {showRuler && !readOnly && (
        <PageRuler
          pageSetup={activeSectionSetup}
          zoom={zoom}
          activeParagraph={activeSelection?.paragraph ?? null}
          showIndentHandles={Boolean(
            activeSelection && !activeSelection.inTableCell && !activeSelection.isHeaderFooter,
          )}
          onUpdatePageSetup={handleRulerPageSetup}
          onUpdateParagraphIndent={handleRulerParagraphIndent}
        />
      )}
      {pageView && (
        <div ref={measureRef} className="page-measure paged-layout" inert aria-hidden="true">
          {flows.map((flow, i) => {
            const flowSetup = sections[flow.sectionIndex]?.pageSetup ?? document.pageSetup;
            const flowGeo = pageGeometry(flowSetup);
            return (
              <div
                key={i}
                className="page-flow"
                style={{
                  width: flowGeo.columnWidth,
                  height: flowGeo.bodyHeight,
                  columnGap: COLUMN_GAP,
                  '--body-height': `${flowGeo.bodyHeight}px`,
                } as React.CSSProperties}
              >
                {flow.fragments.map(part => renderBlock(part, true))}
              </div>
            );
          })}
        </div>
      )}
      {(() => {
        const sheetGeos = blockPages.map((pg) => {
          const setup = sections[pg.sectionIndex]?.pageSetup ?? document.pageSetup;
          return { setup, geo: pageGeometry(setup) };
        });
        const maxSheetWidth = Math.max(width, ...sheetGeos.map((g) => g.geo.width));
        const totalStackHeight = sheetGeos.reduce((sum, g) => sum + g.geo.height, 0) + Math.max(0, blockPages.length - 1) * 24;
        return (
      <div className="paper-wrapper" style={{
        width: maxSheetWidth * zoom,
        height: pageView ? totalStackHeight * zoom : undefined,
      }}>
        <div className={pageView ? 'paper-stack paged-layout' : 'paper-stack'}
          style={{
            width: maxSheetWidth, zoom: pageView ? undefined : zoom,
            transform: pageView ? `scale(${zoom})` : undefined,
          } as React.CSSProperties}>
        {blockPages.map((pageObj, pageIdx) => {
          const pageBlocks = pageObj.fragments;
          const { setup: sheetSetup, geo: sheetGeo } = sheetGeos[pageIdx];
          const pnMeta = pageNumberMeta[pageIdx] ?? { label: String(pageIdx + 1), isFirstInSection: pageIdx === 0, totalLabel: String(blockPages.length) };
          const suppressHf = Boolean(sheetSetup.differentFirstPage && pnMeta.isFirstInSection);
          const secInfo = sections[pageObj.sectionIndex];
          const hasSectionHdrMeta = sections.some((s) => s.headerPartPath !== undefined);
          const hasSectionFtrMeta = sections.some((s) => s.footerPartPath !== undefined);
          const secHeader = secInfo?.headerPartPath
            ? document.headers.find((h) => h.partPath === secInfo.headerPartPath)
            : undefined;
          const secFooter = secInfo?.footerPartPath
            ? document.footers.find((f) => f.partPath === secInfo.footerPartPath)
            : undefined;
          const pageHeaders = suppressHf
            ? []
            : hasSectionHdrMeta
              ? (expandHeaders && pageIdx === 0 ? document.headers : secHeader ? [secHeader] : [])
              : (pageIdx === 0 ? visibleHeaders : document.headers.slice(0, 1));
          const pageFooters = suppressHf
            ? []
            : hasSectionFtrMeta
              ? (expandFooters && pageIdx === blockPages.length - 1 ? document.footers : secFooter ? [secFooter] : [])
              : (pageIdx === blockPages.length - 1 ? visibleFooters : document.footers.slice(0, 1));
          const editingHeaderOnPage =
            clampedHfPage === pageIdx &&
            pageHeaders.some((hf) => hf.paragraphs.some((p) => p.id === activeTargetId));
          const editingFooterOnPage =
            clampedHfPage === pageIdx &&
            pageFooters.some((hf) => hf.paragraphs.some((p) => p.id === activeTargetId));
          return (
          <article key={pageIdx} className={`paper-sheet ${pageView ? 'paged-sheet' : ''}`}
            data-section-index={pageObj.sectionIndex}
            style={{
              width: sheetGeo.width,
              height: pageView ? sheetGeo.height : undefined,
              padding: `${sheetGeo.top}px ${sheetGeo.right}px ${sheetGeo.bottom}px ${sheetGeo.left}px`,
              marginInline: 'auto',
              '--pad-top': `${sheetGeo.top}px`,
              '--pad-bottom': `${sheetGeo.bottom}px`,
              '--pad-left': `${sheetGeo.left}px`,
              '--pad-right': `${sheetGeo.right}px`,
              '--body-height': `${sheetGeo.bodyHeight}px`,
            } as React.CSSProperties}>
            {pageHeaders.length > 0 && (
              <div className={`hf-band ${editingHeaderOnPage || showFormattingMarks ? 'hf-active' : ''}`}>
                {(editingHeaderOnPage || (showFormattingMarks && pageIdx === 0)) && (
                  <div className="hf-tag" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                    <span>页眉{document.headers.length > 1 ? ` · 共 ${document.headers.length} 节` : ''}</span>
                    {document.headers.length > 1 && pageIdx === 0 && (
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
                )}
                {pageHeaders.map((hf) =>
                  hf.paragraphs.map(p => paragraph(p, false, {
                    isHeaderFooter: true,
                    omitId: pageIdx !== 0,
                    livePageNumber: pnMeta.label,
                    liveTotalPages: pnMeta.totalLabel,
                    isEditing: activeTargetId === p.id && clampedHfPage === pageIdx,
                    initialOffset: clicked?.id === p.id ? clicked.offset : undefined,
                    onActivate: (ctx, e) => {
                      const node = e.currentTarget.querySelector('.doc-paragraph');
                      const range = node?.ownerDocument.caretRangeFromPoint(e.clientX, e.clientY);
                      let offset = p.plainText.length;
                      if (node && range && node.contains(range.startContainer)) {
                        range.setStart(node, 0);
                        const prefix = range.cloneContents();
                        prefix.querySelectorAll('.list-marker, .empty-placeholder, del, .protected-chip, .omml-locked-box, .footnote-ref-chip, .doc-image-box, .page-break-line').forEach(el => el.remove());
                        prefix.querySelectorAll('br').forEach(br => br.replaceWith('\n'));
                        offset = (prefix.textContent ?? '').replaceAll('\u2003\u2003', '\t').length;
                      }
                      setActiveHfPage(pageIdx);
                      handleActivate(ctx);
                      setClicked({ id: p.id, offset });
                    },
                  })),
                )}
              </div>
            )}

            <div
              className={`paper-body-content ${pageView && sheetGeo.columnCount > 1 ? 'multi-column' : ''} ${sheetSetup.columnSeparator ? 'with-col-sep' : ''}`}
              style={
                sheetGeo.columnCount > 1
                  ? pageView
                    ? ({
                        '--col-count': sheetGeo.columnCount,
                        '--col-gap': `${sheetGeo.columnSpacePx}px`,
                      } as React.CSSProperties)
                    : {
                        columnCount: sheetGeo.columnCount,
                        columnGap: `${sheetGeo.columnSpacePx}px`,
                        columnRule: sheetSetup.columnSeparator ? '1px solid #cbd5e1' : undefined,
                      }
                  : undefined
              }
            >
              {pageView && sheetGeo.columnCount > 1
                ? Array.from({ length: sheetGeo.columnCount }, (_, cIdx) => (
                    <div key={cIdx} className="page-column-track" data-col-index={cIdx}>
                      {pageBlocks
                        .filter((part) => part.colIndex === cIdx)
                        .map((part) => (
                          <div
                            key={`${cIdx}-${part.block.id}`}
                            className="page-fragment"
                            data-block={part.block.id}
                          >
                            {renderBlock(part)}
                          </div>
                        ))}
                    </div>
                  ))
                : pageBlocks.map((part) =>
                    pageView ? (
                      <div key={part.block.id} className="page-fragment" data-block={part.block.id}>
                        {renderBlock(part)}
                      </div>
                    ) : (
                      renderBlock(part)
                    ),
                  )}
            </div>

            {pageFooters.length > 0 && (
              <div className={`hf-band footer ${editingFooterOnPage || showFormattingMarks ? 'hf-active' : ''}`}>
                {(editingFooterOnPage || (showFormattingMarks && pageIdx === blockPages.length - 1)) && (
                  <div className="hf-tag" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                    <span>页脚{document.footers.length > 1 ? ` · 共 ${document.footers.length} 节` : ''}</span>
                    {document.footers.length > 1 && pageIdx === blockPages.length - 1 && (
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
                )}
                {pageFooters.map((hf) =>
                  hf.paragraphs.map(p => paragraph(p, false, {
                    isHeaderFooter: true,
                    omitId: pageIdx !== blockPages.length - 1,
                    livePageNumber: pnMeta.label,
                    liveTotalPages: pnMeta.totalLabel,
                    isEditing: activeTargetId === p.id && clampedHfPage === pageIdx,
                    initialOffset: clicked?.id === p.id ? clicked.offset : undefined,
                    onActivate: (ctx, e) => {
                      const node = e.currentTarget.querySelector('.doc-paragraph');
                      const range = node?.ownerDocument.caretRangeFromPoint(e.clientX, e.clientY);
                      let offset = p.plainText.length;
                      if (node && range && node.contains(range.startContainer)) {
                        range.setStart(node, 0);
                        const prefix = range.cloneContents();
                        prefix.querySelectorAll('.list-marker, .empty-placeholder, del, .protected-chip, .omml-locked-box, .footnote-ref-chip, .doc-image-box, .page-break-line').forEach(el => el.remove());
                        prefix.querySelectorAll('br').forEach(br => br.replaceWith('\n'));
                        offset = (prefix.textContent ?? '').replaceAll('\u2003\u2003', '\t').length;
                      }
                      setActiveHfPage(pageIdx);
                      handleActivate(ctx);
                      setClicked({ id: p.id, offset });
                    },
                  })),
                )}
              </div>
            )}

            {pageView && showFormattingMarks && (
              <div className="page-number-badge">
                {sections.length > 1 ? `第 ${pageObj.sectionIndex + 1} 节 · ` : ''}第 {pnMeta.label} / {pnMeta.totalLabel} 页
              </div>
            )}
          </article>
          );
        })}
        </div>
      </div>
        );
      })()}
      {contextMenu && !readOnly && (() => {
        const cmCtx = contextMenu.ctx;
        const freshTarget =
          activeSelection && activeSelection.paragraph.id === cmCtx.paragraph.id
            ? activeSelection
            : cmCtx;
        const targetP = freshTarget.paragraph;
        const selRange =
          freshTarget.selectionRange && freshTarget.selectionRange.end > freshTarget.selectionRange.start
            ? freshTarget.selectionRange
            : undefined;
        const fmt = getFormatAtSelection(targetP, selRange, freshTarget.caretOffset);
        const runCtxEdit = (op: EditOperation) => {
          setContextMenu(null);
          const commit = localCommitRef.current;
          if (commit) void commit().then(() => onEdit(op));
          else void onEdit(op);
        };
        return (
          <div
            className="word-context-menu"
            data-context-menu="true"
            style={{ left: contextMenu.x, top: contextMenu.y }}
            onMouseDown={(e) => e.preventDefault()}
            onClick={(e) => e.stopPropagation()}
          >
            <button
              onClick={() => {
                setContextMenu(null);
                window.document.execCommand('cut');
              }}
            >
              <span>剪切</span>
              <kbd>⌘X</kbd>
            </button>
            <button
              onClick={() => {
                setContextMenu(null);
                window.document.execCommand('copy');
              }}
            >
              <span>拷贝</span>
              <kbd>⌘C</kbd>
            </button>
            <button
              onClick={() => {
                setContextMenu(null);
                window.document.execCommand('paste');
              }}
            >
              <span>粘贴</span>
              <kbd>⌘V</kbd>
            </button>
            <div className="ctx-sep" />
            <button
              className={fmt.bold ? 'checked' : ''}
              onClick={() =>
                runCtxEdit({
                  type: 'formatParagraph',
                  targetId: targetP.id,
                  format: { bold: !fmt.bold },
                  range: selRange,
                })
              }
            >
              <span>{fmt.bold ? '✓ 加粗' : '加粗'}</span>
              <kbd>⌘B</kbd>
            </button>
            <button
              className={fmt.italic ? 'checked' : ''}
              onClick={() =>
                runCtxEdit({
                  type: 'formatParagraph',
                  targetId: targetP.id,
                  format: { italic: !fmt.italic },
                  range: selRange,
                })
              }
            >
              <span>{fmt.italic ? '✓ 斜体' : '斜体'}</span>
              <kbd>⌘I</kbd>
            </button>
            <button
              className={fmt.underline ? 'checked' : ''}
              onClick={() =>
                runCtxEdit({
                  type: 'formatParagraph',
                  targetId: targetP.id,
                  format: { underline: !fmt.underline },
                  range: selRange,
                })
              }
            >
              <span>{fmt.underline ? '✓ 取消下划线' : '下划线'}</span>
              <kbd>⌘U</kbd>
            </button>
            <button
              onClick={() =>
                runCtxEdit({
                  type: 'formatParagraph',
                  targetId: targetP.id,
                  format: { clearFormatting: true },
                  range: selRange,
                })
              }
            >
              <span>清除格式</span>
            </button>
            {cmCtx.inTableCell && cmCtx.tableId && cmCtx.rowIndex !== undefined && cmCtx.colIndex !== undefined && (
              <>
                <div className="ctx-sep" />
                <button
                  onClick={() =>
                    runCtxEdit({
                      type: 'cloneTableRow',
                      tableId: cmCtx.tableId!,
                      afterRowIndex: cmCtx.rowIndex!,
                    })
                  }
                >
                  <span>在下方插入行</span>
                </button>
                {cmCtx.canDeleteRow && (
                  <button
                    className="danger"
                    onClick={() =>
                      runCtxEdit({
                        type: 'deleteTableRow',
                        tableId: cmCtx.tableId!,
                        rowIndex: cmCtx.rowIndex!,
                      })
                    }
                  >
                    <span>删除本行</span>
                  </button>
                )}
                <button
                  onClick={() =>
                    runCtxEdit({
                      type: 'insertTableColumn',
                      tableId: cmCtx.tableId!,
                      afterColIndex: cmCtx.colIndex!,
                    })
                  }
                >
                  <span>在右侧插入列</span>
                </button>
                <button
                  className="danger"
                  onClick={() =>
                    runCtxEdit({
                      type: 'deleteTableColumn',
                      tableId: cmCtx.tableId!,
                      colIndex: cmCtx.colIndex!,
                    })
                  }
                >
                  <span>删除本列</span>
                </button>
              </>
            )}
          </div>
        );
      })()}
    </main>
  );
};
