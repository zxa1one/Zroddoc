import React, { useCallback, useEffect, useRef, useState } from 'react';
import { CopyPlus, Lock, Trash2 } from 'lucide-react';
import type {
  DocxDocumentModel,
  EditOperation,
  ParagraphBlock,
  RunFormat,
  TableBlock,
} from '@intact-office/core';
import type { ActiveSelectionContext } from './FormatBar';

interface DocumentCanvasProps {
  document: DocxDocumentModel;
  zoom: number;
  trackChanges: boolean;
  author: string;
  searchQuery: string;
  caseSensitive: boolean;
  activeHighlightId: string | null;
  activeTargetId: string | null;
  onActiveChange: (ctx: ActiveSelectionContext | null) => void;
  onRegisterCommitDraft: (fn: (() => Promise<void>) | null) => void;
  onEdit: (op: EditOperation) => Promise<void>;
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
  onActivate: (ctx: ActiveSelectionContext) => void;
  onDeactivate: () => void;
  onSelectionRangeChange: (range: { start: number; end: number } | undefined) => void;
  onRegisterCommitDraft: (fn: (() => Promise<void>) | null) => void;
  onEdit: (op: EditOperation) => Promise<void>;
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
  onActivate,
  onDeactivate,
  onSelectionRangeChange,
  onRegisterCommitDraft,
  onEdit,
}) => {
  const [draft, setDraft] = useState(p.plainText);
  const draftRef = useRef(draft);
  draftRef.current = draft;
  const textareaRef = useRef<HTMLTextAreaElement>(null);

  useEffect(() => {
    setDraft(p.plainText);
  }, [p.plainText, isEditing]);

  useEffect(() => {
    if (isEditing && textareaRef.current) {
      const ta = textareaRef.current;
      if (document.activeElement !== ta) ta.focus();
      ta.style.height = '0px';
      ta.style.height = `${Math.max(20, ta.scrollHeight)}px`;
    }
  }, [isEditing, draft]);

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

  return (
    <div
      id={`block-${p.id}`}
      className={`doc-paragraph-wrap ${isEditing ? 'editing' : ''} ${isHighlighted ? 'highlighted' : ''}`}
      onClick={(e) => {
        e.stopPropagation();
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
      {p.pageBreakBefore && <div className="page-break-line">分页符</div>}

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
            onChange={(e) => setDraft(e.target.value)}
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
              if (e.key === 'Escape') {
                e.preventDefault();
                setDraft(p.plainText);
                onDeactivate();
              } else if ((e.metaKey || e.ctrlKey) && e.key === 'Enter') {
                e.preventDefault();
                void commitAndExit();
              } else if ((e.metaKey || e.ctrlKey) && ['b', 'i', 'u'].includes(e.key.toLowerCase())) {
                e.preventDefault();
                const ta = textareaRef.current;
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

          {p.hasProtectedNodes && (
            <div className="inline-protected-hint">
              <Lock size={11} />
              <span>本段含受保护公式/图片/域代码，修改文字时原微软节点将 100% 锁定保留</span>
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
                return (
                  <span
                    key={idx}
                    style={{
                      ...css,
                      color: seg.hyperlink ? '#2563eb' : css.color,
                      textDecoration: seg.hyperlink ? 'underline' : css.textDecoration,
                    }}
                  >
                    {content}
                  </span>
                );
              }
              if (seg.kind === 'image') {
                const asset = seg.mediaPath ? media[seg.mediaPath] : undefined;
                if (asset) {
                  return (
                    <img
                      key={idx}
                      src={asset.dataUrl}
                      alt={seg.alt ?? 'Embedded image'}
                      className="doc-inline-image"
                      style={{
                        width: seg.widthPx ? `${Math.min(seg.widthPx, 640)}px` : undefined,
                      }}
                    />
                  );
                }
                return (
                  <span key={idx} className="protected-chip">
                    <Lock size={11} />
                    <span>图片: {seg.alt ?? seg.relId}</span>
                  </span>
                );
              }
              if (seg.kind === 'protected') {
                return (
                  <span key={idx} className="protected-chip" title="受保护的微软原生态节点，保存时一字节不动">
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

export const DocumentCanvas: React.FC<DocumentCanvasProps> = ({
  document,
  zoom,
  trackChanges,
  author,
  searchQuery,
  caseSensitive,
  activeHighlightId,
  activeTargetId,
  onActiveChange,
  onRegisterCommitDraft,
  onEdit,
}) => {
  const [expandHeaders, setExpandHeaders] = useState(false);
  const [expandFooters, setExpandFooters] = useState(false);
  const activeCtxRef = useRef<ActiveSelectionContext | null>(null);

  const visibleHeaders = expandHeaders ? document.headers : document.headers.slice(0, 1);
  const visibleFooters = expandFooters ? document.footers : document.footers.slice(0, 1);

  const handleActivate = useCallback(
    (ctx: ActiveSelectionContext) => {
      activeCtxRef.current = ctx;
      onActiveChange(ctx);
    },
    [onActiveChange],
  );

  const handleDeactivate = useCallback(() => {
    activeCtxRef.current = null;
    onActiveChange(null);
  }, [onActiveChange]);

  const handleSelectionRangeChange = useCallback(
    (range: { start: number; end: number } | undefined) => {
      if (!activeCtxRef.current) return;
      const updated = { ...activeCtxRef.current, selectionRange: range };
      activeCtxRef.current = updated;
      onActiveChange(updated);
    },
    [onActiveChange],
  );

  const paperWidthPx = Math.round(document.pageSetup.widthPt * PT_TO_PX);
  const padTop = Math.max(32, Math.round(document.pageSetup.marginTopPt * PT_TO_PX * 0.72));
  const padBottom = Math.max(36, Math.round(document.pageSetup.marginBottomPt * PT_TO_PX * 0.72));
  const padLeft = Math.max(36, Math.round(document.pageSetup.marginLeftPt * PT_TO_PX * 0.8));
  const padRight = Math.max(36, Math.round(document.pageSetup.marginRightPt * PT_TO_PX * 0.8));

  const renderTable = (tbl: TableBlock) => (
    <div key={tbl.id} id={`block-${tbl.id}`} className="doc-table-wrap">
      <table className="doc-table">
        <tbody>
          {tbl.rows.map((row) => {
            const canDeleteRow = tbl.rows.length > 1 && !row.hasVerticalMerge;
            return (
              <tr key={row.id}>
                {row.cells.map((cell, cIdx) => {
                  if (cell.vMergedContinuation) return null;
                  return (
                    <td
                      key={cell.id}
                      colSpan={cell.colSpan}
                      rowSpan={cell.rowSpan}
                      style={{
                        backgroundColor: cell.shadingColor,
                        borderColor: cell.borderColor ?? tbl.borderColor ?? '#cbd5e1',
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
                          onActivate={handleActivate}
                          onDeactivate={handleDeactivate}
                          onSelectionRangeChange={handleSelectionRangeChange}
                          onRegisterCommitDraft={onRegisterCommitDraft}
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

  return (
    <main className="canvas-viewport" onClick={handleDeactivate}>
      <div
        className="paper-wrapper"
        style={{
          transform: zoom === 1 ? undefined : `scale(${zoom})`,
          marginBottom: zoom > 1 ? `${(zoom - 1) * 900}px` : undefined,
        }}
      >
        <article
          className="paper-sheet"
          style={{
            width: `${paperWidthPx}px`,
            padding: `${padTop}px ${padRight}px ${padBottom}px ${padLeft}px`,
          }}
        >
          {document.headers.length > 0 && (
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
                    onActivate={handleActivate}
                    onDeactivate={handleDeactivate}
                    onSelectionRangeChange={handleSelectionRangeChange}
                    onRegisterCommitDraft={onRegisterCommitDraft}
                    onEdit={onEdit}
                  />
                )),
              )}
            </div>
          )}

          {document.blocks.map((block) =>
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
                onActivate={handleActivate}
                onDeactivate={handleDeactivate}
                onSelectionRangeChange={handleSelectionRangeChange}
                onRegisterCommitDraft={onRegisterCommitDraft}
                onEdit={onEdit}
              />
            ) : (
              renderTable(block)
            ),
          )}

          {document.footers.length > 0 && (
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
                    onActivate={handleActivate}
                    onDeactivate={handleDeactivate}
                    onSelectionRangeChange={handleSelectionRangeChange}
                    onRegisterCommitDraft={onRegisterCommitDraft}
                    onEdit={onEdit}
                  />
                )),
              )}
            </div>
          )}
        </article>
      </div>
    </main>
  );
};
