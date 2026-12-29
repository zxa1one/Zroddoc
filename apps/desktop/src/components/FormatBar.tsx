import React, { useEffect, useRef, useState } from 'react';
import {
  AlignCenter,
  AlignJustify,
  AlignLeft,
  AlignRight,
  Bold,
  CopyPlus,
  Highlighter,
  IndentIncrease,
  Italic,
  Palette,
  Plus,
  Strikethrough,
  Trash2,
  Underline,
} from 'lucide-react';
import type { EditOperation, ParagraphBlock } from '@intact-office/core';

export interface ActiveSelectionContext {
  paragraph: ParagraphBlock;
  inTableCell: boolean;
  isHeaderFooter: boolean;
  tableId?: string;
  rowIndex?: number;
  canDeleteRow?: boolean;
  selectionRange?: { start: number; end: number };
}

interface FormatBarProps {
  active: ActiveSelectionContext | null;
  onFormatOp: (op: EditOperation) => Promise<void>;
}

const FONT_OPTIONS = [
  { label: '宋体', value: '宋体' },
  { label: '微软雅黑', value: '微软雅黑' },
  { label: '黑体', value: '黑体' },
  { label: '楷体', value: '楷体' },
  { label: '仿宋', value: '仿宋' },
  { label: 'Times New Roman', value: 'Times New Roman' },
  { label: 'Calibri', value: 'Calibri' },
  { label: 'Arial', value: 'Arial' },
];

const SIZE_OPTIONS = [
  { label: '9 pt', value: 9 },
  { label: '10.5 pt (五号)', value: 10.5 },
  { label: '11 pt', value: 11 },
  { label: '12 pt (小四)', value: 12 },
  { label: '14 pt (四号)', value: 14 },
  { label: '15 pt (小三)', value: 15 },
  { label: '16 pt (三号)', value: 16 },
  { label: '18 pt (小二)', value: 18 },
  { label: '22 pt (二号)', value: 22 },
  { label: '26 pt (一号)', value: 26 },
  { label: '36 pt', value: 36 },
];

const LINE_HEIGHT_OPTIONS = [
  { label: '1.0×', value: 1.0 },
  { label: '1.15×', value: 1.15 },
  { label: '1.5×', value: 1.5 },
  { label: '1.75×', value: 1.75 },
  { label: '2.0×', value: 2.0 },
];

const TEXT_COLORS = [
  { label: '自动黑色', value: 'AUTO', swatch: '#111827' },
  { label: '深灰', value: '#4B5563', swatch: '#4B5563' },
  { label: '正红', value: '#DC2626', swatch: '#DC2626' },
  { label: '商务蓝', value: '#2563EB', swatch: '#2563EB' },
  { label: '深海蓝', value: '#1E3A8A', swatch: '#1E3A8A' },
  { label: '翠绿', value: '#15803D', swatch: '#15803D' },
  { label: '琥珀橙', value: '#D97706', swatch: '#D97706' },
  { label: '紫色', value: '#7C3AED', swatch: '#7C3AED' },
];

const HIGHLIGHT_COLORS = [
  { label: '无高亮', value: 'none', swatch: 'transparent' },
  { label: '柠檬黄', value: '#FEF08A', swatch: '#FEF08A' },
  { label: '薄荷绿', value: '#BBF7D0', swatch: '#BBF7D0' },
  { label: '天蓝', value: '#BFDBFE', swatch: '#BFDBFE' },
  { label: '浅粉红', value: '#FECACA', swatch: '#FECACA' },
  { label: '浅灰', value: '#E5E7EB', swatch: '#E5E7EB' },
];

export const FormatBar: React.FC<FormatBarProps> = ({ active, onFormatOp }) => {
  const [openMenu, setOpenMenu] = useState<'color' | 'highlight' | null>(null);
  const barRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    const close = (e: MouseEvent) => {
      if (barRef.current && !barRef.current.contains(e.target as Node)) {
        setOpenMenu(null);
      }
    };
    window.addEventListener('mousedown', close);
    return () => window.removeEventListener('mousedown', close);
  }, []);

  const p = active?.paragraph;
  const disabled = !p;
  const hasRange = Boolean(
    active?.selectionRange && active.selectionRange.end > active.selectionRange.start,
  );

  // Derive representative active formatting from first text segment or defaultFormat
  const firstTextFmt = p?.segments.find((s) => s.kind === 'text')?.format ?? p?.defaultFormat;
  const currentFont = firstTextFmt?.eastAsiaFont ?? firstTextFmt?.fontFamily ?? '';
  const currentSize = firstTextFmt?.fontSizePt ?? p?.defaultFormat.fontSizePt ?? 11;
  const currentHeading = p?.outlineLevel !== undefined ? Math.min(3, p.outlineLevel + 1) : 0;
  const currentAlign = p?.align ?? 'left';
  const currentLineHeight = p?.lineHeight ?? 1.5;
  const hasIndent = (p?.indentFirstLinePt ?? 0) > 4;

  const applyCharFmt = (
    format: Extract<EditOperation, { type: 'formatParagraph' }>['format'],
  ) => {
    if (!p) return;
    void onFormatOp({
      type: 'formatParagraph',
      targetId: p.id,
      format,
      range: hasRange ? active?.selectionRange : undefined,
    });
  };

  const applyLayout = (
    layout: Extract<EditOperation, { type: 'formatParagraphLayout' }>['layout'],
  ) => {
    if (!p) return;
    void onFormatOp({
      type: 'formatParagraphLayout',
      targetId: p.id,
      layout,
    });
  };

  const keepFocus = (e: React.MouseEvent) => e.preventDefault();

  return (
    <div ref={barRef} className="format-bar" data-format-bar="true">
      <div className="format-bar-scroll">
        {/* Heading / Style selector */}
        <select
          className="fmt-select style-select"
          disabled={disabled || active?.isHeaderFooter}
          value={String(currentHeading)}
          title="段落样式（同步更新左侧大纲）"
          onChange={(e) => {
            const lvl = Number(e.target.value) as 0 | 1 | 2 | 3;
            applyLayout({ headingLevel: lvl });
          }}
        >
          <option value="0">正文</option>
          <option value="1">标题 1</option>
          <option value="2">标题 2</option>
          <option value="3">标题 3</option>
        </select>

        {/* Font family */}
        <select
          className="fmt-select font-select"
          disabled={disabled}
          value={FONT_OPTIONS.some((f) => f.value === currentFont) ? currentFont : '__orig__'}
          title="字体（修改后无损写入原文档）"
          onChange={(e) => {
            if (e.target.value !== '__orig__') {
              applyCharFmt({ fontFamily: e.target.value });
            }
          }}
        >
          <option value="__orig__">{currentFont ? `原字体: ${currentFont}` : '原文档字体'}</option>
          {FONT_OPTIONS.map((f) => (
            <option key={f.value} value={f.value}>
              {f.label}
            </option>
          ))}
        </select>

        {/* Font size */}
        <select
          className="fmt-select size-select"
          disabled={disabled}
          value={
            SIZE_OPTIONS.some((s) => Math.abs(s.value - currentSize) < 0.1)
              ? String(SIZE_OPTIONS.find((s) => Math.abs(s.value - currentSize) < 0.1)!.value)
              : '__custom__'
          }
          title="字号"
          onChange={(e) => {
            const val = Number(e.target.value);
            if (Number.isFinite(val) && val > 0) applyCharFmt({ fontSizePt: val });
          }}
        >
          {!SIZE_OPTIONS.some((s) => Math.abs(s.value - currentSize) < 0.1) && (
            <option value="__custom__">{Math.round(currentSize * 10) / 10} pt</option>
          )}
          {SIZE_OPTIONS.map((s) => (
            <option key={s.value} value={String(s.value)}>
              {s.label}
            </option>
          ))}
        </select>

        <div className="fmt-divider" />

        {/* Inline text formatting */}
        <button
          className={`fmt-btn ${firstTextFmt?.bold ? 'active' : ''}`}
          disabled={disabled}
          onMouseDown={keepFocus}
          onClick={() => applyCharFmt({ bold: !firstTextFmt?.bold })}
          title={hasRange ? '加粗选中文字' : '加粗当前段落'}
        >
          <Bold size={14} />
        </button>
        <button
          className={`fmt-btn ${firstTextFmt?.italic ? 'active' : ''}`}
          disabled={disabled}
          onMouseDown={keepFocus}
          onClick={() => applyCharFmt({ italic: !firstTextFmt?.italic })}
          title={hasRange ? '斜体选中文字' : '斜体当前段落'}
        >
          <Italic size={14} />
        </button>
        <button
          className={`fmt-btn ${firstTextFmt?.underline ? 'active' : ''}`}
          disabled={disabled}
          onMouseDown={keepFocus}
          onClick={() => applyCharFmt({ underline: !firstTextFmt?.underline })}
          title={hasRange ? '给选中文字加下划线' : '下划线当前段落'}
        >
          <Underline size={14} />
        </button>
        <button
          className={`fmt-btn ${firstTextFmt?.strike ? 'active' : ''}`}
          disabled={disabled}
          onMouseDown={keepFocus}
          onClick={() => applyCharFmt({ strike: !firstTextFmt?.strike })}
          title={hasRange ? '给选中文字加删除线' : '删除线当前段落'}
        >
          <Strikethrough size={14} />
        </button>

        {/* Text color picker */}
        <div className="fmt-popover-anchor">
          <button
            className={`fmt-btn ${openMenu === 'color' ? 'active' : ''}`}
            disabled={disabled}
            onMouseDown={keepFocus}
            onClick={() => setOpenMenu((m) => (m === 'color' ? null : 'color'))}
            title="文字颜色"
          >
            <Palette size={14} />
            <span
              className="color-dot"
              style={{ background: firstTextFmt?.color ?? '#111827' }}
            />
          </button>
          {openMenu === 'color' && (
            <div className="fmt-color-popover" onMouseDown={keepFocus}>
              <div className="fmt-popover-title">文字颜色{hasRange ? '（选区）' : '（整段）'}</div>
              <div className="swatch-grid">
                {TEXT_COLORS.map((c) => (
                  <button
                    key={c.value}
                    className="swatch-btn"
                    title={c.label}
                    onClick={() => {
                      applyCharFmt({ color: c.value });
                      setOpenMenu(null);
                    }}
                  >
                    <span className="swatch-circle" style={{ background: c.swatch }} />
                  </button>
                ))}
              </div>
            </div>
          )}
        </div>

        {/* Highlight color picker */}
        <div className="fmt-popover-anchor">
          <button
            className={`fmt-btn ${openMenu === 'highlight' ? 'active' : ''}`}
            disabled={disabled}
            onMouseDown={keepFocus}
            onClick={() => setOpenMenu((m) => (m === 'highlight' ? null : 'highlight'))}
            title="荧光笔高亮"
          >
            <Highlighter size={14} />
          </button>
          {openMenu === 'highlight' && (
            <div className="fmt-color-popover" onMouseDown={keepFocus}>
              <div className="fmt-popover-title">荧光高亮{hasRange ? '（选区）' : '（整段）'}</div>
              <div className="swatch-grid">
                {HIGHLIGHT_COLORS.map((c) => (
                  <button
                    key={c.value}
                    className="swatch-btn"
                    title={c.label}
                    onClick={() => {
                      applyCharFmt({ highlight: c.value });
                      setOpenMenu(null);
                    }}
                  >
                    <span
                      className="swatch-circle"
                      style={{
                        background: c.swatch === 'transparent' ? '#ffffff' : c.swatch,
                        border: '1px solid #cbd5e1',
                      }}
                    >
                      {c.value === 'none' ? '×' : ''}
                    </span>
                  </button>
                ))}
              </div>
            </div>
          )}
        </div>

        <div className="fmt-divider" />

        {/* Paragraph alignment */}
        <button
          className={`fmt-btn ${currentAlign === 'left' ? 'active' : ''}`}
          disabled={disabled}
          onMouseDown={keepFocus}
          onClick={() => applyLayout({ align: 'left' })}
          title="左对齐"
        >
          <AlignLeft size={14} />
        </button>
        <button
          className={`fmt-btn ${currentAlign === 'center' ? 'active' : ''}`}
          disabled={disabled}
          onMouseDown={keepFocus}
          onClick={() => applyLayout({ align: 'center' })}
          title="居中对齐"
        >
          <AlignCenter size={14} />
        </button>
        <button
          className={`fmt-btn ${currentAlign === 'right' ? 'active' : ''}`}
          disabled={disabled}
          onMouseDown={keepFocus}
          onClick={() => applyLayout({ align: 'right' })}
          title="右对齐"
        >
          <AlignRight size={14} />
        </button>
        <button
          className={`fmt-btn ${currentAlign === 'justify' ? 'active' : ''}`}
          disabled={disabled}
          onMouseDown={keepFocus}
          onClick={() => applyLayout({ align: 'justify' })}
          title="两端对齐"
        >
          <AlignJustify size={14} />
        </button>

        {/* Line spacing & indent */}
        <select
          className="fmt-select spacing-select"
          disabled={disabled}
          value={
            LINE_HEIGHT_OPTIONS.reduce((best, item) =>
              Math.abs(item.value - currentLineHeight) < Math.abs(best.value - currentLineHeight)
                ? item
                : best,
            ).value.toString()
          }
          title="行距"
          onChange={(e) => applyLayout({ lineHeight: Number(e.target.value) })}
        >
          {LINE_HEIGHT_OPTIONS.map((o) => (
            <option key={o.value} value={String(o.value)}>
              行距 {o.label}
            </option>
          ))}
        </select>

        <button
          className={`fmt-btn ${hasIndent ? 'active' : ''}`}
          disabled={disabled}
          onMouseDown={keepFocus}
          onClick={() => applyLayout({ indentFirstLinePt: hasIndent ? 0 : 24 })}
          title={hasIndent ? '取消首行缩进' : '首行缩进 2 字符'}
        >
          <IndentIncrease size={14} />
        </button>

        <div className="fmt-divider" />

        {/* Structural actions */}
        <button
          className="fmt-btn text-btn"
          disabled={disabled || active?.inTableCell || active?.isHeaderFooter}
          onMouseDown={keepFocus}
          onClick={() => {
            if (!p) return;
            void onFormatOp({ type: 'insertParagraphAfter', targetId: p.id, text: '新段落内容' });
          }}
          title="在当前段落下方克隆同样式新段落"
        >
          <Plus size={13} />
          <span>插段落</span>
        </button>

        {active?.inTableCell && active.tableId !== undefined && active.rowIndex !== undefined && (
          <button
            className="fmt-btn text-btn"
            onMouseDown={keepFocus}
            onClick={() =>
              void onFormatOp({
                type: 'cloneTableRow',
                tableId: active.tableId!,
                afterRowIndex: active.rowIndex!,
              })
            }
            title="在当前行下方无损克隆一行（继承列宽与边框）"
          >
            <CopyPlus size={13} />
            <span>克隆行</span>
          </button>
        )}

        <button
          className="fmt-btn danger"
          disabled={
            disabled ||
            active?.isHeaderFooter ||
            (active?.inTableCell ? !active.canDeleteRow : false)
          }
          onMouseDown={keepFocus}
          onClick={() => {
            if (!p) return;
            if (active?.inTableCell && active.tableId !== undefined && active.rowIndex !== undefined) {
              void onFormatOp({
                type: 'deleteTableRow',
                tableId: active.tableId,
                rowIndex: active.rowIndex,
              });
            } else {
              void onFormatOp({ type: 'deleteParagraph', targetId: p.id });
            }
          }}
          title={active?.inTableCell ? '删除当前表格行' : '删除当前段落'}
        >
          <Trash2 size={14} />
        </button>
      </div>

      <div className="fmt-status-pill">
        {p ? (
          hasRange ? (
            <span>
              已选 <strong>{active!.selectionRange!.end - active!.selectionRange!.start}</strong> 字 · 局部无损格式化
            </span>
          ) : (
            <span>编辑中 · ⌘↵ 或点空白处确认</span>
          )
        ) : (
          <span>点击任意段落或单元格开始编辑</span>
        )}
      </div>
    </div>
  );
};
