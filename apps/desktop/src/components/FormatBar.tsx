import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlignCenter,
  AlignJustify,
  AlignLeft,
  AlignRight,
  AlignVerticalJustifyCenter,
  AArrowDown,
  AArrowUp,
  Bold,
  CheckCheck,
  ChevronDown,
  Columns2,
  CopyPlus,
  Eraser,
  FileDown,
  FileEdit,
  Grid3x3,
  Highlighter,
  ImagePlus,
  IndentDecrease,
  IndentIncrease,
  Italic,
  Link2,
  List,
  ListOrdered,
  Minus,
  PaintBucket,
  Palette,
  Plus,
  Search,
  SeparatorHorizontal,
  Strikethrough,
  Subscript,
  Superscript,
  Table2,
  Trash2,
  Underline,
  XCircle,
} from 'lucide-react';
import type { EditOperation, ParagraphBlock } from '@intact-office/core';
import { getFormatAtSelection } from './richText';

export interface ActiveSelectionContext {
  paragraph: ParagraphBlock;
  inTableCell: boolean;
  isHeaderFooter: boolean;
  tableId?: string;
  rowIndex?: number;
  colIndex?: number;
  canDeleteRow?: boolean;
  selectionRange?: { start: number; end: number };
  caretOffset?: number;
}

interface FormatBarProps {
  active: ActiveSelectionContext | null;
  installedFonts: string[];
  trackChanges: boolean;
  author: string;
  hasTrackChangesInDoc: boolean;
  onToggleTrackChanges: () => void;
  onAuthorChange: (val: string) => void;
  onOpenFind: () => void;
  onInsertImage: (targetId: string) => Promise<void>;
  onExportPdf: () => Promise<void>;
  onFormatOp: (op: EditOperation) => Promise<void>;
}

interface FontGroup {
  group: string;
  fonts: Array<{ name: string; display?: string; tag?: string }>;
}

const WORD_FONT_GROUPS: FontGroup[] = [
  {
    group: 'Word 常用中文字体',
    fonts: [
      { name: '等线', display: '等线 (Word 默认中文)' },
      { name: '等线 Light', display: '等线 Light' },
      { name: '宋体', display: '宋体 (SimSun)' },
      { name: '新宋体', display: '新宋体 (NSimSun)' },
      { name: '微软雅黑', display: '微软雅黑 (Microsoft YaHei)' },
      { name: '微软雅黑 Light', display: '微软雅黑 Light' },
      { name: '黑体', display: '黑体 (SimHei)' },
      { name: '楷体', display: '楷体 (KaiTi)' },
      { name: '仿宋', display: '仿宋 (FangSong)' },
      { name: '仿宋_GB2312', display: '仿宋_GB2312 (公文标准)' },
      { name: '楷体_GB2312', display: '楷体_GB2312' },
      { name: '隶书', display: '隶书 (LiSu)' },
      { name: '幼圆', display: '幼圆 (YouYuan)' },
      { name: '华文宋体', display: '华文宋体 (STSong)' },
      { name: '华文中宋', display: '华文中宋 (STZhongsong)' },
      { name: '华文黑体', display: '华文黑体 (STHeiti)' },
      { name: '华文细黑', display: '华文细黑 (STXihei)' },
      { name: '华文楷体', display: '华文楷体 (STKaiti)' },
      { name: '华文仿宋', display: '华文仿宋 (STFangsong)' },
      { name: '华文新魏', display: '华文新魏 (STXinwei)' },
      { name: '华文行楷', display: '华文行楷 (STXingkai)' },
      { name: '华文彩云', display: '华文彩云 (STCaiyun)' },
      { name: '方正小标宋简体', display: '方正小标宋简体 (公文标题)' },
      { name: '方正舒体', display: '方正舒体' },
      { name: '方正姚体', display: '方正姚体' },
      { name: '思源黑体', display: '思源黑体 (Source Han Sans)' },
      { name: '思源宋体', display: '思源宋体 (Source Han Serif)' },
    ],
  },
  {
    group: 'Word 经典英文字体',
    fonts: [
      { name: 'Calibri', display: 'Calibri (Word 经典默认)' },
      { name: 'Calibri Light', display: 'Calibri Light' },
      { name: 'Aptos', display: 'Aptos (Office 2024+ 默认)' },
      { name: 'Times New Roman', display: 'Times New Roman (论文标准)' },
      { name: 'Cambria', display: 'Cambria' },
      { name: 'Arial', display: 'Arial' },
      { name: 'Arial Black', display: 'Arial Black' },
      { name: 'Arial Narrow', display: 'Arial Narrow' },
      { name: 'Segoe UI', display: 'Segoe UI' },
      { name: 'Georgia', display: 'Georgia' },
      { name: 'Verdana', display: 'Verdana' },
      { name: 'Tahoma', display: 'Tahoma' },
      { name: 'Trebuchet MS', display: 'Trebuchet MS' },
      { name: 'Garamond', display: 'Garamond' },
      { name: 'Book Antiqua', display: 'Book Antiqua' },
      { name: 'Palatino Linotype', display: 'Palatino Linotype' },
      { name: 'Century Gothic', display: 'Century Gothic' },
      { name: 'Comic Sans MS', display: 'Comic Sans MS' },
      { name: 'Impact', display: 'Impact' },
      { name: 'Consolas', display: 'Consolas (代码等宽)' },
      { name: 'Courier New', display: 'Courier New' },
      { name: 'Helvetica Neue', display: 'Helvetica Neue' },
    ],
  },
  {
    group: 'macOS 原生中文字体',
    fonts: [
      { name: 'PingFang SC', display: '苹方-简 (PingFang SC)' },
      { name: 'Hiragino Sans GB', display: '冬青黑体 (Hiragino Sans GB)' },
      { name: 'Songti SC', display: '宋体-简 (Songti SC)' },
      { name: 'Heiti SC', display: '黑体-简 (Heiti SC)' },
      { name: 'Kaiti SC', display: '楷体-简 (Kaiti SC)' },
      { name: 'Yuanti SC', display: '圆体-简 (Yuanti SC)' },
    ],
  },
];

const SIZE_OPTIONS = [
  { label: '初号 (42pt)', value: 42 },
  { label: '小初 (36pt)', value: 36 },
  { label: '一号 (26pt)', value: 26 },
  { label: '小一 (24pt)', value: 24 },
  { label: '二号 (22pt)', value: 22 },
  { label: '小二 (18pt)', value: 18 },
  { label: '三号 (16pt)', value: 16 },
  { label: '小三 (15pt)', value: 15 },
  { label: '四号 (14pt)', value: 14 },
  { label: '小四 (12pt)', value: 12 },
  { label: '11 pt', value: 11 },
  { label: '五号 (10.5pt)', value: 10.5 },
  { label: '10 pt', value: 10 },
  { label: '小五 (9pt)', value: 9 },
  { label: '8 pt', value: 8 },
  { label: '六号 (7.5pt)', value: 7.5 },
  { label: '小六 (6.5pt)', value: 6.5 },
  { label: '七号 (5.5pt)', value: 5.5 },
  { label: '八号 (5pt)', value: 5 },
  { label: '28 pt', value: 28 },
  { label: '48 pt', value: 48 },
  { label: '72 pt', value: 72 },
];

const SIZE_STEP_LADDER = [5, 5.5, 6.5, 7.5, 8, 9, 10, 10.5, 11, 12, 14, 15, 16, 18, 22, 24, 26, 28, 36, 42, 48, 72];

const LINE_HEIGHT_OPTIONS = [
  { label: '1.0×', value: 1.0 },
  { label: '1.15×', value: 1.15 },
  { label: '1.25×', value: 1.25 },
  { label: '1.5×', value: 1.5 },
  { label: '1.75×', value: 1.75 },
  { label: '2.0×', value: 2.0 },
  { label: '2.5×', value: 2.5 },
  { label: '3.0×', value: 3.0 },
];

const TEXT_COLORS = [
  { label: '自动黑色', value: 'AUTO', swatch: '#111827' },
  { label: '炭灰', value: '#374151', swatch: '#374151' },
  { label: '中灰', value: '#6B7280', swatch: '#6B7280' },
  { label: '浅灰', value: '#9CA3AF', swatch: '#9CA3AF' },
  { label: '深红', value: '#991B1B', swatch: '#991B1B' },
  { label: '正红', value: '#DC2626', swatch: '#DC2626' },
  { label: '珊瑚红', value: '#F43F5E', swatch: '#F43F5E' },
  { label: '琥珀橙', value: '#D97706', swatch: '#D97706' },
  { label: '金黄', value: '#CA8A04', swatch: '#CA8A04' },
  { label: '深绿', value: '#166534', swatch: '#166534' },
  { label: '翠绿', value: '#15803D', swatch: '#15803D' },
  { label: '青绿', value: '#0F766E', swatch: '#0F766E' },
  { label: '湖蓝', value: '#0284C7', swatch: '#0284C7' },
  { label: '商务蓝', value: '#2563EB', swatch: '#2563EB' },
  { label: '深海蓝', value: '#1E3A8A', swatch: '#1E3A8A' },
  { label: '靛蓝', value: '#4338CA', swatch: '#4338CA' },
  { label: '紫色', value: '#7C3AED', swatch: '#7C3AED' },
  { label: '洋红', value: '#BE185D', swatch: '#BE185D' },
  { label: '棕色', value: '#78350F', swatch: '#78350F' },
  { label: '纯白', value: '#FFFFFF', swatch: '#FFFFFF' },
];

const HIGHLIGHT_COLORS = [
  { label: '无高亮', value: 'none', swatch: 'transparent' },
  { label: '柠檬黄', value: '#FEF08A', swatch: '#FEF08A' },
  { label: '亮黄', value: 'yellow', swatch: '#FDE047' },
  { label: '薄荷绿', value: '#BBF7D0', swatch: '#BBF7D0' },
  { label: '青色', value: '#A5F3FC', swatch: '#A5F3FC' },
  { label: '天蓝', value: '#BFDBFE', swatch: '#BFDBFE' },
  { label: '浅粉红', value: '#FECACA', swatch: '#FECACA' },
  { label: '淡紫', value: '#F5D0FE', swatch: '#F5D0FE' },
  { label: '浅灰', value: '#E5E7EB', swatch: '#E5E7EB' },
];

const CELL_SHADING_COLORS = [
  { label: '无底纹', value: 'AUTO', swatch: '#FFFFFF' },
  { label: '浅蓝表头', value: '#EFF6FF', swatch: '#EFF6FF' },
  { label: '浅灰斑马', value: '#F3F4F6', swatch: '#F3F4F6' },
  { label: '浅绿通过', value: '#ECFDF5', swatch: '#ECFDF5' },
  { label: '浅黄提醒', value: '#FEF3C7', swatch: '#FEF3C7' },
  { label: '浅红警告', value: '#FEE2E2', swatch: '#FEE2E2' },
  { label: '浅紫强调', value: '#F3E8FF', swatch: '#F3E8FF' },
  { label: '暖米色', value: '#FEFCE8', swatch: '#FEFCE8' },
];

export const FormatBar: React.FC<FormatBarProps> = ({
  active,
  installedFonts,
  trackChanges,
  author,
  hasTrackChangesInDoc,
  onToggleTrackChanges,
  onAuthorChange,
  onOpenFind,
  onInsertImage,
  onExportPdf,
  onFormatOp,
}) => {
  const [ribbonTab, setRibbonTab] = useState<'home' | 'insert' | 'review'>('home');
  const [openMenu, setOpenMenu] = useState<
    'font' | 'color' | 'highlight' | 'table' | 'shading' | 'link' | 'tblPreset' | null
  >(null);
  const [fontSearch, setFontSearch] = useState('');
  const [hoverTable, setHoverTable] = useState<{ r: number; c: number }>({ r: 3, c: 3 });
  const [linkUrl, setLinkUrl] = useState('https://');
  const [linkText, setLinkText] = useState('');
  const barRef = useRef<HTMLDivElement>(null);
  const fontSearchRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    const close = (e: MouseEvent) => {
      if (barRef.current && !barRef.current.contains(e.target as Node)) {
        setOpenMenu(null);
      }
    };
    window.addEventListener('mousedown', close);
    return () => window.removeEventListener('mousedown', close);
  }, []);

  useEffect(() => {
    if (openMenu === 'font') {
      window.setTimeout(() => fontSearchRef.current?.focus(), 20);
    } else {
      setFontSearch('');
    }
  }, [openMenu]);

  const installedSet = useMemo(
    () => new Set(installedFonts.map((f) => f.toLowerCase())),
    [installedFonts],
  );

  // Merge Word curated font groups + all remaining local macOS installed fonts
  const allFontGroups = useMemo<FontGroup[]>(() => {
    const curatedNames = new Set(
      WORD_FONT_GROUPS.flatMap((g) => g.fonts.map((f) => f.name.toLowerCase())),
    );
    const extraLocal = installedFonts
      .filter((name) => {
        const clean = name.trim();
        if (!clean || clean.startsWith('.') || clean.startsWith('_')) return false;
        if (curatedNames.has(clean.toLowerCase())) return false;
        // Skip noisy internal/Apple UI font fragments
        if (/^(SF|LastResort|AppleSymbols|NotoSans[A-Z]{4,}|Keyboard)/i.test(clean)) return false;
        return true;
      })
      .slice(0, 120)
      .map((name) => ({ name, display: name }));

    const groups = [...WORD_FONT_GROUPS];
    if (extraLocal.length > 0) {
      groups.push({ group: `本机其他已安装字体 (${extraLocal.length})`, fonts: extraLocal });
    }

    const q = fontSearch.trim().toLowerCase();
    if (!q) return groups;

    return groups
      .map((g) => ({
        group: g.group,
        fonts: g.fonts.filter(
          (f) =>
            f.name.toLowerCase().includes(q) || (f.display ?? '').toLowerCase().includes(q),
        ),
      }))
      .filter((g) => g.fonts.length > 0);
  }, [fontSearch, installedFonts]);

  const p = active?.paragraph;
  const disabled = !p;
  const hasRange = Boolean(
    active?.selectionRange && active.selectionRange.end > active.selectionRange.start,
  );

  const firstTextFmt = p
    ? getFormatAtSelection(p, active?.selectionRange, active?.caretOffset)
    : undefined;
  const currentFont = firstTextFmt?.eastAsiaFont ?? firstTextFmt?.fontFamily ?? '';
  const currentSize = firstTextFmt?.fontSizePt ?? p?.defaultFormat.fontSizePt ?? 11;
  const currentHeading = p?.outlineLevel !== undefined ? Math.min(4, p.outlineLevel + 1) : 0;
  const currentAlign = p?.align ?? 'left';
  const currentLineHeight = p?.lineHeight ?? 1.5;
  const hasIndent = (p?.indentFirstLinePt ?? 0) > 4;
  const currentLeftIndent = p?.indentLeftPt ?? 0;
  const isBulletList = p?.listMarker === '•' || p?.listMarker === '◦' || p?.listMarker === '▪';
  const isDecimalList = Boolean(p?.listMarker && /^\d+\.$/.test(p.listMarker));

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

  const stepFontSize = (dir: 1 | -1) => {
    if (!p) return;
    let next = currentSize;
    if (dir === 1) {
      next = SIZE_STEP_LADDER.find((s) => s > currentSize + 0.05) ?? Math.min(72, currentSize + 2);
    } else {
      const lower = [...SIZE_STEP_LADDER].reverse().find((s) => s < currentSize - 0.05);
      next = lower ?? Math.max(5, currentSize - 1);
    }
    applyCharFmt({ fontSizePt: next });
  };

  const keepFocus = (e: React.MouseEvent) => e.preventDefault();

  return (
    <div ref={barRef} className="format-bar" data-format-bar="true">
      {/* Compact Word Ribbon Tabs */}
      <div className="ribbon-tabs" onMouseDown={keepFocus}>
        <button
          className={`ribbon-tab ${ribbonTab === 'home' ? 'active' : ''}`}
          onClick={() => {
            setRibbonTab('home');
            setOpenMenu(null);
          }}
        >
          开始
        </button>
        <button
          className={`ribbon-tab ${ribbonTab === 'insert' ? 'active' : ''}`}
          onClick={() => {
            setRibbonTab('insert');
            setOpenMenu(null);
          }}
        >
          插入
        </button>
        <button
          className={`ribbon-tab ${ribbonTab === 'review' ? 'active' : ''}`}
          onClick={() => {
            setRibbonTab('review');
            setOpenMenu(null);
          }}
        >
          审阅
        </button>
      </div>

      <div className="fmt-divider" />

      {ribbonTab === 'home' && (
        <div className="format-bar-scroll">
          {/* Heading / Style selector */}
          <select
            className="fmt-select style-select"
            disabled={disabled || active?.isHeaderFooter}
            value={String(currentHeading)}
            title="段落样式（同步更新左侧大纲）"
            onChange={(e) => applyLayout({ headingLevel: Number(e.target.value) as 0 | 1 | 2 | 3 | 4 })}
          >
            <option value="0">正文</option>
            <option value="1">标题 1</option>
            <option value="2">标题 2</option>
            <option value="3">标题 3</option>
            <option value="4">标题 4</option>
          </select>

          {/* Searchable Full Word Font Picker */}
          <div className="fmt-popover-anchor">
            <button
              className={`fmt-font-trigger ${openMenu === 'font' ? 'active' : ''}`}
              disabled={disabled}
              onMouseDown={keepFocus}
              onClick={() => setOpenMenu((m) => (m === 'font' ? null : 'font'))}
              title="选择完整 Word 中英文字体或本机系统字体（中英混排自动分设 eastAsia 与 ascii）"
            >
              <span className="fmt-font-label">{currentFont || '原文档字体'}</span>
              <ChevronDown size={12} />
            </button>

            {openMenu === 'font' && (
              <div className="fmt-font-popover">
                <div className="fmt-font-search-wrap">
                  <Search size={13} color="#9ca3af" />
                  <input
                    ref={fontSearchRef}
                    className="fmt-font-search"
                    placeholder="搜索 Word / 本机字体（如 宋体、雅黑、Times）…"
                    value={fontSearch}
                    onChange={(e) => setFontSearch(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === 'Escape') setOpenMenu(null);
                    }}
                  />
                </div>
                <div className="fmt-font-list" onMouseDown={keepFocus}>
                  {allFontGroups.length === 0 ? (
                    <div className="fmt-font-empty">未找到匹配字体</div>
                  ) : (
                    allFontGroups.map((g) => (
                      <div key={g.group} className="fmt-font-group">
                        <div className="fmt-font-group-title">{g.group}</div>
                        {g.fonts.map((f) => {
                          const isInstalled = installedSet.has(f.name.toLowerCase());
                          const isSelected = currentFont.toLowerCase() === f.name.toLowerCase();
                          return (
                            <button
                              key={`${g.group}-${f.name}`}
                              className={`fmt-font-option ${isSelected ? 'selected' : ''}`}
                              onClick={() => {
                                applyCharFmt({ fontFamily: f.name });
                                setOpenMenu(null);
                              }}
                            >
                              <span style={{ fontFamily: `"${f.name}", sans-serif` }}>
                                {f.display ?? f.name}
                              </span>
                              <span className={`fmt-font-badge ${isInstalled ? 'ok' : ''}`}>
                                {isInstalled ? '已装' : 'Win'}
                              </span>
                            </button>
                          );
                        })}
                      </div>
                    ))
                  )}
                </div>
              </div>
            )}
          </div>

          {/* Full Chinese Word Font Size selector + A+ / A- */}
          <select
            className="fmt-select size-select"
            disabled={disabled}
            value={
              SIZE_OPTIONS.some((s) => Math.abs(s.value - currentSize) < 0.1)
                ? String(SIZE_OPTIONS.find((s) => Math.abs(s.value - currentSize) < 0.1)!.value)
                : '__custom__'
            }
            title="Word 全套中文字号与磅值"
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

          <button
            className="fmt-btn"
            disabled={disabled}
            onMouseDown={keepFocus}
            onClick={() => stepFontSize(1)}
            title="增大字号"
          >
            <AArrowUp size={15} />
          </button>
          <button
            className="fmt-btn"
            disabled={disabled}
            onMouseDown={keepFocus}
            onClick={() => stepFontSize(-1)}
            title="减小字号"
          >
            <AArrowDown size={15} />
          </button>

          <div className="fmt-divider" />

          {/* Character styles */}
          <button
            className={`fmt-btn ${firstTextFmt?.bold ? 'active' : ''}`}
            disabled={disabled}
            onMouseDown={keepFocus}
            onClick={() => applyCharFmt({ bold: !firstTextFmt?.bold })}
            title="加粗 (⌘B)"
          >
            <Bold size={14} />
          </button>
          <button
            className={`fmt-btn ${firstTextFmt?.italic ? 'active' : ''}`}
            disabled={disabled}
            onMouseDown={keepFocus}
            onClick={() => applyCharFmt({ italic: !firstTextFmt?.italic })}
            title="斜体 (⌘I)"
          >
            <Italic size={14} />
          </button>
          <button
            className={`fmt-btn ${firstTextFmt?.underline ? 'active' : ''}`}
            disabled={disabled}
            onMouseDown={keepFocus}
            onClick={() => applyCharFmt({ underline: !firstTextFmt?.underline })}
            title="下划线 (⌘U)"
          >
            <Underline size={14} />
          </button>
          <button
            className={`fmt-btn ${firstTextFmt?.strike ? 'active' : ''}`}
            disabled={disabled}
            onMouseDown={keepFocus}
            onClick={() => applyCharFmt({ strike: !firstTextFmt?.strike })}
            title="删除线"
          >
            <Strikethrough size={14} />
          </button>
          <button
            className={`fmt-btn ${firstTextFmt?.superscript ? 'active' : ''}`}
            disabled={disabled}
            onMouseDown={keepFocus}
            onClick={() =>
              applyCharFmt({
                superscript: !firstTextFmt?.superscript,
                subscript: false,
              })
            }
            title="上标 (X²)"
          >
            <Superscript size={14} />
          </button>
          <button
            className={`fmt-btn ${firstTextFmt?.subscript ? 'active' : ''}`}
            disabled={disabled}
            onMouseDown={keepFocus}
            onClick={() =>
              applyCharFmt({
                subscript: !firstTextFmt?.subscript,
                superscript: false,
              })
            }
            title="下标 (X₂)"
          >
            <Subscript size={14} />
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
              <div className="fmt-color-popover wide" onMouseDown={keepFocus}>
                <div className="fmt-popover-title">文字颜色{hasRange ? '（选中文字）' : '（当前段落）'}</div>
                <div className="swatch-grid five">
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
                      <span
                        className="swatch-circle"
                        style={{
                          background: c.swatch,
                          border: c.swatch === '#FFFFFF' ? '1px solid #cbd5e1' : undefined,
                        }}
                      />
                    </button>
                  ))}
                </div>
                <label className="custom-color-row">
                  <span>自定义颜色</span>
                  <input
                    type="color"
                    defaultValue={firstTextFmt?.color ?? '#2563eb'}
                    onChange={(e) => applyCharFmt({ color: e.target.value })}
                  />
                </label>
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
                <div className="fmt-popover-title">荧光高亮{hasRange ? '（选中文字）' : '（当前段落）'}</div>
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

          <button
            className="fmt-btn"
            disabled={disabled}
            onMouseDown={keepFocus}
            onClick={() => applyCharFmt({ clearFormatting: true })}
            title="清除局部格式（保留原字体，清除加粗/颜色/高亮等）"
          >
            <Eraser size={14} />
          </button>

          <div className="fmt-divider" />

          {/* Alignment & Lists */}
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

          <button
            className={`fmt-btn ${isBulletList ? 'active' : ''}`}
            disabled={disabled || active?.isHeaderFooter}
            onMouseDown={keepFocus}
            onClick={() => applyLayout({ listType: isBulletList ? 'none' : 'bullet' })}
            title="项目符号列表 (•)"
          >
            <List size={14} />
          </button>
          <button
            className={`fmt-btn ${isDecimalList ? 'active' : ''}`}
            disabled={disabled || active?.isHeaderFooter}
            onMouseDown={keepFocus}
            onClick={() => applyLayout({ listType: isDecimalList ? 'none' : 'decimal' })}
            title="编号列表 (1. 2. 3.)"
          >
            <ListOrdered size={14} />
          </button>

          {/* Line spacing & Indents */}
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
            <span style={{ fontSize: 11, fontWeight: 700 }}>缩</span>
          </button>
          <button
            className="fmt-btn"
            disabled={disabled}
            onMouseDown={keepFocus}
            onClick={() => applyLayout({ indentLeftPt: Math.max(0, currentLeftIndent - 18) })}
            title="减少左缩进"
          >
            <IndentDecrease size={14} />
          </button>
          <button
            className="fmt-btn"
            disabled={disabled}
            onMouseDown={keepFocus}
            onClick={() => applyLayout({ indentLeftPt: Math.min(240, currentLeftIndent + 18) })}
            title="增加左缩进"
          >
            <IndentIncrease size={14} />
          </button>
        </div>
      )}

      {ribbonTab === 'insert' && (
        <div className="format-bar-scroll">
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
            <Plus size={14} />
            <span>新段落</span>
          </button>

          <button
            className="fmt-btn text-btn"
            disabled={disabled || active?.inTableCell || active?.isHeaderFooter}
            onMouseDown={keepFocus}
            onClick={() => {
              if (!p) return;
              void onFormatOp({ type: 'insertPageBreakAfter', targetId: p.id });
            }}
            title="在当前段落下方插入 Word 标准分页符"
          >
            <SeparatorHorizontal size={14} />
            <span>分页符</span>
          </button>

          {/* Interactive Table Grid Picker */}
          <div className="fmt-popover-anchor">
            <button
              className={`fmt-btn text-btn ${openMenu === 'table' ? 'active' : ''}`}
              disabled={disabled || active?.inTableCell || active?.isHeaderFooter}
              onMouseDown={keepFocus}
              onClick={() => setOpenMenu((m) => (m === 'table' ? null : 'table'))}
              title="在当前段落下方插入标准 Word 表格"
            >
              <Table2 size={14} />
              <span>插入表格</span>
            </button>
            {openMenu === 'table' && (
              <div className="fmt-color-popover" style={{ minWidth: 196 }} onMouseDown={keepFocus}>
                <div className="fmt-popover-title">
                  插入 {hoverTable.r} 行 × {hoverTable.c} 列 表格
                </div>
                <div className="table-grid-picker">
                  {Array.from({ length: 6 }, (_, r) =>
                    Array.from({ length: 8 }, (_, c) => {
                      const activeCell = r < hoverTable.r && c < hoverTable.c;
                      return (
                        <button
                          key={`${r}-${c}`}
                          className={`grid-pick-cell ${activeCell ? 'active' : ''}`}
                          onMouseEnter={() => setHoverTable({ r: r + 1, c: c + 1 })}
                          onClick={() => {
                            if (!p) return;
                            void onFormatOp({
                              type: 'insertTableAfter',
                              targetId: p.id,
                              rows: r + 1,
                              cols: c + 1,
                            });
                            setOpenMenu(null);
                          }}
                        />
                      );
                    }),
                  )}
                </div>
              </div>
            )}
          </div>

          <button
            className="fmt-btn text-btn"
            disabled={disabled || active?.inTableCell || active?.isHeaderFooter}
            onMouseDown={keepFocus}
            onClick={() => {
              if (!p) return;
              void onInsertImage(p.id);
            }}
            title="选择本地 PNG/JPG/WebP 图片无损嵌入文档"
          >
            <ImagePlus size={14} />
            <span>插入图片</span>
          </button>

          {/* Insert Hyperlink */}
          <div className="fmt-popover-anchor">
            <button
              className={`fmt-btn text-btn ${openMenu === 'link' ? 'active' : ''}`}
              disabled={disabled}
              onMouseDown={keepFocus}
              onClick={() => setOpenMenu((m) => (m === 'link' ? null : 'link'))}
              title="在当前段落插入 Word 原生可点击超链接"
            >
              <Link2 size={14} />
              <span>超链接</span>
            </button>
            {openMenu === 'link' && (
              <div className="fmt-color-popover" style={{ minWidth: 240 }}>
                <div className="fmt-popover-title">插入外部超链接</div>
                <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
                  <input
                    className="find-input"
                    placeholder="显示文字（如：项目主页）"
                    value={linkText}
                    onChange={(e) => setLinkText(e.target.value)}
                  />
                  <input
                    className="find-input"
                    placeholder="https://..."
                    value={linkUrl}
                    onChange={(e) => setLinkUrl(e.target.value)}
                  />
                  <button
                    className="small-btn"
                    style={{ background: '#2563eb', color: '#fff', borderColor: '#2563eb', justifyContent: 'center' }}
                    onClick={() => {
                      if (!p || !linkUrl.trim()) return;
                      void onFormatOp({
                        type: 'setHyperlink',
                        targetId: p.id,
                        url: linkUrl.trim(),
                        linkText: linkText.trim() || linkUrl.trim(),
                      });
                      setLinkText('');
                      setLinkUrl('https://');
                      setOpenMenu(null);
                    }}
                  >
                    确认插入链接
                  </button>
                </div>
              </div>
            )}
          </div>

          <div className="fmt-divider" />

          {/* Table context tools */}
          <button
            className="fmt-btn text-btn"
            disabled={!active?.inTableCell || active.tableId === undefined || active.rowIndex === undefined}
            onMouseDown={keepFocus}
            onClick={() => {
              if (!active?.tableId || active.rowIndex === undefined) return;
              void onFormatOp({
                type: 'cloneTableRow',
                tableId: active.tableId,
                afterRowIndex: active.rowIndex,
              });
            }}
            title="在当前表格行下方克隆一行（继承列宽与边框）"
          >
            <CopyPlus size={14} />
            <span>插行</span>
          </button>

          <button
            className="fmt-btn text-btn"
            disabled={!active?.inTableCell || active.tableId === undefined || active.colIndex === undefined}
            onMouseDown={keepFocus}
            onClick={() => {
              if (!active?.tableId || active.colIndex === undefined) return;
              void onFormatOp({
                type: 'insertTableColumn',
                tableId: active.tableId,
                afterColIndex: active.colIndex,
              });
            }}
            title="在当前列右侧插入新列（克隆列样式）"
          >
            <Columns2 size={14} />
            <span>插列</span>
          </button>

          <button
            className="fmt-btn text-btn danger"
            disabled={!active?.inTableCell || active.tableId === undefined || active.colIndex === undefined}
            onMouseDown={keepFocus}
            onClick={() => {
              if (!active?.tableId || active.colIndex === undefined) return;
              void onFormatOp({
                type: 'deleteTableColumn',
                tableId: active.tableId,
                colIndex: active.colIndex,
              });
            }}
            title="删除当前列"
          >
            <Minus size={13} />
            <span>删列</span>
          </button>

          {/* Three-line / Grid / Borderless table preset */}
          <div className="fmt-popover-anchor">
            <button
              className={`fmt-btn text-btn ${openMenu === 'tblPreset' ? 'active' : ''}`}
              disabled={!active?.inTableCell || !active.tableId}
              onMouseDown={keepFocus}
              onClick={() => setOpenMenu((m) => (m === 'tblPreset' ? null : 'tblPreset'))}
              title="一键应用学术三线表 / 标准全框线 / 无框线"
            >
              <Grid3x3 size={14} />
              <span>三线表/框线</span>
            </button>
            {openMenu === 'tblPreset' && (
              <div className="fmt-color-popover" style={{ minWidth: 160 }} onMouseDown={keepFocus}>
                <div className="fmt-popover-title">表格框线预设</div>
                <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
                  <button
                    className="small-btn"
                    onClick={() => {
                      if (!active?.tableId) return;
                      void onFormatOp({ type: 'applyTablePreset', tableId: active.tableId, preset: 'three-line' });
                      setOpenMenu(null);
                    }}
                  >
                    🎓 学术三线表（论文标准）
                  </button>
                  <button
                    className="small-btn"
                    onClick={() => {
                      if (!active?.tableId) return;
                      void onFormatOp({ type: 'applyTablePreset', tableId: active.tableId, preset: 'grid' });
                      setOpenMenu(null);
                    }}
                  >
                    ▦ 标准全框线表格
                  </button>
                  <button
                    className="small-btn"
                    onClick={() => {
                      if (!active?.tableId) return;
                      void onFormatOp({ type: 'applyTablePreset', tableId: active.tableId, preset: 'borderless' });
                      setOpenMenu(null);
                    }}
                  >
                    ◻ 无框线布局表格
                  </button>
                </div>
              </div>
            )}
          </div>

          <button
            className="fmt-btn"
            disabled={
              !active?.inTableCell ||
              !active.tableId ||
              active.rowIndex === undefined ||
              active.colIndex === undefined
            }
            onMouseDown={keepFocus}
            onClick={() => {
              if (!active?.tableId || active.rowIndex === undefined || active.colIndex === undefined) return;
              void onFormatOp({
                type: 'setTableCellVerticalAlign',
                tableId: active.tableId,
                rowIndex: active.rowIndex,
                colIndex: active.colIndex,
                vAlign: 'center',
              });
            }}
            title="当前单元格垂直居中"
          >
            <AlignVerticalJustifyCenter size={14} />
          </button>

          <div className="fmt-popover-anchor">
            <button
              className={`fmt-btn text-btn ${openMenu === 'shading' ? 'active' : ''}`}
              disabled={
                !active?.inTableCell ||
                active.tableId === undefined ||
                active.rowIndex === undefined ||
                active.colIndex === undefined
              }
              onMouseDown={keepFocus}
              onClick={() => setOpenMenu((m) => (m === 'shading' ? null : 'shading'))}
              title="设置当前表格单元格底纹颜色"
            >
              <PaintBucket size={14} />
              <span>单元格底纹</span>
            </button>
            {openMenu === 'shading' && (
              <div className="fmt-color-popover" onMouseDown={keepFocus}>
                <div className="fmt-popover-title">单元格底纹色</div>
                <div className="swatch-grid">
                  {CELL_SHADING_COLORS.map((c) => (
                    <button
                      key={c.value}
                      className="swatch-btn"
                      title={c.label}
                      onClick={() => {
                        if (
                          !active?.tableId ||
                          active.rowIndex === undefined ||
                          active.colIndex === undefined
                        ) {
                          return;
                        }
                        void onFormatOp({
                          type: 'setTableCellShading',
                          tableId: active.tableId,
                          rowIndex: active.rowIndex,
                          colIndex: active.colIndex,
                          fillHex: c.value,
                        });
                        setOpenMenu(null);
                      }}
                    >
                      <span
                        className="swatch-circle"
                        style={{ background: c.swatch, border: '1px solid #cbd5e1' }}
                      >
                        {c.value === 'AUTO' ? '×' : ''}
                      </span>
                    </button>
                  ))}
                </div>
              </div>
            )}
          </div>

          <button
            className="fmt-btn text-btn danger"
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
            <span>{active?.inTableCell ? '删除行' : '删除段落'}</span>
          </button>
        </div>
      )}

      {ribbonTab === 'review' && (
        <div className="format-bar-scroll">
          <button
            className={`fmt-btn text-btn ${trackChanges ? 'active' : ''}`}
            style={
              trackChanges
                ? { background: '#fef2f2', color: '#dc2626', borderColor: 'rgba(220,38,38,0.3)' }
                : undefined
            }
            onMouseDown={keepFocus}
            onClick={onToggleTrackChanges}
          >
            <FileEdit size={14} />
            <span>{trackChanges ? '修订模式已开启' : '开启红线修订'}</span>
          </button>

          <label className="author-inline">
            <span>修订署名:</span>
            <input
              className="author-input"
              value={author}
              onChange={(e) => onAuthorChange(e.target.value)}
              placeholder="作者名"
            />
          </label>

          <div className="fmt-divider" />

          <button
            className="fmt-btn text-btn"
            disabled={!hasTrackChangesInDoc}
            onMouseDown={keepFocus}
            onClick={() => void onFormatOp({ type: 'acceptAllTrackChanges' })}
            title="接受文档中全部 Word 红线修订并合并为正式正文"
          >
            <CheckCheck size={14} color="#059669" />
            <span>接受全部修订</span>
          </button>

          <button
            className="fmt-btn text-btn danger"
            disabled={!hasTrackChangesInDoc}
            onMouseDown={keepFocus}
            onClick={() => void onFormatOp({ type: 'rejectAllTrackChanges' })}
            title="拒绝文档中全部 Word 红线修订并恢复原文字"
          >
            <XCircle size={14} />
            <span>拒绝全部修订</span>
          </button>

          <div className="fmt-divider" />

          <button
            className="fmt-btn text-btn"
            onMouseDown={keepFocus}
            onClick={onOpenFind}
            title="查找与全局无损替换 (⌘F)"
          >
            <Search size={14} />
            <span>查找替换</span>
          </button>

          <button
            className="fmt-btn text-btn"
            onMouseDown={keepFocus}
            onClick={() => void onExportPdf()}
            title="导出干净的 A4 PDF 文件 (⌘P)"
          >
            <FileDown size={14} />
            <span>导出 PDF</span>
          </button>
        </div>
      )}

      <div className="fmt-status-pill">
        {p ? (
          hasRange ? (
            <span>
              已选 <strong>{active!.selectionRange!.end - active!.selectionRange!.start}</strong> 字
            </span>
          ) : (
            <span>编辑中 · ⌘↵ 完成</span>
          )
        ) : (
          <span>点击正文/表格即可编辑</span>
        )}
      </div>
    </div>
  );
};
