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
  BookMarked,
  CheckCheck,
  ChevronDown,
  Columns2,
  Columns3,
  CopyPlus,
  Eraser,
  FileDown,
  FileEdit,
  FileText,
  Grid3x3,
  Hash,
  Highlighter,
  ImagePlus,
  IndentDecrease,
  IndentIncrease,
  Italic,
  Link2,
  List,
  ListOrdered,
  Maximize2,
  Merge,
  Minus,
  PaintBucket,
  Paintbrush,
  Palette,
  Pilcrow,
  Plus,
  RectangleHorizontal,
  RectangleVertical,
  Ruler,
  Search,
  SeparatorHorizontal,
  Split,
  SplitSquareVertical,
  Strikethrough,
  Subscript,
  Superscript,
  Table2,
  Trash2,
  Underline,
  XCircle,
} from 'lucide-react';
import type {
  EditOperation,
  PageNumberFormat,
  PageSetup,
  ParagraphBlock,
  ReferenceTargetItem,
  SectionLayoutInfo,
} from '@intact-office/core';
import { cmToPt, ptToCm } from './PageRuler';
import type { ResolvedMultiSelection } from './multiSelection';
import type { FormatPainterPayload } from './richPaste';
import { bundledPreview } from '../../fonts.js';
import { buildFontStack, getFormatAtSelection } from './richText';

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
  multiSelection?: ResolvedMultiSelection | null;
  pageSetup: PageSetup;
  sections?: SectionLayoutInfo[];
  activeSectionIndex?: number;
  hasToc?: boolean;
  references?: ReferenceTargetItem[];
  headingPageHints?: Record<string, number>;
  showRuler: boolean;
  showFormattingMarks?: boolean;
  onToggleFormattingMarks?: () => void;
  formatPainter: FormatPainterPayload | null;
  installedFonts: string[];
  trackChanges: boolean;
  author: string;
  hasTrackChangesInDoc: boolean;
  onToggleTrackChanges: () => void;
  onToggleRuler: () => void;
  onTriggerFormatPainter: (mode: 'single' | 'locked') => void;
  onCancelFormatPainter: () => void;
  onAuthorChange: (val: string) => void;
  onOpenFind: () => void;
  onInsertImage: (targetId: string) => Promise<void>;
  onExportPdf: () => Promise<void>;
  onFormatOp: (op: EditOperation) => Promise<boolean>;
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
      { name: 'Carlito', display: 'Carlito' },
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

const PAPER_SIZE_PRESETS = [
  { id: 'A4', label: 'A4', detail: '21.0 × 29.7 cm', widthPt: 595.3, heightPt: 841.9 },
  { id: 'Letter', label: 'US Letter', detail: '21.59 × 27.94 cm', widthPt: 612, heightPt: 792 },
  { id: 'B5', label: 'B5 (JIS)', detail: '18.2 × 25.7 cm', widthPt: 515.9, heightPt: 728.5 },
  { id: 'A5', label: 'A5', detail: '14.8 × 21.0 cm', widthPt: 419.5, heightPt: 595.3 },
  { id: 'A3', label: 'A3', detail: '29.7 × 42.0 cm', widthPt: 841.9, heightPt: 1190.6 },
  { id: 'Legal', label: 'US Legal', detail: '21.59 × 35.56 cm', widthPt: 612, heightPt: 1008 },
];

const MARGIN_PRESETS = [
  {
    id: 'normal',
    label: '常规（Word 默认）',
    detail: '上下 2.54 cm · 左右 3.18 cm',
    marginTopPt: 72,
    marginBottomPt: 72,
    marginLeftPt: 90,
    marginRightPt: 90,
  },
  {
    id: 'narrow',
    label: '窄边距',
    detail: '四边 1.27 cm',
    marginTopPt: 36,
    marginBottomPt: 36,
    marginLeftPt: 36,
    marginRightPt: 36,
  },
  {
    id: 'moderate',
    label: '适中',
    detail: '上下 2.54 cm · 左右 1.91 cm',
    marginTopPt: 72,
    marginBottomPt: 72,
    marginLeftPt: 54,
    marginRightPt: 54,
  },
  {
    id: 'wide',
    label: '宽边距',
    detail: '上下 2.54 cm · 左右 5.08 cm',
    marginTopPt: 72,
    marginBottomPt: 72,
    marginLeftPt: 144,
    marginRightPt: 144,
  },
  {
    id: 'official',
    label: '公文 / 学术论文标准',
    detail: '上 3.7 · 下 3.5 · 左 2.8 · 右 2.6 cm',
    marginTopPt: 104.9,
    marginBottomPt: 99.2,
    marginLeftPt: 79.4,
    marginRightPt: 73.7,
  },
];

function detectPaperSizeLabel(pageSetup: PageSetup): string {
  const shortPt = Math.min(pageSetup.widthPt, pageSetup.heightPt);
  const longPt = Math.max(pageSetup.widthPt, pageSetup.heightPt);
  const match = PAPER_SIZE_PRESETS.find(
    (s) => Math.abs(s.widthPt - shortPt) < 4 && Math.abs(s.heightPt - longPt) < 4,
  );
  return match ? match.label : `${ptToCm(pageSetup.widthPt).toFixed(1)}×${ptToCm(pageSetup.heightPt).toFixed(1)}cm`;
}

export const FormatBar: React.FC<FormatBarProps> = ({
  active,
  multiSelection,
  pageSetup,
  sections = [],
  activeSectionIndex = 0,
  hasToc = false,
  references = [],
  headingPageHints,
  showRuler,
  showFormattingMarks = false,
  onToggleFormattingMarks,
  formatPainter,
  installedFonts,
  trackChanges,
  author,
  hasTrackChangesInDoc,
  onToggleTrackChanges,
  onToggleRuler,
  onTriggerFormatPainter,
  onCancelFormatPainter,
  onAuthorChange,
  onOpenFind,
  onInsertImage,
  onExportPdf,
  onFormatOp,
}) => {
  const [ribbonTab, setRibbonTab] = useState<'home' | 'insert' | 'layout' | 'references' | 'review'>('home');
  const [openMenu, setOpenMenu] = useState<
    | 'font'
    | 'color'
    | 'highlight'
    | 'table'
    | 'shading'
    | 'link'
    | 'tblPreset'
    | 'margins'
    | 'paperSize'
    | 'columns'
    | 'sectionBreak'
    | 'pageNumbers'
    | 'caption'
    | 'crossRef'
    | null
  >(null);
  const [captionKind, setCaptionKind] = useState<'figure' | 'table'>('figure');
  const [captionTitle, setCaptionTitle] = useState('');
  const [applyToAllSections, setApplyToAllSections] = useState(false);
  const [pnFormat, setPnFormat] = useState<PageNumberFormat>(pageSetup.pageNumberFormat ?? 'decimal');
  const [pnStart, setPnStart] = useState(String(pageSetup.pageNumberStart ?? 1));
  const [pnDiffFirst, setPnDiffFirst] = useState(Boolean(pageSetup.differentFirstPage));
  const [fontSearch, setFontSearch] = useState('');
  const [hoverTable, setHoverTable] = useState<{ r: number; c: number }>({ r: 3, c: 3 });
  const [linkUrl, setLinkUrl] = useState('https://');
  const [linkText, setLinkText] = useState('');
  const [customMargins, setCustomMargins] = useState({
    top: ptToCm(pageSetup.marginTopPt).toFixed(2),
    bottom: ptToCm(pageSetup.marginBottomPt).toFixed(2),
    left: ptToCm(pageSetup.marginLeftPt).toFixed(2),
    right: ptToCm(pageSetup.marginRightPt).toFixed(2),
  });
  const barRef = useRef<HTMLDivElement>(null);
  const fontSearchRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (openMenu === 'margins') {
      setCustomMargins({
        top: ptToCm(pageSetup.marginTopPt).toFixed(2),
        bottom: ptToCm(pageSetup.marginBottomPt).toFixed(2),
        left: ptToCm(pageSetup.marginLeftPt).toFixed(2),
        right: ptToCm(pageSetup.marginRightPt).toFixed(2),
      });
    }
  }, [openMenu, pageSetup]);

  useEffect(() => {
    if (openMenu === 'pageNumbers') {
      setPnFormat(pageSetup.pageNumberFormat ?? 'decimal');
      setPnStart(String(pageSetup.pageNumberStart ?? 1));
      setPnDiffFirst(Boolean(pageSetup.differentFirstPage));
    }
  }, [openMenu, pageSetup]);

  const applySectionPageSetup = (patch: Partial<PageSetup>) => {
    void onFormatOp({
      type: 'updatePageSetup',
      pageSetup: patch,
      sectionIndex: sections.length > 1 && !applyToAllSections ? activeSectionIndex : undefined,
      applyToAllSections: sections.length > 1 && applyToAllSections,
    });
  };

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
  const multiSelectionIds = multiSelection?.targetIds ?? [];
  const hasMulti = multiSelectionIds.length >= 2;
  const disabled = !p && !hasMulti;
  const hasRange = Boolean(
    !hasMulti && active?.selectionRange && active.selectionRange.end > active.selectionRange.start,
  );

  const firstTextFmt = multiSelection ? multiSelection.format : p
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
    if (hasMulti) {
      void onFormatOp({
        type: 'formatMultiParagraphs',
        targetIds: multiSelectionIds,
        ranges: multiSelection?.ranges,
        format,
      });
      return;
    }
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
    if (hasMulti) {
      void onFormatOp({
        type: 'formatMultiParagraphs',
        targetIds: multiSelectionIds,
        layout,
      });
      return;
    }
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
          className={`ribbon-tab ${ribbonTab === 'layout' ? 'active' : ''}`}
          onClick={() => {
            setRibbonTab('layout');
            setOpenMenu(null);
          }}
        >
          布局
        </button>
        <button
          className={`ribbon-tab ${ribbonTab === 'references' ? 'active' : ''}`}
          onClick={() => {
            setRibbonTab('references');
            setOpenMenu(null);
          }}
        >
          引用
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
          {/* Format Painter (single click = once, double click = locked continuous mode) */}
          <button
            className={`fmt-btn text-btn ${formatPainter ? 'active painter-on' : ''}`}
            disabled={!formatPainter && disabled}
            onMouseDown={keepFocus}
            onClick={() => {
              if (formatPainter) onCancelFormatPainter();
              else onTriggerFormatPainter('single');
            }}
            onDoubleClick={() => onTriggerFormatPainter('locked')}
            title={
              formatPainter
                ? '点击或按 Esc 退出格式刷'
                : '格式刷：单击刷一次，双击锁定连续刷多段（⌘⇧C 复制 / ⌘⇧V 应用）'
            }
          >
            <Paintbrush size={14} />
            <span>{formatPainter?.mode === 'locked' ? '连续刷' : '格式刷'}</span>
          </button>

          <div className="fmt-divider" />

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
                          const preview = bundledPreview(f.name);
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
                              <span style={{ fontFamily: buildFontStack({ fontFamily: f.name }) }}>
                                {f.display ?? f.name}
                              </span>
                              <span className={`fmt-font-badge ${isInstalled ? 'ok' : ''}`}>
                                {isInstalled ? '已装' : preview === f.name ? '内置' : preview ? '替代预览' : '未安装'}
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
          {onToggleFormattingMarks && (
            <>
              <div className="fmt-divider" />
              <button
                className={`fmt-btn ${showFormattingMarks ? 'active' : ''}`}
                onMouseDown={keepFocus}
                onClick={onToggleFormattingMarks}
                title={showFormattingMarks ? '隐藏编辑标记（段落符、分节符、表格虚线）' : '显示编辑标记（像 Word 的 ¶ 按钮一样查看段落符与分节符）'}
                aria-label="显示或隐藏编辑标记"
              >
                <Pilcrow size={14} />
              </button>
            </>
          )}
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

          <button
            className="fmt-btn text-btn"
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
                type: 'mergeTableCells',
                tableId: active.tableId,
                rowIndex: active.rowIndex,
                colIndex: active.colIndex,
                direction: 'right',
              });
            }}
            title="与右侧相邻单元格合并（自动校验矩形网格）"
          >
            <Merge size={13} />
            <span>右合并</span>
          </button>

          <button
            className="fmt-btn text-btn"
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
                type: 'mergeTableCells',
                tableId: active.tableId,
                rowIndex: active.rowIndex,
                colIndex: active.colIndex,
                direction: 'down',
              });
            }}
            title="与下方相邻单元格合并（写入标准 Word <w:vMerge>）"
          >
            <Merge size={13} style={{ transform: 'rotate(90deg)' }} />
            <span>下合并</span>
          </button>

          <button
            className="fmt-btn text-btn"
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
                type: 'splitTableCell',
                tableId: active.tableId,
                rowIndex: active.rowIndex,
                colIndex: active.colIndex,
              });
            }}
            title="拆分已合并的单元格，或将当前单元格水平一分为二"
          >
            <Split size={13} />
            <span>拆分格</span>
          </button>

          <button
            className="fmt-btn text-btn"
            disabled={!active?.inTableCell || !active.tableId}
            onMouseDown={keepFocus}
            onClick={() => {
              if (!active?.tableId) return;
              void onFormatOp({ type: 'autoFitTableToPage', tableId: active.tableId });
            }}
            title="按当前纸张正文宽度等比自适应调整全部列宽"
          >
            <Maximize2 size={12} />
            <span>自适应宽</span>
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

      {ribbonTab === 'layout' && (
        <div className="format-bar-scroll">
          {sections.length > 1 && (
            <>
              <button
                className={`fmt-btn text-btn ${!applyToAllSections ? 'active' : ''}`}
                onMouseDown={keepFocus}
                onClick={() => setApplyToAllSections((v) => !v)}
                title={
                  applyToAllSections
                    ? '当前更改作用于整篇所有分节（点击切为仅作用于当前节）'
                    : `当前更改仅作用于第 ${activeSectionIndex + 1} 节（共 ${sections.length} 节，点击切为整篇应用）`
                }
              >
                <span>{applyToAllSections ? `整篇 (${sections.length}节)` : `第 ${activeSectionIndex + 1}/${sections.length} 节`}</span>
              </button>
              <div className="fmt-divider" />
            </>
          )}
          {/* Page Margins Picker */}
          <div className="fmt-popover-anchor">
            <button
              className={`fmt-btn text-btn ${openMenu === 'margins' ? 'active' : ''}`}
              onMouseDown={keepFocus}
              onClick={() => setOpenMenu((m) => (m === 'margins' ? null : 'margins'))}
              title="设置文档页边距（无损写回 Word <w:pgMar>，保留页眉页脚与装订线）"
            >
              <Maximize2 size={13} />
              <span>页边距</span>
              <ChevronDown size={11} />
            </button>
            {openMenu === 'margins' && (
              <div className="fmt-color-popover layout-popover" style={{ minWidth: 268 }}>
                <div className="fmt-popover-title">页边距预设</div>
                <div className="layout-preset-list" onMouseDown={keepFocus}>
                  {MARGIN_PRESETS.map((preset) => {
                    const isMatch =
                      Math.abs(pageSetup.marginTopPt - preset.marginTopPt) < 2 &&
                      Math.abs(pageSetup.marginBottomPt - preset.marginBottomPt) < 2 &&
                      Math.abs(pageSetup.marginLeftPt - preset.marginLeftPt) < 2 &&
                      Math.abs(pageSetup.marginRightPt - preset.marginRightPt) < 2;
                    return (
                      <button
                        key={preset.id}
                        className={`layout-preset-item ${isMatch ? 'selected' : ''}`}
                        onClick={() => {
                          applySectionPageSetup({
                            marginTopPt: preset.marginTopPt,
                            marginBottomPt: preset.marginBottomPt,
                            marginLeftPt: preset.marginLeftPt,
                            marginRightPt: preset.marginRightPt,
                          });
                          setOpenMenu(null);
                        }}
                      >
                        <strong>{preset.label}</strong>
                        <span>{preset.detail}</span>
                      </button>
                    );
                  })}
                </div>
                <div className="fmt-popover-title" style={{ marginTop: 8 }}>自定义页边距（cm）</div>
                <div className="margin-input-grid">
                  {([
                    ['top', '上'],
                    ['bottom', '下'],
                    ['left', '左'],
                    ['right', '右'],
                  ] as const).map(([key, label]) => (
                    <label key={key} className="margin-field">
                      <span>{label}</span>
                      <input
                        type="number"
                        step="0.1"
                        min="0"
                        max="10"
                        value={customMargins[key]}
                        onChange={(e) =>
                          setCustomMargins((prev) => ({ ...prev, [key]: e.target.value }))
                        }
                      />
                    </label>
                  ))}
                </div>
                <button
                  className="small-btn"
                  style={{
                    width: '100%',
                    marginTop: 8,
                    justifyContent: 'center',
                    background: '#2563eb',
                    color: '#fff',
                    borderColor: '#2563eb',
                  }}
                  onClick={() => {
                    const top = Number.parseFloat(customMargins.top);
                    const bottom = Number.parseFloat(customMargins.bottom);
                    const left = Number.parseFloat(customMargins.left);
                    const right = Number.parseFloat(customMargins.right);
                    if ([top, bottom, left, right].some((n) => !Number.isFinite(n) || n < 0)) return;
                    applySectionPageSetup({
                      marginTopPt: cmToPt(top),
                      marginBottomPt: cmToPt(bottom),
                      marginLeftPt: cmToPt(left),
                      marginRightPt: cmToPt(right),
                    });
                    setOpenMenu(null);
                  }}
                >
                  应用自定义页边距
                </button>
              </div>
            )}
          </div>

          {/* Orientation Toggle */}
          <button
            className={`fmt-btn text-btn ${pageSetup.orientation === 'portrait' ? 'active' : ''}`}
            onMouseDown={keepFocus}
            onClick={() => applySectionPageSetup({ orientation: 'portrait' })}
            title="纵向纸张（Portrait）"
          >
            <RectangleVertical size={14} />
            <span>纵向</span>
          </button>
          <button
            className={`fmt-btn text-btn ${pageSetup.orientation === 'landscape' ? 'active' : ''}`}
            onMouseDown={keepFocus}
            onClick={() => applySectionPageSetup({ orientation: 'landscape' })}
            title="横向纸张（Landscape）"
          >
            <RectangleHorizontal size={14} />
            <span>横向</span>
          </button>

          {/* Paper Size Picker */}
          <div className="fmt-popover-anchor">
            <button
              className={`fmt-btn text-btn ${openMenu === 'paperSize' ? 'active' : ''}`}
              onMouseDown={keepFocus}
              onClick={() => setOpenMenu((m) => (m === 'paperSize' ? null : 'paperSize'))}
              title="选择纸张大小（自动保持当前纵横向）"
            >
              <FileText size={13} />
              <span>纸张: {detectPaperSizeLabel(pageSetup)}</span>
              <ChevronDown size={11} />
            </button>
            {openMenu === 'paperSize' && (
              <div className="fmt-color-popover layout-popover" style={{ minWidth: 210 }} onMouseDown={keepFocus}>
                <div className="fmt-popover-title">纸张大小</div>
                <div className="layout-preset-list">
                  {PAPER_SIZE_PRESETS.map((size) => {
                    const isSelected = detectPaperSizeLabel(pageSetup) === size.label;
                    const isLand = pageSetup.orientation === 'landscape';
                    return (
                      <button
                        key={size.id}
                        className={`layout-preset-item ${isSelected ? 'selected' : ''}`}
                        onClick={() => {
                          applySectionPageSetup({
                            widthPt: isLand ? size.heightPt : size.widthPt,
                            heightPt: isLand ? size.widthPt : size.heightPt,
                            orientation: pageSetup.orientation,
                          });
                          setOpenMenu(null);
                        }}
                      >
                        <strong>{size.label}</strong>
                        <span>{size.detail}</span>
                      </button>
                    );
                  })}
                </div>
              </div>
            )}
          </div>

          {/* Columns Picker (1 / 2 / 3 columns + separator line) */}
          <div className="fmt-popover-anchor">
            <button
              className={`fmt-btn text-btn ${openMenu === 'columns' || (pageSetup.columnCount ?? 1) > 1 ? 'active' : ''}`}
              onMouseDown={keepFocus}
              onClick={() => setOpenMenu((m) => (m === 'columns' ? null : 'columns'))}
              title="设置分栏排版（无损写入 Word <w:cols>，精确分页与 PDF 导出同步生效）"
            >
              <Columns3 size={14} />
              <span>
                {(pageSetup.columnCount ?? 1) > 1 ? `分栏: ${pageSetup.columnCount} 栏` : '分栏'}
              </span>
              <ChevronDown size={11} />
            </button>
            {openMenu === 'columns' && (
              <div className="fmt-color-popover layout-popover" style={{ minWidth: 210 }} onMouseDown={keepFocus}>
                <div className="fmt-popover-title">分栏排版</div>
                <div className="layout-preset-list">
                  {(
                    [
                      { count: 1, label: '一栏（默认）', detail: '标准整页通栏排版', spacePt: 21.25 },
                      { count: 2, label: '两栏', detail: '双栏期刊 / 论文常用（栏距 0.75cm）', spacePt: 21.25 },
                      { count: 3, label: '三栏', detail: '三栏简报 / 折页（栏距 0.64cm）', spacePt: 18 },
                    ] as const
                  ).map((opt) => {
                    const isCur = (pageSetup.columnCount ?? 1) === opt.count;
                    return (
                      <button
                        key={opt.count}
                        className={`layout-preset-item ${isCur ? 'selected' : ''}`}
                        onClick={() => {
                          applySectionPageSetup({
                            columnCount: opt.count,
                            columnSpacePt: opt.spacePt,
                            columnSeparator: opt.count > 1 ? pageSetup.columnSeparator : false,
                          });
                          setOpenMenu(null);
                        }}
                      >
                        <strong>{opt.label}</strong>
                        <span>{opt.detail}</span>
                      </button>
                    );
                  })}
                </div>
                {(pageSetup.columnCount ?? 1) > 1 && (
                  <button
                    className={`small-btn ${pageSetup.columnSeparator ? 'active' : ''}`}
                    style={{ width: '100%', marginTop: 6, justifyContent: 'center' }}
                    onClick={() => {
                      applySectionPageSetup({ columnSeparator: !pageSetup.columnSeparator });
                      setOpenMenu(null);
                    }}
                  >
                    {pageSetup.columnSeparator ? '✓ 已开启栏间分隔线（点击关闭）' : '开启栏间垂直分隔线'}
                  </button>
                )}
              </div>
            )}
          </div>

          {/* Section Break Picker */}
          <div className="fmt-popover-anchor">
            <button
              className={`fmt-btn text-btn ${openMenu === 'sectionBreak' ? 'active' : ''}`}
              disabled={disabled || active?.inTableCell || active?.isHeaderFooter}
              onMouseDown={keepFocus}
              onClick={() => setOpenMenu((m) => (m === 'sectionBreak' ? null : 'sectionBreak'))}
              title="在当前段落后插入 Word 原生分节符"
            >
              <SplitSquareVertical size={14} />
              <span>分节符</span>
              <ChevronDown size={11} />
            </button>
            {openMenu === 'sectionBreak' && (
              <div className="fmt-color-popover layout-popover" style={{ minWidth: 215 }} onMouseDown={keepFocus}>
                <div className="fmt-popover-title">插入 Word 分节符</div>
                <div className="layout-preset-list">
                  <button
                    className="layout-preset-item"
                    onClick={() => {
                      if (!p) return;
                      void onFormatOp({
                        type: 'insertSectionBreakAfter',
                        targetId: p.id,
                        breakType: 'nextPage',
                      });
                      setOpenMenu(null);
                    }}
                  >
                    <strong>下一页分节符</strong>
                    <span>插入分节并从下一页顶部开始新节</span>
                  </button>
                  <button
                    className="layout-preset-item"
                    onClick={() => {
                      if (!p) return;
                      void onFormatOp({
                        type: 'insertSectionBreakAfter',
                        targetId: p.id,
                        breakType: 'continuous',
                      });
                      setOpenMenu(null);
                    }}
                  >
                    <strong>连续分节符</strong>
                    <span>在当前页原位开启新节（不换页）</span>
                  </button>
                </div>
              </div>
            )}
          </div>

          {/* Page Numbers Picker */}
          <div className="fmt-popover-anchor">
            <button
              className={`fmt-btn text-btn ${openMenu === 'pageNumbers' ? 'active' : ''}`}
              onMouseDown={keepFocus}
              onClick={() => setOpenMenu((m) => (m === 'pageNumbers' ? null : 'pageNumbers'))}
              title="配置 Word 原生页码（支持罗马/阿拉伯数字、起始页码与首页不同）"
            >
              <Hash size={13} />
              <span>页码</span>
              <ChevronDown size={11} />
            </button>
            {openMenu === 'pageNumbers' && (
              <div className="fmt-color-popover layout-popover" style={{ minWidth: 258 }}>
                <div className="fmt-popover-title">页码格式与首页控制</div>
                <div style={{ display: 'flex', gap: 4, marginBottom: 6 }}>
                  {(
                    [
                      ['decimal', '1, 2, 3'],
                      ['upperRoman', 'I, II, III'],
                      ['lowerRoman', 'i, ii, iii'],
                    ] as const
                  ).map(([val, label]) => (
                    <button
                      key={val}
                      className={`small-btn ${pnFormat === val ? 'active' : ''}`}
                      style={{ flex: 1, justifyContent: 'center' }}
                      onClick={() => setPnFormat(val)}
                    >
                      {label}
                    </button>
                  ))}
                </div>
                <div style={{ display: 'flex', alignItems: 'center', gap: 8, marginBottom: 8 }}>
                  <label className="margin-field" style={{ flex: 1 }}>
                    <span>起始页码</span>
                    <input
                      type="number"
                      min="1"
                      max="999"
                      value={pnStart}
                      onChange={(e) => setPnStart(e.target.value)}
                    />
                  </label>
                  <button
                    className={`small-btn ${pnDiffFirst ? 'active' : ''}`}
                    onClick={() => setPnDiffFirst((v) => !v)}
                    title="首页独立使用自己的页眉页脚，不添加页码"
                  >
                    {pnDiffFirst ? '✓ 首页不同' : '首页不同'}
                  </button>
                </div>
                <div className="fmt-popover-title">选择页码样式并插入</div>
                <div className="layout-preset-list" onMouseDown={keepFocus}>
                  {(
                    [
                      { pos: 'bottom-center', style: 'number', label: '底部居中（纯页码）', detail: '如：1 / I' },
                      { pos: 'bottom-right', style: 'number', label: '底部右侧（纯页码）', detail: '适合报告 / 合同' },
                      { pos: 'bottom-center', style: 'zh-page-of-total', label: '第 1 页 / 共 N 页', detail: '中文公文与标书常用' },
                      { pos: 'bottom-center', style: 'page-of-total', label: '1 / N（页码 / 总页）', detail: '简洁双数字格式' },
                    ] as const
                  ).map((item) => (
                    <button
                      key={`${item.pos}-${item.style}`}
                      className="layout-preset-item"
                      onClick={() => {
                        const startNum = Math.max(1, Number.parseInt(pnStart, 10) || 1);
                        void onFormatOp({
                          type: 'configurePageNumbers',
                          enabled: true,
                          position: item.pos,
                          style: item.style,
                          format: pnFormat,
                          startAt: startNum,
                          differentFirstPage: pnDiffFirst,
                          sectionIndex: sections.length > 1 && !applyToAllSections ? activeSectionIndex : undefined,
                        });
                        setOpenMenu(null);
                      }}
                    >
                      <strong>{item.label}</strong>
                      <span>{item.detail}</span>
                    </button>
                  ))}
                </div>
                <button
                  className="small-btn"
                  style={{ width: '100%', marginTop: 6, justifyContent: 'center', color: '#dc2626' }}
                  onClick={() => {
                    void onFormatOp({
                      type: 'configurePageNumbers',
                      enabled: false,
                      sectionIndex: sections.length > 1 && !applyToAllSections ? activeSectionIndex : undefined,
                    });
                    setOpenMenu(null);
                  }}
                >
                  移除当前页码
                </button>
              </div>
            )}
          </div>

          <div className="fmt-divider" />

          {/* Ruler Toggle */}
          <button
            className={`fmt-btn text-btn ${showRuler ? 'active' : ''}`}
            onMouseDown={keepFocus}
            onClick={onToggleRuler}
            title="显示 / 隐藏页面顶部水平标尺（支持拖动页边距与段落缩进）"
          >
            <Ruler size={14} />
            <span>{showRuler ? '标尺: 开' : '标尺: 关'}</span>
          </button>

          <div className="fmt-divider" />

          {/* Paragraph Space Before / After */}
          <select
            className="fmt-select spacing-select"
            disabled={disabled}
            value={String(Math.round(p?.spaceBeforePt ?? 0))}
            title="当前段落段前间距"
            onChange={(e) => applyLayout({ spaceBeforePt: Number(e.target.value) })}
          >
            {![0, 4, 6, 8, 12, 18, 24].includes(Math.round(p?.spaceBeforePt ?? 0)) && (
              <option value={String(Math.round(p?.spaceBeforePt ?? 0))}>
                段前 {Math.round(p?.spaceBeforePt ?? 0)}pt
              </option>
            )}
            {[0, 4, 6, 8, 12, 18, 24].map((v) => (
              <option key={v} value={String(v)}>
                段前 {v}pt
              </option>
            ))}
          </select>

          <select
            className="fmt-select spacing-select"
            disabled={disabled}
            value={String(Math.round(p?.spaceAfterPt ?? 6))}
            title="当前段落段后间距"
            onChange={(e) => applyLayout({ spaceAfterPt: Number(e.target.value) })}
          >
            {![0, 4, 6, 8, 12, 18, 24].includes(Math.round(p?.spaceAfterPt ?? 6)) && (
              <option value={String(Math.round(p?.spaceAfterPt ?? 6))}>
                段后 {Math.round(p?.spaceAfterPt ?? 6)}pt
              </option>
            )}
            {[0, 4, 6, 8, 12, 18, 24].map((v) => (
              <option key={v} value={String(v)}>
                段后 {v}pt
              </option>
            ))}
          </select>
        </div>
      )}

      {ribbonTab === 'references' && (
        <div className="format-bar-scroll">
          <button
            className={`fmt-btn text-btn ${hasToc ? 'active' : ''}`}
            onMouseDown={keepFocus}
            onClick={() =>
              void onFormatOp({
                type: 'insertOrUpdateToc',
                targetId: p && !active?.inTableCell && !active?.isHeaderFooter ? p.id : undefined,
                title: '目  录',
                maxLevel: 3,
                pageHints: headingPageHints,
              })
            }
            title="按文档标题 1–3 一键生成或原地更新 Word 原生自动目录（支持点击跳转）"
          >
            <BookMarked size={14} />
            <span>{hasToc ? '更新目录' : '插入目录'}</span>
          </button>

          <div className="fmt-divider" />

          <button
            className="fmt-btn text-btn"
            onMouseDown={keepFocus}
            onClick={() => void onFormatOp({ type: 'applyHeadingNumbering', enabled: true })}
            title="为所有标题 1–4 一键应用 1 / 1.1 / 1.1.1 多级联动编号"
          >
            <ListOrdered size={14} />
            <span>多级标题编号</span>
          </button>
          <button
            className="fmt-btn text-btn"
            onMouseDown={keepFocus}
            onClick={() => void onFormatOp({ type: 'applyHeadingNumbering', enabled: false })}
            title="取消标题自动编号"
          >
            <span>取消编号</span>
          </button>

          <div className="fmt-divider" />

          {/* Insert Figure / Table Caption */}
          <div className="fmt-popover-anchor">
            <button
              className={`fmt-btn text-btn ${openMenu === 'caption' ? 'active' : ''}`}
              disabled={disabled || active?.inTableCell || active?.isHeaderFooter}
              onMouseDown={keepFocus}
              onClick={() => setOpenMenu((m) => (m === 'caption' ? null : 'caption'))}
              title="在当前段落下方插入带自动序号的图/表题注（Word SEQ 域）"
            >
              <FileText size={13} />
              <span>插入题注</span>
              <ChevronDown size={11} />
            </button>
            {openMenu === 'caption' && (
              <div className="fmt-color-popover layout-popover" style={{ minWidth: 250 }}>
                <div className="fmt-popover-title">插入图 / 表题注</div>
                <div style={{ display: 'flex', gap: 6, marginBottom: 8 }}>
                  <button
                    className={`small-btn ${captionKind === 'figure' ? 'active' : ''}`}
                    style={{ flex: 1, justifyContent: 'center' }}
                    onClick={() => setCaptionKind('figure')}
                  >
                    图 (Figure)
                  </button>
                  <button
                    className={`small-btn ${captionKind === 'table' ? 'active' : ''}`}
                    style={{ flex: 1, justifyContent: 'center' }}
                    onClick={() => setCaptionKind('table')}
                  >
                    表 (Table)
                  </button>
                </div>
                <input
                  className="font-search-input"
                  value={captionTitle}
                  onChange={(e) => setCaptionTitle(e.target.value)}
                  placeholder="输入题注说明，如：系统架构图"
                  style={{ marginBottom: 8 }}
                />
                <button
                  className="small-btn"
                  style={{
                    width: '100%',
                    justifyContent: 'center',
                    background: '#2563eb',
                    color: '#fff',
                    borderColor: '#2563eb',
                  }}
                  onClick={() => {
                    if (!p) return;
                    void onFormatOp({
                      type: 'insertCaption',
                      targetId: p.id,
                      kind: captionKind,
                      title: captionTitle.trim() || (captionKind === 'figure' ? '示意图' : '数据表'),
                    });
                    setCaptionTitle('');
                    setOpenMenu(null);
                  }}
                >
                  插入{captionKind === 'figure' ? '图' : '表'}题注
                </button>
              </div>
            )}
          </div>

          {/* Insert Cross-Reference */}
          <div className="fmt-popover-anchor">
            <button
              className={`fmt-btn text-btn ${openMenu === 'crossRef' ? 'active' : ''}`}
              disabled={disabled || active?.isHeaderFooter || references.length === 0}
              onMouseDown={keepFocus}
              onClick={() => setOpenMenu((m) => (m === 'crossRef' ? null : 'crossRef'))}
              title="向当前段落插入可点击跳转的 Word 交叉引用（REF 域）"
            >
              <Link2 size={13} />
              <span>交叉引用</span>
              <ChevronDown size={11} />
            </button>
            {openMenu === 'crossRef' && (
              <div className="fmt-color-popover layout-popover" style={{ minWidth: 270, maxHeight: 300, overflowY: 'auto' }} onMouseDown={keepFocus}>
                <div className="fmt-popover-title">选择要引用的标题 / 图 / 表</div>
                <div className="layout-preset-list">
                  {references.map((ref) => (
                    <button
                      key={ref.id}
                      className="layout-preset-item"
                      onClick={() => {
                        if (!p) return;
                        void onFormatOp({
                          type: 'insertCrossReference',
                          targetId: p.id,
                          refTargetId: ref.id,
                        });
                        setOpenMenu(null);
                      }}
                    >
                      <strong>{ref.label}</strong>
                      <span>{ref.kind === 'heading' ? '章节标题' : ref.kind === 'figure' ? '图题注' : '表题注'}</span>
                    </button>
                  ))}
                </div>
              </div>
            )}
          </div>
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
        {formatPainter ? (
          <span className="painter-status">
            <strong>{formatPainter.mode === 'locked' ? '连续格式刷' : '格式刷就绪'}</strong> · 点击段落应用（Esc 取消）
          </span>
        ) : hasMulti ? (
          <span className="painter-status" title="已跨段选中多段，可直接批量改格式、⌘C 复制、⌘X 剪切或按退格键删除">
            跨段已选 <strong>{multiSelectionIds.length}</strong> 段
          </span>
        ) : p ? (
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
