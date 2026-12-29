export interface RunFormat {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  highlight?: string;
  fontFamily?: string;
  eastAsiaFont?: string;
  fontSizePt?: number;
  superscript?: boolean;
  subscript?: boolean;
}

export interface TrackChangeMeta {
  type: 'ins' | 'del';
  id?: string;
  author?: string;
  date?: string;
}

export type ParagraphSegment =
  | {
      kind: 'text';
      text: string;
      format: RunFormat;
      trackChange?: TrackChangeMeta;
      hyperlink?: string;
    }
  | {
      kind: 'image';
      relId: string;
      mediaPath?: string;
      widthPx?: number;
      heightPx?: number;
      alt?: string;
    }
  | {
      kind: 'protected';
      category:
        | 'equation'
        | 'field'
        | 'drawing'
        | 'comment'
        | 'footnote'
        | 'contentControl'
        | 'other';
      label: string;
    }
  | {
      kind: 'break';
      breakType: 'line' | 'page' | 'tab';
    };

export interface ParagraphBlock {
  type: 'paragraph';
  id: string;
  partPath: string;
  styleId?: string;
  styleName?: string;
  outlineLevel?: number;
  listMarker?: string;
  align?: 'left' | 'center' | 'right' | 'justify';
  indentFirstLinePt?: number;
  indentLeftPt?: number;
  spaceBeforePt?: number;
  spaceAfterPt?: number;
  lineHeight?: number;
  pageBreakBefore?: boolean;
  hasSectionBreak?: boolean;
  hasProtectedNodes?: boolean;
  segments: ParagraphSegment[];
  plainText: string;
  defaultFormat: RunFormat;
}

export interface TableCellModel {
  id: string;
  colSpan: number;
  rowSpan: number;
  vMergedContinuation: boolean;
  shadingColor?: string;
  borderColor?: string;
  widthPt?: number;
  verticalAlign?: 'top' | 'center' | 'bottom';
  paragraphs: ParagraphBlock[];
}

export interface TableRowModel {
  id: string;
  rowIndex: number;
  isHeader: boolean;
  hasVerticalMerge: boolean;
  cells: TableCellModel[];
}

export interface TableBlock {
  type: 'table';
  id: string;
  partPath: string;
  borderColor?: string;
  rows: TableRowModel[];
}

export type DocBlock = ParagraphBlock | TableBlock;

export interface HeaderFooterPart {
  partPath: string;
  kind: 'header' | 'footer';
  label: string;
  paragraphs: ParagraphBlock[];
}

export interface OutlineItem {
  id: string;
  level: number;
  text: string;
}

export interface PageSetup {
  widthPt: number;
  heightPt: number;
  marginTopPt: number;
  marginRightPt: number;
  marginBottomPt: number;
  marginLeftPt: number;
  orientation: 'portrait' | 'landscape';
}

export interface StyleDefinition {
  id: string;
  name?: string;
  type: 'paragraph' | 'character' | 'table' | 'numbering' | 'other';
  basedOn?: string;
  outlineLevel?: number;
  align?: 'left' | 'center' | 'right' | 'justify';
  indentFirstLinePt?: number;
  indentLeftPt?: number;
  spaceBeforePt?: number;
  spaceAfterPt?: number;
  lineHeight?: number;
  runFormat: RunFormat;
}

export interface MediaAsset {
  path: string;
  mimeType: string;
  dataUrl: string;
  byteLength: number;
}

export interface FontAuditItem {
  name: string;
  isWindowsStandard: boolean;
  installedOnSystem: boolean | null;
  fallbackSuggestion?: string;
}

export interface ProtectedFeatureItem {
  key: string;
  label: string;
  count: number;
  status: 'preserved';
}

export interface CompatibilityReport {
  totalZipEntries: number;
  fonts: FontAuditItem[];
  missingWindowsFonts: string[];
  protectedFeatures: ProtectedFeatureItem[];
  hasTrackChanges: boolean;
  hasMacros: boolean;
  summary: string;
}

export interface DocxDocumentModel {
  fileName: string;
  pageSetup: PageSetup;
  headers: HeaderFooterPart[];
  footers: HeaderFooterPart[];
  blocks: DocBlock[];
  outline: OutlineItem[];
  media: Record<string, MediaAsset>;
  compatibility: CompatibilityReport;
  stats: {
    paragraphs: number;
    tables: number;
    words: number;
    characters: number;
  };
}

export type EditOperation =
  | {
      type: 'editParagraphText';
      targetId: string;
      newText: string;
      trackChanges?: boolean;
      author?: string;
    }
  | {
      type: 'formatParagraph';
      targetId: string;
      format: Partial<
        Pick<
          RunFormat,
          | 'bold'
          | 'italic'
          | 'underline'
          | 'strike'
          | 'color'
          | 'highlight'
          | 'fontSizePt'
          | 'fontFamily'
          | 'superscript'
          | 'subscript'
        >
      > & { clearFormatting?: boolean };
      /** Optional character range in paragraph plainText; omit to format entire paragraph. */
      range?: { start: number; end: number };
    }
  | {
      type: 'formatParagraphLayout';
      targetId: string;
      layout: {
        align?: 'left' | 'center' | 'right' | 'justify';
        lineHeight?: number;
        indentFirstLinePt?: number;
        indentLeftPt?: number;
        spaceBeforePt?: number;
        spaceAfterPt?: number;
        headingLevel?: 0 | 1 | 2 | 3 | 4;
        listType?: 'none' | 'bullet' | 'decimal';
      };
    }
  | {
      type: 'insertParagraphAfter';
      targetId: string;
      text: string;
    }
  | {
      type: 'insertPageBreakAfter';
      targetId: string;
    }
  | {
      type: 'insertTableAfter';
      targetId: string;
      rows: number;
      cols: number;
    }
  | {
      type: 'insertImageAfter';
      targetId: string;
      bytes: Uint8Array;
      ext: 'png' | 'jpg' | 'jpeg' | 'webp' | 'gif';
      widthPx: number;
      heightPx: number;
      alt?: string;
    }
  | {
      type: 'setTableCellShading';
      tableId: string;
      rowIndex: number;
      colIndex: number;
      fillHex: string;
    }
  | {
      type: 'deleteParagraph';
      targetId: string;
    }
  | {
      type: 'cloneTableRow';
      tableId: string;
      afterRowIndex: number;
      cellTexts?: string[];
    }
  | {
      type: 'deleteTableRow';
      tableId: string;
      rowIndex: number;
    }
  | {
      type: 'acceptAllTrackChanges';
    }
  | {
      type: 'rejectAllTrackChanges';
    }
  | {
      type: 'replaceAll';
      find: string;
      replace: string;
      caseSensitive?: boolean;
      trackChanges?: boolean;
      author?: string;
    };

export interface ChangeRecord {
  id: string;
  targetId: string;
  targetLabel: string;
  kind: EditOperation['type'];
  before: string;
  after: string;
  trackChanges?: boolean;
  timestamp: string;
}

export interface SaveVerificationReport {
  validZip: boolean;
  validXmlParts: string[];
  xmlErrors: string[];
  totalEntries: number;
  untouchedEntries: number;
  modifiedEntries: string[];
  untouchedSha256Verified: boolean;
  originalBytes: number;
  outputBytes: number;
  byteDelta: number;
}
