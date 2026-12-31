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
  letterSpacingPt?: number;
  superscript?: boolean;
  subscript?: boolean;
}

export interface ParagraphBorders {
  top?: string;
  bottom?: string;
  left?: string;
  right?: string;
}

export interface TrackChangeMeta {
  type: 'ins' | 'del';
  id?: string;
  author?: string;
  date?: string;
}

export type ImageWrapMode = 'inline' | 'square-left' | 'square-right' | 'top-bottom' | 'behind-text' | 'in-front';

export type PageNumberFormat = 'decimal' | 'upperRoman' | 'lowerRoman';

export type ParagraphSegment =
  | {
      kind: 'text';
      text: string;
      format: RunFormat;
      trackChange?: TrackChangeMeta;
      hyperlink?: string;
    }
  | {
      kind: 'field';
      fieldKind: 'page' | 'numpages';
      fallbackText: string;
      format: RunFormat;
    }
  | {
      kind: 'image';
      relId: string;
      mediaPath?: string;
      widthPx?: number;
      heightPx?: number;
      alt?: string;
      wrapMode?: ImageWrapMode;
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
      /** Rich rendered HTML for protected equations (OMML) */
      mathHtml?: string;
      /** Footnote / comment id for hover preview */
      refId?: string;
      /** Preview tooltip text (e.g. footnote body) */
      detail?: string;
    }
  | {
      kind: 'break';
      breakType: 'line' | 'page' | 'tab';
    };

export interface TabStop {
  positionPt: number;
  align: 'left' | 'right' | 'center' | 'decimal' | 'clear';
  leader?: 'dot' | 'hyphen' | 'underscore' | 'heavy' | 'middleDot';
}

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
  indentRightPt?: number;
  tabStops?: TabStop[];
  spaceBeforePt?: number;
  spaceAfterPt?: number;
  lineHeight?: number;
  lineHeightPt?: number;
  lineHeightRule?: 'auto' | 'exact' | 'atLeast';
  borders?: ParagraphBorders;
  pageBreakBefore?: boolean;
  keepNext?: boolean;
  keepLines?: boolean;
  widowControl?: boolean;
  hasSectionBreak?: boolean;
  sectionBreakNextPage?: boolean;
  hasProtectedNodes?: boolean;
  commentIds?: string[];
  bookmarks?: string[];
  segments: ParagraphSegment[];
  plainText: string;
  defaultFormat: RunFormat;
}

export interface TableBorderSpec {
  top?: string;
  bottom?: string;
  left?: string;
  right?: string;
  insideH?: string;
  insideV?: string;
}

export interface TableCellModel {
  id: string;
  colSpan: number;
  rowSpan: number;
  vMergedContinuation: boolean;
  shadingColor?: string;
  borderColor?: string;
  cellBorders?: { top?: string; bottom?: string; left?: string; right?: string };
  widthPt?: number;
  verticalAlign?: 'top' | 'center' | 'bottom';
  paragraphs: ParagraphBlock[];
}

export interface TableRowModel {
  id: string;
  rowIndex: number;
  isHeader: boolean;
  hasVerticalMerge: boolean;
  heightPt?: number;
  heightRule?: 'auto' | 'exact' | 'atLeast';
  cells: TableCellModel[];
}

export interface TableBlock {
  type: 'table';
  id: string;
  partPath: string;
  align?: 'left' | 'center' | 'right';
  widthType?: 'auto' | 'dxa' | 'pct' | 'nil';
  widthValue?: number;
  borderColor?: string;
  borders?: TableBorderSpec;
  colWidthsPt?: number[];
  rows: TableRowModel[];
}

export interface DocxComment {
  id: string;
  author: string;
  date?: string;
  text: string;
  targetParagraphId?: string;
  paraId?: string;
  parentId?: string;
  resolved?: boolean;
}

export interface RevisionItem {
  id: string;
  type: 'ins' | 'del';
  author?: string;
  date?: string;
  text: string;
  targetParagraphId: string;
  partPath: string;
}

export type DocBlock = ParagraphBlock | TableBlock;

export interface HeaderFooterPart {
  partPath: string;
  kind: 'header' | 'footer';
  label: string;
  paragraphs: ParagraphBlock[];
}

export interface ReferenceTargetItem {
  id: string;
  kind: 'heading' | 'figure' | 'table';
  label: string;
  bookmarkName?: string;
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
  columnCount?: number;
  columnSpacePt?: number;
  columnSeparator?: boolean;
  pageNumberFormat?: PageNumberFormat;
  pageNumberStart?: number;
  differentFirstPage?: boolean;
}

export interface SectionLayoutInfo {
  sectionIndex: number;
  startBlockIndex: number;
  endBlockIndex: number;
  pageSetup: PageSetup;
  headerPartPath?: string;
  footerPartPath?: string;
  firstHeaderPartPath?: string;
  firstFooterPartPath?: string;
  evenHeaderPartPath?: string;
  evenFooterPartPath?: string;
  evenAndOddHeaders?: boolean;
  startType?: 'continuous' | 'nextPage' | 'oddPage' | 'evenPage' | 'nextColumn';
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
  indentRightPt?: number;
  tabStops?: TabStop[];
  spaceBeforePt?: number;
  spaceAfterPt?: number;
  lineHeight?: number;
  lineHeightPt?: number;
  lineHeightRule?: 'auto' | 'exact' | 'atLeast';
  borders?: ParagraphBorders;
  tableBorders?: TableBorderSpec;
  keepNext?: boolean;
  keepLines?: boolean;
  widowControl?: boolean;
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
  /** Extension for lossless saves, including older copies with a mislabeled suffix. */
  saveExtension: 'docx' | 'docm';
  pageSetup: PageSetup;
  sections: SectionLayoutInfo[];
  headers: HeaderFooterPart[];
  footers: HeaderFooterPart[];
  blocks: DocBlock[];
  outline: OutlineItem[];
  references: ReferenceTargetItem[];
  hasToc: boolean;
  comments: DocxComment[];
  revisions: RevisionItem[];
  footnotes: Record<string, string>;
  media: Record<string, MediaAsset>;
  compatibility: CompatibilityReport;
  stats: {
    paragraphs: number;
    tables: number;
    words: number;
    characters: number;
  };
}

export interface RichPasteRun {
  text: string;
  format?: Partial<
    Pick<
      RunFormat,
      | 'bold'
      | 'italic'
      | 'underline'
      | 'strike'
      | 'color'
      | 'highlight'
      | 'fontFamily'
      | 'fontSizePt'
      | 'superscript'
      | 'subscript'
    >
  >;
}

export interface RichPasteParagraph {
  align?: 'left' | 'center' | 'right' | 'justify';
  headingLevel?: 0 | 1 | 2 | 3 | 4;
  runs: RichPasteRun[];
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
        indentRightPt?: number;
        spaceBeforePt?: number;
        spaceAfterPt?: number;
        headingLevel?: 0 | 1 | 2 | 3 | 4;
        listType?: 'none' | 'bullet' | 'decimal';
      };
    }
  | {
      type: 'applyPaintedFormat';
      targetId: string;
      range?: { start: number; end: number };
      charFormat: Partial<
        Pick<
          RunFormat,
          | 'bold'
          | 'italic'
          | 'underline'
          | 'strike'
          | 'color'
          | 'highlight'
          | 'fontFamily'
          | 'fontSizePt'
          | 'superscript'
          | 'subscript'
        >
      >;
      paragraphLayout?: {
        align?: 'left' | 'center' | 'right' | 'justify';
        lineHeight?: number;
        indentFirstLinePt?: number;
        indentLeftPt?: number;
        indentRightPt?: number;
        spaceBeforePt?: number;
        spaceAfterPt?: number;
        headingLevel?: 0 | 1 | 2 | 3 | 4;
      };
    }
  | {
      type: 'pasteRichContent';
      targetId: string;
      offset: number;
      endOffset?: number;
      paragraphs: RichPasteParagraph[];
    }
  | {
      type: 'formatMultiParagraphs';
      targetIds: string[];
      ranges?: Record<string, { start: number; end: number }>;
      format?: Partial<
        Pick<
          RunFormat,
          | 'bold'
          | 'italic'
          | 'underline'
          | 'strike'
          | 'color'
          | 'highlight'
          | 'fontFamily'
          | 'fontSizePt'
          | 'superscript'
          | 'subscript'
        >
      > & { clearFormatting?: boolean };
      layout?: {
        align?: 'left' | 'center' | 'right' | 'justify';
        lineHeight?: number;
        indentFirstLinePt?: number;
        indentLeftPt?: number;
        indentRightPt?: number;
        spaceBeforePt?: number;
        spaceAfterPt?: number;
        headingLevel?: 0 | 1 | 2 | 3 | 4;
        listType?: 'none' | 'bullet' | 'decimal';
      };
    }
  | {
      type: 'deleteMultiParagraphRange';
      startId: string;
      startOffset: number;
      endId: string;
      endOffset: number;
      replacementText?: string;
      replacementParagraphs?: RichPasteParagraph[];
    }
  | {
      type: 'updatePageSetup';
      pageSetup: Partial<PageSetup>;
      sectionIndex?: number;
      applyToAllSections?: boolean;
    }
  | {
      type: 'configurePageNumbers';
      enabled: boolean;
      position?: 'bottom-center' | 'bottom-right' | 'bottom-left';
      style?: 'number' | 'page-of-total' | 'zh-page-of-total';
      format?: PageNumberFormat;
      startAt?: number;
      differentFirstPage?: boolean;
      sectionIndex?: number;
    }
  | {
      type: 'insertOrUpdateToc';
      targetId?: string;
      title?: string;
      maxLevel?: 2 | 3 | 4;
      pageHints?: Record<string, number>;
    }
  | {
      type: 'applyHeadingNumbering';
      enabled: boolean;
    }
  | {
      type: 'insertCaption';
      targetId: string;
      kind: 'figure' | 'table';
      title: string;
    }
  | {
      type: 'insertCrossReference';
      targetId: string;
      refTargetId: string;
      displayText?: string;
    }
  | {
      type: 'insertParagraphAfter';
      targetId: string;
      text: string;
    }
  | {
      type: 'splitParagraph';
      targetId: string;
      offset: number;
    }
  | {
      type: 'mergeParagraphWithPrevious';
      targetId: string;
    }
  | {
      type: 'insertPageBreakAfter';
      targetId: string;
    }
  | {
      type: 'insertSectionBreakAfter';
      targetId: string;
      breakType: 'nextPage' | 'continuous';
    }
  | {
      type: 'insertTableAfter';
      targetId: string;
      rows: number;
      cols: number;
    }
  | {
      type: 'insertTableColumn';
      tableId: string;
      afterColIndex: number;
    }
  | {
      type: 'deleteTableColumn';
      tableId: string;
      colIndex: number;
    }
  | {
      type: 'resizeTableColumns';
      tableId: string;
      colWidthsPt: number[];
    }
  | {
      type: 'autoFitTableToPage';
      tableId: string;
    }
  | {
      type: 'mergeTableCells';
      tableId: string;
      rowIndex: number;
      colIndex: number;
      direction: 'right' | 'down';
    }
  | {
      type: 'splitTableCell';
      tableId: string;
      rowIndex: number;
      colIndex: number;
    }
  | {
      type: 'applyTablePreset';
      tableId: string;
      preset: 'grid' | 'three-line' | 'borderless';
    }
  | {
      type: 'setTableCellVerticalAlign';
      tableId: string;
      rowIndex: number;
      colIndex: number;
      vAlign: 'top' | 'center' | 'bottom';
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
      type: 'resizeImage';
      targetId: string;
      relId: string;
      widthPx: number;
      heightPx: number;
    }
  | {
      type: 'setImageWrapMode';
      targetId: string;
      relId: string;
      wrapMode: ImageWrapMode;
    }
  | {
      type: 'deleteImage';
      targetId: string;
      relId: string;
    }
  | {
      type: 'setHyperlink';
      targetId: string;
      url: string;
      linkText?: string;
    }
  | {
      type: 'addComment';
      targetId: string;
      text: string;
      author?: string;
    }
  | {
      type: 'deleteComment';
      commentId: string;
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
      type: 'resolveSingleTrackChange';
      revisionId: string;
      partPath: string;
      action: 'accept' | 'reject';
    }
  | {
      type: 'replyToComment';
      parentCommentId: string;
      text: string;
      author?: string;
    }
  | {
      type: 'setCommentResolved';
      commentId: string;
      resolved: boolean;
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
