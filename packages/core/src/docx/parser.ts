import type {
  CompatibilityReport,
  DocBlock,
  DocxComment,
  DocxDocumentModel,
  FontAuditItem,
  HeaderFooterPart,
  ImageWrapMode,
  MediaAsset,
  OutlineItem,
  ParagraphBlock,
  ParagraphSegment,
  ProtectedFeatureItem,
  ReferenceTargetItem,
  RevisionItem,
  RunFormat,
  SectionLayoutInfo,
  TableBlock,
  TableBorderSpec,
  TableCellModel,
  TableRowModel,
} from '../types.js';
import { renderOmmlToHtml } from './omml.js';
import {
  collectDescendants,
  findChild,
  findChildren,
  getAttr,
  parseXml,
  type XmlElement,
} from '../xml/surgicalXml.js';
import {
  bytesToBase64,
  readZipText,
  type SurgicalZipArchive,
} from '../zip/surgicalZip.js';
import {
  matchWindowsStandardFont,
  mergeRunFormats,
  normalizeHexColor,
  parseBorderCss,
  parseNumberingXml,
  parsePageSetup,
  parseParagraphProperties,
  parseRelationshipsXml,
  parseRunProperties,
  parseStylesXml,
  parseTableBorders,
  resolveStyleChain,
  twipsToPt,
  type NumberingInfo,
  type RelationshipMap,
} from './styles.js';

export interface ParseDocxOptions {
  fileName?: string;
  installedFonts?: string[];
  /** Overridden XML strings (in-memory edited parts). */
  xmlOverrides?: Map<string, string>;
  /** Newly added binary assets (e.g., inserted images). */
  binaryAdditions?: Map<string, Uint8Array>;
}

const MIME_BY_EXT: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  webp: 'image/webp',
  svg: 'image/svg+xml',
  bmp: 'image/bmp',
};

function resolveMediaPath(partPath: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const dir = partPath.includes('/') ? partPath.slice(0, partPath.lastIndexOf('/') + 1) : '';
  const combined = dir + target;
  const parts: string[] = [];
  for (const seg of combined.split('/')) {
    if (!seg || seg === '.') continue;
    if (seg === '..') parts.pop();
    else parts.push(seg);
  }
  return parts.join('/');
}

function getRelsPathForPart(partPath: string): string {
  const slash = partPath.lastIndexOf('/');
  if (slash === -1) return `_rels/${partPath}.rels`;
  return `${partPath.slice(0, slash)}/_rels/${partPath.slice(slash + 1)}.rels`;
}

function extractMathPreview(mathEl: XmlElement): string {
  const texts = collectDescendants(mathEl, (n) => n.localName === 't').map((n) => n.directText);
  const joined = texts.join('').trim();
  return joined ? `公式: ${joined.slice(0, 48)}` : '数学公式 (OMML)';
}

function emuToPx(val: string | undefined): number | undefined {
  if (!val) return undefined;
  const n = Number.parseFloat(val);
  if (!Number.isFinite(n) || n <= 0) return undefined;
  return Math.round(n / 9525);
}

interface ParseContext {
  archive: SurgicalZipArchive;
  binaryAdditions?: Map<string, Uint8Array>;
  docDefaults: ReturnType<typeof parseStylesXml>['docDefaults'];
  styles: ReturnType<typeof parseStylesXml>['styles'];
  numbering: NumberingInfo;
  listCounters: Map<string, number>;
  usedFonts: Set<string>;
  media: Record<string, MediaAsset>;
  footnotes: Record<string, string>;
  commentTargets: Map<string, string>;
  revisions: RevisionItem[];
  protectedCounts: {
    equations: number;
    fields: number;
    drawings: number;
    comments: number;
    footnotes: number;
    contentControls: number;
    images: number;
    trackChanges: number;
  };
}

function ensureMediaAsset(ctx: ParseContext, mediaPath: string): MediaAsset | undefined {
  if (ctx.media[mediaPath]) return ctx.media[mediaPath];
  const raw = ctx.binaryAdditions?.get(mediaPath) ?? ctx.archive.entries.get(mediaPath);
  if (!raw) return undefined;
  const ext = mediaPath.split('.').pop()?.toLowerCase() ?? '';
  const mime = MIME_BY_EXT[ext];
  if (!mime) return undefined;
  // Cap inline base64 preview at 8MB per image to keep renderer snappy
  if (raw.byteLength > 8 * 1024 * 1024) return undefined;
  const asset: MediaAsset = {
    path: mediaPath,
    mimeType: mime,
    dataUrl: `data:${mime};base64,${bytesToBase64(raw)}`,
    byteLength: raw.byteLength,
  };
  ctx.media[mediaPath] = asset;
  return asset;
}

// A Word font table is a catalog, not evidence that a font is used.
// Count the effective script slots of rendered text, including inherited styles.
const eastAsian = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\p{Script=Bopomofo}\u3000-\u303f\uff01-\uffef]/u;
const otherScript = /[^\s\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\p{Script=Bopomofo}\u3000-\u303f\uff01-\uffef]/u;

function recordTextFonts(ctx: ParseContext, fmt: RunFormat, text: string): void {
  if (!text.trim()) return;
  const latin = fmt.fontFamily ?? fmt.eastAsiaFont;
  const cjk = fmt.eastAsiaFont ?? fmt.fontFamily;
  if (latin && otherScript.test(text)) ctx.usedFonts.add(latin);
  if (cjk && eastAsian.test(text)) ctx.usedFonts.add(cjk);
}

function parseRunElement(
  runEl: XmlElement,
  baseFormat: RunFormat,
  rels: RelationshipMap,
  partPath: string,
  ctx: ParseContext,
  trackChange?: { type: 'ins' | 'del'; id?: string; author?: string; date?: string },
  hyperlink?: string,
): { segments: ParagraphSegment[]; plainText: string; hasProtected: boolean } {
  const rPr = findChild(runEl, 'w:rPr');
  const style = rPr && findChild(rPr, 'w:rStyle');
  const inherited = style && resolveStyleChain(getAttr(style, 'val'), ctx.styles);
  const format = mergeRunFormats(baseFormat, inherited?.runFormat, parseRunProperties(rPr));

  const segments: ParagraphSegment[] = [];
  let plainText = '';
  let hasProtected = false;

  for (const child of runEl.children) {
    if (child.name === 'w:t' || child.localName === 't') {
      const text = child.directText;
      if (text.length > 0) {
        segments.push({ kind: 'text', text, format, trackChange, hyperlink });
        if (trackChange?.type !== 'del') {
          plainText += text;
        }
      }
    } else if (child.name === 'w:delText' || child.localName === 'delText') {
      const text = child.directText;
      if (text.length > 0) {
        segments.push({
          kind: 'text',
          text,
          format,
          trackChange: trackChange ?? { type: 'del' },
          hyperlink,
        });
      }
    } else if (child.name === 'w:br') {
      const brType = getAttr(child, 'type');
      if (brType === 'page') {
        segments.push({ kind: 'break', breakType: 'page' });
      } else {
        segments.push({ kind: 'break', breakType: 'line' });
        if (trackChange?.type !== 'del') plainText += '\n';
      }
    } else if (child.name === 'w:tab') {
      segments.push({ kind: 'break', breakType: 'tab' });
      if (trackChange?.type !== 'del') plainText += '\t';
    } else if (child.name === 'w:drawing' || child.name === 'w:pict') {
      hasProtected = true;
      const blip = collectDescendants(child, (n) => n.localName === 'blip')[0];
      const imagedata = !blip ? collectDescendants(child, (n) => n.localName === 'imagedata')[0] : undefined;
      const relId = blip ? getAttr(blip, 'embed') ?? getAttr(blip, 'link') : imagedata ? getAttr(imagedata, 'id') : undefined;
      const extent = collectDescendants(child, (n) => n.localName === 'extent')[0];
      const docPr = collectDescendants(child, (n) => n.localName === 'docPr')[0];

      if (relId && rels.byId.has(relId)) {
        const rel = rels.byId.get(relId)!;
        const mediaPath = resolveMediaPath(partPath, rel.target);
        const asset = ensureMediaAsset(ctx, mediaPath);
        if (asset) {
          ctx.protectedCounts.images++;
          let wrapMode: ImageWrapMode = 'inline';
          const anchor = collectDescendants(child, (n) => n.localName === 'anchor')[0];
          if (anchor) {
            const hasTopBottom = collectDescendants(anchor, (n) => n.localName === 'wrapTopAndBottom').length > 0;
            if (hasTopBottom) {
              wrapMode = 'top-bottom';
            } else {
              const posH = collectDescendants(anchor, (n) => n.localName === 'positionH')[0];
              const alignEl = posH ? collectDescendants(posH, (n) => n.localName === 'align')[0] : undefined;
              const alignVal = alignEl?.directText.trim().toLowerCase();
              wrapMode = alignVal === 'right' ? 'square-right' : 'square-left';
            }
          }
          segments.push({
            kind: 'image',
            relId,
            mediaPath,
            widthPx: emuToPx(extent ? getAttr(extent, 'cx') : undefined),
            heightPx: emuToPx(extent ? getAttr(extent, 'cy') : undefined),
            alt: docPr ? getAttr(docPr, 'descr') ?? getAttr(docPr, 'name') : undefined,
            wrapMode,
          });
          continue;
        }
      }
      ctx.protectedCounts.drawings++;
      segments.push({
        kind: 'protected',
        category: 'drawing',
        label: docPr ? `图形/图表: ${getAttr(docPr, 'name') ?? 'Drawing'}` : '受保护图形/图表',
      });
    } else if (child.name === 'w:footnoteReference' || child.name === 'w:endnoteReference') {
      hasProtected = true;
      ctx.protectedCounts.footnotes++;
      const noteId = getAttr(child, 'id') ?? '';
      const fnText = ctx.footnotes[noteId];
      segments.push({
        kind: 'protected',
        category: 'footnote',
        label: `[${noteId}]`,
        refId: noteId,
        detail: fnText ? `脚注 [${noteId}]：${fnText}` : `脚注 [${noteId}]`,
      });
    } else if (child.name === 'w:commentReference') {
      hasProtected = true;
      ctx.protectedCounts.comments++;
      const cid = getAttr(child, 'id') ?? '';
      segments.push({ kind: 'protected', category: 'comment', label: `批注#${cid}`, refId: cid });
    } else if (child.name === 'w:fldChar') {
      if (getAttr(child, 'fldCharType') === 'begin') {
        hasProtected = true;
        ctx.protectedCounts.fields++;
      }
    } else if (child.name === 'w:object') {
      hasProtected = true;
      ctx.protectedCounts.drawings++;
      segments.push({ kind: 'protected', category: 'other', label: '嵌入对象 (OLE)' });
    }
  }

  return { segments, plainText, hasProtected };
}

function resolveListMarker(
  numId: string | undefined,
  ilvl: string | undefined,
  ctx: ParseContext,
): string | undefined {
  if (!numId || numId === '0') return undefined;
  const levelStr = ilvl ?? '0';
  const levelNum = Math.max(0, Number.parseInt(levelStr, 10) || 0);
  const absId = ctx.numbering.numToAbstract.get(numId);
  const lvlDef = absId ? ctx.numbering.abstractLevels.get(absId)?.get(levelStr) : undefined;
  if (!lvlDef) return '•';
  if (lvlDef.numFmt === 'bullet') {
    return levelStr === '0' ? '•' : levelStr === '1' ? '◦' : '▪';
  }
  const counterKey = `${numId}:${levelNum}`;
  const next = (ctx.listCounters.get(counterKey) ?? 0) + 1;
  ctx.listCounters.set(counterKey, next);
  // Reset deeper sub-levels when a higher level advances (standard Word multi-level numbering)
  for (let deeper = levelNum + 1; deeper <= 8; deeper++) {
    ctx.listCounters.delete(`${numId}:${deeper}`);
  }
  const template = lvlDef.lvlText?.trim();
  if (template && /%\d/.test(template)) {
    return template.replace(/%(\d+)/g, (_, digit) => {
      const refLvl = Math.max(0, Number.parseInt(digit, 10) - 1);
      const val = ctx.listCounters.get(`${numId}:${refLvl}`) ?? (refLvl === levelNum ? next : 1);
      return String(val);
    });
  }
  return `${next}.`;
}

export function parseParagraphElement(
  pEl: XmlElement,
  id: string,
  partPath: string,
  rels: RelationshipMap,
  ctx: ParseContext,
  tableRunFormat?: RunFormat,
): ParagraphBlock {
  const pPrEl = findChild(pEl, 'w:pPr');
  const pProps = parseParagraphProperties(pPrEl);
  const styleDef = resolveStyleChain(pProps.styleId ?? ctx.docDefaults.paragraphStyleId, ctx.styles);
  // Per ECMA-376 §17.3.1.29, <w:pPr><w:rPr> formats the paragraph mark (and empty-paragraph typing)
  // only — existing <w:r> runs inherit docDefaults -> tableStyle -> paragraphStyle, never <w:pPr><w:rPr>.
  const runBaseFormat = mergeRunFormats(ctx.docDefaults.runFormat, tableRunFormat, styleDef?.runFormat);
  const pPrRunFmt = parseRunProperties(pPrEl ? findChild(pPrEl, 'w:rPr') : undefined);
  const defaultFormat = mergeRunFormats(runBaseFormat, pPrRunFmt);

  const segments: ParagraphSegment[] = [];
  let plainText = '';
  let hasProtected = false;
  const pSectPr = pPrEl ? findChild(pPrEl, 'w:sectPr') : undefined;
  const hasSectionBreak = Boolean(pSectPr);
  const sectionTypeEl = pSectPr ? findChild(pSectPr, 'w:type') : undefined;
  const sectionType = sectionTypeEl ? getAttr(sectionTypeEl, 'val')?.toLowerCase() : undefined;
  const sectionBreakNextPage = Boolean(pSectPr && sectionType !== 'continuous');
  const commentIds: string[] = [];
  const bookmarks: string[] = [];
  let fieldState: { phase: 'instr' | 'result'; instr: string; emitted: boolean } | null = null;

  const detectPageFieldKind = (instr: string): 'page' | 'numpages' | null => {
    const m = /^\s*(PAGE|NUMPAGES)\b/i.exec(instr.trim());
    if (!m) return null;
    return m[1].toLowerCase() as 'page' | 'numpages';
  };

  const walkInline = (
    container: XmlElement,
    trackChange?: { type: 'ins' | 'del'; id?: string; author?: string; date?: string },
    hyperlink?: string,
  ) => {
    for (const child of container.children) {
      if (child.name === 'w:pPr') continue;
      if (child.name === 'w:commentRangeStart') {
        const cid = getAttr(child, 'id');
        if (cid) {
          if (!commentIds.includes(cid)) commentIds.push(cid);
          if (!ctx.commentTargets.has(cid)) ctx.commentTargets.set(cid, id);
        }
        continue;
      }
      if (child.name === 'w:bookmarkStart') {
        const bmName = getAttr(child, 'name');
        if (bmName && bmName !== '_GoBack' && !bookmarks.includes(bmName)) {
          bookmarks.push(bmName);
        }
        continue;
      }
      if (child.name === 'w:r') {
        const fldChar = findChild(child, 'w:fldChar');
        const instrEl = findChild(child, 'w:instrText');
        if (fldChar) {
          const fType = getAttr(fldChar, 'fldCharType');
          if (fType === 'begin') {
            hasProtected = true;
            ctx.protectedCounts.fields++;
            fieldState = { phase: 'instr', instr: '', emitted: false };
            continue;
          }
          if (fType === 'separate' && fieldState) {
            fieldState.phase = 'result';
            continue;
          }
          if (fType === 'end' && fieldState) {
            const fk = detectPageFieldKind(fieldState.instr);
            if (fk && !fieldState.emitted) {
              const rFmt = mergeRunFormats(runBaseFormat, parseRunProperties(findChild(child, 'w:rPr')));
              segments.push({ kind: 'field', fieldKind: fk, fallbackText: '1', format: rFmt });
            }
            fieldState = null;
            continue;
          }
        }
        if (instrEl && fieldState && fieldState.phase === 'instr') {
          fieldState.instr += instrEl.directText;
          continue;
        }
        if (fieldState && fieldState.phase === 'result') {
          const fk = detectPageFieldKind(fieldState.instr);
          if (fk) {
            if (!fieldState.emitted) {
              const rFmt = mergeRunFormats(runBaseFormat, parseRunProperties(findChild(child, 'w:rPr')));
              const tEl = findChild(child, 'w:t');
              segments.push({
                kind: 'field',
                fieldKind: fk,
                fallbackText: tEl?.directText || '1',
                format: rFmt,
              });
              fieldState.emitted = true;
            }
            continue;
          }
        }

        const res = parseRunElement(child, runBaseFormat, rels, partPath, ctx, trackChange, hyperlink);
        for (const s of res.segments) {
          if (s.kind === 'protected' && s.category === 'comment' && s.refId) {
            if (!commentIds.includes(s.refId)) commentIds.push(s.refId);
            if (!ctx.commentTargets.has(s.refId)) ctx.commentTargets.set(s.refId, id);
          }
        }
        segments.push(...res.segments);
        plainText += res.plainText;
        if (res.hasProtected) hasProtected = true;
      } else if (child.name === 'w:hyperlink') {
        const relId = getAttr(child, 'id');
        const anchor = getAttr(child, 'anchor');
        const href = relId
          ? rels.byId.get(relId)?.target
          : anchor
            ? `#${anchor}`
            : undefined;
        walkInline(child, trackChange, href ?? '#');
      } else if (child.name === 'w:ins') {
        ctx.protectedCounts.trackChanges++;
        const revId = getAttr(child, 'id');
        const revAuthor = getAttr(child, 'author');
        const revDate = getAttr(child, 'date');
        if (revId) {
          const revText = collectDescendants(child, (n) => n.name === 'w:t')
            .map((t) => t.directText)
            .join('');
          ctx.revisions.push({
            id: revId,
            type: 'ins',
            author: revAuthor,
            date: revDate,
            text: revText,
            targetParagraphId: id,
            partPath,
          });
        }
        walkInline(
          child,
          {
            type: 'ins',
            id: revId,
            author: revAuthor,
            date: revDate,
          },
          hyperlink,
        );
      } else if (child.name === 'w:del') {
        ctx.protectedCounts.trackChanges++;
        const revId = getAttr(child, 'id');
        const revAuthor = getAttr(child, 'author');
        const revDate = getAttr(child, 'date');
        if (revId) {
          const revText = collectDescendants(child, (n) => n.name === 'w:delText' || n.name === 'w:t')
            .map((t) => t.directText)
            .join('');
          ctx.revisions.push({
            id: revId,
            type: 'del',
            author: revAuthor,
            date: revDate,
            text: revText,
            targetParagraphId: id,
            partPath,
          });
        }
        walkInline(
          child,
          {
            type: 'del',
            id: revId,
            author: revAuthor,
            date: revDate,
          },
          hyperlink,
        );
      } else if (child.localName === 'oMath' || child.localName === 'oMathPara') {
        hasProtected = true;
        ctx.protectedCounts.equations++;
        segments.push({
          kind: 'protected',
          category: 'equation',
          label: extractMathPreview(child),
          mathHtml: renderOmmlToHtml(child),
        });
      } else if (child.name === 'w:sdt') {
        hasProtected = true;
        ctx.protectedCounts.contentControls++;
        const content = findChild(child, 'w:sdtContent');
        if (content) walkInline(content, trackChange, hyperlink);
      } else if (child.name === 'w:fldSimple') {
        hasProtected = true;
        ctx.protectedCounts.fields++;
        const fk = detectPageFieldKind(getAttr(child, 'instr') ?? '');
        if (fk) {
          const firstR = findChild(child, 'w:r');
          const rFmt = mergeRunFormats(runBaseFormat, parseRunProperties(firstR ? findChild(firstR, 'w:rPr') : undefined));
          const fallback = collectDescendants(child, (n) => n.name === 'w:t')
            .map((t) => t.directText)
            .join('') || '1';
          segments.push({ kind: 'field', fieldKind: fk, fallbackText: fallback, format: rFmt });
        } else {
          walkInline(child, trackChange, hyperlink);
        }
      } else if (child.name === 'w:smartTag') {
        walkInline(child, trackChange, hyperlink);
      }
    }
  };

  walkInline(pEl);
  for (const seg of segments) {
    if (seg.kind === 'text' && seg.trackChange?.type !== 'del') recordTextFonts(ctx, seg.format, seg.text);
    if (seg.kind === 'field') recordTextFonts(ctx, seg.format, seg.fallbackText);
  }

  const outlineLevel = pProps.outlineLevel ?? styleDef?.outlineLevel;
  const listMarker = resolveListMarker(pProps.numId, pProps.ilvl, ctx);

  const mergedBorders =
    styleDef?.borders || pProps.borders
      ? {
          top: pProps.borders?.top ?? styleDef?.borders?.top,
          bottom: pProps.borders?.bottom ?? styleDef?.borders?.bottom,
          left: pProps.borders?.left ?? styleDef?.borders?.left,
          right: pProps.borders?.right ?? styleDef?.borders?.right,
        }
      : undefined;
  const effectiveLineHeightRule = pProps.lineHeightRule ?? styleDef?.lineHeightRule;
  const effectiveLineHeightPt =
    pProps.lineHeightRule !== undefined
      ? pProps.lineHeightPt
      : pProps.lineHeight !== undefined
        ? undefined
        : styleDef?.lineHeightPt;

  return {
    type: 'paragraph',
    id,
    partPath,
    styleId: pProps.styleId,
    styleName: styleDef?.name,
    outlineLevel,
    listMarker,
    align: pProps.align ?? styleDef?.align,
    indentFirstLinePt: pProps.indentFirstLinePt ?? styleDef?.indentFirstLinePt,
    indentLeftPt: pProps.indentLeftPt ?? styleDef?.indentLeftPt,
    indentRightPt: pProps.indentRightPt ?? styleDef?.indentRightPt,
    spaceBeforePt: pProps.spaceBeforePt ?? styleDef?.spaceBeforePt,
    spaceAfterPt: pProps.spaceAfterPt ?? styleDef?.spaceAfterPt ?? ctx.docDefaults.spaceAfterPt,
    lineHeight: pProps.lineHeight ?? styleDef?.lineHeight ?? ctx.docDefaults.lineHeight ?? 1.45,
    lineHeightPt: effectiveLineHeightPt,
    lineHeightRule: effectiveLineHeightRule,
    borders: mergedBorders,
    pageBreakBefore: pProps.pageBreakBefore,
    keepNext: pProps.keepNext ?? styleDef?.keepNext,
    keepLines: pProps.keepLines ?? styleDef?.keepLines,
    widowControl: pProps.widowControl ?? styleDef?.widowControl,
    hasSectionBreak,
    sectionBreakNextPage: sectionBreakNextPage || undefined,
    hasProtectedNodes: hasProtected,
    commentIds: commentIds.length > 0 ? commentIds : undefined,
    bookmarks: bookmarks.length > 0 ? bookmarks : undefined,
    segments,
    plainText,
    defaultFormat,
  };
}

function parseTableElement(
  tblEl: XmlElement,
  tableId: string,
  partPath: string,
  rels: RelationshipMap,
  ctx: ParseContext,
): TableBlock {
  const tblPr = findChild(tblEl, 'w:tblPr');
  const tblStyleEl = tblPr ? findChild(tblPr, 'w:tblStyle') : undefined;
  const tblStyleDef = resolveStyleChain(tblStyleEl ? getAttr(tblStyleEl, 'val') : undefined, ctx.styles);
  const styleBorders = tblStyleDef?.tableBorders;

  let align: TableBlock['align'];
  let widthType: TableBlock['widthType'];
  let widthValue: number | undefined;
  let tableBorderColor: string | undefined;
  let directBorders: TableBorderSpec | undefined;

  if (tblPr) {
    const jcEl = findChild(tblPr, 'w:jc');
    const jcVal = jcEl ? getAttr(jcEl, 'val')?.toLowerCase() : undefined;
    if (jcVal === 'center' || jcVal === 'right' || jcVal === 'left') align = jcVal;
    else if (jcVal === 'end') align = 'right';
    else if (jcVal === 'start') align = 'left';

    const tblW = findChild(tblPr, 'w:tblW');
    if (tblW) {
      const rawType = getAttr(tblW, 'type')?.toLowerCase();
      if (rawType === 'auto' || rawType === 'dxa' || rawType === 'pct' || rawType === 'nil') {
        widthType = rawType;
      }
      const rawW = Number.parseFloat(getAttr(tblW, 'w') ?? '');
      if (Number.isFinite(rawW) && rawW > 0) widthValue = rawW;
    }

    const bordersEl = findChild(tblPr, 'w:tblBorders');
    if (bordersEl) {
      const top = findChild(bordersEl, 'w:top');
      const insideH = findChild(bordersEl, 'w:insideH');
      tableBorderColor = normalizeHexColor((top ?? insideH) ? getAttr((top ?? insideH)!, 'color') : undefined);
      directBorders = parseTableBorders(bordersEl);
    }
  }

  const borders: TableBorderSpec | undefined =
    styleBorders || directBorders
      ? {
          top: directBorders?.top ?? styleBorders?.top,
          bottom: directBorders?.bottom ?? styleBorders?.bottom,
          left: directBorders?.left ?? styleBorders?.left,
          right: directBorders?.right ?? styleBorders?.right,
          insideH: directBorders?.insideH ?? styleBorders?.insideH,
          insideV: directBorders?.insideV ?? styleBorders?.insideV,
        }
      : undefined;

  const tblGrid = findChild(tblEl, 'w:tblGrid');
  const rawGridCols = tblGrid
    ? findChildren(tblGrid, 'w:gridCol')
        .map((gc) => twipsToPt(getAttr(gc, 'w')))
        .filter((w): w is number => w !== undefined && w > 0)
    : [];
  const colWidthsPt = rawGridCols.length > 0 ? rawGridCols : undefined;

  const trEls = findChildren(tblEl, 'w:tr');
  const rows: TableRowModel[] = [];

  for (let rIdx = 0; rIdx < trEls.length; rIdx++) {
    const tr = trEls[rIdx];
    const trPr = findChild(tr, 'w:trPr');
    const isHeader = Boolean(trPr && findChild(trPr, 'w:tblHeader')) || rIdx === 0;
    const trHeightEl = trPr ? findChild(trPr, 'w:trHeight') : undefined;
    const heightPt = trHeightEl ? twipsToPt(getAttr(trHeightEl, 'val')) : undefined;
    const rawHRule = trHeightEl ? getAttr(trHeightEl, 'hRule')?.toLowerCase() : undefined;
    const heightRule: TableRowModel['heightRule'] =
      rawHRule === 'exact' ? 'exact' : rawHRule === 'atleast' ? 'atLeast' : heightPt ? 'atLeast' : undefined;
    const tcEls = findChildren(tr, 'w:tc');
    const cells: TableCellModel[] = [];
    let hasVerticalMerge = false;

    for (let cIdx = 0; cIdx < tcEls.length; cIdx++) {
      const tc = tcEls[cIdx];
      const tcPr = findChild(tc, 'w:tcPr');
      const gridSpanEl = tcPr ? findChild(tcPr, 'w:gridSpan') : undefined;
      const colSpan = Math.max(1, Number.parseInt(gridSpanEl ? getAttr(gridSpanEl, 'val') ?? '1' : '1', 10) || 1);

      const vMergeEl = tcPr ? findChild(tcPr, 'w:vMerge') : undefined;
      const vMergeVal = vMergeEl ? getAttr(vMergeEl, 'val') : undefined;
      const isVMergeContinue = Boolean(vMergeEl && vMergeVal !== 'restart');
      if (vMergeEl) hasVerticalMerge = true;

      const shdEl = tcPr ? findChild(tcPr, 'w:shd') : undefined;
      const shadingColor = normalizeHexColor(shdEl ? getAttr(shdEl, 'fill') : undefined);

      const tcBordersEl = tcPr ? findChild(tcPr, 'w:tcBorders') : undefined;
      const cellBorders = tcBordersEl
        ? {
            top: parseBorderCss(findChild(tcBordersEl, 'w:top')),
            bottom: parseBorderCss(findChild(tcBordersEl, 'w:bottom')),
            left: parseBorderCss(findChild(tcBordersEl, 'w:left')),
            right: parseBorderCss(findChild(tcBordersEl, 'w:right')),
          }
        : undefined;

      const tcW = tcPr ? findChild(tcPr, 'w:tcW') : undefined;
      const widthPt = tcW && getAttr(tcW, 'type') !== 'pct' ? twipsToPt(getAttr(tcW, 'w')) : undefined;

      const vAlignEl = tcPr ? findChild(tcPr, 'w:vAlign') : undefined;
      const vAlignRaw = vAlignEl ? getAttr(vAlignEl, 'val') : undefined;
      const verticalAlign: TableCellModel['verticalAlign'] =
        vAlignRaw === 'center' || vAlignRaw === 'bottom' ? vAlignRaw : 'top';

      const cellParagraphs: ParagraphBlock[] = [];
      const pEls = findChildren(tc, 'w:p');
      for (let pIdx = 0; pIdx < pEls.length; pIdx++) {
        const pid = `${tableId}:r:${rIdx}:c:${cIdx}:p:${pIdx}`;
        cellParagraphs.push(parseParagraphElement(pEls[pIdx], pid, partPath, rels, ctx, tblStyleDef?.runFormat));
      }

      cells.push({
        id: `${tableId}:r:${rIdx}:c:${cIdx}`,
        colSpan,
        rowSpan: 1,
        vMergedContinuation: isVMergeContinue,
        shadingColor,
        borderColor: tableBorderColor,
        cellBorders,
        widthPt,
        verticalAlign,
        paragraphs: cellParagraphs,
      });
    }

    rows.push({
      id: `${tableId}:r:${rIdx}`,
      rowIndex: rIdx,
      isHeader,
      hasVerticalMerge,
      heightPt,
      heightRule,
      cells,
    });
  }

  // Compute accurate rowSpan for vertically merged cells
  for (let r = 0; r < rows.length; r++) {
    let colCursor = 0;
    for (const cell of rows[r].cells) {
      if (!cell.vMergedContinuation) {
        let span = 1;
        for (let nr = r + 1; nr < rows.length; nr++) {
          let nextCol = 0;
          let matchedContinuation = false;
          for (const nextCell of rows[nr].cells) {
            if (nextCol === colCursor && nextCell.vMergedContinuation) {
              matchedContinuation = true;
              break;
            }
            nextCol += nextCell.colSpan;
          }
          if (matchedContinuation) span++;
          else break;
        }
        cell.rowSpan = span;
      }
      colCursor += cell.colSpan;
    }
  }

  return {
    type: 'table',
    id: tableId,
    partPath,
    align,
    widthType,
    widthValue,
    borderColor: tableBorderColor,
    borders,
    colWidthsPt,
    rows,
  };
}

function getPartXml(archive: SurgicalZipArchive, partPath: string, overrides?: Map<string, string>): string | null {
  if (overrides?.has(partPath)) return overrides.get(partPath)!;
  return readZipText(archive, partPath);
}

// A macro-enabled Word document can have no VBA project. Inspect the main
// document declaration, not content types belonging to embedded documents.
function declaresDocm(contentTypes: string | null): boolean {
  if (!contentTypes) return false;
  const root = parseXml(contentTypes).root;
  if (!root) return false;
  const main = findChildren(root, 'Override').find(part =>
    getAttr(part, 'PartName')?.toLowerCase() === '/word/document.xml');
  return !!main && getAttr(main, 'ContentType')?.toLowerCase() ===
    'application/vnd.ms-word.document.macroenabled.main+xml';
}

function countWordsAndChars(blocks: DocBlock[]): { paragraphs: number; tables: number; words: number; characters: number } {
  let paragraphs = 0;
  let tables = 0;
  let words = 0;
  let characters = 0;

  const countText = (text: string) => {
    const trimmed = text.trim();
    if (!trimmed) return;
    characters += trimmed.replace(/\s+/g, '').length;
    const cjk = (trimmed.match(/[\u4e00-\u9fff\u3400-\u4dbf]/g) ?? []).length;
    const latin = (trimmed.replace(/[\u4e00-\u9fff\u3400-\u4dbf]/g, ' ').match(/[A-Za-z0-9_'-]+/g) ?? []).length;
    words += cjk + latin;
  };

  for (const b of blocks) {
    if (b.type === 'paragraph') {
      paragraphs++;
      countText(b.plainText);
    } else {
      tables++;
      for (const row of b.rows) {
        for (const cell of row.cells) {
          for (const p of cell.paragraphs) {
            paragraphs++;
            countText(p.plainText);
          }
        }
      }
    }
  }

  return { paragraphs, tables, words, characters };
}

export function parseDocxArchive(
  archive: SurgicalZipArchive,
  options: ParseDocxOptions = {},
): DocxDocumentModel {
  const docXml = getPartXml(archive, 'word/document.xml', options.xmlOverrides);
  if (!docXml) {
    throw new Error('Invalid .docx file: missing word/document.xml');
  }

  const parsedDoc = parseXml(docXml);
  if (!parsedDoc.root) {
    throw new Error(`Failed to parse word/document.xml: ${parsedDoc.error ?? 'Unknown XML error'}`);
  }

  const bodyEl = findChild(parsedDoc.root, 'w:body');
  if (!bodyEl) {
    throw new Error('Invalid word/document.xml: missing <w:body>');
  }

  const { docDefaults, styles } = parseStylesXml(getPartXml(archive, 'word/styles.xml', options.xmlOverrides));
  const numbering = parseNumberingXml(getPartXml(archive, 'word/numbering.xml', options.xmlOverrides));
  const mainRels = parseRelationshipsXml(
    getPartXml(archive, 'word/_rels/document.xml.rels', options.xmlOverrides),
  );

  const footnotes: Record<string, string> = {};
  const footnotesXml = getPartXml(archive, 'word/footnotes.xml', options.xmlOverrides);
  if (footnotesXml) {
    const parsedFn = parseXml(footnotesXml);
    if (parsedFn.root) {
      for (const fn of findChildren(parsedFn.root, 'w:footnote')) {
        const id = getAttr(fn, 'id');
        if (!id || id === '-1' || id === '0') continue;
        const txt = collectDescendants(fn, (n) => n.name === 'w:t')
          .map((t) => t.directText)
          .join('')
          .trim();
        if (txt) footnotes[id] = txt;
      }
    }
  }

  const ctx: ParseContext = {
    archive,
    binaryAdditions: options.binaryAdditions,
    docDefaults,
    styles,
    numbering,
    listCounters: new Map(),
    usedFonts: new Set<string>(),
    media: {},
    footnotes,
    commentTargets: new Map(),
    revisions: [],
    protectedCounts: {
      equations: 0,
      fields: 0,
      drawings: 0,
      comments: 0,
      footnotes: 0,
      contentControls: 0,
      images: 0,
      trackChanges: 0,
    },
  };

  const blocks: DocBlock[] = [];
  const outline: OutlineItem[] = [];
  const references: ReferenceTargetItem[] = [];
  let hasToc = false;
  const sections: SectionLayoutInfo[] = [];
  let sectionStartBlock = 0;
  let pCounter = 0;
  let tCounter = 0;
  let prevHeaderPartPath: string | undefined;
  let prevFooterPartPath: string | undefined;

  const resolveSectionHf = (
    sp: XmlElement | undefined,
  ): { headerPartPath?: string; footerPartPath?: string } => {
    if (!sp) return { headerPartPath: prevHeaderPartPath, footerPartPath: prevFooterPartPath };
    const pickRef = (tagName: string): string | undefined => {
      const refs = findChildren(sp, tagName);
      if (refs.length === 0) return undefined;
      const chosen = refs.find((r) => (getAttr(r, 'type') ?? 'default').toLowerCase() === 'default') ?? refs[0];
      const rid = getAttr(chosen, 'id');
      const target = rid ? mainRels.byId.get(rid)?.target : undefined;
      return target ? resolveMediaPath('word/document.xml', target) : undefined;
    };
    const nextHdr = pickRef('w:headerReference') ?? prevHeaderPartPath;
    const nextFtr = pickRef('w:footerReference') ?? prevFooterPartPath;
    prevHeaderPartPath = nextHdr;
    prevFooterPartPath = nextFtr;
    return { headerPartPath: nextHdr, footerPartPath: nextFtr };
  };

  const walkBodyChildren = (container: XmlElement) => {
    for (const child of container.children) {
      if (child.name === 'w:p') {
        const pid = `body:p:${pCounter++}`;
        const pBlock = parseParagraphElement(child, pid, 'word/document.xml', mainRels, ctx);
        blocks.push(pBlock);
        const trimmed = pBlock.plainText.trim();
        if (pBlock.outlineLevel !== undefined && trimmed) {
          const numberedText = pBlock.listMarker ? `${pBlock.listMarker} ${trimmed}` : trimmed;
          outline.push({
            id: pBlock.id,
            level: pBlock.outlineLevel + 1,
            text: numberedText,
          });
          references.push({
            id: pBlock.id,
            kind: 'heading',
            label: numberedText,
            bookmarkName: pBlock.bookmarks?.[0],
          });
        } else if (trimmed && /^(图|Figure)\s*\d+/i.test(trimmed)) {
          references.push({
            id: pBlock.id,
            kind: 'figure',
            label: trimmed,
            bookmarkName: pBlock.bookmarks?.[0],
          });
        } else if (trimmed && /^(表|Table)\s*\d+/i.test(trimmed)) {
          references.push({
            id: pBlock.id,
            kind: 'table',
            label: trimmed,
            bookmarkName: pBlock.bookmarks?.[0],
          });
        }
        const pPrEl = findChild(child, 'w:pPr');
        const pSectPr = pPrEl ? findChild(pPrEl, 'w:sectPr') : undefined;
        if (pSectPr) {
          const { headerPartPath, footerPartPath } = resolveSectionHf(pSectPr);
          sections.push({
            sectionIndex: sections.length,
            startBlockIndex: sectionStartBlock,
            endBlockIndex: blocks.length - 1,
            pageSetup: parsePageSetup(pSectPr),
            headerPartPath,
            footerPartPath,
          });
          sectionStartBlock = blocks.length;
        }
      } else if (child.name === 'w:tbl') {
        const tid = `body:t:${tCounter++}`;
        blocks.push(parseTableElement(child, tid, 'word/document.xml', mainRels, ctx));
      } else if (child.name === 'w:sdt') {
        ctx.protectedCounts.contentControls++;
        const sdtPr = findChild(child, 'w:sdtPr');
        const gallery = sdtPr ? collectDescendants(sdtPr, (n) => n.name === 'w:docPartGallery')[0] : undefined;
        if (gallery && /table of contents/i.test(getAttr(gallery, 'val') ?? '')) {
          hasToc = true;
        }
        const sdtContent = findChild(child, 'w:sdtContent');
        if (sdtContent) walkBodyChildren(sdtContent);
      }
    }
  };

  walkBodyChildren(bodyEl);

  const sectPr = findChild(bodyEl, 'w:sectPr');
  const pageSetup = parsePageSetup(sectPr);
  const finalHf = resolveSectionHf(sectPr);
  sections.push({
    sectionIndex: sections.length,
    startBlockIndex: Math.min(sectionStartBlock, Math.max(0, blocks.length - 1)),
    endBlockIndex: Math.max(sectionStartBlock, blocks.length - 1),
    pageSetup,
    headerPartPath: finalHf.headerPartPath,
    footerPartPath: finalHf.footerPartPath,
  });

  // Parse headers and footers (including parts newly added via xmlOverrides)
  const headers: HeaderFooterPart[] = [];
  const footers: HeaderFooterPart[] = [];
  const allCandidatePaths = [
    ...new Set([...archive.originalOrder, ...(options.xmlOverrides?.keys() ?? [])]),
  ];

  for (const path of allCandidatePaths) {
    const isHeader = /^word\/header\d*\.xml$/i.test(path);
    const isFooter = /^word\/footer\d*\.xml$/i.test(path);
    if (!isHeader && !isFooter) continue;
    const hfXml = getPartXml(archive, path, options.xmlOverrides);
    if (!hfXml) continue;
    const parsedHf = parseXml(hfXml);
    if (!parsedHf.root) continue;
    const hfRels = parseRelationshipsXml(getPartXml(archive, getRelsPathForPart(path), options.xmlOverrides));
    const hfParas: ParagraphBlock[] = [];
    const pEls = findChildren(parsedHf.root, 'w:p');
    const shortName = path.replace(/^word\//, '');
    for (let i = 0; i < pEls.length; i++) {
      const pid = `${isHeader ? 'hdr' : 'ftr'}:${shortName}:p:${i}`;
      hfParas.push(parseParagraphElement(pEls[i], pid, path, hfRels, ctx));
    }
    const nonEmpty = hfParas.some(
      (p) => p.plainText.trim().length > 0 || p.segments.some((s) => s.kind === 'field'),
    );
    if (nonEmpty) {
      const item: HeaderFooterPart = {
        partPath: path,
        kind: isHeader ? 'header' : 'footer',
        label: isHeader ? `页眉 (${shortName})` : `页脚 (${shortName})`,
        paragraphs: hfParas,
      };
      if (isHeader) headers.push(item);
      else footers.push(item);
    }
  }

  // Build Windows compatibility audit
  const fontKey = (name: string) => (matchWindowsStandardFont(name)?.canonical ?? name).toLowerCase();
  const installedSet = options.installedFonts ? new Set(options.installedFonts.map(fontKey)) : null;

  const fonts: FontAuditItem[] = [];
  const missingWindowsFonts: string[] = [];
  const seenFontKeys = new Set<string>();

  for (const rawName of ctx.usedFonts) {
    const trimmed = rawName.trim();
    const key = fontKey(trimmed);
    if (!trimmed || seenFontKeys.has(key)) continue;
    seenFontKeys.add(key);
    const winMatch = matchWindowsStandardFont(trimmed);
    const installed = installedSet ? installedSet.has(key) : null;

    if (winMatch && installed === false && !missingWindowsFonts.includes(trimmed)) {
      missingWindowsFonts.push(trimmed);
    }

    fonts.push({
      name: trimmed,
      isWindowsStandard: Boolean(winMatch),
      installedOnSystem: installed,
      fallbackSuggestion: winMatch?.fallback,
    });
  }

  // Sort Windows missing fonts first for high visibility
  fonts.sort((a, b) => {
    const score = (x: FontAuditItem) =>
      x.isWindowsStandard && x.installedOnSystem === false ? 0 : x.isWindowsStandard ? 1 : 2;
    return score(a) - score(b) || a.name.localeCompare(b.name);
  });

  const entryPaths = [...new Set([
    ...archive.originalOrder, ...(options.xmlOverrides?.keys() ?? []), ...(options.binaryAdditions?.keys() ?? []),
  ])];
  const chartCount = entryPaths.filter((p) => /^word\/charts\/chart\d+\.xml$/i.test(p)).length;
  const smartArtCount = entryPaths.filter((p) => /^word\/diagrams\//i.test(p)).length;
  const hasMacros = entryPaths.some((p) => /(?:^|\/)vbaProject\.bin$/i.test(p));
  const useDocm = hasMacros || /\.docm$/i.test(options.fileName ?? '')
    || declaresDocm(getPartXml(archive, '[Content_Types].xml', options.xmlOverrides));
  const hasStyles = archive.entries.has('word/styles.xml');
  const hasTheme = entryPaths.some((p) => /^word\/theme\//i.test(p));
  const hasNumbering = entryPaths.includes('word/numbering.xml');

  const protectedFeatures: ProtectedFeatureItem[] = [];
  if (hasStyles) protectedFeatures.push({ key: 'styles', label: '原版样式表 (styles.xml)', count: 1, status: 'preserved' });
  if (hasTheme) protectedFeatures.push({ key: 'theme', label: '主题与配色方案', count: 1, status: 'preserved' });
  if (hasNumbering) protectedFeatures.push({ key: 'numbering', label: '自动编号与多级列表', count: 1, status: 'preserved' });
  if (headers.length + footers.length > 0) {
    protectedFeatures.push({
      key: 'headersFooters',
      label: '页眉与页脚',
      count: headers.length + footers.length,
      status: 'preserved',
    });
  }
  if (ctx.protectedCounts.images > 0) {
    protectedFeatures.push({ key: 'images', label: '内嵌图片资源', count: ctx.protectedCounts.images, status: 'preserved' });
  }
  if (ctx.protectedCounts.equations > 0) {
    protectedFeatures.push({ key: 'equations', label: '微软数学公式 (OMML)', count: ctx.protectedCounts.equations, status: 'preserved' });
  }
  if (chartCount > 0) {
    protectedFeatures.push({ key: 'charts', label: 'Office 原生图表', count: chartCount, status: 'preserved' });
  }
  if (smartArtCount > 0) {
    protectedFeatures.push({ key: 'smartArt', label: 'SmartArt 图形', count: smartArtCount, status: 'preserved' });
  }
  if (ctx.protectedCounts.drawings > 0) {
    protectedFeatures.push({ key: 'drawings', label: '矢量图形/文本框', count: ctx.protectedCounts.drawings, status: 'preserved' });
  }
  if (ctx.protectedCounts.fields > 0) {
    protectedFeatures.push({ key: 'fields', label: 'Word 域代码/目录/页码', count: ctx.protectedCounts.fields, status: 'preserved' });
  }
  if (ctx.protectedCounts.footnotes > 0) {
    protectedFeatures.push({ key: 'footnotes', label: '脚注与尾注', count: ctx.protectedCounts.footnotes, status: 'preserved' });
  }
  if (ctx.protectedCounts.comments > 0) {
    protectedFeatures.push({ key: 'comments', label: '原文档批注', count: ctx.protectedCounts.comments, status: 'preserved' });
  }
  if (hasMacros) {
    protectedFeatures.push({ key: 'macros', label: 'VBA 宏 (vbaProject.bin)', count: 1, status: 'preserved' });
  }

  const compatibility: CompatibilityReport = {
    totalZipEntries: entryPaths.length,
    fonts,
    missingWindowsFonts,
    protectedFeatures,
    hasTrackChanges: ctx.protectedCounts.trackChanges > 0,
    hasMacros,
    summary: '未编辑的样式、页眉页脚和公式等组件会原样保留。',
  };

  // Parse native Word comments (word/comments.xml + word/commentsExtended.xml for replies & resolved status)
  const comments: DocxComment[] = [];
  const commentsXml = getPartXml(archive, 'word/comments.xml', options.xmlOverrides);
  const commentsExXml = getPartXml(archive, 'word/commentsExtended.xml', options.xmlOverrides);
  const exByParaId = new Map<string, { parentParaId?: string; done: boolean }>();
  if (commentsExXml) {
    const parsedEx = parseXml(commentsExXml);
    if (parsedEx.root) {
      for (const ex of findChildren(parsedEx.root, 'w15:commentEx')) {
        const paraId = getAttr(ex, 'paraId');
        if (!paraId) continue;
        const parentParaId = getAttr(ex, 'paraIdParent');
        const doneRaw = getAttr(ex, 'done');
        exByParaId.set(paraId, {
          parentParaId,
          done: doneRaw === '1' || doneRaw?.toLowerCase() === 'true',
        });
      }
    }
  }

  if (commentsXml) {
    const parsedComments = parseXml(commentsXml);
    if (parsedComments.root) {
      const idByParaId = new Map<string, string>();
      const rawList: Array<{ comment: DocxComment; paraId?: string }> = [];
      for (const cEl of findChildren(parsedComments.root, 'w:comment')) {
        const id = getAttr(cEl, 'id');
        if (!id) continue;
        const author = getAttr(cEl, 'author') ?? '未知作者';
        const date = getAttr(cEl, 'date');
        const text = collectDescendants(cEl, (n) => n.name === 'w:t')
          .map((t) => t.directText)
          .join('')
          .trim();
        const cParas = findChildren(cEl, 'w:p');
        const lastP = cParas[cParas.length - 1];
        const paraId = lastP ? getAttr(lastP, 'paraId') : undefined;
        if (paraId) idByParaId.set(paraId, id);
        rawList.push({
          paraId,
          comment: {
            id,
            author,
            date,
            text,
            targetParagraphId: ctx.commentTargets.get(id),
            paraId,
          },
        });
      }
      for (const item of rawList) {
        if (item.paraId && exByParaId.has(item.paraId)) {
          const ex = exByParaId.get(item.paraId)!;
          if (ex.parentParaId && idByParaId.has(ex.parentParaId)) {
            item.comment.parentId = idByParaId.get(ex.parentParaId);
          }
          if (ex.done) item.comment.resolved = true;
        }
        comments.push(item.comment);
      }
    }
  }

  return {
    fileName: options.fileName ?? 'Untitled.docx',
    saveExtension: useDocm ? 'docm' : 'docx',
    pageSetup,
    sections,
    headers,
    footers,
    blocks,
    outline,
    references,
    hasToc,
    comments,
    revisions: ctx.revisions,
    footnotes,
    media: ctx.media,
    compatibility,
    stats: countWordsAndChars(blocks),
  };
}
