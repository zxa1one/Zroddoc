import type {
  ChangeRecord,
  DocxDocumentModel,
  EditOperation,
  PageSetup,
  ParagraphBlock,
  SaveVerificationReport,
} from '../types.js';
import { sha256Hex } from '../utils/sha256.js';
import {
  applyXmlPatches,
  collectDescendants,
  findChild,
  escapeXmlAttr,
  findChildren,
  getAttr,
  parseXml,
  validateXmlWellFormed,
  type XmlPatch,
} from '../xml/surgicalXml.js';
import {
  encodeXmlPart,
  openSurgicalZip,
  readZipText,
  writeSurgicalZip,
  type SurgicalZipArchive,
} from '../zip/surgicalZip.js';
import { appendChildXml, orderedProperties } from './propertyOrder.js';
import { paragraphStyleIds } from './styles.js';
import { textWidthPt } from './sections.js';
import { getRelsPathForPart, parseDocxArchive } from './parser.js';
import {
  buildRunContentWithLineBreaks,
  findNextRevisionId,
  patchApplyTablePreset,
  patchAttachCommentToParagraph,
  patchCloneTableRow,
  patchDeleteImage,
  patchDeleteMultiParagraphRange,
  patchDeleteParagraph,
  patchDeleteTableColumn,
  patchDeleteTableRow,
  patchFooterReference,
  type FooterVariant,
  patchEnsureParagraphBookmark,
  patchFooterPageNumbers,
  patchInsertCaptionAfter,
  patchInsertCrossReferenceInParagraph,
  patchInsertHyperlinkInParagraph,
  patchInsertImageAfter,
  patchInsertOrUpdateToc,
  patchInsertPageBreakAfter,
  patchInsertParagraphAfter,
  patchInsertSectionBreakAfter,
  patchInsertTableAfter,
  patchInsertTableColumn,
  patchMergeParagraphWithPrevious,
  patchMergeTableCells,
  patchPageSetup,
  patchParagraphFormat,
  patchParagraphLayout,
  patchParagraphNumPr,
  patchParagraphText,
  patchPasteRichContent,
  patchRemoveCommentAnchors,
  patchResizeImage,
  patchResizeTableColumns,
  patchResolveAllTrackChanges,
  patchResolveSingleTrackChange,
  patchSetImageWrapMode,
  patchSetTableCellShading,
  patchSetTableCellVerticalAlign,
  patchSplitParagraph,
  patchSplitTableCell,
  resolveTargetElement,
  resolveTargets,
} from './patcher.js';

interface HistorySnapshot {
  xmlOverrides: Map<string, string>;
  binaryAdditions: Map<string, Uint8Array>;
  changes: ChangeRecord[];
}

export interface SessionOptions {
  fileName?: string;
  installedFonts?: string[];
  author?: string;
}

function cloneMap(map: Map<string, string>): Map<string, string> {
  return new Map(map.entries());
}

// Binary additions are immutable, so snapshots can share the same byte arrays.
function sameParts<T>(a: Map<string, T>, b: Map<string, T>): boolean {
  if (a.size !== b.size) return false;
  for (const [name, value] of a) if (b.get(name) !== value) return false;
  return true;
}

function sharedPrefix(a: ChangeRecord[], b: ChangeRecord[]): number {
  let i = 0;
  while (i < a.length && a[i] === b[i]) i++;
  return i;
}

export class IntactDocxSession {
  private readonly archive: SurgicalZipArchive;
  private fileName: string;
  private installedFonts?: string[];
  private readonly defaultAuthor: string;

  private xmlOverrides = new Map<string, string>();
  private binaryAdditions = new Map<string, Uint8Array>();
  private changes: ChangeRecord[] = [];
  private saved = this.snapshot();
  private savedByteLength: number;
  private undoStack: HistorySnapshot[] = [];
  private redoStack: HistorySnapshot[] = [];
  private cachedDoc: DocxDocumentModel | null = null;
  private cachedStyleIds?: string[];
  private get styleIds() {
    return this.cachedStyleIds ??= paragraphStyleIds(this.getCurrentXml('word/styles.xml'));
  }

  private changeSeq = 1;
  private assetSeq = 1;

  private constructor(archive: SurgicalZipArchive, options: SessionOptions) {
    this.archive = archive;
    this.savedByteLength = archive.originalByteLength;
    this.fileName = options.fileName ?? 'Untitled.docx';
    this.installedFonts = options.installedFonts;
    this.defaultAuthor = options.author ?? 'IntactOffice';
  }

  static fromBuffer(bytes: Uint8Array, options: SessionOptions = {}): IntactDocxSession {
    const archive = openSurgicalZip(bytes);
    const session = new IntactDocxSession(archive, options);
    // Validate document structure upfront
    session.getDocument();
    return session;
  }

  /** Refresh the preview audit without changing the document or its undo history. */
  setInstalledFonts(fonts: string[]): void {
    this.installedFonts = fonts;
    this.cachedDoc = null;
  }

  getDocument(): DocxDocumentModel {
    if (!this.cachedDoc) {
      this.cachedDoc = parseDocxArchive(this.archive, {
        fileName: this.fileName,
        installedFonts: this.installedFonts,
        xmlOverrides: this.xmlOverrides,
        binaryAdditions: this.binaryAdditions,
      });
    }
    return this.cachedDoc;
  }

  /** Advance the save point only after a verified export has reached disk. */
  markSaved(fileName: string, byteLength: number): void {
    // Drop change records that can no longer be reached by undo or redo.
    const history = [...this.undoStack, ...this.redoStack];
    const common = history.reduce((n, item) =>
      Math.min(n, sharedPrefix(this.changes, item.changes)), this.changes.length);
    if (common) {
      this.changes = this.changes.slice(common);
      for (const item of history) item.changes = item.changes.slice(common);
    }
    this.saved = this.snapshot();
    this.savedByteLength = byteLength;
    this.fileName = fileName;
    this.cachedDoc = null;
  }

  getChanges(): ChangeRecord[] {
    if (!this.isDirty()) return [];
    // Undo may cross the save point and a new edit may then fork the history.
    const shared = sharedPrefix(this.saved.changes, this.changes);
    const undone = this.saved.changes.slice(shared).reverse().map(change => ({
      ...change,
      targetLabel: `撤销 · ${change.targetLabel}`,
      before: change.after,
      after: change.before,
    }));
    return [...undone, ...this.changes.slice(shared)];
  }

  isDirty(): boolean {
    return !sameParts(this.xmlOverrides, this.saved.xmlOverrides)
      || !sameParts(this.binaryAdditions, this.saved.binaryAdditions);
  }

  canUndo(): boolean {
    return this.undoStack.length > 0;
  }

  canRedo(): boolean {
    return this.redoStack.length > 0;
  }

  private getCurrentXml = (partPath: string): string | null => {
    if (this.xmlOverrides.has(partPath)) return this.xmlOverrides.get(partPath)!;
    return readZipText(this.archive, partPath);
  };

  private snapshot(): HistorySnapshot {
    return {
      xmlOverrides: cloneMap(this.xmlOverrides),
      binaryAdditions: new Map(this.binaryAdditions),
      changes: [...this.changes],
    };
  }

  private restore(snap: HistorySnapshot): void {
    this.xmlOverrides = cloneMap(snap.xmlOverrides);
    this.binaryAdditions = new Map(snap.binaryAdditions);
    this.changes = [...snap.changes];
    this.cachedDoc = null;
  }

  private pushUndoSnapshot(previous = this.snapshot()): void {
    this.undoStack.push(previous);
    if (this.undoStack.length > 100) this.undoStack.shift();
    this.redoStack = [];
  }

  undo(): boolean {
    const snap = this.undoStack.pop();
    if (!snap) return false;
    this.redoStack.push(this.snapshot());
    this.restore(snap);
    return true;
  }

  redo(): boolean {
    const snap = this.redoStack.pop();
    if (!snap) return false;
    this.undoStack.push(this.snapshot());
    this.restore(snap);
    return true;
  }

  resetAllChanges(): void {
    if (!this.isDirty()) return;
    this.pushUndoSnapshot();
    this.restore(this.saved);
  }

  private ensureContentTypeDefault(ext: string, contentType: string): void {
    const ctXml = this.getCurrentXml('[Content_Types].xml');
    if (!ctXml) return;
    const parsed = parseXml(ctXml);
    if (!parsed.root) return;
    const exists = findChildren(parsed.root, 'Default').some(
      (d) => (getAttr(d, 'Extension') ?? '').toLowerCase() === ext.toLowerCase(),
    );
    if (exists) return;
    const insertTag = `<Default Extension="${escapeXmlAttr(ext)}" ContentType="${escapeXmlAttr(contentType)}"/>`;
    const nextCt = appendChildXml(ctXml, parsed.root, insertTag);
    this.xmlOverrides.set('[Content_Types].xml', nextCt);
  }

  private ensureContentTypeOverride(partName: string, contentType: string): void {
    const ctXml = this.getCurrentXml('[Content_Types].xml');
    if (!ctXml) return;
    const parsed = parseXml(ctXml);
    if (!parsed.root) return;
    const exists = findChildren(parsed.root, 'Override').some(
      (o) => (getAttr(o, 'PartName') ?? '').toLowerCase() === partName.toLowerCase(),
    );
    if (exists) return;
    const insertTag = `<Override PartName="${escapeXmlAttr(partName)}" ContentType="${escapeXmlAttr(contentType)}"/>`;
    const nextCt = appendChildXml(ctXml, parsed.root, insertTag);
    this.xmlOverrides.set('[Content_Types].xml', nextCt);
  }

  private ensureRelationship(typeUri: string, target: string, targetMode?: 'External', partPath = 'word/document.xml'): string {
    const relsPath = getRelsPathForPart(partPath);
    let relsXml =
      this.getCurrentXml(relsPath) ??
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`;
    const parsed = parseXml(relsXml);
    if (!parsed.root) throw new Error(`Invalid ${relsPath}`);

    const rels = findChildren(parsed.root, 'Relationship');
    const existing = rels.find(
      (r) =>
        getAttr(r, 'Type') === typeUri &&
        getAttr(r, 'Target') === target &&
        (getAttr(r, 'TargetMode') ?? undefined) === targetMode,
    );
    if (existing) return getAttr(existing, 'Id')!;

    const usedIds = new Set(rels.map((r) => getAttr(r, 'Id') ?? ''));
    let num = rels.length + 100;
    while (usedIds.has(`rId${num}`)) num++;
    const newId = `rId${num}`;

    const modeAttr = targetMode ? ` TargetMode="${targetMode}"` : '';
    const relTag = `<Relationship Id="${newId}" Type="${escapeXmlAttr(typeUri)}" Target="${escapeXmlAttr(target)}"${modeAttr}/>`;
    relsXml = appendChildXml(relsXml, parsed.root, relTag);
    this.xmlOverrides.set(relsPath, relsXml);
    return newId;
  }

  private generateParaId(seed: number): string {
    const existing = this.getCurrentXml('word/comments.xml') ?? '';
    const used = new Set([...existing.matchAll(/\bparaId\s*=\s*["']([A-F0-9]+)["']/gi)].map(m => parseInt(m[1], 16)));
    let id = (Math.imul(seed, 2654435761) & 0x7fffffff) || 1;
    while (used.has(id)) id = (id + 1) & 0x7fffffff || 1;
    return id.toString(16).toUpperCase().padStart(8, '0');
  }

  private ensureCommentParaId(commentId: string): { paraId: string; commentsXml: string } {
    const commentsPath = 'word/comments.xml';
    let commentsXml = this.getCurrentXml(commentsPath);
    if (!commentsXml) throw new Error('word/comments.xml 不存在');
    const parsed = parseXml(commentsXml);
    if (!parsed.root) throw new Error('Invalid word/comments.xml');

    const cEl = findChildren(parsed.root, 'w:comment').find((c) => getAttr(c, 'id') === commentId);
    if (!cEl) throw new Error(`找不到批注 #${commentId}`);
    const paras = findChildren(cEl, 'w:p');
    const targetP = paras[paras.length - 1];
    const existingParaId = targetP ? getAttr(targetP, 'paraId') : undefined;
    if (existingParaId) return { paraId: existingParaId, commentsXml };

    const paraId = this.generateParaId(Number.parseInt(commentId, 10) + this.changeSeq + 9100);
    const patches: XmlPatch[] = [];
    if (!parsed.root.attrs['xmlns:w14']) {
      const insertNsPos = parsed.root.openTagEnd - (parsed.root.selfClosing ? 2 : 1);
      patches.push({
        start: insertNsPos,
        end: insertNsPos,
        replacement: ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"',
      });
    }
    if (targetP) {
      const pos = targetP.openTagEnd - (targetP.selfClosing ? 2 : 1);
      patches.push({ start: pos, end: pos, replacement: ` w14:paraId="${paraId}"` });
    } else {
      const content = `<w:p w14:paraId="${paraId}"/>`;
      patches.push(cEl.selfClosing
        ? { start: cEl.openTagEnd - 2, end: cEl.end, replacement: '>' + content + '</w:comment>' }
        : { start: cEl.closeTagStart, end: cEl.closeTagStart, replacement: content });
    }
    commentsXml = applyXmlPatches(commentsXml, patches);
    this.xmlOverrides.set(commentsPath, commentsXml);
    return { paraId, commentsXml };
  }

  private upsertCommentExtended(paraId: string, opts: { parentParaId?: string; done?: boolean }): void {
    const exPath = 'word/commentsExtended.xml';
    let exXml = this.getCurrentXml(exPath);
    if (!exXml) {
      exXml =
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"></w15:commentsEx>`;
      this.ensureContentTypeOverride(
        '/word/commentsExtended.xml',
        'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml',
      );
      this.ensureRelationship(
        'http://schemas.microsoft.com/office/2011/relationships/commentsExtended',
        'commentsExtended.xml',
      );
    }

    const parsed = parseXml(exXml);
    if (!parsed.root) throw new Error('Invalid word/commentsExtended.xml');
    const existing = findChildren(parsed.root, 'w15:commentEx').find((e) => getAttr(e, 'paraId') === paraId);

    const parentAttr =
      opts.parentParaId !== undefined
        ? opts.parentParaId
        : existing
          ? getAttr(existing, 'paraIdParent')
          : undefined;
    const doneVal =
      opts.done !== undefined
        ? opts.done
          ? '1'
          : '0'
        : existing
          ? (getAttr(existing, 'done') ?? '0')
          : '0';

    const tag =
      `<w15:commentEx w15:paraId="${escapeXmlAttr(paraId)}"` +
      (parentAttr ? ` w15:paraIdParent="${escapeXmlAttr(parentAttr)}"` : '') +
      ` w15:done="${doneVal}"/>`;

    let nextEx: string;
    if (existing) {
      nextEx = applyXmlPatches(exXml, [{ start: existing.start, end: existing.end, replacement: tag }]);
    } else {
      nextEx = appendChildXml(exXml, parsed.root, tag);
    }
    this.xmlOverrides.set(exPath, nextEx);
  }

  private appendWordComment(text: string, author: string, parentParaId?: string): { commentId: string; paraId: string } {
    const commentsPath = 'word/comments.xml';
    let commentsXml = this.getCurrentXml(commentsPath);
    const dateIso = new Date().toISOString().replace(/\.\d{3}Z$/, 'Z');
    let nextId = 1;

    if (!commentsXml) {
      commentsXml =
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"></w:comments>`;
      this.ensureContentTypeOverride(
        '/word/comments.xml',
        'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml',
      );
      this.ensureRelationship(
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments',
        'comments.xml',
      );
    } else {
      const parsed = parseXml(commentsXml);
      if (parsed.root) {
        for (const c of findChildren(parsed.root, 'w:comment')) {
          const id = Number.parseInt(getAttr(c, 'id') ?? '0', 10);
          if (Number.isFinite(id) && id >= nextId) nextId = id + 1;
        }
      }
    }

    const parsed = parseXml(commentsXml);
    if (!parsed.root) throw new Error('Invalid word/comments.xml');
    const commentId = String(nextId);
    const paraId = this.generateParaId(nextId + this.changeSeq + 4200);
    const patches: XmlPatch[] = [];
    if (!parsed.root.attrs['xmlns:w14']) {
      const nsPos = parsed.root.openTagEnd - (parsed.root.selfClosing ? 2 : 1);
      patches.push({
        start: nsPos,
        end: nsPos,
        replacement: ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"',
      });
    }
    const commentNode =
      `<w:comment w:id="${commentId}" w:author="${escapeXmlAttr(author)}" w:date="${escapeXmlAttr(dateIso)}">` +
      `<w:p w14:paraId="${paraId}"><w:r>${buildRunContentWithLineBreaks(text, 'w:t')}</w:r></w:p></w:comment>`;

    const withNs = applyXmlPatches(commentsXml, patches);
    const nextCommentsXml = appendChildXml(withNs, parseXml(withNs).root!, commentNode);
    this.xmlOverrides.set(commentsPath, nextCommentsXml);
    if (parentParaId) {
      this.upsertCommentExtended(paraId, { parentParaId, done: false });
    }
    return { commentId, paraId };
  }

  /**
   * Ensures a valid OOXML bullet or decimal numbering definition exists in
   * word/numbering.xml without altering any pre-existing numbering definitions.
   */
  private ensureListNumId(kind: 'bullet' | 'decimal' | 'heading'): string {
    const numPath = 'word/numbering.xml';
    let numXml = this.getCurrentXml(numPath);
    if (!numXml) {
      numXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>';
      this.ensureContentTypeOverride('/word/numbering.xml',
        'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml');
      this.ensureRelationship('http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering', 'numbering.xml');
    }
    const root = parseXml(numXml).root;
    if (!root) throw new Error('Invalid word/numbering.xml');
    const abstracts = findChildren(root, 'w:abstractNum');
    const nums = findChildren(root, 'w:num');
    const isHeading = kind === 'heading';
    const format = kind === 'bullet' ? 'bullet' : 'decimal';
    const patterns = isHeading ? ['%1', '%1.%2', '%1.%2.%3', '%1.%2.%3.%4'] : [kind === 'bullet' ? '•' : '%1.'];
    let id = isHeading ? 710 : kind === 'bullet' ? 901 : 902;
    // These preferred IDs may already belong to a user-defined list. Only
    // reuse a definition when both its actual levels and binding match.
    for (;; id++) {
      const abs = abstracts.find(n => getAttr(n, 'abstractNumId') === String(id));
      const num = nums.find(n => getAttr(n, 'numId') === String(id));
      if (!abs && !num) break;
      if (!abs || !num || getAttr(findChild(num, 'w:abstractNumId'), 'val') !== String(id)) continue;
      const levels = findChildren(abs, 'w:lvl');
      if (levels.length === patterns.length && levels.every((level, i) =>
        getAttr(findChild(level, 'w:numFmt'), 'val') === format &&
        getAttr(findChild(level, 'w:lvlText'), 'val') === patterns[i])) return String(id);
    }
    const ind = isHeading ? '<w:ind w:left="0"/>' : '<w:ind w:left="420" w:hanging="240"/>';
    const lvls = patterns.map((pattern, i) =>
      `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="${format}"/><w:lvlText w:val="${pattern}"/>` +
      `<w:lvlJc w:val="left"/><w:pPr>${ind}</w:pPr></w:lvl>`).join('');
    const mode = isHeading ? '<w:multiLevelType w:val="multilevel"/>' : '';
    const definition = `<w:abstractNum w:abstractNumId="${id}">${mode}${lvls}</w:abstractNum>` +
      `<w:num w:numId="${id}"><w:abstractNumId w:val="${id}"/></w:num>`;
    this.xmlOverrides.set(numPath, orderedProperties(appendChildXml(numXml, root, definition)));
    return String(id);
  }

  private formatTargetLabel(targetId: string): string {
    const pMatch = /^body:p:(\d+)$/.exec(targetId);
    if (pMatch) return `正文第 ${Number(pMatch[1]) + 1} 段`;
    const cellMatch = /^body:t:(\d+):r:(\d+):c:(\d+):p:(\d+)$/.exec(targetId);
    if (cellMatch) {
      return `表格 ${Number(cellMatch[1]) + 1}（第 ${Number(cellMatch[2]) + 1} 行第 ${Number(cellMatch[3]) + 1} 列）`;
    }
    const tblMatch = /^body:t:(\d+)$/.exec(targetId);
    if (tblMatch) return `表格 ${Number(tblMatch[1]) + 1}`;
    const hfMatch = /^(hdr|ftr):([^:]+):p:(\d+)$/.exec(targetId);
    if (hfMatch) return `${hfMatch[1] === 'hdr' ? '页眉' : '页脚'} 第 ${Number(hfMatch[3]) + 1} 段`;
    return targetId;
  }

  /** Batch operations do not insert or remove paragraphs. Each transform
   * receives one standalone paragraph and all offsets refer to the source. */
  private transformParagraphs(
    ids: string[],
    transform: (id: string, fragment: string, revisionId?: number) => string,
    tracked = false,
  ): boolean {
    const parts = new Map<string, { xml: string; patches: XmlPatch[]; nextId?: number }>();
    for (const [id, { partPath, xml, element }] of resolveTargets(ids, this.getCurrentXml)) {
      if (element.name !== 'w:p') throw new Error('批量编辑仅支持段落。');
      let part = parts.get(partPath);
      if (!part) {
        part = { xml, patches: [], nextId: tracked ? findNextRevisionId(xml) : undefined };
        parts.set(partPath, part);
      }
      const original = xml.slice(element.start, element.end);
      const replacement = transform(id, original, part.nextId);
      if (replacement === original) continue;
      if (part.nextId !== undefined) part.nextId = Math.max(part.nextId, findNextRevisionId(replacement));
      part.patches.push({ start: element.start, end: element.end, replacement });
    }
    let changed = false;
    for (const [path, { xml, patches }] of parts) {
      if (!patches.length) continue;
      this.xmlOverrides.set(path, applyXmlPatches(xml, patches));
      changed = true;
    }
    return changed;
  }

  private newFooter(xml: string, source?: string) {
    let index = 1;
    let path: string;
    do { path = `word/footer${index++}.xml`; }
    while (this.getCurrentXml(path) !== null || this.getCurrentXml(getRelsPathForPart(path)) !== null);
    this.xmlOverrides.set(path, xml);
    this.ensureContentTypeOverride('/' + path,
      'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml');
    // A detached footer still owns its image and hyperlink relationships.
    const rels = source && this.getCurrentXml(getRelsPathForPart(source));
    if (rels) this.xmlOverrides.set(getRelsPathForPart(path), rels);
    return path;
  }

  /** A section may share a footer through the same rId or by inheriting it.
   * Detach only when other users of that part must keep different contents. */
  private configureFooters(xml: string, op: Extract<EditOperation, { type: 'configurePageNumbers' }>) {
    const sections = this.getDocument().sections;
    const empty = '<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p/></w:ftr>';
    const variants = ['default', 'even', 'first'] as const;
    const uses = sections.flatMap(s => variants.map(variant => {
      const path = variant === 'default' ? s.footerPartPath :
        variant === 'even' ? s.evenFooterPartPath : s.firstFooterPartPath;
      const selected = op.sectionIndex === undefined || op.sectionIndex === s.sectionIndex;
      const visible = variant === 'default' || (variant === 'even' && s.evenAndOddHeaders);
      // A different first page keeps its own content and receives no new page field.
      const edit = selected && (visible || !op.enabled ||
        (variant === 'first' && op.differentFirstPage === true));
      return { index: s.sectionIndex, variant, path, edit, enabled: Boolean(op.enabled && visible) };
    }));
    let changed = false;
    const paths = new Map<string, string>();
    const previous = new Map<FooterVariant, string | undefined>();
    let blank: string | undefined;
    for (const use of uses) {
      const { index, variant, path, edit, enabled } = use;
      const key = String(enabled) + ':' + (path ?? '');
      let desired = path;
      if (edit && (enabled || path)) {
        if (paths.has(key)) desired = paths.get(key);
        else {
          const original = path ? this.getCurrentXml(path) : null;
          const patched = patchFooterPageNumbers(original ?? empty, { ...op, enabled });
          if (patched.changed) {
            const shared = uses.some(u => u.path === path && (!u.edit || u.enabled !== enabled));
            if (path && original && !shared) this.xmlOverrides.set(path, patched.xml);
            else desired = this.newFooter(patched.xml, path);
            changed = true;
          }
          if (desired) paths.set(key, desired);
        }
      }
      // If this section used to inherit the old contents, terminate a newly
      // introduced link here. Never propagate a local edit to a later section.
      const inherited = index > 0 && uses[(index - 1) * variants.length + variants.indexOf(variant)].path === path;
      const prev = previous.get(variant);
      if (desired !== path || (inherited && prev !== desired)) {
        if (!desired) desired = blank ??= this.newFooter(empty);
        const relId = this.ensureRelationship(
          'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer',
          desired.slice('word/'.length),
        );
        xml = patchFooterReference(xml, index, variant, relId);
      }
      previous.set(variant, desired);
    }
    return { xml, changed };
  }

  /** Roll back every affected part, history and generated IDs on a failed compound edit. */
  applyEdit(op: EditOperation) {
    const before = this.snapshot();
    const undo = this.undoStack.slice();
    const redo = this.redoStack.slice();
    const { changeSeq, assetSeq } = this;
    try {
      return this.performEdit(op);
    } catch (error) {
      this.restore(before);
      this.undoStack = undo;
      this.redoStack = redo;
      this.changeSeq = changeSeq;
      this.assetSeq = assetSeq;
      throw error;
    }
  }

  private performEdit(
    op: EditOperation,
  ): {
    changed: boolean;
    change?: ChangeRecord;
    count?: number;
    focusTargetId?: string;
    focusOffset?: number;
  } {
    if (op.type === 'editParagraphText') {
      const target = resolveTargetElement(op.targetId, this.getCurrentXml);
      const res = patchParagraphText(target.xml, target.element, op.newText, {
        trackChanges: op.trackChanges,
        author: op.author ?? this.defaultAuthor,
      });
      if (!res.changed) return { changed: false };

      this.pushUndoSnapshot();
      this.xmlOverrides.set(target.partPath, res.xml);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: op.targetId,
        targetLabel: this.formatTargetLabel(op.targetId),
        kind: op.type,
        before: res.before,
        after: res.after,
        trackChanges: op.trackChanges,
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'formatParagraph') {
      const target = resolveTargetElement(op.targetId, this.getCurrentXml);
      const res = patchParagraphFormat(target.xml, target.element, op.format, op.range);
      if (!res.changed) return { changed: false };

      this.pushUndoSnapshot();
      this.xmlOverrides.set(target.partPath, res.xml);
      const summary = Object.entries(op.format)
        .map(([k, v]) => `${k}=${String(v)}`)
        .join(', ');
      const scope = op.range ? `选区[${op.range.start}-${op.range.end}]` : '整段';
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: op.targetId,
        targetLabel: this.formatTargetLabel(op.targetId),
        kind: op.type,
        before: '原样式',
        after: `${scope}格式 (${summary})`,
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'formatParagraphLayout') {
      const target = resolveTargetElement(op.targetId, this.getCurrentXml);
      const previous = this.snapshot();

      let listNumId: string | null | undefined;
      if (op.layout.listType === 'none') listNumId = null;
      else if (op.layout.listType === 'bullet' || op.layout.listType === 'decimal') {
        listNumId = this.ensureListNumId(op.layout.listType);
      }

      const res = patchParagraphLayout(target.xml, target.element, {
        align: op.layout.align,
        lineHeight: op.layout.lineHeight,
        indentFirstLinePt: op.layout.indentFirstLinePt,
        indentLeftPt: op.layout.indentLeftPt,
        indentRightPt: op.layout.indentRightPt,
        spaceBeforePt: op.layout.spaceBeforePt,
        spaceAfterPt: op.layout.spaceAfterPt,
        headingLevel: op.layout.headingLevel,
        listNumId,
      }, this.styleIds);
      if (!res.changed) {
        this.restore(previous);
        return { changed: false };
      }

      this.pushUndoSnapshot(previous);
      this.xmlOverrides.set(target.partPath, res.xml);
      const summary = Object.entries(op.layout)
        .map(([k, v]) => `${k}=${String(v)}`)
        .join(', ');
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: op.targetId,
        targetLabel: this.formatTargetLabel(op.targetId),
        kind: op.type,
        before: '原段落排版',
        after: `段落排版 (${summary})`,
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'applyPaintedFormat') {
      const target = resolveTargetElement(op.targetId, this.getCurrentXml);
      let nextXml = target.xml;
      let anyChanged = false;

      if (op.charFormat && Object.keys(op.charFormat).length > 0) {
        const charRes = patchParagraphFormat(nextXml, target.element, op.charFormat, op.range);
        if (charRes.changed) {
          nextXml = charRes.xml;
          anyChanged = true;
        }
      }

      if (!op.range && op.paragraphLayout && Object.keys(op.paragraphLayout).length > 0) {
        const reparsedTarget = resolveTargetElement(op.targetId, (partPath) =>
          partPath === target.partPath ? nextXml : this.getCurrentXml(partPath),
        );
        const layoutRes = patchParagraphLayout(nextXml, reparsedTarget.element, op.paragraphLayout, this.styleIds);
        if (layoutRes.changed) {
          nextXml = layoutRes.xml;
          anyChanged = true;
        }
      }

      if (!anyChanged) return { changed: false };
      this.pushUndoSnapshot();
      this.xmlOverrides.set(target.partPath, nextXml);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: op.targetId,
        targetLabel: this.formatTargetLabel(op.targetId),
        kind: op.type,
        before: '原样式',
        after: op.range ? `格式刷应用（局部 ${op.range.end - op.range.start} 字）` : '格式刷应用（整段样式）',
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'pasteRichContent') {
      const target = resolveTargetElement(op.targetId, this.getCurrentXml);
      const isHeaderFooter = op.targetId.startsWith('hdr:') || op.targetId.startsWith('ftr:');
      const res = patchPasteRichContent(
        target.xml,
        target.element,
        op.offset,
        op.endOffset,
        op.paragraphs,
        !isHeaderFooter,
        this.styleIds,
      );
      if (res.xml === target.xml) return { changed: false };

      this.pushUndoSnapshot();
      this.xmlOverrides.set(target.partPath, res.xml);

      let focusTargetId = op.targetId;
      if (res.addedParagraphs > 0) {
        const match = /^(body(?::t:\d+:r:\d+:c:\d+)?:p:)(\d+)$/.exec(op.targetId);
        if (match) focusTargetId = `${match[1]}${Number(match[2]) + res.addedParagraphs}`;
      }

      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: op.targetId,
        targetLabel: this.formatTargetLabel(op.targetId),
        kind: op.type,
        before: '',
        after: `保留格式粘贴 (${res.insertedSummary})`,
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return {
        changed: true,
        change: record,
        focusTargetId,
        focusOffset: res.focusOffset,
      };
    }

    if (op.type === 'formatMultiParagraphs') {
      const uniqueIds = Array.from(new Set(op.targetIds));
      if (uniqueIds.length === 0) return { changed: false };
      const previous = this.snapshot();
      let listNumId: string | null | undefined;
      if (op.layout?.listType === 'none') listNumId = null;
      else if (op.layout?.listType === 'bullet' || op.layout?.listType === 'decimal') {
        listNumId = this.ensureListNumId(op.layout.listType);
      }

      const anyChanged = this.transformParagraphs(uniqueIds, (id, xml) => {
        const range = op.ranges?.[id];
        if (op.format && Object.keys(op.format).length && (!range || range.end > range.start)) {
          xml = patchParagraphFormat(xml, parseXml(xml).root!, op.format, range).xml;
        }
        if (op.layout && Object.keys(op.layout).length) {
          xml = patchParagraphLayout(xml, parseXml(xml).root!, { ...op.layout, listNumId }, this.styleIds).xml;
        }
        return xml;
      });

      if (!anyChanged) {
        this.restore(previous);
        return { changed: false };
      }

      this.pushUndoSnapshot(previous);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: uniqueIds[0],
        targetLabel: `跨段选中（共 ${uniqueIds.length} 段）`,
        kind: op.type,
        before: '原样式',
        after: op.format ? '批量更新文字格式' : '批量更新段落排版',
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'deleteMultiParagraphRange') {
      const startTarget = resolveTargetElement(op.startId, this.getCurrentXml);
      const endTarget = resolveTargetElement(op.endId, this.getCurrentXml);
      if (startTarget.partPath !== endTarget.partPath || startTarget.partPath !== 'word/document.xml') {
        throw new Error('仅支持在正文段落之间执行跨段删除');
      }
      const orderedStartId =
        startTarget.element.start <= endTarget.element.start ? op.startId : op.endId;
      const res = patchDeleteMultiParagraphRange(
        startTarget.xml,
        startTarget.element,
        op.startOffset,
        endTarget.element,
        op.endOffset,
        op.replacementParagraphs?.length ? undefined : op.replacementText,
      );
      let focusTargetId = orderedStartId;
      if (op.replacementParagraphs?.length) {
        const target = resolveTargetElement(orderedStartId, () => res.xml);
        const paste = patchPasteRichContent(res.xml, target.element, res.focusOffset, undefined,
          op.replacementParagraphs, true, this.styleIds);
        res.xml = paste.xml;
        res.focusOffset = paste.focusOffset;
        focusTargetId = orderedStartId.replace(/\d+$/, n => String(Number(n) + paste.addedParagraphs));
      }
      if (res.xml === startTarget.xml) return { changed: false };

      this.pushUndoSnapshot();
      this.xmlOverrides.set(startTarget.partPath, res.xml);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: orderedStartId,
        targetLabel: '跨段选区',
        kind: op.type,
        before: `跨段内容（删除 ${res.deletedParagraphs} 段）`,
        after: op.replacementParagraphs?.length ? '跨段粘贴' : op.replacementText ? `替换为「${op.replacementText.slice(0, 32)}」` : '跨段删除',
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return {
        changed: true,
        change: record,
        focusTargetId,
        focusOffset: res.focusOffset,
      };
    }

    if (op.type === 'updatePageSetup') {
      const partPath = 'word/document.xml';
      const curXml = this.getCurrentXml(partPath);
      if (!curXml) throw new Error('Missing word/document.xml');
      const res = patchPageSetup(curXml, op.pageSetup, {
        sectionIndex: op.sectionIndex,
        applyToAllSections: op.applyToAllSections,
      });
      if (!res.changed) return { changed: false };
      this.pushUndoSnapshot();
      this.xmlOverrides.set(partPath, res.xml);
      this.cachedDoc = null;
      const docAfter = this.getDocument();
      const next =
        op.sectionIndex !== undefined && docAfter.sections[op.sectionIndex]
          ? docAfter.sections[op.sectionIndex].pageSetup
          : docAfter.pageSetup;
      const cm = (pt: number) => `${Math.round((pt / 28.3465) * 100) / 100}cm`;
      const colSummary = next.columnCount && next.columnCount > 1 ? ` · ${next.columnCount} 栏` : '';
      const secLabel =
        op.applyToAllSections
          ? '（整篇所有节）'
          : op.sectionIndex !== undefined
            ? `（第 ${op.sectionIndex + 1} 节）`
            : '';
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: 'document:pageSetup',
        targetLabel: `页面设置${secLabel}`,
        kind: op.type,
        before: '原页面设置',
        after: `${Math.round(next.widthPt)}×${Math.round(next.heightPt)}pt (${next.orientation === 'landscape' ? '横向' : '纵向'}${colSummary}) · 边距 上${cm(next.marginTopPt)} 下${cm(next.marginBottomPt)} 左${cm(next.marginLeftPt)} 右${cm(next.marginRightPt)}`,
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      return { changed: true, change: record };
    }

    if (op.type === 'configurePageNumbers') {
      const partPath = 'word/document.xml';
      const curXml = this.getCurrentXml(partPath);
      if (!curXml) throw new Error('Missing word/document.xml');
      if (op.sectionIndex !== undefined && !this.getDocument().sections[op.sectionIndex]) {
        throw new Error('找不到指定分节。');
      }
      const previous = this.snapshot();

      let docXml = curXml;
      const sectPatch: Partial<PageSetup> = {};
      if (op.format !== undefined) sectPatch.pageNumberFormat = op.format;
      if (op.startAt !== undefined) sectPatch.pageNumberStart = op.startAt;
      if (op.differentFirstPage !== undefined) sectPatch.differentFirstPage = op.differentFirstPage;

      if (Object.keys(sectPatch).length > 0) {
        docXml = patchPageSetup(docXml, sectPatch, {
          sectionIndex: op.sectionIndex,
          applyToAllSections: op.sectionIndex === undefined,
          continueNumbering: op.sectionIndex === undefined && op.startAt !== undefined,
        }).xml;
      }

      const footers = this.configureFooters(docXml, op);
      if (footers.xml !== curXml) this.xmlOverrides.set(partPath, footers.xml);
      else if (!footers.changed) return { changed: false };
      this.pushUndoSnapshot(previous);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: 'document:pageNumbers',
        targetLabel: '页码设置',
        kind: op.type,
        before: '原页码配置',
        after: op.enabled
          ? `启用 Word 原生页码 (${op.format ?? 'decimal'}${op.differentFirstPage ? ' · 首页不同' : ''})`
          : '移除页码',
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'insertOrUpdateToc') {
      const partPath = 'word/document.xml';
      const curXml = this.getCurrentXml(partPath);
      if (!curXml) throw new Error('Missing word/document.xml');
      const previous = this.snapshot();
      const maxLevel = op.maxLevel ?? 3;
      const docBefore = this.getDocument();

      const headings = docBefore.blocks.filter(
        (b): b is ParagraphBlock =>
          b.type === 'paragraph' &&
          b.outlineLevel !== undefined &&
          b.outlineLevel < maxLevel &&
          b.plainText.trim().length > 0,
      );

      let workXml = curXml;
      const entries: Array<{ level: number; text: string; bookmarkName: string; pageLabel: string }> = [];
      for (let i = 0; i < headings.length; i++) {
        const h = headings[i];
        const target = resolveTargetElement(h.id, (p) => (p === partPath ? workXml : this.getCurrentXml(p)));
        const bmRes = patchEnsureParagraphBookmark(workXml, target.element, `_Toc_Intact_${i + 1}`);
        workXml = bmRes.xml;
        const label = h.listMarker ? `${h.listMarker} ${h.plainText.trim()}` : h.plainText.trim();
        const pageNum = op.pageHints?.[h.id] ?? 1;
        entries.push({
          level: (h.outlineLevel ?? 0) + 1,
          text: label,
          bookmarkName: bmRes.bookmarkName,
          pageLabel: String(pageNum),
        });
      }

      let insertAfterEl;
      if (op.targetId && !op.targetId.includes(':t:') && op.targetId.startsWith('body:p:')) {
        insertAfterEl = resolveTargetElement(op.targetId, (p) =>
          p === partPath ? workXml : this.getCurrentXml(p),
        ).element;
      }
      const tocRes = patchInsertOrUpdateToc(workXml, entries, {
        title: op.title?.trim() || '目  录',
        maxLevel,
        widthPt: textWidthPt(docBefore, op.targetId ?? docBefore.blocks[0]?.id),
        insertAfterEl,
      });

      this.pushUndoSnapshot(previous);
      this.xmlOverrides.set(partPath, tocRes.xml);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: 'document:toc',
        targetLabel: '自动目录 (TOC)',
        kind: op.type,
        before: tocRes.updatedExisting ? '旧目录' : '',
        after: `${tocRes.updatedExisting ? '更新' : '生成'}目录（共 ${entries.length} 条标题）`,
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'applyHeadingNumbering') {
      const partPath = 'word/document.xml';
      const curXml = this.getCurrentXml(partPath);
      if (!curXml) throw new Error('Missing word/document.xml');
      const previous = this.snapshot();
      const docBefore = this.getDocument();
      const headings = docBefore.blocks.filter(
        (b): b is ParagraphBlock =>
          b.type === 'paragraph' && b.outlineLevel !== undefined && b.outlineLevel <= 3,
      );
      if (headings.length === 0) return { changed: false };

      const numId = op.enabled ? this.ensureListNumId('heading') : null;
      let workXml = curXml;
      let anyChanged = false;
      for (const h of headings) {
        const target = resolveTargetElement(h.id, (p) => (p === partPath ? workXml : this.getCurrentXml(p)));
        const res = patchParagraphNumPr(
          workXml,
          target.element,
          op.enabled && numId ? { numId, ilvl: h.outlineLevel! } : null,
        );
        if (res.changed) {
          workXml = res.xml;
          anyChanged = true;
        }
      }
      if (!anyChanged) {
        this.restore(previous);
        return { changed: false };
      }

      this.pushUndoSnapshot(previous);
      this.xmlOverrides.set(partPath, workXml);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: 'document:headingNumbering',
        targetLabel: '多级标题自动编号',
        kind: op.type,
        before: op.enabled ? '无编号' : '多级编号',
        after: op.enabled ? `已启用 1 / 1.1 / 1.1.1 编号（${headings.length} 条标题）` : '已取消标题编号',
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'insertCaption') {
      const target = resolveTargetElement(op.targetId, this.getCurrentXml);
      if (target.partPath !== 'word/document.xml' || op.targetId.includes(':t:')) {
        throw new Error('请在正文段落后插入图/表题注');
      }
      const docBefore = this.getDocument();
      const existingCount = docBefore.references.filter((r) => r.kind === op.kind).length;
      const res = patchInsertCaptionAfter(
        target.xml,
        target.element,
        op.kind,
        existingCount + 1,
        op.title,
      );
      this.pushUndoSnapshot();
      this.xmlOverrides.set(target.partPath, res.xml);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: op.targetId,
        targetLabel: '图/表题注',
        kind: op.type,
        before: '',
        after: `插入题注：${res.captionLabel}`,
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'insertCrossReference') {
      const partPath = 'word/document.xml';
      const curXml = this.getCurrentXml(partPath);
      if (!curXml) throw new Error('Missing word/document.xml');
      const docBefore = this.getDocument();
      const refMeta = docBefore.references.find((r) => r.id === op.refTargetId);
      const displayText = op.displayText?.trim() || refMeta?.label || '交叉引用';

      const previous = this.snapshot();
      const refTarget = resolveTargetElement(op.refTargetId, this.getCurrentXml);
      const bmRes = patchEnsureParagraphBookmark(
        refTarget.xml,
        refTarget.element,
        `_Ref_Intact_${this.changeSeq}`,
      );
      const workXml = bmRes.xml;
      const insertTarget = resolveTargetElement(op.targetId, (p) =>
        p === partPath ? workXml : this.getCurrentXml(p),
      );
      const refRes = patchInsertCrossReferenceInParagraph(
        insertTarget.xml,
        insertTarget.element,
        bmRes.bookmarkName,
        displayText,
      );

      this.pushUndoSnapshot(previous);
      this.xmlOverrides.set(insertTarget.partPath, refRes.xml);
      if (insertTarget.partPath !== partPath) {
        this.xmlOverrides.set(partPath, workXml);
      }
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: op.targetId,
        targetLabel: this.formatTargetLabel(op.targetId),
        kind: op.type,
        before: '',
        after: `插入交叉引用：${displayText}`,
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'insertPageBreakAfter') {
      const target = resolveTargetElement(op.targetId, this.getCurrentXml);
      const res = patchInsertPageBreakAfter(target.xml, target.element);
      this.pushUndoSnapshot();
      this.xmlOverrides.set(target.partPath, res.xml);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: op.targetId,
        targetLabel: `${this.formatTargetLabel(op.targetId)} 后方`,
        kind: op.type,
        before: '',
        after: '插入分页符',
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'insertSectionBreakAfter') {
      const target = resolveTargetElement(op.targetId, this.getCurrentXml);
      if (target.partPath !== 'word/document.xml' || op.targetId.includes(':t:')) {
        throw new Error('仅支持在正文段落后插入分节符，不能在表格单元格或页眉页脚内插入分节符');
      }
      const res = patchInsertSectionBreakAfter(target.xml, target.element, op.breakType);
      this.pushUndoSnapshot();
      this.xmlOverrides.set(target.partPath, res.xml);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: op.targetId,
        targetLabel: `${this.formatTargetLabel(op.targetId)} 后方`,
        kind: op.type,
        before: '',
        after: op.breakType === 'nextPage' ? '插入分节符（下一页）' : '插入分节符（连续）',
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'insertTableAfter') {
      const target = resolveTargetElement(op.targetId, this.getCurrentXml);
      const res = patchInsertTableAfter(target.xml, target.element, op.rows, op.cols);
      this.pushUndoSnapshot();
      this.xmlOverrides.set(target.partPath, res.xml);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: op.targetId,
        targetLabel: `${this.formatTargetLabel(op.targetId)} 后方`,
        kind: op.type,
        before: '',
        after: `插入表格 (${op.rows} 行 × ${op.cols} 列)`,
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'insertImageAfter') {
      const target = resolveTargetElement(op.targetId, this.getCurrentXml);
      this.pushUndoSnapshot();
      const ext = op.ext.toLowerCase();
      const mimeMap: Record<string, string> = {
        png: 'image/png',
        jpg: 'image/jpeg',
        jpeg: 'image/jpeg',
        gif: 'image/gif',
        webp: 'image/webp',
      };
      const mediaFile = `media/intact_img_${Date.now()}_${this.assetSeq++}.${ext}`;
      const mediaPath = `word/${mediaFile}`;
      this.binaryAdditions.set(mediaPath, new Uint8Array(op.bytes));
      this.ensureContentTypeDefault(ext, mimeMap[ext] ?? 'image/png');
      const relId = this.ensureRelationship(
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
        mediaFile,
        undefined,
        target.partPath,
      );
      const res = patchInsertImageAfter(
        target.xml,
        target.element,
        relId,
        op.widthPx,
        op.heightPx,
        op.alt ?? 'Image',
        textWidthPt(this.getDocument(), op.targetId) * 4 / 3,
      );
      this.xmlOverrides.set(target.partPath, res.xml);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: op.targetId,
        targetLabel: `${this.formatTargetLabel(op.targetId)} 后方`,
        kind: op.type,
        before: '',
        after: `插入图片 (${op.alt ?? mediaFile})`,
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'setTableCellShading') {
      const target = resolveTargetElement(op.tableId, this.getCurrentXml);
      const res = patchSetTableCellShading(
        target.xml,
        target.element,
        op.rowIndex,
        op.colIndex,
        op.fillHex,
      );
      this.pushUndoSnapshot();
      this.xmlOverrides.set(target.partPath, res.xml);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: `${op.tableId}:r:${op.rowIndex}:c:${op.colIndex}:p:0`,
        targetLabel: `${this.formatTargetLabel(op.tableId)} 第 ${op.rowIndex + 1} 行第 ${op.colIndex + 1} 列`,
        kind: op.type,
        before: '原底纹',
        after: `单元格底纹 (${op.fillHex})`,
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'resolveSingleTrackChange') {
      const curXml = this.getCurrentXml(op.partPath);
      if (!curXml) return { changed: false };
      const res = patchResolveSingleTrackChange(curXml, op.revisionId, op.action);
      if (!res.changed) return { changed: false };
      this.pushUndoSnapshot();
      this.xmlOverrides.set(op.partPath, res.xml);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: 'document:revisions',
        targetLabel: `修订 #${op.revisionId}`,
        kind: op.type,
        before: '待审阅修订',
        after: op.action === 'accept' ? '已接受此条修订' : '已拒绝此条修订',
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'replyToComment') {
      const cleanText = op.text.trim();
      if (!cleanText) return { changed: false };
      const parentComment = this.getDocument().comments.find(c => c.id === op.parentCommentId);
      if (!parentComment?.targetParagraphId?.startsWith('body:')) {
        throw new Error('此批注没有有效的正文锚点，无法写入 Word 回复。');
      }
      const previous = this.snapshot();
      const { paraId: parentParaId } = this.ensureCommentParaId(op.parentCommentId);
      const author = op.author?.trim() || this.defaultAuthor;
      const { commentId: replyId } = this.appendWordComment(cleanText, author, parentParaId);

      const target = resolveTargetElement(parentComment.targetParagraphId, this.getCurrentXml);
      const anchored = patchAttachCommentToParagraph(target.xml, target.element, replyId);
      this.xmlOverrides.set(target.partPath, anchored.xml);

      this.pushUndoSnapshot(previous);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: parentComment?.targetParagraphId ?? 'document:comments',
        targetLabel: `批注 #${op.parentCommentId} 回复`,
        kind: op.type,
        before: '',
        after: `${author}: ${cleanText.slice(0, 60)}`,
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'setCommentResolved') {
      const previous = this.snapshot();
      const { paraId } = this.ensureCommentParaId(op.commentId);
      this.upsertCommentExtended(paraId, { done: op.resolved });
      this.pushUndoSnapshot(previous);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: 'document:comments',
        targetLabel: `批注 #${op.commentId}`,
        kind: op.type,
        before: op.resolved ? '未解决' : '已解决',
        after: op.resolved ? '已标记解决' : '重新打开',
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'acceptAllTrackChanges' || op.type === 'rejectAllTrackChanges') {
      const mode = op.type === 'acceptAllTrackChanges' ? 'accept' : 'reject';
      const candidateParts = [...new Set([...this.archive.originalOrder, ...this.xmlOverrides.keys()])].filter(
        (p) => p === 'word/document.xml' || /^word\/(?:header|footer)\d*\.xml$/i.test(p),
      );
      let totalResolved = 0;
      const updates = new Map<string, string>();
      for (const partPath of candidateParts) {
        const curXml = this.getCurrentXml(partPath);
        if (!curXml) continue;
        const res = patchResolveAllTrackChanges(curXml, mode);
        if (res.count > 0) {
          updates.set(partPath, res.xml);
          totalResolved += res.count;
        }
      }
      if (totalResolved === 0) return { changed: false, count: 0 };
      this.pushUndoSnapshot();
      for (const [k, v] of updates.entries()) this.xmlOverrides.set(k, v);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: 'document:all',
        targetLabel: mode === 'accept' ? '接受全部红线修订' : '拒绝全部红线修订',
        kind: op.type,
        before: `${totalResolved} 处修订标记`,
        after: mode === 'accept' ? '已全部接受并合并为正文' : '已全部拒绝并还原',
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record, count: totalResolved };
    }

    if (op.type === 'insertParagraphAfter') {
      const target = resolveTargetElement(op.targetId, this.getCurrentXml);
      const res = patchInsertParagraphAfter(target.xml, target.element, op.text);
      this.pushUndoSnapshot();
      this.xmlOverrides.set(target.partPath, res.xml);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: op.targetId,
        targetLabel: `${this.formatTargetLabel(op.targetId)} 后方`,
        kind: op.type,
        before: '',
        after: op.text || '(空段落)',
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'splitParagraph') {
      const target = resolveTargetElement(op.targetId, this.getCurrentXml);
      const res = patchSplitParagraph(target.xml, target.element, op.offset, this.styleIds);
      this.pushUndoSnapshot();
      this.xmlOverrides.set(target.partPath, res.xml);

      // Compute newly created next paragraph ID
      let nextTargetId: string | undefined;
      const bodyM = /^body:p:(\d+)$/.exec(op.targetId);
      if (bodyM) nextTargetId = `body:p:${Number(bodyM[1]) + 1}`;
      const cellM = /^body:t:(\d+):r:(\d+):c:(\d+):p:(\d+)$/.exec(op.targetId);
      if (cellM) nextTargetId = `body:t:${cellM[1]}:r:${cellM[2]}:c:${cellM[3]}:p:${Number(cellM[4]) + 1}`;

      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: op.targetId,
        targetLabel: `${this.formatTargetLabel(op.targetId)} 回车分段`,
        kind: op.type,
        before: res.leftText + res.rightText,
        after: `${res.leftText} ↵ ${res.rightText}`,
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record, focusTargetId: nextTargetId, focusOffset: 0 };
    }

    if (op.type === 'mergeParagraphWithPrevious') {
      const match = /^(body(?::t:\d+:r:\d+:c:\d+)?:p:)(\d+)$/.exec(op.targetId);
      if (!match || Number(match[2]) === 0) return { changed: false };

      const curTarget = resolveTargetElement(op.targetId, this.getCurrentXml);
      const res = patchMergeParagraphWithPrevious(curTarget);
      if (!res) return { changed: false };

      // Use numbering only for focus after the XML siblings were verified.
      const prevId = match[1] + (Number(match[2]) - 1);
      this.pushUndoSnapshot();
      this.xmlOverrides.set(curTarget.partPath, res.xml);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: prevId,
        targetLabel: `合并到 ${this.formatTargetLabel(prevId)}`,
        kind: op.type,
        before: this.formatTargetLabel(op.targetId),
        after: '已无缝合并到上一段',
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record, focusTargetId: prevId, focusOffset: res.joinOffset };
    }

    if (op.type === 'insertTableColumn') {
      const target = resolveTargetElement(op.tableId, this.getCurrentXml);
      const res = patchInsertTableColumn(target.xml, target.element, op.afterColIndex);
      this.pushUndoSnapshot();
      this.xmlOverrides.set(target.partPath, res.xml);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: op.tableId,
        targetLabel: `${this.formatTargetLabel(op.tableId)} 第 ${op.afterColIndex + 1} 列后`,
        kind: op.type,
        before: '',
        after: '克隆新增一列',
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'deleteTableColumn') {
      const target = resolveTargetElement(op.tableId, this.getCurrentXml);
      const res = patchDeleteTableColumn(target.xml, target.element, op.colIndex);
      this.pushUndoSnapshot();
      this.xmlOverrides.set(target.partPath, res.xml);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: op.tableId,
        targetLabel: `${this.formatTargetLabel(op.tableId)} 第 ${op.colIndex + 1} 列`,
        kind: op.type,
        before: `第 ${op.colIndex + 1} 列`,
        after: '(已删除列)',
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'resizeTableColumns') {
      const target = resolveTargetElement(op.tableId, this.getCurrentXml);
      const res = patchResizeTableColumns(target.xml, target.element, op.colWidthsPt);
      if (!res.changed) return { changed: false };
      this.pushUndoSnapshot();
      this.xmlOverrides.set(target.partPath, res.xml);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: op.tableId,
        targetLabel: this.formatTargetLabel(op.tableId),
        kind: op.type,
        before: '原列宽',
        after: `调整列宽 (${op.colWidthsPt.map((w) => `${Math.round(w)}pt`).join(' / ')})`,
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'autoFitTableToPage') {
      const doc = this.getDocument();
      const tbl = doc.blocks.find((b) => b.type === 'table' && b.id === op.tableId);
      if (!tbl || tbl.type !== 'table') throw new Error(`Table not found: ${op.tableId}`);
      let colCount = 0;
      for (const r of tbl.rows) {
        colCount = Math.max(colCount, r.cells.reduce((s, c) => s + Math.max(1, c.colSpan), 0));
      }
      if (colCount === 0) return { changed: false };
      const bodyPt = textWidthPt(doc, op.tableId);
      const base =
        tbl.colWidthsPt && tbl.colWidthsPt.length === colCount
          ? tbl.colWidthsPt
          : Array<number>(colCount).fill(bodyPt / colCount);
      const baseSum = base.reduce((a, b) => a + b, 0) || 1;
      const scaled = base.map((w) => Math.max(24, Math.round(((w / baseSum) * bodyPt) * 10) / 10));
      const target = resolveTargetElement(op.tableId, this.getCurrentXml);
      const res = patchResizeTableColumns(target.xml, target.element, scaled);
      if (!res.changed) return { changed: false };
      this.pushUndoSnapshot();
      this.xmlOverrides.set(target.partPath, res.xml);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: op.tableId,
        targetLabel: this.formatTargetLabel(op.tableId),
        kind: op.type,
        before: '原列宽',
        after: `自适应页面宽度 (${Math.round(bodyPt)}pt)`,
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'mergeTableCells') {
      const target = resolveTargetElement(op.tableId, this.getCurrentXml);
      const res = patchMergeTableCells(
        target.xml,
        target.element,
        op.rowIndex,
        op.colIndex,
        op.direction,
      );
      if (!res.changed) return { changed: false };
      this.pushUndoSnapshot();
      this.xmlOverrides.set(target.partPath, res.xml);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: `${op.tableId}:r:${op.rowIndex}:c:${op.colIndex}:p:0`,
        targetLabel: this.formatTargetLabel(op.tableId),
        kind: op.type,
        before: '相邻单元格',
        after: op.direction === 'right' ? '向右合并单元格' : '向下合并单元格',
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return {
        changed: true,
        change: record,
        focusTargetId: `${op.tableId}:r:${op.rowIndex}:c:${op.colIndex}:p:0`,
        focusOffset: 0,
      };
    }

    if (op.type === 'splitTableCell') {
      const target = resolveTargetElement(op.tableId, this.getCurrentXml);
      const res = patchSplitTableCell(target.xml, target.element, op.rowIndex, op.colIndex);
      if (!res.changed) return { changed: false };
      this.pushUndoSnapshot();
      this.xmlOverrides.set(target.partPath, res.xml);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: `${op.tableId}:r:${op.rowIndex}:c:${op.colIndex}:p:0`,
        targetLabel: this.formatTargetLabel(op.tableId),
        kind: op.type,
        before: '原单元格',
        after: '拆分单元格',
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return {
        changed: true,
        change: record,
        focusTargetId: `${op.tableId}:r:${op.rowIndex}:c:${op.colIndex}:p:0`,
        focusOffset: 0,
      };
    }

    if (op.type === 'applyTablePreset') {
      const target = resolveTargetElement(op.tableId, this.getCurrentXml);
      const res = patchApplyTablePreset(target.xml, target.element, op.preset);
      this.pushUndoSnapshot();
      this.xmlOverrides.set(target.partPath, res.xml);
      const labelMap = { 'three-line': '学术三线表', grid: '标准全框线', borderless: '无框线' };
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: op.tableId,
        targetLabel: this.formatTargetLabel(op.tableId),
        kind: op.type,
        before: '原框线样式',
        after: `应用表格样式：${labelMap[op.preset]}`,
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'setTableCellVerticalAlign') {
      const target = resolveTargetElement(op.tableId, this.getCurrentXml);
      const res = patchSetTableCellVerticalAlign(
        target.xml,
        target.element,
        op.rowIndex,
        op.colIndex,
        op.vAlign,
      );
      this.pushUndoSnapshot();
      this.xmlOverrides.set(target.partPath, res.xml);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: `${op.tableId}:r:${op.rowIndex}:c:${op.colIndex}:p:0`,
        targetLabel: `${this.formatTargetLabel(op.tableId)} 单元格`,
        kind: op.type,
        before: '原垂直对齐',
        after: `垂直对齐 (${op.vAlign})`,
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'resizeImage') {
      const target = resolveTargetElement(op.targetId, this.getCurrentXml);
      const res = patchResizeImage(target.xml, target.element, op.relId, op.widthPx, op.heightPx);
      if (!res.changed) return { changed: false };
      this.pushUndoSnapshot();
      this.xmlOverrides.set(target.partPath, res.xml);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: op.targetId,
        targetLabel: this.formatTargetLabel(op.targetId),
        kind: op.type,
        before: '原图片尺寸',
        after: `调整图片至 ${Math.round(op.widthPx)}×${Math.round(op.heightPx)}px`,
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'setImageWrapMode') {
      const target = resolveTargetElement(op.targetId, this.getCurrentXml);
      const res = patchSetImageWrapMode(target.xml, target.element, op.relId, op.wrapMode);
      if (!res.changed) return { changed: false };
      this.pushUndoSnapshot();
      this.xmlOverrides.set(target.partPath, res.xml);
      const labels = {
        inline: '嵌入行内',
        'square-left': '左浮文字环绕',
        'square-right': '右浮文字环绕',
        'top-bottom': '上下型居中',
        'behind-text': '衬于文字下方',
        'in-front': '浮于文字上方',
      };
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: op.targetId,
        targetLabel: `${this.formatTargetLabel(op.targetId)} 图片`,
        kind: op.type,
        before: '原环绕方式',
        after: `图片布局 (${labels[op.wrapMode]})`,
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'deleteImage') {
      const target = resolveTargetElement(op.targetId, this.getCurrentXml);
      const res = patchDeleteImage(target.xml, target.element, op.relId);
      if (!res.changed) return { changed: false };
      this.pushUndoSnapshot();
      this.xmlOverrides.set(target.partPath, res.xml);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: op.targetId,
        targetLabel: this.formatTargetLabel(op.targetId),
        kind: op.type,
        before: `图片 (${op.relId})`,
        after: '(已移除图片引用)',
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'setHyperlink') {
      const cleanUrl = op.url.trim();
      if (!cleanUrl) return { changed: false };
      const target = resolveTargetElement(op.targetId, this.getCurrentXml);
      this.pushUndoSnapshot();
      const relId = this.ensureRelationship(
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
        cleanUrl,
        'External',
        target.partPath,
      );
      const res = patchInsertHyperlinkInParagraph(
        target.xml,
        target.element,
        relId,
        (op.linkText ?? cleanUrl).trim() || cleanUrl,
      );
      this.xmlOverrides.set(target.partPath, res.xml);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: op.targetId,
        targetLabel: this.formatTargetLabel(op.targetId),
        kind: op.type,
        before: '',
        after: `插入超链接 (${cleanUrl})`,
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'addComment') {
      const commentText = op.text.trim();
      if (!commentText) return { changed: false };
      const target = resolveTargetElement(op.targetId, this.getCurrentXml);
      // WordprocessingCommentsPart belongs to the main document. Header and
      // footer parts cannot own that relationship, even if the ID exists.
      if (target.partPath !== 'word/document.xml' || target.element.name !== 'w:p') {
        throw new Error('请在正文或表格段落中添加 Word 批注。');
      }
      this.pushUndoSnapshot();
      const author = op.author?.trim() || this.defaultAuthor;
      const { commentId } = this.appendWordComment(commentText, author);
      const res = patchAttachCommentToParagraph(target.xml, target.element, commentId);
      this.xmlOverrides.set(target.partPath, res.xml);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: op.targetId,
        targetLabel: `${this.formatTargetLabel(op.targetId)} 新增批注`,
        kind: op.type,
        before: '',
        after: `${author}: ${commentText}`,
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'deleteComment') {
      const commentsPath = 'word/comments.xml';
      const commentsXml = this.getCurrentXml(commentsPath);
      if (!commentsXml) return { changed: false };
      const parsed = parseXml(commentsXml);
      if (!parsed.root) return { changed: false };
      const cNode = findChildren(parsed.root, 'w:comment').find(
        (c) => getAttr(c, 'id') === op.commentId,
      );
      if (!cNode) return { changed: false };

      this.pushUndoSnapshot();
      // Replies are linked by the last paragraph's ID, not the comment ID.
      const comments = this.getDocument().comments;
      const ids = new Set([op.commentId]);
      for (let prev = 0; prev < ids.size;) {
        prev = ids.size;
        for (const c of comments) if (c.parentId && ids.has(c.parentId)) ids.add(c.id);
      }
      const paraIds = new Set<string>();
      const removed = findChildren(parsed.root, 'w:comment').filter(c => ids.has(getAttr(c, 'id') ?? ''));
      for (const c of removed) {
        for (const p of collectDescendants(c, n => n.name === 'w:p')) {
          const pid = getAttr(p, 'paraId');
          if (pid) paraIds.add(pid);
        }
      }
      this.xmlOverrides.set(commentsPath, applyXmlPatches(commentsXml,
        removed.map(c => ({ start: c.start, end: c.end, replacement: '' }))));
      const durableIds = new Set<string>();
      for (const file of ['commentsExtended', 'commentsIds', 'commentsExtensible']) {
        const path = 'word/' + file + '.xml';
        const xml = this.getCurrentXml(path);
        if (!xml) continue;
        const root = parseXml(xml).root;
        if (!root) throw new Error('无法读取批注扩展信息 ' + path);
        const patches: XmlPatch[] = [];
        for (const el of root.children) {
          const durableId = getAttr(el, 'durableId');
          if (!paraIds.has(getAttr(el, 'paraId') ?? '') &&
              !(file === 'commentsExtensible' && durableId && durableIds.has(durableId))) continue;
          if (durableId) durableIds.add(durableId);
          patches.push({ start: el.start, end: el.end, replacement: '' });
        }
        if (patches.length) this.xmlOverrides.set(path, applyXmlPatches(xml, patches));
      }
      for (const path of new Set([...this.archive.originalOrder, ...this.xmlOverrides.keys()])) {
        if (!/^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/i.test(path)) continue;
        const original = this.getCurrentXml(path);
        if (!original || !original.includes('w:comment')) continue;
        let xml = original;
        for (const id of ids) xml = patchRemoveCommentAnchors(xml, id).xml;
        if (xml !== original) this.xmlOverrides.set(path, xml);
      }

      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: 'document:all',
        targetLabel: `批注 #${op.commentId}`,
        kind: op.type,
        before: `批注 #${op.commentId}`,
        after: '(已删除批注)',
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'deleteParagraph') {
      const doc = this.getDocument();
      const prevPara = this.findParagraphInModel(doc, op.targetId);
      const target = resolveTargetElement(op.targetId, this.getCurrentXml);
      const res = patchDeleteParagraph(target.xml, target.element);
      this.pushUndoSnapshot();
      this.xmlOverrides.set(target.partPath, res.xml);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: op.targetId,
        targetLabel: this.formatTargetLabel(op.targetId),
        kind: op.type,
        before: prevPara?.plainText ?? '',
        after: res.clearedOnly ? '(已清空正文，保留分节符)' : '(已删除段落)',
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'cloneTableRow') {
      const target = resolveTargetElement(op.tableId, this.getCurrentXml);
      const res = patchCloneTableRow(target.xml, target.element, op.afterRowIndex, op.cellTexts);
      this.pushUndoSnapshot();
      this.xmlOverrides.set(target.partPath, res.xml);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: op.tableId,
        targetLabel: `${this.formatTargetLabel(op.tableId)} 第 ${op.afterRowIndex + 1} 行后`,
        kind: op.type,
        before: '',
        after: `克隆新增行${op.cellTexts?.length ? `: ${op.cellTexts.join(' | ')}` : ''}`,
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'deleteTableRow') {
      const target = resolveTargetElement(op.tableId, this.getCurrentXml);
      const res = patchDeleteTableRow(target.xml, target.element, op.rowIndex);
      this.pushUndoSnapshot();
      this.xmlOverrides.set(target.partPath, res.xml);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: op.tableId,
        targetLabel: `${this.formatTargetLabel(op.tableId)} 第 ${op.rowIndex + 1} 行`,
        kind: op.type,
        before: `第 ${op.rowIndex + 1} 行`,
        after: '(已删除行)',
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: true, change: record };
    }

    if (op.type === 'replaceAll') {
      if (!op.find) return { changed: false, count: 0 };
      const doc = this.getDocument();
      const allParas: ParagraphBlock[] = [];
      for (const b of doc.blocks) {
        if (b.type === 'paragraph') allParas.push(b);
        else {
          for (const row of b.rows) {
            for (const cell of row.cells) {
              allParas.push(...cell.paragraphs);
            }
          }
        }
      }
      for (const h of doc.headers) allParas.push(...h.paragraphs);
      for (const f of doc.footers) allParas.push(...f.paragraphs);

      const escapedFind = op.find.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      const regex = new RegExp(escapedFind, op.caseSensitive ? 'g' : 'gi');

      const matches = new Map<string, { text: string; hits: RegExpExecArray[] }>();
      for (const p of allParas) {
        const hits = [...p.plainText.matchAll(regex)];
        if (hits.length) matches.set(p.id, { text: p.plainText, hits });
      }
      if (!matches.size) return { changed: false, count: 0 };
      const previous = this.snapshot();
      let totalReplacements = 0;
      let matchingParagraphs = 0;
      const changed = this.transformParagraphs([...matches.keys()], (id, original, firstRevisionId) => {
        const { text, hits } = matches.get(id)!;
        let fragment = original;
        let current = text;
        // Editing right to left keeps every earlier match in source coordinates.
        for (const hit of hits.reverse()) {
          const start = hit.index;
          const end = start + hit[0].length;
          const newText = current.slice(0, start) + op.replace + current.slice(end);
          const res = patchParagraphText(fragment, parseXml(fragment).root!, newText, {
            trackChanges: op.trackChanges, author: op.author ?? this.defaultAuthor,
            firstRevisionId, match: { start, end, text: op.replace },
          });
          if (!res.changed) continue;
          totalReplacements++;
          current = res.after;
          fragment = res.xml;
        }
        if (fragment !== original) matchingParagraphs++;
        return fragment;
      }, op.trackChanges);
      if (!changed) return { changed: false, count: 0 };
      this.pushUndoSnapshot(previous);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: 'document:all',
        targetLabel: `全文替换 (${matchingParagraphs} 处段落)`,
        kind: op.type,
        before: op.find,
        after: `${op.replace}（共 ${totalReplacements} 处）`,
        trackChanges: op.trackChanges,
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return { changed: totalReplacements > 0, change: record, count: totalReplacements };
    }

    return { changed: false };
  }

  private findParagraphInModel(doc: DocxDocumentModel, targetId: string): ParagraphBlock | undefined {
    for (const b of doc.blocks) {
      if (b.type === 'paragraph' && b.id === targetId) return b;
      if (b.type === 'table') {
        for (const r of b.rows) {
          for (const c of r.cells) {
            const hit = c.paragraphs.find((p) => p.id === targetId);
            if (hit) return hit;
          }
        }
      }
    }
    for (const h of doc.headers) {
      const hit = h.paragraphs.find((p) => p.id === targetId);
      if (hit) return hit;
    }
    for (const f of doc.footers) {
      const hit = f.paragraphs.find((p) => p.id === targetId);
      if (hit) return hit;
    }
    return undefined;
  }

  /**
   * Exports the surgically patched .docx bytes AND performs a full lossless
   * verification audit (re-opens the output ZIP, validates XML well-formedness,
   * and verifies SHA-256 identity of every single untouched ZIP entry).
   */
  exportAndVerify(draft?: Extract<EditOperation, { type: 'editParagraphText' }>): {
    bytes: Uint8Array;
    report: SaveVerificationReport;
  } {
    // Preview a still-focused paragraph without committing it or touching undo/redo.
    if (draft) {
      const preview = new IntactDocxSession(this.archive, { fileName: this.fileName, author: this.defaultAuthor });
      preview.xmlOverrides = cloneMap(this.xmlOverrides);
      preview.binaryAdditions = new Map(this.binaryAdditions);
      preview.saved = this.saved;
      preview.savedByteLength = this.savedByteLength;
      preview.applyEdit(draft);
      return preview.exportAndVerify();
    }

    const outputBytes = writeSurgicalZip(this.archive, this.xmlOverrides, this.binaryAdditions);
    // Write against the original ZIP so undo can also remove parts added before
    // a save. Report changes against the most recent successful save instead.
    const outputPaths = new Set([
      ...this.archive.originalOrder, ...this.xmlOverrides.keys(), ...this.binaryAdditions.keys(),
    ]);
    const candidates = new Set([
      ...this.saved.xmlOverrides.keys(), ...this.saved.binaryAdditions.keys(),
      ...this.xmlOverrides.keys(), ...this.binaryAdditions.keys(),
    ]);
    const modified = new Set([...candidates].filter(path =>
      this.saved.xmlOverrides.get(path) !== this.xmlOverrides.get(path)
      || this.saved.binaryAdditions.get(path) !== this.binaryAdditions.get(path)));

    let validZip = false;
    const validXmlParts: string[] = [];
    const xmlErrors: string[] = [];
    let untouchedEntries = 0;
    let untouchedSha256Verified = true;

    try {
      const reopened = openSurgicalZip(outputBytes);
      validZip = true;

      for (const path of outputPaths) {
        const outHash = reopened.originalHashes.get(path);
        if (!outHash) {
          untouchedSha256Verified = false;
          xmlErrors.push(`Missing entry in output archive: ${path}`);
          continue;
        }
        const xml = this.xmlOverrides.get(path);
        if (xml !== undefined) {
          const check = validateXmlWellFormed(readZipText(reopened, path) ?? '');
          if (check.ok) validXmlParts.push(path);
          else xmlErrors.push(`${path}: ${check.error}`);
        }
        if (!modified.has(path)) untouchedEntries++;
        // Verify newly saved parts too, even when they're absent from the original ZIP.
        const data = xml === undefined ? this.binaryAdditions.get(path) : encodeXmlPart(xml, this.archive.entries.get(path));
        const expected = data ? sha256Hex(data) : this.archive.originalHashes.get(path);
        if (expected !== outHash) {
          untouchedSha256Verified = false;
          xmlErrors.push(`Entry SHA-256 mismatch: ${path}`);
        }
      }
      for (const path of modified) {
        if (!outputPaths.has(path) && reopened.entries.has(path)) {
          xmlErrors.push(`Removed entry still present: ${path}`);
        }
      }
    } catch (err) {
      validZip = false;
      untouchedSha256Verified = false;
      xmlErrors.push(err instanceof Error ? err.message : String(err));
    }

    return {
      bytes: outputBytes,
      report: {
        validZip,
        validXmlParts,
        xmlErrors,
        totalEntries: outputPaths.size,
        untouchedEntries,
        modifiedEntries: [...modified].sort(),
        untouchedSha256Verified,
        originalBytes: this.savedByteLength,
        outputBytes: outputBytes.byteLength,
        byteDelta: outputBytes.byteLength - this.savedByteLength,
      },
    };
  }
}
