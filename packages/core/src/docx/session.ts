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
  buildTextTag,
  escapeXmlAttr,
  findChildren,
  getAttr,
  parseXml,
  validateXmlWellFormed,
  type XmlPatch,
} from '../xml/surgicalXml.js';
import {
  encodeUtf8,
  openSurgicalZip,
  readZipText,
  writeSurgicalZip,
  type SurgicalZipArchive,
} from '../zip/surgicalZip.js';
import { parseDocxArchive } from './parser.js';
import {
  patchApplyTablePreset,
  patchAttachCommentToParagraph,
  patchCloneTableRow,
  patchDeleteImage,
  patchDeleteMultiParagraphRange,
  patchDeleteParagraph,
  patchDeleteTableColumn,
  patchDeleteTableRow,
  patchEnsureFooterReference,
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
    const nextCt = applyXmlPatches(ctXml, [
      { start: parsed.root.closeTagStart, end: parsed.root.closeTagStart, replacement: insertTag },
    ]);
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
    const nextCt = applyXmlPatches(ctXml, [
      { start: parsed.root.closeTagStart, end: parsed.root.closeTagStart, replacement: insertTag },
    ]);
    this.xmlOverrides.set('[Content_Types].xml', nextCt);
  }

  private ensureDocumentRelationship(typeUri: string, target: string, targetMode?: 'External'): string {
    const relsPath = 'word/_rels/document.xml.rels';
    let relsXml =
      this.getCurrentXml(relsPath) ??
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`;
    const parsed = parseXml(relsXml);
    if (!parsed.root) throw new Error('Invalid document.xml.rels');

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
    relsXml = parsed.root.selfClosing
      ? relsXml.replace(/\/>$/, `>${relTag}</Relationships>`)
      : applyXmlPatches(relsXml, [
          { start: parsed.root.closeTagStart, end: parsed.root.closeTagStart, replacement: relTag },
        ]);
    this.xmlOverrides.set(relsPath, relsXml);
    return newId;
  }

  private generateParaId(seed: number): string {
    const val = ((seed * 2654435761) >>> 0) || 1;
    return val.toString(16).toUpperCase().padStart(8, '0').slice(0, 8);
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
      patches.push({
        start: cEl.closeTagStart,
        end: cEl.closeTagStart,
        replacement: `<w:p w14:paraId="${paraId}"/>`,
      });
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
      this.ensureDocumentRelationship(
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
    } else if (parsed.root.selfClosing) {
      nextEx = exXml.replace(/\/>$/, `>${tag}</w15:commentsEx>`);
    } else {
      nextEx = applyXmlPatches(exXml, [
        { start: parsed.root.closeTagStart, end: parsed.root.closeTagStart, replacement: tag },
      ]);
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
      this.ensureDocumentRelationship(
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
      `<w:p w14:paraId="${paraId}"><w:r>${buildTextTag('w:t', text)}</w:r></w:p></w:comment>`;

    let nextCommentsXml: string;
    if (parsed.root.selfClosing) {
      const withNs = patches.length ? applyXmlPatches(commentsXml, patches) : commentsXml;
      nextCommentsXml = withNs.replace(/\/>$/, `>${commentNode}</w:comments>`);
    } else {
      patches.push({ start: parsed.root.closeTagStart, end: parsed.root.closeTagStart, replacement: commentNode });
      nextCommentsXml = applyXmlPatches(commentsXml, patches);
    }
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
  private ensureListNumId(kind: 'bullet' | 'decimal'): string {
    const numPath = 'word/numbering.xml';
    let numXml = this.getCurrentXml(numPath);
    if (!numXml) {
      numXml =
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
        `<w:abstractNum w:abstractNumId="901"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="420" w:hanging="240"/></w:pPr></w:lvl></w:abstractNum>` +
        `<w:abstractNum w:abstractNumId="902"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="420" w:hanging="240"/></w:pPr></w:lvl></w:abstractNum>` +
        `<w:num w:numId="901"><w:abstractNumId w:val="901"/></w:num>` +
        `<w:num w:numId="902"><w:abstractNumId w:val="902"/></w:num>` +
        `</w:numbering>`;
      this.xmlOverrides.set(numPath, numXml);
      this.ensureContentTypeOverride(
        '/word/numbering.xml',
        'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml',
      );
      this.ensureDocumentRelationship(
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering',
        'numbering.xml',
      );
      return kind === 'bullet' ? '901' : '902';
    }

    const parsed = parseXml(numXml);
    if (!parsed.root) return kind === 'bullet' ? '901' : '902';
    const desiredId = kind === 'bullet' ? '901' : '902';
    const hasDesired = findChildren(parsed.root, 'w:num').some(
      (n) => getAttr(n, 'numId') === desiredId,
    );
    if (hasDesired) return desiredId;

    const absEl =
      kind === 'bullet'
        ? `<w:abstractNum w:abstractNumId="901"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="420" w:hanging="240"/></w:pPr></w:lvl></w:abstractNum>`
        : `<w:abstractNum w:abstractNumId="902"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="420" w:hanging="240"/></w:pPr></w:lvl></w:abstractNum>`;
    const numEl = `<w:num w:numId="${desiredId}"><w:abstractNumId w:val="${desiredId}"/></w:num>`;
    // Insert abstractNum before first <w:num> and append <w:num> at end to respect OOXML schema ordering!
    const firstNum = findChildren(parsed.root, 'w:num')[0];
    const patches = firstNum
      ? [
          { start: firstNum.start, end: firstNum.start, replacement: absEl },
          { start: parsed.root.closeTagStart, end: parsed.root.closeTagStart, replacement: numEl },
        ]
      : [{ start: parsed.root.closeTagStart, end: parsed.root.closeTagStart, replacement: absEl + numEl }];
    this.xmlOverrides.set(numPath, applyXmlPatches(numXml, patches));
    return desiredId;
  }

  /**
   * Ensures a multi-level hierarchical heading numbering definition
   * (1 / 1.1 / 1.1.1 / 1.1.1.1) exists in word/numbering.xml.
   */
  private ensureHeadingMultiLevelNumId(): string {
    const numPath = 'word/numbering.xml';
    let numXml = this.getCurrentXml(numPath);
    if (!numXml) {
      numXml =
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:numbering>`;
      this.ensureContentTypeOverride(
        '/word/numbering.xml',
        'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml',
      );
      this.ensureDocumentRelationship(
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering',
        'numbering.xml',
      );
    }

    const parsed = parseXml(numXml);
    if (!parsed.root) throw new Error('Invalid word/numbering.xml');

    const absId = 710;
    const numId = 710;
    const hasNum = findChildren(parsed.root, 'w:num').some((n) => getAttr(n, 'numId') === String(numId));
    if (hasNum) return String(numId);

    const lvls = [
      { i: 0, text: '%1', ind: 0 },
      { i: 1, text: '%1.%2', ind: 0 },
      { i: 2, text: '%1.%2.%3', ind: 0 },
      { i: 3, text: '%1.%2.%3.%4', ind: 0 },
    ]
      .map(
        (l) =>
          `<w:lvl w:ilvl="${l.i}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="${l.text}"/><w:lvlJc w:val="left"/>` +
          `<w:pPr><w:ind w:left="${l.ind}"/></w:pPr></w:lvl>`,
      )
      .join('');
    const absXml = `<w:abstractNum w:abstractNumId="${absId}"><w:multiLevelType w:val="multilevel"/>${lvls}</w:abstractNum>`;
    const numDefXml = `<w:num w:numId="${numId}"><w:abstractNumId w:val="${absId}"/></w:num>`;

    const firstNum = findChildren(parsed.root, 'w:num')[0];
    let nextXml: string;
    if (parsed.root.selfClosing) {
      nextXml = numXml.replace(/\/>$/, `>${absXml}${numDefXml}</w:numbering>`);
    } else if (firstNum) {
      nextXml = applyXmlPatches(numXml, [
        { start: firstNum.start, end: firstNum.start, replacement: absXml },
        { start: parsed.root.closeTagStart, end: parsed.root.closeTagStart, replacement: numDefXml },
      ]);
    } else {
      nextXml = applyXmlPatches(numXml, [
        { start: parsed.root.closeTagStart, end: parsed.root.closeTagStart, replacement: `${absXml}${numDefXml}` },
      ]);
    }
    this.xmlOverrides.set(numPath, nextXml);
    return String(numId);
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

  applyEdit(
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
      });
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
        const layoutRes = patchParagraphLayout(nextXml, reparsedTarget.element, op.paragraphLayout);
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

      let anyChanged = false;
      for (const id of uniqueIds) {
        const target = resolveTargetElement(id, this.getCurrentXml);
        let curXml = target.xml;
        if (op.format && Object.keys(op.format).length > 0) {
          const fmtRes = patchParagraphFormat(curXml, target.element, op.format);
          if (fmtRes.changed) {
            curXml = fmtRes.xml;
            this.xmlOverrides.set(target.partPath, curXml);
            anyChanged = true;
          }
        }
        if (op.layout && Object.keys(op.layout).length > 0) {
          const refreshed = resolveTargetElement(id, this.getCurrentXml);
          const layRes = patchParagraphLayout(refreshed.xml, refreshed.element, {
            align: op.layout.align,
            lineHeight: op.layout.lineHeight,
            indentFirstLinePt: op.layout.indentFirstLinePt,
            indentLeftPt: op.layout.indentLeftPt,
            indentRightPt: op.layout.indentRightPt,
            spaceBeforePt: op.layout.spaceBeforePt,
            spaceAfterPt: op.layout.spaceAfterPt,
            headingLevel: op.layout.headingLevel,
            listNumId,
          });
          if (layRes.changed) {
            this.xmlOverrides.set(refreshed.partPath, layRes.xml);
            anyChanged = true;
          }
        }
      }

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
        op.replacementText,
      );
      if (res.xml === startTarget.xml) return { changed: false };

      this.pushUndoSnapshot();
      this.xmlOverrides.set(startTarget.partPath, res.xml);
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: orderedStartId,
        targetLabel: '跨段选区',
        kind: op.type,
        before: `跨段内容（删除 ${res.deletedParagraphs} 段）`,
        after: op.replacementText ? `替换为「${op.replacementText.slice(0, 32)}」` : '跨段删除',
        timestamp: new Date().toISOString(),
      };
      this.changes.push(record);
      this.cachedDoc = null;
      return {
        changed: true,
        change: record,
        focusTargetId: orderedStartId,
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
        }).xml;
      }

      // Resolve or create the default footer part
      const relsXmlBefore = this.getCurrentXml('word/_rels/document.xml.rels');
      const relMap = new Map<string, string>();
      if (relsXmlBefore) {
        const parsedRels = parseXml(relsXmlBefore);
        if (parsedRels.root) {
          for (const r of findChildren(parsedRels.root, 'Relationship')) {
            const id = getAttr(r, 'Id');
            const target = getAttr(r, 'Target');
            if (id && target) relMap.set(id, target);
          }
        }
      }

      const probe = patchEnsureFooterReference(docXml, '__probe__', op.sectionIndex);
      let footerPartPath: string;
      if (probe.existingRelId && relMap.has(probe.existingRelId)) {
        const relTarget = relMap.get(probe.existingRelId)!;
        footerPartPath = relTarget.startsWith('word/') ? relTarget : `word/${relTarget.replace(/^\//, '')}`;
      } else {
        footerPartPath = 'word/footer1.xml';
        if (!this.getCurrentXml(footerPartPath)) {
          this.xmlOverrides.set(
            footerPartPath,
            `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p/></w:ftr>`,
          );
          this.ensureContentTypeOverride(
            '/word/footer1.xml',
            'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml',
          );
        }
        const newRelId = this.ensureDocumentRelationship(
          'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer',
          'footer1.xml',
        );
        docXml = patchEnsureFooterReference(docXml, newRelId, op.sectionIndex).xml;
      }

      const footerXml =
        this.getCurrentXml(footerPartPath) ??
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p/></w:ftr>`;
      const patchedFooter = patchFooterPageNumbers(footerXml, {
        enabled: op.enabled,
        position: op.position,
        style: op.style,
      });

      this.xmlOverrides.set(partPath, docXml);
      if (patchedFooter.changed || !this.archive.entries.has(footerPartPath)) {
        this.xmlOverrides.set(footerPartPath, patchedFooter.xml);
      }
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

      const numId = op.enabled ? this.ensureHeadingMultiLevelNumId() : null;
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
      const relId = this.ensureDocumentRelationship(
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
        mediaFile,
      );
      const res = patchInsertImageAfter(
        target.xml,
        target.element,
        relId,
        op.widthPx,
        op.heightPx,
        op.alt ?? 'Image',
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
      const previous = this.snapshot();
      const { paraId: parentParaId } = this.ensureCommentParaId(op.parentCommentId);
      const author = op.author?.trim() || this.defaultAuthor;
      const { commentId: replyId } = this.appendWordComment(cleanText, author, parentParaId);

      const docBefore = this.getDocument();
      const parentComment = docBefore.comments.find((c) => c.id === op.parentCommentId);
      if (parentComment?.targetParagraphId) {
        const target = resolveTargetElement(parentComment.targetParagraphId, this.getCurrentXml);
        const anchored = patchAttachCommentToParagraph(target.xml, target.element, replyId);
        this.xmlOverrides.set(target.partPath, anchored.xml);
      }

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
      const candidateParts = this.archive.originalOrder.filter(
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
      const res = patchSplitParagraph(target.xml, target.element, op.offset);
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
      const bodyPt = Math.max(144, doc.pageSetup.widthPt - doc.pageSetup.marginLeftPt - doc.pageSetup.marginRightPt);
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
      const relId = this.ensureDocumentRelationship(
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
        cleanUrl,
        'External',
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
      const nextCommentsXml = applyXmlPatches(commentsXml, [
        { start: cNode.start, end: cNode.end, replacement: '' },
      ]);
      this.xmlOverrides.set(commentsPath, nextCommentsXml);

      const docXml = this.getCurrentXml('word/document.xml');
      if (docXml) {
        const cleaned = patchRemoveCommentAnchors(docXml, op.commentId);
        this.xmlOverrides.set('word/document.xml', cleaned.xml);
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

      const matching = allParas.filter((p) => regex.test(p.plainText));
      if (matching.length === 0) return { changed: false, count: 0 };

      let totalReplacements = 0;

      for (const p of matching) {
        regex.lastIndex = 0;
        const hits = p.plainText.match(regex)?.length ?? 0;
        const nextText = p.plainText.replace(regex, op.replace);
        const target = resolveTargetElement(p.id, this.getCurrentXml);
        const res = patchParagraphText(target.xml, target.element, nextText, {
          trackChanges: op.trackChanges,
          author: op.author ?? this.defaultAuthor,
        });
        if (res.changed) {
          if (!totalReplacements) this.pushUndoSnapshot();
          this.xmlOverrides.set(target.partPath, res.xml);
          totalReplacements += hits;
        }
      }

      if (!totalReplacements) return { changed: false, count: 0 };
      const record: ChangeRecord = {
        id: `chg-${this.changeSeq++}`,
        targetId: 'document:all',
        targetLabel: `全文替换 (${matching.length} 处段落)`,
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
        const data = xml === undefined ? this.binaryAdditions.get(path) : encodeUtf8(xml);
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
