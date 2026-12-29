import type {
  ChangeRecord,
  DocxDocumentModel,
  EditOperation,
  ParagraphBlock,
  SaveVerificationReport,
} from '../types.js';
import { sha256Hex } from '../utils/sha256.js';
import {
  applyXmlPatches,
  escapeXmlAttr,
  findChildren,
  getAttr,
  parseXml,
  validateXmlWellFormed,
} from '../xml/surgicalXml.js';
import {
  openSurgicalZip,
  readZipText,
  writeSurgicalZip,
  type SurgicalZipArchive,
} from '../zip/surgicalZip.js';
import { parseDocxArchive } from './parser.js';
import {
  patchCloneTableRow,
  patchDeleteParagraph,
  patchDeleteTableRow,
  patchInsertImageAfter,
  patchInsertPageBreakAfter,
  patchInsertParagraphAfter,
  patchInsertTableAfter,
  patchParagraphFormat,
  patchParagraphLayout,
  patchParagraphText,
  patchResolveAllTrackChanges,
  patchSetTableCellShading,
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

export class IntactDocxSession {
  private readonly archive: SurgicalZipArchive;
  private readonly fileName: string;
  private readonly installedFonts?: string[];
  private readonly defaultAuthor: string;

  private xmlOverrides = new Map<string, string>();
  private binaryAdditions = new Map<string, Uint8Array>();
  private changes: ChangeRecord[] = [];
  private undoStack: HistorySnapshot[] = [];
  private redoStack: HistorySnapshot[] = [];
  private cachedDoc: DocxDocumentModel | null = null;
  private changeSeq = 1;
  private assetSeq = 1;

  private constructor(archive: SurgicalZipArchive, options: SessionOptions) {
    this.archive = archive;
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

  getChanges(): ChangeRecord[] {
    return [...this.changes];
  }

  isDirty(): boolean {
    return this.xmlOverrides.size > 0 || this.binaryAdditions.size > 0;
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

  private pushUndoSnapshot(): void {
    this.undoStack.push({
      xmlOverrides: cloneMap(this.xmlOverrides),
      binaryAdditions: new Map(this.binaryAdditions.entries()),
      changes: [...this.changes],
    });
    if (this.undoStack.length > 100) this.undoStack.shift();
    this.redoStack = [];
  }

  undo(): boolean {
    const snap = this.undoStack.pop();
    if (!snap) return false;
    this.redoStack.push({
      xmlOverrides: cloneMap(this.xmlOverrides),
      binaryAdditions: new Map(this.binaryAdditions.entries()),
      changes: [...this.changes],
    });
    this.xmlOverrides = snap.xmlOverrides;
    this.binaryAdditions = snap.binaryAdditions;
    this.changes = snap.changes;
    this.cachedDoc = null;
    return true;
  }

  redo(): boolean {
    const snap = this.redoStack.pop();
    if (!snap) return false;
    this.undoStack.push({
      xmlOverrides: cloneMap(this.xmlOverrides),
      binaryAdditions: new Map(this.binaryAdditions.entries()),
      changes: [...this.changes],
    });
    this.xmlOverrides = snap.xmlOverrides;
    this.binaryAdditions = snap.binaryAdditions;
    this.changes = snap.changes;
    this.cachedDoc = null;
    return true;
  }

  resetAllChanges(): void {
    if (!this.isDirty()) return;
    this.pushUndoSnapshot();
    this.xmlOverrides = new Map();
    this.binaryAdditions = new Map();
    this.changes = [];
    this.cachedDoc = null;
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

  private ensureDocumentRelationship(typeUri: string, target: string): string {
    const relsPath = 'word/_rels/document.xml.rels';
    let relsXml =
      this.getCurrentXml(relsPath) ??
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`;
    const parsed = parseXml(relsXml);
    if (!parsed.root) throw new Error('Invalid document.xml.rels');

    const rels = findChildren(parsed.root, 'Relationship');
    const existing = rels.find(
      (r) => getAttr(r, 'Type') === typeUri && getAttr(r, 'Target') === target,
    );
    if (existing) return getAttr(existing, 'Id')!;

    const usedIds = new Set(rels.map((r) => getAttr(r, 'Id') ?? ''));
    let num = rels.length + 100;
    while (usedIds.has(`rId${num}`)) num++;
    const newId = `rId${num}`;

    const relTag = `<Relationship Id="${newId}" Type="${escapeXmlAttr(typeUri)}" Target="${escapeXmlAttr(target)}"/>`;
    relsXml = parsed.root.selfClosing
      ? relsXml.replace(/\/>$/, `>${relTag}</Relationships>`)
      : applyXmlPatches(relsXml, [
          { start: parsed.root.closeTagStart, end: parsed.root.closeTagStart, replacement: relTag },
        ]);
    this.xmlOverrides.set(relsPath, relsXml);
    return newId;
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

  applyEdit(op: EditOperation): { changed: boolean; change?: ChangeRecord; count?: number } {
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
      this.pushUndoSnapshot();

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
        spaceBeforePt: op.layout.spaceBeforePt,
        spaceAfterPt: op.layout.spaceAfterPt,
        headingLevel: op.layout.headingLevel,
        listNumId,
      });
      if (!res.changed) {
        this.undoStack.pop();
        return { changed: false };
      }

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

      this.pushUndoSnapshot();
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
          this.xmlOverrides.set(target.partPath, res.xml);
          totalReplacements += hits;
        }
      }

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
  exportAndVerify(): { bytes: Uint8Array; report: SaveVerificationReport } {
    const outputBytes = writeSurgicalZip(this.archive, this.xmlOverrides, this.binaryAdditions);
    const modifiedEntries = [
      ...Array.from(this.xmlOverrides.keys()),
      ...Array.from(this.binaryAdditions.keys()),
    ].sort();

    let validZip = false;
    const validXmlParts: string[] = [];
    const xmlErrors: string[] = [];
    let untouchedEntries = 0;
    let untouchedSha256Verified = true;

    try {
      const reopened = openSurgicalZip(outputBytes);
      validZip = true;

      for (const path of this.archive.originalOrder) {
        const outBuf = reopened.entries.get(path);
        if (!outBuf) {
          untouchedSha256Verified = false;
          xmlErrors.push(`Missing entry in output archive: ${path}`);
          continue;
        }
        if (this.xmlOverrides.has(path)) {
          const outXml = readZipText(reopened, path) ?? '';
          const check = validateXmlWellFormed(outXml);
          if (check.ok) validXmlParts.push(path);
          else xmlErrors.push(`${path}: ${check.error}`);
        } else {
          untouchedEntries++;
          const origHash = this.archive.originalHashes.get(path);
          const outHash = sha256Hex(outBuf);
          if (origHash !== outHash) {
            untouchedSha256Verified = false;
            xmlErrors.push(`Untouched entry SHA-256 mismatch: ${path}`);
          }
        }
      }

      // Also validate any newly created XML parts (e.g. word/numbering.xml)
      for (const [path] of this.xmlOverrides.entries()) {
        if (this.archive.entries.has(path)) continue;
        const outXml = readZipText(reopened, path) ?? '';
        const check = validateXmlWellFormed(outXml);
        if (check.ok) validXmlParts.push(path);
        else xmlErrors.push(`${path}: ${check.error}`);
      }
    } catch (err) {
      validZip = false;
      untouchedSha256Verified = false;
      xmlErrors.push(err instanceof Error ? err.message : String(err));
    }

    const totalEntries =
      this.archive.originalOrder.length +
      Array.from(this.xmlOverrides.keys()).filter((k) => !this.archive.entries.has(k)).length +
      Array.from(this.binaryAdditions.keys()).filter((k) => !this.archive.entries.has(k)).length;

    return {
      bytes: outputBytes,
      report: {
        validZip,
        validXmlParts,
        xmlErrors,
        totalEntries,
        untouchedEntries,
        modifiedEntries,
        untouchedSha256Verified,
        originalBytes: this.archive.originalByteLength,
        outputBytes: outputBytes.byteLength,
        byteDelta: outputBytes.byteLength - this.archive.originalByteLength,
      },
    };
  }
}
