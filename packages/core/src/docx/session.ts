import type {
  ChangeRecord,
  DocxDocumentModel,
  EditOperation,
  ParagraphBlock,
  SaveVerificationReport,
} from '../types.js';
import { sha256Hex } from '../utils/sha256.js';
import { validateXmlWellFormed } from '../xml/surgicalXml.js';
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
  patchInsertParagraphAfter,
  patchParagraphFormat,
  patchParagraphLayout,
  patchParagraphText,
  resolveTargetElement,
} from './patcher.js';

interface HistorySnapshot {
  xmlOverrides: Map<string, string>;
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
  private changes: ChangeRecord[] = [];
  private undoStack: HistorySnapshot[] = [];
  private redoStack: HistorySnapshot[] = [];
  private cachedDoc: DocxDocumentModel | null = null;
  private changeSeq = 1;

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
      });
    }
    return this.cachedDoc;
  }

  getChanges(): ChangeRecord[] {
    return [...this.changes];
  }

  isDirty(): boolean {
    return this.xmlOverrides.size > 0;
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
      changes: [...this.changes],
    });
    this.xmlOverrides = snap.xmlOverrides;
    this.changes = snap.changes;
    this.cachedDoc = null;
    return true;
  }

  redo(): boolean {
    const snap = this.redoStack.pop();
    if (!snap) return false;
    this.undoStack.push({
      xmlOverrides: cloneMap(this.xmlOverrides),
      changes: [...this.changes],
    });
    this.xmlOverrides = snap.xmlOverrides;
    this.changes = snap.changes;
    this.cachedDoc = null;
    return true;
  }

  resetAllChanges(): void {
    if (!this.isDirty()) return;
    this.pushUndoSnapshot();
    this.xmlOverrides = new Map();
    this.changes = [];
    this.cachedDoc = null;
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
      const res = patchParagraphLayout(target.xml, target.element, op.layout);
      if (!res.changed) return { changed: false };

      this.pushUndoSnapshot();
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
    const outputBytes = writeSurgicalZip(this.archive, this.xmlOverrides);
    const modifiedEntries = Array.from(this.xmlOverrides.keys()).sort();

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
        totalEntries: this.archive.originalOrder.length,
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
