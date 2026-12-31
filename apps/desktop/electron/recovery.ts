import { randomUUID } from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { IntactDocxSession, type DocxDocumentModel, type EditOperation, type SessionOptions } from '@intact-office/core';

export type ParagraphDraft = Extract<EditOperation, { type: 'editParagraphText' }>;

export interface Snapshot {
  path: string;
  name: string;
  modified: Date;
}

function snapshotName({ fileName, saveExtension }: DocxDocumentModel): string {
  const stem = path.basename(fileName).replace(/(?:\.doc[xm])+$/i, '').replace(/[\x00-\x1f\\/:]/g, '_');
  // Leave space for the UUID and extension even on byte-limited filesystems.
  let short = '';
  for (const char of stem) {
    if (Buffer.byteLength(short + char) > 180) break;
    short += char;
  }
  return `${randomUUID()}--${short || '未命名文档'}.${saveExtension}`;
}

export function listSnapshots(directory: string): Snapshot[] {
  if (!fs.existsSync(directory)) return [];
  const found: Snapshot[] = [];
  for (const entry of fs.readdirSync(directory, { withFileTypes: true })) {
    if (!entry.isFile()) continue;
    const match = /^[0-9a-f-]{36}--(.+\.doc[xm])$/i.exec(entry.name);
    // The first desktop build wrote tab-1.docx, tab-2.docx, etc.
    if (!match && !/^tab-\d+\.docx$/i.test(entry.name)) continue;
    const file = path.join(directory, entry.name);
    const stat = fs.statSync(file, { throwIfNoEntry: false });
    if (stat) found.push({ path: file, name: match?.[1] ?? entry.name, modified: stat.mtime });
  }
  return found.sort((a, b) => b.modified.getTime() - a.modified.getTime());
}

export function openSnapshot(snapshot: Snapshot, options: SessionOptions = {}) {
  return IntactDocxSession.fromBuffer(fs.readFileSync(snapshot.path), {
    ...options,
    fileName: snapshot.name.replace(/(\.doc[xm])$/i, '（已恢复）$1'),
  });
}

export function writeAtomic(file: string, bytes: Uint8Array, recovery = false) {
  const dir = path.dirname(file);
  if (recovery) fs.mkdirSync(dir, { recursive: true, mode: 0o700 });
  const tmp = path.join(dir, `.${randomUUID()}.tmp`);
  try {
    fs.writeFileSync(tmp, bytes, { flag: 'wx', mode: recovery ? 0o600 : fs.statSync(file, { throwIfNoEntry: false })?.mode ?? 0o666, flush: true });
    fs.renameSync(tmp, file);
  } finally {
    fs.rmSync(tmp, { force: true });
  }
}

/** One recovery file per open document, independent of transient UI tab IDs. */
export class TabRecovery {
  readonly path: string;
  readonly recovered: boolean;
  private draft?: ParagraphDraft;
  private idle?: NodeJS.Timeout;
  private deadline?: NodeJS.Timeout;
  private warned = false;

  constructor(
    directory: string,
    private session: IntactDocxSession,
    private onFailure: (error: unknown) => void,
    source?: Snapshot,
  ) {
    this.path = source?.path ?? path.join(directory, snapshotName(session.getDocument()));
    this.recovered = !!source;
  }

  get dirty() {
    return this.recovered || !!this.draft || this.session.isDirty();
  }

  setDraft(draft: ParagraphDraft | null) {
    this.draft = draft ?? undefined;
    this.changed();
  }

  commitDraft() {
    if (!this.draft) return;
    this.session.applyEdit(this.draft);
    this.setDraft(null);
  }

  changed() {
    if (!this.dirty) {
      this.clear();
      return;
    }
    clearTimeout(this.idle);
    this.idle = setTimeout(this.flush, 2000);
    this.deadline ??= setTimeout(this.flush, 30_000);
  }

  private cancelTimers() {
    clearTimeout(this.idle);
    clearTimeout(this.deadline);
    this.idle = this.deadline = undefined;
  }

  flush = () => {
    if (!this.deadline) return;
    this.cancelTimers();
    try {
      const { bytes, report } = this.session.exportAndVerify(this.draft);
      if (!report.validZip || !report.untouchedSha256Verified || report.xmlErrors.length) {
        throw new Error('恢复副本校验未通过');
      }
      writeAtomic(this.path, bytes, true);
      this.warned = false;
    } catch (error) {
      // Leave the previous good snapshot intact and retry independently of other tabs.
      this.deadline = setTimeout(this.flush, 30_000);
      if (!this.warned) this.onFailure(error);
      this.warned = true;
    }
  };

  clear() {
    this.cancelTimers();
    try {
      fs.rmSync(this.path, { force: true });
    } catch (error) {
      this.onFailure(error);
    }
  }
}
