import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createSampleDocx, IntactDocxSession } from '@intact-office/core';
import { listSnapshots, openSnapshot, TabRecovery, type ParagraphDraft } from '../electron/recovery.js';

const original = createSampleDocx();
function draft(newText: string): ParagraphDraft {
  return { type: 'editParagraphText', targetId: 'body:p:1', newText };
}

describe('local recovery files', () => {
  let directory: string;
  let session: IntactDocxSession;
  let recovery: TabRecovery;
  const warn = vi.fn();

  beforeEach(() => {
    vi.useFakeTimers();
    warn.mockClear();
    directory = fs.mkdtempSync(path.join(os.tmpdir(), 'intact-recovery-'));
    session = IntactDocxSession.fromBuffer(original, { fileName: '报告.docx' });
    recovery = new TabRecovery(directory, session, warn);
  });

  afterEach(() => {
    vi.restoreAllMocks();
    vi.useRealTimers();
    fs.rmSync(directory, { recursive: true, force: true });
  });

  const readDraft = () => openSnapshot(listSnapshots(directory)[0]).getDocument().blocks[1];

  it('backs up a focused paragraph over previous edits without changing live history', () => {
    session.applyEdit({ ...draft('新标题'), targetId: 'body:p:0' });
    session.applyEdit(draft('可重做'));
    session.undo();
    const before = session.getDocument();
    recovery.setDraft(draft('输入中'));
    vi.advanceTimersByTime(1999);
    expect(listSnapshots(directory)).toHaveLength(0);
    vi.advanceTimersByTime(1);
    const saved = openSnapshot(listSnapshots(directory)[0]).getDocument();
    expect(saved.blocks[0]).toMatchObject({ plainText: '新标题' });
    expect(saved.blocks[1]).toMatchObject({ plainText: '输入中' });
    expect(session.getDocument()).toBe(before);
    expect(session.getChanges()).toHaveLength(1);
    expect(session.redo()).toBe(true);
    expect(session.getDocument().blocks[1]).toMatchObject({ plainText: '可重做' });
    expect(warn).not.toHaveBeenCalled();
  });

  it('limits continuous typing to 30s between attempts and cancels pending writes on discard', () => {
    for (let i = 0; i < 30; i++) {
      recovery.setDraft(draft(String(i)));
      vi.advanceTimersByTime(1000);
    }
    expect(readDraft()).toMatchObject({ plainText: '29' });
    expect(session.isDirty()).toBe(false);
    recovery.setDraft(draft('取消'));
    recovery.setDraft(null);
    expect(recovery.dirty).toBe(false);
    vi.advanceTimersByTime(60_000);
    expect(listSnapshots(directory)).toEqual([]);
  });

  it('keeps concurrent copies, legacy files and long names distinct and ignores non-snapshots', () => {
    const other = new TabRecovery(directory, session, warn);
    const longName = new TabRecovery(directory, IntactDocxSession.fromBuffer(original, {
      fileName: '测'.repeat(200) + '.docm',
    }), warn);
    for (const tab of [recovery, other, longName]) tab.setDraft(draft('备份'));
    vi.advanceTimersByTime(2000);
    for (const name of ['tab-1.docx', '.unfinished.tmp', 'private.docx']) {
      fs.writeFileSync(path.join(directory, name), original);
    }
    fs.symlinkSync(recovery.path, path.join(directory, 'tab-2.docx'));
    const files = listSnapshots(directory);
    expect(files).toHaveLength(4);
    expect(files.filter(f => f.name === '报告.docx')).toHaveLength(2);
    expect(files.some(f => f.name.endsWith('.docm'))).toBe(true);
    expect(files.some(f => f.name === 'tab-1.docx')).toBe(true);
    expect(warn).not.toHaveBeenCalled();
  });

  it('keeps the previous valid file on failure and retries without touching other tabs', () => {
    recovery.setDraft(draft('上一次'));
    vi.advanceTimersByTime(2000);
    const first = fs.readFileSync(recovery.path);
    const fail = () => { throw new Error('write failed'); };
    vi.spyOn(fs, 'renameSync').mockImplementationOnce(fail).mockImplementationOnce(fail);
    recovery.setDraft(draft('下一次'));
    vi.advanceTimersByTime(32_000);
    expect(warn).toHaveBeenCalledTimes(1);
    expect(fs.readFileSync(recovery.path)).toEqual(first);
    expect(fs.readdirSync(directory)).toHaveLength(1);
    vi.advanceTimersByTime(30_000);
    expect(readDraft()).toMatchObject({ plainText: '下一次' });
  });

  it('updates the same recovery file across repeated crashes until saved or discarded', () => {
    recovery.setDraft(draft('第一轮'));
    recovery.flush();
    const [file] = listSnapshots(directory);
    const copy = openSnapshot(file);
    const next = new TabRecovery(directory, copy, warn, file);
    expect(next.dirty).toBe(true);
    expect(copy.isDirty()).toBe(false);
    next.setDraft(draft('第二轮'));
    next.commitDraft();
    next.flush();
    expect(listSnapshots(directory)).toHaveLength(1);
    expect(readDraft()).toMatchObject({ plainText: '第二轮' });
    next.clear();
    expect(listSnapshots(directory)).toEqual([]);
  });
});
