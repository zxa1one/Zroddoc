import { unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { createSampleDocx, IntactDocxSession } from '../src/index.js';

const original = createSampleDocx();
const targetId = 'body:p:1';
const open = () => IntactDocxSession.fromBuffer(original, { fileName: '初稿.docx' });

function edit(session: IntactDocxSession, newText: string) {
  expect(session.applyEdit({ type: 'editParagraphText', targetId, newText }).changed).toBe(true);
}

function save(session: IntactDocxSession, name = session.getDocument().fileName) {
  const result = session.exportAndVerify();
  expect(result.report).toMatchObject({ validZip: true, untouchedSha256Verified: true, xmlErrors: [] });
  session.markSaved(name, result.bytes.byteLength);
  expect(session.getChanges()).toEqual([]);
  expect(session.isDirty()).toBe(false);
  return result;
}

function text(session: IntactDocxSession) {
  const p = session.getDocument().blocks[1];
  if (p.type !== 'paragraph') throw new Error('Expected a paragraph');
  return p.plainText;
}

describe('save points within an open document', () => {
  it('keeps undo across repeated saves and reports the inverse diff until redo', () => {
    const s = open();
    const before = text(s);
    edit(s, '已保存');
    const first = save(s);
    const again = save(s);
    expect(again.report.originalBytes).toBe(first.bytes.byteLength);
    expect(again.report.modifiedEntries).toEqual([]);
    expect(again.report.untouchedEntries).toBe(again.report.totalEntries);
    expect(s.undo()).toBe(true);
    expect(s.isDirty()).toBe(true);
    expect(text(s)).toBe(before);
    expect(s.getChanges()).toMatchObject([{ before: '已保存', after: before }]);
    expect(s.canUndo()).toBe(false);
    expect(s.exportAndVerify().report.modifiedEntries).toEqual(['word/document.xml']);
    expect(s.redo()).toBe(true);
    expect(s.isDirty()).toBe(false);
    expect(s.getChanges()).toEqual([]);
    expect(text(s)).toBe('已保存');
  });

  it('keeps redo when saving from the middle of history and anchors reset to Save As', () => {
    const s = open();
    edit(s, '甲');
    edit(s, '乙');
    save(s);
    s.undo();
    save(s, '副本.docx');
    expect(s.canUndo()).toBe(true);
    expect(s.applyEdit({ type: 'replaceAll', find: '甲', replace: '甲' }).changed).toBe(false);
    expect(s.redo()).toBe(true);
    expect(s.getChanges()).toMatchObject([{ before: '甲', after: '乙' }]);
    s.resetAllChanges();
    expect(text(s)).toBe('甲');
    expect(s.isDirty()).toBe(false);
    expect(s.undo()).toBe(true);
    expect(text(s)).toBe('乙');
    expect(s.getDocument().fileName).toBe('副本.docx');
    expect(s.redo()).toBe(true);
    expect(text(s)).toBe('甲');
    expect(s.isDirty()).toBe(false);
  });

  it('distinguishes an edit branch from the save point at the same undo depth', () => {
    const s = open();
    edit(s, '共同起点');
    edit(s, '原分支');
    save(s);
    s.undo();
    edit(s, '新分支');
    expect(s.canRedo()).toBe(false);
    expect(s.isDirty()).toBe(true);
    expect(s.getChanges()).toMatchObject([
      { before: '原分支', after: '共同起点' },
      { before: '共同起点', after: '新分支' },
    ]);
    s.resetAllChanges();
    expect(text(s)).toBe('原分支');
    edit(s, '再次修改');
    s.resetAllChanges();
    expect(text(s)).toBe('原分支');
    s.undo();
    expect(text(s)).toBe('再次修改');
  });

  it('removes and reinstates image, relationships and comment parts across saves', () => {
    const s = open();
    s.applyEdit({ type: 'addComment', targetId, text: '批注' });
    s.applyEdit({
      type: 'insertImageAfter', targetId, ext: 'png', widthPx: 1, heightPx: 1,
      bytes: Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==', 'base64'),
    });
    const rich = save(s);
    const image = rich.report.modifiedEntries.find(name => name.startsWith('word/media/'));
    expect(image).toBeDefined();
    expect(s.getDocument().compatibility.totalZipEntries).toBe(rich.report.totalEntries);
    edit(s, '仅改正文');
    expect(s.exportAndVerify().report.modifiedEntries).toEqual(['word/document.xml']);
    s.undo();
    expect(s.isDirty()).toBe(false);
    s.undo();
    s.undo();
    const reverted = save(s);
    expect(reverted.report.modifiedEntries).toContain(image);
    expect(unzipSync(reverted.bytes)).toEqual(unzipSync(original));
    expect(s.redo()).toBe(true);
    expect(s.redo()).toBe(true);
    expect(unzipSync(save(s).bytes)).toEqual(unzipSync(rich.bytes));
  });

  it('keeps reset available past the 100-step history limit', () => {
    const s = open();
    edit(s, '保留版本');
    save(s);
    for (let i = 0; i < 103; i++) edit(s, String(i));
    s.resetAllChanges();
    expect(text(s)).toBe('保留版本');
    expect(s.isDirty()).toBe(false);
    for (let i = 0; i < 100; i++) expect(s.undo()).toBe(true);
    expect(s.undo()).toBe(false);
    save(s);
    expect(s.redo()).toBe(true);
    expect(s.getChanges()).toHaveLength(1);
    expect(s.undo()).toBe(true);
    expect(s.isDirty()).toBe(false);
  });
});
