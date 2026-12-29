import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { createNewDocx, createSampleDocx, IntactDocxSession } from '../src/index.js';

const part = 'word/document.xml';
const first = '<w:p><w:r><w:t>前文</w:t></w:r></w:p>';
const second = '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>后文</w:t></w:r></w:p>';
const table = '<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>';

function fromBody(body: string) {
  const entries = unzipSync(createNewDocx('blank'));
  const xml = strFromU8(entries[part]).replace(/<w:body>[\s\S]*?<\/w:body>/, () => `<w:body>${body}</w:body>`);
  entries[part] = strToU8(xml);
  return IntactDocxSession.fromBuffer(zipSync(entries));
}

function documentXml(session: IntactDocxSession) {
  return strFromU8(unzipSync(session.exportAndVerify().bytes)[part]);
}

function merge(session: IntactDocxSession, targetId: string) {
  return session.applyEdit({ type: 'mergeParagraphWithPrevious', targetId });
}

function expectNoMerge(session: IntactDocxSession, targetId: string) {
  const before = documentXml(session);
  const changes = session.getChanges();
  const history = () => [session.isDirty(), session.canUndo(), session.canRedo()];
  const prior = history();
  expect(merge(session, targetId)).toEqual({ changed: false });
  expect(documentXml(session)).toBe(before);
  expect(session.getChanges()).toEqual(changes);
  expect(history()).toEqual(prior);
}

describe('Backspace at the beginning of a paragraph', () => {
  it('does not move the second sample heading across the table', () => {
    const session = IntactDocxSession.fromBuffer(createSampleDocx());
    expect(session.getDocument().blocks[3].type).toBe('table');
    expectNoMerge(session, 'body:p:3');
  });

  it('uses the current structure after inserting a table, undoing and redoing', () => {
    const session = fromBody(first + second);
    session.applyEdit({ type: 'insertTableAfter', targetId: 'body:p:0', rows: 2, cols: 2 });
    expectNoMerge(session, 'body:p:1');
    expect(session.undo()).toBe(true);
    expect(session.redo()).toBe(true);
    expectNoMerge(session, 'body:p:1');
    expect(session.undo()).toBe(true);
    expect(merge(session, 'body:p:1')).toMatchObject({ changed: true, focusOffset: 2 });
  });

  it('keeps the redo stack when Backspace is blocked', () => {
    const session = fromBody(first + table + second);
    session.applyEdit({ type: 'editParagraphText', targetId: 'body:p:1', newText: '新文字' });
    expect(session.undo()).toBe(true);
    expectNoMerge(session, 'body:p:1');
    expect(session.redo()).toBe(true);
    expect(session.getDocument().blocks[2]).toMatchObject({ plainText: '新文字' });
  });

  it.each([
    ['a nested table', table],
    ['a content control', '<w:sdt><w:sdtContent><w:p/></w:sdtContent></w:sdt>'],
  ])('does not skip %s inside a cell', (_, barrier) => {
    const session = fromBody(`<w:tbl><w:tr><w:tc>${first}${barrier}${second}</w:tc></w:tr></w:tbl>`);
    expectNoMerge(session, 'body:t:0:r:0:c:0:p:1');
  });

  it('does not cross into or out of a content control', () => {
    const session = fromBody(`${first}<w:sdt><w:sdtContent>${second}</w:sdtContent></w:sdt>${first}`);
    expectNoMerge(session, 'body:p:1');
    expectNoMerge(session, 'body:p:2');
  });

  it('does not pull text from the next section into the preceding one', () => {
    const session = fromBody('<w:p><w:pPr><w:sectPr/></w:pPr></w:p>' + second);
    expectNoMerge(session, 'body:p:1');
  });

  it('merges adjacent paragraphs after a table and preserves styling, cursor and undo', () => {
    const session = fromBody(table + first + '\n  ' + second);
    const before = documentXml(session);
    expect(merge(session, 'body:p:1')).toMatchObject({
      changed: true, focusTargetId: 'body:p:0', focusOffset: 2,
    });
    const { bytes, report } = session.exportAndVerify();
    expect(report.xmlErrors).toEqual([]);
    expect(report.untouchedSha256Verified).toBe(true);
    expect(IntactDocxSession.fromBuffer(bytes).getDocument().blocks).toMatchObject([
      { type: 'table' },
      { plainText: '前文后文', segments: [{ text: '前文' }, { text: '后文', format: { bold: true } }] },
    ]);
    expect(session.undo()).toBe(true);
    expect(documentXml(session)).toBe(before);
  });

  it('merges within the same cell but never into a different cell', () => {
    const session = fromBody(`<w:tbl><w:tr><w:tc>${first}</w:tc><w:tc>${first}${second}</w:tc></w:tr></w:tbl>`);
    const prefix = 'body:t:0:r:0:c:1:p:';
    expectNoMerge(session, prefix + '0');
    expect(merge(session, prefix + '1')).toMatchObject({
      changed: true, focusTargetId: prefix + '0', focusOffset: 2,
    });
    const [block] = IntactDocxSession.fromBuffer(session.exportAndVerify().bytes).getDocument().blocks;
    if (block.type !== 'table') throw new Error('Expected table');
    expect(block.rows[0].cells.map(c => c.paragraphs.map(p => p.plainText))).toEqual([['前文'], ['前文后文']]);
  });
});
