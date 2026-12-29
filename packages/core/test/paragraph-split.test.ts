import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { createSampleDocx, IntactDocxSession, type ParagraphBlock } from '../src/index.js';

const original = createSampleDocx();
const part = 'word/document.xml';
const sampleXml = strFromU8(unzipSync(original)[part]);

function fixture(content: string) {
  const xml = sampleXml.replace(/<w:p w14:paraId="10000002">[\s\S]*?<\/w:p>/,
    () => `<w:p w14:paraId="10000002">${content}</w:p>`);
  return IntactDocxSession.fromBuffer(zipSync({ ...unzipSync(original), [part]: strToU8(xml) }));
}

function paragraph(session: IntactDocxSession, index: number) {
  const block = session.getDocument().blocks[index];
  if (block.type !== 'paragraph') throw new Error('Expected a paragraph');
  return block;
}

// Compare what each character actually looks like after a save and reopen.
// A well-formed XML file can still have lost the formatting of an entire run.
function styledCharacters(p: ParagraphBlock) {
  return p.segments.flatMap(s => s.kind === 'text'
    ? Array.from(s.text, char => ({ char, format: s.format, hyperlink: s.hyperlink }))
    : []);
}

function splitAndReopen(session: IntactDocxSession, offset: number) {
  const before = paragraph(session, 1);
  const result = session.applyEdit({ type: 'splitParagraph', targetId: before.id, offset });
  expect(result.focusTargetId).toBe('body:p:2');
  const { bytes, report } = session.exportAndVerify();
  expect(report.xmlErrors).toEqual([]);
  expect(report.untouchedSha256Verified).toBe(true);
  const reopened = IntactDocxSession.fromBuffer(bytes);
  const left = paragraph(reopened, 1);
  const right = paragraph(reopened, 2);
  expect(left.plainText).toBe(before.plainText.slice(0, offset));
  expect(right.plainText).toBe(before.plainText.slice(offset));
  expect([...styledCharacters(left), ...styledCharacters(right)]).toEqual(styledCharacters(before));
  return { left, right, xml: strFromU8(unzipSync(bytes)[part]) };
}

describe('Enter preserves the formatting of both paragraphs', () => {
  it.each([0, 4, 9, 12, 18])('splits the mixed-format sample at offset %i', offset => {
    const session = IntactDocxSession.fromBuffer(original);
    const { xml } = splitAndReopen(session, offset);
    expect(xml.match(/w14:paraId="10000002"/g)).toHaveLength(1);
    expect(session.undo()).toBe(true);
    expect(session.isDirty()).toBe(false);
    expect(session.redo()).toBe(true);
    expect(strFromU8(unzipSync(session.exportAndVerify().bytes)[part])).toBe(xml);
  });

  it('keeps spaces, entities, inline breaks, tabs and the styling of multi-text runs', () => {
    const props = '<w:rPr><w:i/><w:u w:val="single"/><w:sz w:val="32"/></w:rPr>';
    const run = `<w:r w:rsidR="ABCD0123">${props}<w:t>A&amp; B</w:t><w:tab/><w:t>中</w:t><w:br/><w:t>😊尾</w:t></w:r>`;
    for (const offset of [1, 2, 3, 4, 5, 6, 7, 9, 10]) {
      const { xml } = splitAndReopen(fixture(run), offset);
      if (offset === 2) expect(xml).toContain('<w:t xml:space="preserve"> B</w:t>');
      if (offset === 3) expect(xml).toContain('<w:t xml:space="preserve">A&amp; </w:t>');
    }
  });

  it('keeps hyperlink wrappers, bookmarks and a protected equation without duplicating them', () => {
    const math = '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>';
    const link = '<w:hyperlink w:anchor="here"><w:r><w:rPr><w:u/></w:rPr><w:t>查看这里</w:t></w:r></w:hyperlink>';
    const source = `<w:bookmarkStart w:id="8" w:name="here"/>${link}${math}<w:bookmarkEnd w:id="8"/>`;
    const { xml, right } = splitAndReopen(fixture(source), 2);
    expect(xml.match(/<w:hyperlink w:anchor="here">/g)).toHaveLength(2);
    expect(xml.match(/<w:bookmarkStart /g)).toHaveLength(1);
    expect(xml.match(/<w:bookmarkEnd /g)).toHaveLength(1);
    expect(xml.split(math)).toHaveLength(2);
    expect(right.segments.some(s => s.kind === 'protected' && s.category === 'equation')).toBe(true);
  });

  it('keeps the bookmark and comment starts with the following text at a run boundary', () => {
    const start = '<w:bookmarkStart w:id="4" w:name="target"/><w:commentRangeStart w:id="1"/>';
    const marked = start + '<w:r><w:t>标注</w:t></w:r><w:commentRangeEnd w:id="1"/><w:bookmarkEnd w:id="4"/>';
    const { left, right, xml } = splitAndReopen(fixture('<w:r><w:t>前言</w:t></w:r>' + marked), 2);
    expect(left.commentIds ?? []).toEqual([]);
    expect(right.commentIds).toEqual(['1']);
    expect(xml).toContain(marked);
  });

  it('keeps the section after the text and the page break only on the first paragraph', () => {
    const props = '<w:pPr><w:pageBreakBefore/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr>';
    const { left, right } = splitAndReopen(fixture(props + '<w:r><w:t>分节</w:t></w:r>'), 1);
    expect(left.hasSectionBreak).toBeFalsy();
    expect(right.hasSectionBreak).toBe(true);
    expect(left.pageBreakBefore).toBe(true);
    expect(right.pageBreakBefore).toBeFalsy();
  });

  it('splits a tracked insertion into distinct revisions with matching authors and styling', () => {
    const ins = '<w:ins w:id="27" w:author="Editor"><w:r><w:rPr><w:b/></w:rPr><w:t>修订内容</w:t></w:r></w:ins>';
    const { left, right } = splitAndReopen(fixture(ins), 2);
    expect(left.segments[0]).toMatchObject({ trackChange: { type: 'ins', id: '27', author: 'Editor' } });
    expect(right.segments[0]).toMatchObject({ trackChange: { type: 'ins', id: '28', author: 'Editor' } });
  });

  it('leaves a protected field intact and does not add undo history on refusal', () => {
    const field = '<w:fldSimple w:instr="AUTHOR"><w:r><w:t>作者</w:t></w:r></w:fldSimple>';
    const session = fixture(field);
    expect(() => session.applyEdit({ type: 'splitParagraph', targetId: 'body:p:1', offset: 1 })).toThrow(/域/);
    expect(session.canUndo()).toBe(false);
    expect(session.isDirty()).toBe(false);
    expect(strFromU8(unzipSync(session.exportAndVerify().bytes)[part])).toContain(field);
  });

  it('preserves the formatted parts of a split inside a table cell', () => {
    const session = IntactDocxSession.fromBuffer(original);
    const targetId = 'body:t:0:r:0:c:0:p:0';
    session.applyEdit({ type: 'formatParagraph', targetId, range: { start: 2, end: 4 }, format: { italic: true } });
    const cell = (s: IntactDocxSession) => {
      const table = s.getDocument().blocks.find(b => b.type === 'table');
      if (!table || table.type !== 'table') throw new Error('Expected table');
      return table.rows[0].cells[0].paragraphs;
    };
    const before = styledCharacters(cell(session)[0]);
    const result = session.applyEdit({ type: 'splitParagraph', targetId, offset: 1 });
    expect(result.focusTargetId).toBe('body:t:0:r:0:c:0:p:1');
    const after = cell(IntactDocxSession.fromBuffer(session.exportAndVerify().bytes));
    expect(after.map(p => p.plainText)).toEqual(['模', '块名称']);
    expect(after.flatMap(styledCharacters)).toEqual(before);
  });
});
