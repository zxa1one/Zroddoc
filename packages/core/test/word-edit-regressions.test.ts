import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { createSampleDocx, IntactDocxSession, parseXml, renderOmmlToHtml, type ParagraphBlock } from '../src/index.js';

const part = 'word/document.xml';
const targetId = 'body:p:0';
const sample = createSampleDocx();
const run = (text: string) => '<w:r><w:t>' + text + '</w:t></w:r>';
const para = (text: string) => '<w:p>' + run(text) + '</w:p>';

function fixture(body: string) {
  const entries = unzipSync(sample);
  entries[part] = strToU8(strFromU8(entries[part]).replace(/<w:body>[\s\S]*?<\/w:body>/,
    () => '<w:body>' + body + '<w:sectPr/></w:body>'));
  return IntactDocxSession.fromBuffer(zipSync(entries));
}

function content(session: IntactDocxSession, i = 0) {
  return (session.getDocument().blocks[i] as ParagraphBlock).plainText;
}

function exported(session: IntactDocxSession) {
  const { bytes, report } = session.exportAndVerify();
  expect(report.xmlErrors).toEqual([]);
  expect(report.untouchedSha256Verified).toBe(true);
  return { xml: strFromU8(unzipSync(bytes)[part]), reopened: IntactDocxSession.fromBuffer(bytes) };
}

describe('Word text coordinates and protected XML', () => {
  const mixed = '<w:p><w:r><w:t>ab</w:t><w:br/><w:t>cd</w:t><w:tab/><w:t>ef</w:t><w:cr/><w:t>gh</w:t></w:r></w:p>';
  it.each(['abcdefgh', 'a新h', 'ab!\ncd\tef\ngh', 'ab\n!cd\tef\ngh', 'ab\ncd\t!ef\ngh', '\n\t', ''])(
    'round trips a multi-node edit to %j', newText => {
      const s = fixture(mixed);
      expect(content(s)).toBe('ab\ncd\tef\ngh');
      s.applyEdit({ type: 'editParagraphText', targetId, newText });
      expect(content(exported(s).reopened)).toBe(newText);
      expect(s.undo()).toBe(true);
      expect(content(s)).toBe('ab\ncd\tef\ngh');
    });
  it('keeps run siblings, page breaks and text boxes exactly once during formatting and paste', () => {
    const box = '<w:drawing><w:txbxContent>' + para('内部') + '</w:txbxContent></w:drawing>';
    const s = fixture(mixed.replace('<w:br/>', '<w:br/>' + box + '<w:br w:type="page"/>'));
    s.applyEdit({ type: 'formatParagraph', targetId, format: { bold: true }, range: { start: 1, end: 7 } });
    expect(content(s)).toBe('ab\ncd\tef\ngh');
    s.applyEdit({ type: 'pasteRichContent', targetId, offset: 1, endOffset: 7,
      paragraphs: [{ runs: [{ text: '新', format: { italic: true } }] }] });
    s.applyEdit({ type: 'formatParagraph', targetId, format: { underline: true } });
    const { xml, reopened } = exported(s);
    expect(content(reopened)).toBe('a新f\ngh');
    expect(xml.split(box)).toHaveLength(2);
    expect(xml.match(/w:type="page"/g)).toHaveLength(1);
  });
  it('does not carry page/section starts into inserted middle paragraphs', () => {
    const s = fixture('<w:p><w:pPr><w:pageBreakBefore/><w:sectPr/></w:pPr>' + run('甲乙') + '</w:p>');
    s.applyEdit({ type: 'pasteRichContent', targetId, offset: 1,
      paragraphs: ['A','B','C','D'].map(text => ({ runs: [{ text }] })) });
    const { xml, reopened } = exported(s);
    expect(reopened.getDocument().sections).toHaveLength(2);
    expect(xml.match(/<w:pageBreakBefore/g)).toHaveLength(1);
    expect([0,1,2,3].map(i => content(reopened,i))).toEqual(['甲A','B','C','D乙']);
  });
  it('ignores cached simple and split complex page results during edits and replace-all', () => {
    const field = '<w:fldChar w:fldCharType="begin"/><w:instrText> PA</w:instrText><w:instrText>GE </w:instrText>' +
      '<w:fldChar w:fldCharType="separate"/><w:t>83</w:t><w:fldChar w:fldCharType="end"/>';
    const simple = '<w:fldSimple w:instr=" NUMPAGES ">' + run('200') + '</w:fldSimple>';
    const s = fixture('<w:p><w:r><w:t>X</w:t>' + field + '<w:t>共</w:t></w:r>' + simple + run('X') + '</w:p>');
    expect(content(s)).toBe('X共X');
    s.applyEdit({ type: 'editParagraphText', targetId, newText: 'X共X页' });
    s.applyEdit({ type: 'replaceAll', find: 'X', replace: '第' });
    const { xml, reopened } = exported(s);
    expect(content(reopened)).toBe('第共第页');
    expect(xml).toContain(simple);
    expect(xml).toContain(field);
    expect((reopened.getDocument().blocks[0] as ParagraphBlock).segments.filter(x => x.kind === 'field')).toHaveLength(2);
  });
  it('resists splitting a complex field and leaves redo intact after a failed edit', () => {
    const s = fixture('<w:p>' + run('前') + '<w:r><w:fldChar w:fldCharType="begin"/><w:instrText> REF name </w:instrText>' +
      '<w:fldChar w:fldCharType="separate"/></w:r>' + run('目标') + '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>');
    s.applyEdit({ type: 'formatParagraph', targetId, format: { italic: true } });
    s.undo();
    expect(() => s.applyEdit({ type: 'splitParagraph', targetId, offset: 2 })).toThrow(/域/);
    expect(s.canUndo()).toBe(false);
    expect(s.canRedo()).toBe(true);
    expect(s.isDirty()).toBe(false);
  });
  it('preserves a last paragraph in a cell, header and footer', () => {
    const s = fixture('<w:tbl><w:tr><w:tc>' + para('cell') + '</w:tc></w:tr></w:tbl>');
    for (const id of ['body:t:0:r:0:c:0:p:0','hdr:header1.xml:p:0','ftr:footer1.xml:p:0']) {
      s.applyEdit({ type: 'deleteParagraph', targetId: id });
    }
    const data = unzipSync(s.exportAndVerify().bytes);
    for (const file of [part, 'word/header1.xml', 'word/footer1.xml']) {
      expect(strFromU8(data[file])).toMatch(/<w:p(?:[ />])/);
    }
    expect(exported(s).xml).toMatch(/<w:tc><w:p[\s\S]*?<\/w:tc>/);
  });
  it('keeps paragraph mark revisions out of newly typed runs and normalizes input', () => {
    const s = fixture('<w:p><w:pPr><w:rPr><w:b/><w:ins w:id="3" w:author="a"/></w:rPr></w:pPr></w:p>');
    s.applyEdit({ type: 'editParagraphText', targetId, newText: 'A\u000bB\u000cC\0\u0007\uD800' });
    const { xml, reopened } = exported(s);
    expect(xml.match(/<w:ins /g)).toHaveLength(1);
    expect(content(reopened)).toBe('A\nB\nC');
    expect(xml).toContain('<w:r><w:rPr><w:b/></w:rPr>');
  });
});

describe('Find, replace and tracked changes', () => {
  it('uses literal dollars and retains intermediate formatting in consecutive paragraphs', () => {
    const link = '<w:hyperlink w:anchor="ref"><w:r><w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr><w:t>中间</w:t></w:r></w:hyperlink>';
    const s = fixture('<w:p>' + run('命中') + link + run('命中') + '</w:p>' + para('命中'));
    const result = s.applyEdit({ type: 'replaceAll', find: '命中', replace: '$100$&' });
    expect(result.count).toBe(3);
    const { xml, reopened } = exported(s);
    expect(content(reopened)).toBe('$100$&中间$100$&');
    expect(content(reopened, 1)).toBe('$100$&');
    expect(xml).toContain(link);
    expect(s.undo()).toBe(true);
    expect(content(s)).toBe('命中中间命中');
    expect(s.canUndo()).toBe(false);
  });
  it('gives tracked replacements unique IDs across paragraphs and restores Unicode and links', () => {
    const s = fixture('<w:p><w:hyperlink w:anchor="a">' + run('😀😀') + '</w:hyperlink></w:p>' +
      '<w:p><w:sdt><w:sdtContent>' + run('😀') + '</w:sdtContent></w:sdt></w:p>');
    expect(s.applyEdit({ type: 'replaceAll', find: '😀', replace: '😁', trackChanges: true }).count).toBe(3);
    const { xml, reopened } = exported(s);
    const ids = [...xml.matchAll(/<w:(?:ins|del) w:id="(\d+)"/g)].map(m => m[1]);
    expect(ids).toHaveLength(6);
    expect(new Set(ids).size).toBe(6);
    expect(xml).not.toContain('�');
    expect(content(reopened)).toBe('😁😁');
    reopened.applyEdit({ type: 'rejectAllTrackChanges' });
    expect(content(reopened)).toBe('😀😀');
    expect(content(reopened,1)).toBe('😀');
  });
  it('tracks edits across several text nodes, breaks and an emoji and restores the full original', () => {
    const s = fixture('<w:p><w:r><w:t>😀</w:t><w:br/><w:t>错</w:t><w:tab/><w:t>末尾</w:t></w:r></w:p>');
    s.applyEdit({ type: 'editParagraphText', targetId, newText: '😁对尾', trackChanges: true });
    const { xml, reopened } = exported(s);
    expect(xml).not.toContain('�');
    expect(content(reopened)).toBe('😁对尾');
    reopened.applyEdit({ type: 'rejectAllTrackChanges' });
    expect(content(reopened)).toBe('😀\n错\t末尾');
  });
  it('resolves nested revisions, including an empty deleted text node', () => {
    const s = fixture('<w:p><w:ins w:id="1" w:author="a">' + run('留') +
      '<w:del w:id="2" w:author="a"><w:r><w:delText>删</w:delText></w:r></w:del></w:ins>' +
      '<w:del w:id="3" w:author="a"><w:r><w:delText/></w:r></w:del></w:p>');
    s.applyEdit({ type: 'resolveSingleTrackChange', partPath: part, revisionId: '3', action: 'reject' });
    expect(exported(s).xml).not.toContain('<w:delText/>');
    s.applyEdit({ type: 'acceptAllTrackChanges' });
    expect(content(s)).toBe('留');
    expect(exported(s).xml).not.toMatch(/<w:(?:ins|del)\b/);
  });
});

it('escapes OMML accent attributes and projects upright runs, arrays, lower bars and upper limits', () => {
  const xml = '<m:oMath><m:acc><m:accPr><m:chr m:val="&quot; data-unsafe=&quot;x"/></m:accPr></m:acc>' +
    '<m:limUpp/><m:bar><m:barPr><m:pos m:val="bot"/></m:barPr></m:bar>' +
    '<m:eqArr><m:e><m:r><m:rPr><m:nor/></m:rPr><m:t>sin</m:t></m:r></m:e>' +
    '<m:e><m:r><m:t>中文</m:t></m:r></m:e></m:eqArr></m:oMath>';
  const html = renderOmmlToHtml(parseXml(xml).root!);
  expect(html).not.toContain('" data-unsafe="');
  for (const value of ['&quot;', 'omml-upper', 'omml-bar-bottom', 'omml-array', 'omml-op">中文', 'omml-op">sin']) {
    expect(html).toContain(value);
  }
});
