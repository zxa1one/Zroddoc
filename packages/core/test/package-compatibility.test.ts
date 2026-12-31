import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { createNewDocx, createSampleDocx, IntactDocxSession, pageStoryPath, type ParagraphBlock } from '../src/index.js';
import { openSurgicalZip, readZipText, writeSurgicalZip } from '../src/zip/surgicalZip.js';

const main = 'word/document.xml';
const rels = 'word/_rels/document.xml.rels';
const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const rid = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const pkg = 'http://schemas.openxmlformats.org/package/2006/relationships';
const para = (content: string) => '<w:p><w:r><w:t>' + content + '</w:t></w:r></w:p>';
const targetId = 'body:p:0';

function doc(body: string, extra: Record<string, string> = {}) {
  const files = unzipSync(createSampleDocx());
  files[main] = strToU8(strFromU8(files[main]).replace(/<w:body>[\s\S]*?<\/w:body>/, '<w:body>' + body + '</w:body>'));
  for (const [key, value] of Object.entries(extra)) files[key] = strToU8(value);
  return IntactDocxSession.fromBuffer(zipSync(files));
}

function save(s: IntactDocxSession) {
  const { bytes, report } = s.exportAndVerify();
  expect(report.xmlErrors).toEqual([]);
  expect(report.untouchedSha256Verified).toBe(true);
  const files = unzipSync(bytes);
  return { files, xml: strFromU8(files[main]), reopened: IntactDocxSession.fromBuffer(bytes) };
}

function paragraph(s: IntactDocxSession, i = 0) {
  return s.getDocument().blocks[i] as ParagraphBlock;
}

function expectOrder(xml: string, ...names: string[]) {
  const offsets = names.map(name => xml.indexOf('<w:' + name));
  for (let i = 0; i < offsets.length; i++) expect(offsets[i], names[i]).toBeGreaterThan(i ? offsets[i-1] : -1);
}

describe('OOXML encodings and part names', () => {
  it.each(['UTF-16LE', 'UTF-16BE', 'UTF-8'])('retains %s byte order, declaration and BOM on edit', encoding => {
    const files = unzipSync(createNewDocx());
    const text = '\uFEFF' + strFromU8(files[main]).replace('UTF-8', encoding);
    const bytes = Buffer.from(text, encoding === 'UTF-8' ? 'utf8' : 'utf16le');
    if (encoding === 'UTF-16BE') bytes.swap16();
    files[main] = bytes;
    const s = IntactDocxSession.fromBuffer(zipSync(files));
    s.applyEdit({ type: 'editParagraphText', targetId, newText: '中文😀' });
    const result = s.exportAndVerify();
    const output = openSurgicalZip(result.bytes);
    expect(result.report.xmlErrors).toEqual([]);
    expect(readZipText(output, main)).toContain(encoding);
    expect([...output.entries.get(main)!.slice(0, 4)]).toEqual([...bytes.slice(0, 4)]);
    expect(paragraph(IntactDocxSession.fromBuffer(result.bytes)).plainText).toBe('中文😀');
  });
  it('decodes unflagged GBK paths and stores empty directory entries without deflate', () => {
    const bytes = zipSync({ 'abcd/': new Uint8Array(), 'abcd/pic.png': new Uint8Array([1, 2, 3]) });
    for (let i = 0; i < bytes.length - 4; i++) {
      if (bytes[i] === 97 && bytes[i+1] === 98 && bytes[i+2] === 99 && bytes[i+3] === 100) {
        bytes.set([0xd6, 0xd0, 0xce, 0xc4], i);
      }
    }
    const a = openSurgicalZip(bytes);
    expect(a.originalOrder).toEqual(['中文/', '中文/pic.png']);
    const out = writeSurgicalZip(a, new Map());
    expect(new DataView(out.buffer, out.byteOffset).getUint16(8, true)).toBe(0);
    expect(openSurgicalZip(out).originalHashes).toEqual(a.originalHashes);
  });
});

describe('Package relationships and review data', () => {
  it.each(['header', 'footer'])('keeps images and external links in their own %s relationship file', kind => {
    const part = kind + '1.xml';
    const prefix = kind === 'header' ? 'hdr' : 'ftr';
    const path = 'word/_rels/' + part + '.rels';
    const s = doc(para('main') + '<w:sectPr/>', {
      [path]: '<Relationships xmlns="' + pkg + '"/>\n',
      ['word/'+part]: '<w:' + prefix + ' xmlns:w="' + word + '"><w:sdt><w:sdtContent>' +
        para('内容') + '</w:sdtContent></w:sdt></w:' + prefix + '>',
    });
    const id = prefix + ':' + part + ':p:0';
    s.applyEdit({ type: 'setHyperlink', targetId: id, url: 'https://example.org/', linkText: 'link' });
    s.applyEdit({ type: 'insertImageAfter', targetId: id, widthPx: 20, heightPx: 15, ext: 'png',
      bytes: unzipSync(createSampleDocx())['word/media/image1.png'] });
    const { files, reopened } = save(s);
    expect(strFromU8(files[rels])).not.toMatch(/intact_img_|example\.org/);
    expect(strFromU8(files[path])).toContain('intact_img_');
    expect(strFromU8(files[path])).toContain('example.org');
    const story = (kind === 'header' ? reopened.getDocument().headers : reopened.getDocument().footers)[0];
    expect(story.paragraphs[1].segments.some(seg => seg.kind === 'image')).toBe(true);
    expect(story.paragraphs[0].segments.some(seg => seg.kind === 'text' && !!seg.hyperlink)).toBe(true);
  });
  it('declines new header/footer anchors that Word cannot resolve without mutating the file', () => {
    const s = IntactDocxSession.fromBuffer(createSampleDocx());
    for (const targetId of ['hdr:header1.xml:p:0', 'ftr:footer1.xml:p:0']) {
      expect(() => s.applyEdit({ type: 'addComment', targetId, text: 'test' })).toThrow(/正文或表格/);
    }
    expect(s.isDirty()).toBe(false);
    expect(s.canUndo()).toBe(false);
  });
  it('round trips multiline comments and removes a full thread including legacy footer anchors and metadata', () => {
    const s = doc(para('main'), {
      'word/comments.xml': '<w:comments xmlns:w="' + word + '"/>\r\n',
      'word/commentsExtended.xml': '<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"/>\n',
    });
    s.applyEdit({ type: 'addComment', targetId, text: '第一行\n第二行\t尾' });
    const parent = s.getDocument().comments[0];
    expect(parent.text).toBe('第一行\n第二行\t尾');
    expect(parseInt(parent.paraId!, 16)).toBeLessThan(0x80000000);
    s.applyEdit({ type: 'replyToComment', parentCommentId: parent.id, text: '回复' });
    const { files } = save(s);
    // Older builds could attach comment IDs to a footer. Reproduce that input
    // without letting a new document acquire those invalid references.
    const anchors = '<w:commentRangeStart w:id="' + parent.id + '"/><w:commentRangeEnd w:id="' + parent.id +
      '"/><w:r><w:commentReference w:id="' + parent.id + '"/></w:r>';
    files['word/footer1.xml'] = strToU8(strFromU8(files['word/footer1.xml']).replace('</w:p>', anchors + '</w:p>'));
    const reopened = IntactDocxSession.fromBuffer(zipSync(files));
    expect(reopened.getDocument().comments).toHaveLength(2);
    expect(strFromU8(files['word/footer1.xml'])).toContain('w:commentRangeStart');
    reopened.applyEdit({ type: 'deleteComment', commentId: parent.id });
    const after = save(reopened);
    expect(after.reopened.getDocument().comments).toEqual([]);
    expect(strFromU8(after.files['word/footer1.xml'])).not.toContain('w:comment');
    expect(strFromU8(after.files['word/commentsExtended.xml'])).not.toContain('<w15:commentEx ');
    expect(reopened.undo()).toBe(true);
    expect(reopened.getDocument().comments).toHaveLength(2);
  });
  it('uses absolute footer paths and updates page fields inside a block control without removing labels', () => {
    const path = 'word/footer1.xml';
    const s = doc(para('main') + '<w:sectPr><w:footerReference w:type="default" r:id="rId4"/></w:sectPr>', {
      [rels]: strFromU8(unzipSync(createSampleDocx())[rels]).replace('Target="footer1.xml"', 'Target="/word/footer1.xml"'),
      [path]: '<w:ftr xmlns:w="' + word + '"><w:sdt><w:sdtContent><w:p><w:r><w:t>公司</w:t></w:r>' +
        '<w:fldSimple w:instr="PAGE"><w:r><w:t>3</w:t></w:r></w:fldSimple></w:p></w:sdtContent></w:sdt></w:ftr>',
    });
    s.applyEdit({ type: 'configurePageNumbers', enabled: true, position: 'bottom-right' });
    const { files, reopened } = save(s);
    expect(files['word/word/footer1.xml']).toBeUndefined();
    expect(strFromU8(files[path]).match(/ PAGE /g)).toHaveLength(1);
    expect(reopened.getDocument().footers[0].paragraphs[0].plainText).toBe('公司');
    reopened.applyEdit({ type: 'configurePageNumbers', enabled: false });
    expect(strFromU8(save(reopened).files[path])).not.toContain('PAGE');
    expect(reopened.getDocument().footers[0].paragraphs[0].plainText).toBe('公司');
  });
});

describe('Word styles, sections and object layout', () => {
  const localized = '<w:styles xmlns:w="' + word + '">' +
    '<w:style w:type="paragraph" w:styleId="a" w:default="1"><w:name w:val="正文"/></w:style>' +
    '<w:style w:type="paragraph" w:styleId="1"><w:name w:val="标题 1"/></w:style>' +
    '<w:style w:type="paragraph" w:styleId="2"><w:name w:val="heading 2"/></w:style></w:styles>';
  it('uses actual local IDs, removes numbering on Enter and orders edited properties', () => {
    const s = doc('<w:p><w:pPr><w:keepNext/><w:pBdr/><w:jc w:val="left"/></w:pPr>' +
      '<w:r><w:rPr><w:rFonts w:asciiTheme="majorAscii" w:eastAsiaTheme="majorEastAsia" w:hAnsiTheme="majorHAnsi"/>' +
      '<w:sz w:val="30"/><w:lang w:val="en-US"/></w:rPr><w:t>标题</w:t></w:r></w:p><w:sectPr/>',
      { 'word/styles.xml': localized, 'word/numbering.xml': '<w:numbering xmlns:w="' + word + '"/>\n' });
    s.applyEdit({ type: 'formatParagraphLayout', targetId, layout: {
      headingLevel: 1, listType: 'decimal', indentLeftPt: 0, lineHeight: 1.4, align: 'center',
    } });
    s.applyEdit({ type: 'formatParagraph', targetId, format: { fontFamily: '宋体', highlight: '#ff0033', bold: true } });
    s.applyEdit({ type: 'applyHeadingNumbering', enabled: true });
    s.applyEdit({ type: 'splitParagraph', targetId, offset: 2 });
    const { files, xml, reopened } = save(s);
    expect(xml).not.toContain('Theme=');
    expect(xml).toContain('<w:highlight w:val="red"/>');
    expectOrder(xml, 'pStyle','keepNext','numPr','pBdr','spacing','ind','jc','outlineLvl');
    expectOrder(xml, 'rFonts', 'b/', 'sz ', 'highlight', 'lang');
    expectOrder(strFromU8(files['word/numbering.xml']), 'abstractNum ', 'num ');
    expect(paragraph(reopened).styleId).toBe('1');
    expect(paragraph(reopened,1).styleId).toBe('a');
    expect(paragraph(reopened,1).listMarker).toBeUndefined();
  });
  it('uses a single undo for rich multi-paste, preserving both ends and localized headings', () => {
    const s = doc(para('abc') + para('def') + para('ghi'), { 'word/styles.xml': localized });
    const result = s.applyEdit({ type: 'deleteMultiParagraphRange', startId: targetId, startOffset: 1,
      endId: 'body:p:2', endOffset: 2, replacementParagraphs: [
        { runs: [{ text: 'A', format: { bold: true } }] },
        { headingLevel: 2, runs: [{ text: 'B' }] },
        { runs: [{ text: 'C', format: { italic: true } }] },
      ] });
    const { xml, reopened } = save(s);
    expect([0,1,2].map(i => paragraph(reopened,i).plainText)).toEqual(['aA','B','Ci']);
    expect(paragraph(reopened,1).styleId).toBe('2');
    expect(xml).toContain('<w:b/>');
    expect(xml).toContain('<w:i/>');
    expect([result.focusTargetId, result.focusOffset]).toEqual(['body:p:2', 1]);
    expect(s.undo()).toBe(true);
    expect(s.canUndo()).toBe(false);
    expect(paragraph(s,1).plainText).toBe('def');
  });
  it('inherits tabs with clear overrides, reads hanging indents, and explicitly clears inherited indent', () => {
    const styles = localized.replace('<w:name w:val="正文"/>', '<w:name w:val="正文"/><w:pPr><w:tabs>' +
      '<w:tab w:val="left" w:pos="180"/><w:tab w:val="right" w:pos="9048" w:leader="dot"/>' +
      '</w:tabs><w:ind w:left="480" w:hanging="480"/></w:pPr>');
    const s = doc('<w:p><w:pPr><w:tabs><w:tab w:val="clear" w:pos="180"/></w:tabs></w:pPr></w:p>',
      { 'word/styles.xml': styles });
    expect(paragraph(s).indentFirstLinePt).toBe(-24);
    expect(paragraph(s).tabStops).toEqual([{ positionPt: 452.4, align: 'right', leader: 'dot' }]);
    s.applyEdit({ type: 'formatParagraphLayout', targetId, layout: { indentFirstLinePt: 0, indentLeftPt: 0 } });
    const p = paragraph(save(s).reopened);
    expect([p.indentFirstLinePt,p.indentLeftPt]).toEqual([0,0]);
  });
  it('puts continuous on the following section and inherits first/even/default variants independently', () => {
    const refs = ['default','first','even'].map((type, i) => '<w:headerReference w:type="' + type + '" r:id="h' + i + '"/>').join('');
    const s = doc(para('one') + para('two') + '<w:sectPr>' + refs + '<w:titlePg/></w:sectPr>', {
      [rels]: '<Relationships xmlns="' + pkg + '">' + [0,1,2].map(i =>
        '<Relationship Id="h' + i + '" Type="' + rid + '/header" Target="header' + i + '.xml"/>').join('') + '</Relationships>',
      'word/settings.xml': '<w:settings xmlns:w="' + word + '"><w:evenAndOddHeaders/></w:settings>',
    });
    s.applyEdit({ type: 'insertSectionBreakAfter', targetId, breakType: 'continuous' });
    const { reopened,xml } = save(s);
    const sections = reopened.getDocument().sections;
    expect(sections.map(x => x.startType)).toEqual(['nextPage','continuous']);
    expect(xml.indexOf('continuous')).toBeGreaterThan(xml.indexOf('two'));
    expect(pageStoryPath(sections[1], 'header', true, 2)).toBe('word/header1.xml');
    expect(pageStoryPath(sections[1], 'header', false, 2)).toBe('word/header2.xml');
    expect(pageStoryPath(sections[1], 'header', false, 3)).toBe('word/header0.xml');
  });
  it('keeps bookmarks unique after reopening, adding another heading and refreshing the TOC', () => {
    const heading = '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>二</w:t></w:r></w:p>';
    const s = doc(para('一') + heading + para('末尾'));
    s.applyEdit({ type: 'insertOrUpdateToc' });
    const { reopened } = save(s);
    const id = reopened.getDocument().blocks.find(b => b.type === 'paragraph' && b.plainText === '一')!.id;
    reopened.applyEdit({ type: 'formatParagraphLayout', targetId: id, layout: { headingLevel: 1 } });
    reopened.applyEdit({ type: 'insertOrUpdateToc' });
    const { xml } = save(reopened);
    const names = [...xml.matchAll(/w:name="(_Toc_Intact_[^"]+)"/g)].map(m => m[1]);
    expect(new Set(names).size).toBe(2);
    expect(xml).toContain('w:leader="dot"');
    const refs = doc(para('a') + para('b') + para('c'));
    refs.applyEdit({ type: 'insertCrossReference', refTargetId: targetId, targetId: 'body:p:2' });
    const again = save(refs).reopened;
    again.applyEdit({ type: 'insertCrossReference', refTargetId: 'body:p:1', targetId: 'body:p:2' });
    const refNames = [...save(again).xml.matchAll(/w:name="(_Ref_Intact_[^"]+)"/g)].map(m => m[1]);
    expect(new Set(refNames).size).toBe(2);
  });
});

describe('numbering without side effects on other sections', () => {
  const ref = '<w:footerReference w:type="default" r:id="rId4"/>';
  const footer = 'word/footer1.xml';
  const source = '<w:ftr xmlns:w="' + word + '"><w:p><w:r><w:t>公司 / 财务</w:t></w:r>' +
    '<w:fldSimple w:instr=" PAGE "><w:r><w:t>2</w:t></w:r></w:fldSimple>' +
    '<w:r><w:t>保密</w:t></w:r></w:p></w:ftr>';
  const boundary = (refs = '') => '<w:p><w:pPr><w:sectPr>' + refs + '</w:sectPr></w:pPr></w:p>';

  it('removing absent numbers leaves a blank document clean', () => {
    const s = IntactDocxSession.fromBuffer(createNewDocx('blank'));
    expect(s.applyEdit({ type: 'configurePageNumbers', enabled: false }).changed).toBe(false);
    expect(s.isDirty()).toBe(false);
    expect(s.canUndo()).toBe(false);
    expect(save(s).files[footer]).toBeUndefined();
  });
  it('changes only the selected inherited part and copies its relationships', () => {
    const sourceRels = '<Relationships xmlns="' + pkg + '"><Relationship Id="rId8" Type="' + rid +
      '/hyperlink" TargetMode="External" Target="https://example.org/"/></Relationships>';
    const s = doc(para('first') + boundary(ref) + para('second') + boundary() + para('third') + '<w:sectPr/>',
      { [footer]: source, 'word/_rels/footer1.xml.rels': sourceRels });
    s.applyEdit({ type: 'configurePageNumbers', sectionIndex: 1, enabled: true, style: 'zh-page-of-total' });
    const { files, reopened } = save(s);
    expect(strFromU8(files[footer])).toBe(source);
    expect(strFromU8(files['word/_rels/footer2.xml.rels'])).toBe(sourceRels);
    expect(reopened.getDocument().sections.map(x => x.footerPartPath)).toEqual([footer, 'word/footer2.xml', footer]);
    expect(reopened.getDocument().footers[1].paragraphs[0].plainText).toBe('公司 / 财务第  页 / 共  页保密');
    reopened.applyEdit({ type: 'configurePageNumbers', enabled: false, sectionIndex: 1 });
    const after = save(reopened);
    expect(after.reopened.getDocument().footers[1].paragraphs[0].plainText).toBe('公司 / 财务保密');
    expect(strFromU8(after.files[footer])).toBe(source);
    expect(strFromU8(after.files['word/footer2.xml'])).not.toContain('PAGE');
    expect(s.undo()).toBe(true);
    expect(save(s).files['word/footer2.xml']).toBeUndefined();
  });
  it('retains self-closing story roots with trailing whitespace and an implicit final section', () => {
    const s = doc(para('first') + boundary(ref) + para('second'), { [footer]: '<w:ftr xmlns:w="' + word + '"/>\n' });
    s.applyEdit({ type: 'configurePageNumbers', sectionIndex: 1, enabled: true, style: 'number', startAt: 3 });
    const { reopened, files } = save(s);
    expect(reopened.getDocument().sections.map(x => x.pageSetup.pageNumberStart)).toEqual([undefined,3]);
    expect(strFromU8(files[footer])).toBe('<w:ftr xmlns:w="' + word + '"/>\n');
    expect(strFromU8(files['word/footer2.xml'])).toMatch(/<\/w:ftr>\n$/);
    expect(reopened.getDocument().footers[0].paragraphs[0].segments[0]).toMatchObject({ kind: 'field', fieldKind: 'page' });
  });
  it('keeps default, first and even footers independent when applying a preset to the entire document', () => {
    const s = doc(para('first') + boundary(ref + ref.replace('default', 'first')) + para('second') + '<w:sectPr/>', {
      [footer]: source, 'word/settings.xml': '<w:settings xmlns:w="' + word + '"><w:evenAndOddHeaders/></w:settings>',
    });
    s.applyEdit({ type: 'configurePageNumbers', enabled: true, differentFirstPage: true, style: 'page-of-total', startAt: 3 });
    const { reopened } = save(s);
    const model = reopened.getDocument();
    expect(model.sections.map(sec => sec.pageSetup.pageNumberStart)).toEqual([3, undefined]);
    const getFields = (path?: string) => model.footers.find(f => f.partPath === path)?.paragraphs
      .flatMap(p => p.segments.filter(s => s.kind === 'field')).map(f => f.fieldKind);
    for (const sec of model.sections) {
      expect(getFields(pageStoryPath(sec, 'footer', true, 1))).toEqual([]);
      expect(getFields(pageStoryPath(sec, 'footer', false, 2))).toEqual(['page', 'numpages']);
      expect(getFields(pageStoryPath(sec, 'footer', false, 3))).toEqual(['page', 'numpages']);
    }
  });
});

describe('table operations and rollback', () => {
  const tableId = 'body:t:0';
  const cell = (text: string, merge = '') => '<w:tc><w:tcPr><w:tcW w:type="dxa" w:w="2400"/>' + merge +
    '<w:tcBorders><w:bottom w:val="single" w:sz="12" w:color="FF0000"/></w:tcBorders></w:tcPr>' + para(text) + '</w:tc>';
  const table = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid>' +
    '<w:tr>' + cell('one', '<w:vMerge w:val="restart"/>') + cell('two') + '</w:tr>' +
    '<w:tr>' + cell('', '<w:vMerge/>') + cell('three') + '</w:tr></w:tbl>';
  function readTable(s: IntactDocxSession) {
    const block = s.getDocument().blocks[0];
    if (block.type !== 'table') throw new Error('expected table');
    return block;
  }
  it('extends a merge only when inserting inside the original chain', () => {
    const s = doc(table);
    expect(readTable(s).rows[0].isHeader).toBe(false);
    s.applyEdit({ type: 'cloneTableRow', tableId, afterRowIndex: 0, cellTexts: ['', 'inserted'] });
    s.applyEdit({ type: 'cloneTableRow', tableId, afterRowIndex: 2, cellTexts: ['new', 'row'] });
    const t = readTable(save(s).reopened);
    expect(t.rows.map(r => r.cells[0].vMergedContinuation ?? false)).toEqual([false,true,true,false]);
    expect(t.rows[0].cells[0].rowSpan).toBe(3);
    expect(t.rows[1].cells[1].paragraphs[0].plainText).toBe('inserted');
    expect(t.rows[3].cells[0].paragraphs[0].plainText).toBe('new');
  });
  it('removes direct cell borders below the first row on all presets', () => {
    const s = doc(table);
    for (const preset of ['three-line','grid','borderless'] as const) {
      s.applyEdit({ type: 'applyTablePreset', tableId, preset });
      const { xml } = save(s);
      expect(xml).not.toContain('FF0000');
      expect(xml.match(/<w:tcBorders>/g) ?? []).toHaveLength(preset === 'three-line' ? 2 : 0);
      expect(s.undo()).toBe(true);
    }
  });
  it('uses the enclosing section column instead of the last page for autofit', () => {
    const s = doc(table + '<w:p><w:pPr><w:sectPr><w:pgSz w:w="16000" w:h="12000"/>' +
      '<w:pgMar w:left="800" w:right="800"/><w:cols w:num="2" w:space="400"/></w:sectPr></w:pPr></w:p>' +
      para('other') + '<w:sectPr><w:pgSz w:w="7000" w:h="12000"/></w:sectPr>');
    s.applyEdit({ type: 'autoFitTableToPage', tableId });
    expect(readTable(save(s).reopened).colWidthsPt).toEqual([175,175]);
  });
  it('leaves the undo/redo graph and the numbering parts unchanged on a late failure', () => {
    const s = doc(para('A') + para('B'));
    s.applyEdit({ type: 'editParagraphText', targetId, newText: 'changed' });
    s.undo();
    expect(() => s.applyEdit({ type: 'formatMultiParagraphs', targetIds: [targetId,'body:p:500'],
      format: { italic: true }, layout: { listType: 'bullet' } })).toThrow();
    expect([s.isDirty(), s.canUndo(), s.canRedo()]).toEqual([false,false,true]);
    expect(save(s).files['word/numbering.xml']).toBeUndefined();
    expect(s.redo()).toBe(true);
    expect(paragraph(s).plainText).toBe('changed');
  });
  it('formats only the marked text of the end paragraphs and undoes it once', () => {
    const s = doc(para('abc') + para('def') + para('ghi'));
    s.applyEdit({ type: 'formatMultiParagraphs', targetIds: [targetId,'body:p:1','body:p:2'],
      ranges: { [targetId]: { start: 1, end: 3 }, 'body:p:2': { start: 0, end: 1 } }, format: { italic: true } });
    const { reopened } = save(s);
    const selected = [0,1,2].map(i => paragraph(reopened,i).segments.map(seg =>
      seg.kind === 'text' && seg.format.italic ? seg.text : '').join(''));
    expect(selected).toEqual(['bc','def','g']);
    expect(s.undo()).toBe(true);
    expect(s.canUndo()).toBe(false);
  });
  it('retains wrapper-local drawing namespaces in front, behind and inline layouts', () => {
    const u = unzipSync(createSampleDocx());
    const namespace = 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"';
    u[main] = strToU8(strFromU8(u[main]).replace(namespace,'').replace('<wp:inline>', '<wp:inline ' + namespace + '>'));
    const s = IntactDocxSession.fromBuffer(zipSync(u));
    for (const wrapMode of ['behind-text','in-front','inline'] as const) {
      s.applyEdit({ type: 'setImageWrapMode', targetId: 'body:p:5', relId: 'rId5', wrapMode });
      const { xml, reopened } = save(s);
      expect(xml).toContain(namespace);
      expect(paragraph(reopened,6).segments.find(seg => seg.kind === 'image')).toMatchObject({ wrapMode });
      if (wrapMode !== 'inline') expect(xml).toContain('behindDoc="' + (wrapMode === 'behind-text' ? '1' : '0') + '"');
    }
  });
});
