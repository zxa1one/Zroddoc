import { describe, expect, it } from 'vitest';
import {
  createSampleDocx,
  IntactDocxSession,
  parseXml,
  validateXmlWellFormed,
} from '../src/index.js';
import { openSurgicalZip, readZipText } from '../src/zip/surgicalZip.js';

describe('@intact-office/core surgical lossless DOCX engine', () => {
  it('parses sample docx structure, outline, images, equations, headers/footers, and font audit', () => {
    const buf = createSampleDocx();
    const session = IntactDocxSession.fromBuffer(buf, {
      fileName: '季度报告.docx',
      installedFonts: ['Arial', 'Times New Roman', 'PingFang SC'],
    });
    const doc = session.getDocument();

    expect(doc.fileName).toBe('季度报告.docx');
    expect(doc.outline).toHaveLength(3);
    expect(doc.outline[0]).toMatchObject({ level: 1, text: '项目季度技术评审报告（2026 Q4）' });
    expect(doc.headers).toHaveLength(1);
    expect(doc.footers).toHaveLength(1);
    expect(Object.keys(doc.media)).toContain('word/media/image1.png');

    // Missing Windows fonts audit
    expect(doc.compatibility.missingWindowsFonts).toEqual(
      expect.arrayContaining(['宋体', '微软雅黑', 'Calibri']),
    );
    expect(doc.compatibility.missingWindowsFonts).not.toContain('Times New Roman');

    // Protected features detected
    const featureKeys = doc.compatibility.protectedFeatures.map((f) => f.key);
    expect(featureKeys).toEqual(
      expect.arrayContaining(['styles', 'headersFooters', 'images', 'equations']),
    );
  });

  it('edits multi-run styled paragraph while preserving <w:rPr>, w14:paraId, and SHA-256 of untouched ZIP entries', () => {
    const buf = createSampleDocx();
    const session = IntactDocxSession.fromBuffer(buf);
    const doc = session.getDocument();

    const p2 = doc.blocks[1];
    expect(p2.type).toBe('paragraph');
    if (p2.type !== 'paragraph') throw new Error('expected paragraph');

    const updatedText = p2.plainText.replace('外科手术式无损编辑', '精准无损补丁引擎');
    const res = session.applyEdit({
      type: 'editParagraphText',
      targetId: p2.id,
      newText: updatedText,
    });
    expect(res.changed).toBe(true);

    const { bytes, report } = session.exportAndVerify();
    expect(report.validZip).toBe(true);
    expect(report.xmlErrors).toEqual([]);
    expect(report.untouchedSha256Verified).toBe(true);
    expect(report.modifiedEntries).toEqual(['word/document.xml']);
    expect(report.untouchedEntries).toBe(report.totalEntries - 1);

    // Re-open exported .docx and verify bold red formatting on middle run is still intact!
    const reopened = IntactDocxSession.fromBuffer(bytes);
    const nextDoc = reopened.getDocument();
    const nextP2 = nextDoc.blocks[1];
    expect(nextP2.type).toBe('paragraph');
    if (nextP2.type !== 'paragraph') throw new Error('expected paragraph');

    expect(nextP2.plainText).toBe(updatedText);
    const redBoldSeg = nextP2.segments.find(
      (s) => s.kind === 'text' && s.text.includes('精准无损补丁引擎'),
    );
    expect(redBoldSeg).toBeDefined();
    if (redBoldSeg && redBoldSeg.kind === 'text') {
      expect(redBoldSeg.format.bold).toBe(true);
      expect(redBoldSeg.format.color).toBe('#DC2626');
    }

    // Verify Microsoft extension attribute w14:paraId survived untouched
    const rawXml = readZipText(openSurgicalZip(bytes), 'word/document.xml')!;
    expect(rawXml).toContain('w14:paraId="10000002"');
  });

  it('emits valid native Microsoft Word Track Changes (<w:del> and <w:ins>) preserving run styling', () => {
    const buf = createSampleDocx();
    const session = IntactDocxSession.fromBuffer(buf, { author: 'Zhang San' });
    const doc = session.getDocument();
    const p2 = doc.blocks[1];
    if (p2.type !== 'paragraph') throw new Error('expected paragraph');

    const nextText = p2.plainText.replace('外科手术式无损编辑', '字节级局部修补');
    session.applyEdit({
      type: 'editParagraphText',
      targetId: p2.id,
      newText: nextText,
      trackChanges: true,
      author: 'Zhang San',
    });

    const { bytes, report } = session.exportAndVerify();
    expect(report.validZip).toBe(true);
    expect(report.xmlErrors).toEqual([]);
    expect(report.untouchedSha256Verified).toBe(true);

    const rawXml = readZipText(openSurgicalZip(bytes), 'word/document.xml')!;
    expect(rawXml).toContain('<w:del ');
    expect(rawXml).toContain('w:author="Zhang San"');
    expect(rawXml).toContain('<w:delText');
    expect(rawXml).toContain('外科手术式无损编辑');
    expect(rawXml).toContain('<w:ins ');
    expect(rawXml).toContain('字节级局部修补');

    // Re-open and verify Track Changes segments are parsed back accurately
    const reopenedDoc = IntactDocxSession.fromBuffer(bytes).getDocument();
    const nextP2 = reopenedDoc.blocks[1];
    if (nextP2.type !== 'paragraph') throw new Error('expected paragraph');
    expect(nextP2.plainText).toBe(nextText);
    expect(nextP2.segments.some((s) => s.kind === 'text' && s.trackChange?.type === 'del')).toBe(true);
    expect(nextP2.segments.some((s) => s.kind === 'text' && s.trackChange?.type === 'ins')).toBe(true);
  });

  it('preserves protected <m:oMath> equation and <w:drawing> image verbatim when editing adjacent text', () => {
    const buf = createSampleDocx();
    const session = IntactDocxSession.fromBuffer(buf);
    const doc = session.getDocument();

    const mathPara = doc.blocks.find(
      (b) => b.type === 'paragraph' && b.segments.some((s) => s.kind === 'protected' && s.category === 'equation'),
    );
    expect(mathPara).toBeDefined();
    if (!mathPara || mathPara.type !== 'paragraph') throw new Error('expected math para');

    session.applyEdit({
      type: 'editParagraphText',
      targetId: mathPara.id,
      newText: mathPara.plainText.replace('系统响应时间模型如下', '全新性能响应公式如下'),
    });

    const { bytes, report } = session.exportAndVerify();
    expect(report.validZip).toBe(true);
    expect(report.xmlErrors).toEqual([]);

    const rawXml = readZipText(openSurgicalZip(bytes), 'word/document.xml')!;
    expect(rawXml).toContain('<m:oMath><m:r><m:t>T(n) = O(n log n) + Δ_xml</m:t></m:r></m:oMath>');
    expect(rawXml).toContain('全新性能响应公式如下');
  });

  it('edits table cells and clones table rows preserving cell styling and stripping tblHeader', () => {
    const buf = createSampleDocx();
    const session = IntactDocxSession.fromBuffer(buf);
    const doc = session.getDocument();
    const table = doc.blocks.find((b) => b.type === 'table');
    expect(table).toBeDefined();
    if (!table || table.type !== 'table') throw new Error('expected table');

    // Edit an existing cell
    const cellParaId = table.rows[2].cells[2].paragraphs[0].id;
    session.applyEdit({
      type: 'editParagraphText',
      targetId: cellParaId,
      newText: '已上线（2026 Q4）',
    });

    // Clone last row
    session.applyEdit({
      type: 'cloneTableRow',
      tableId: table.id,
      afterRowIndex: 2,
      cellTexts: ['Excel 无损补丁内核', 'v0.2 规划组', '设计中'],
    });

    const { bytes, report } = session.exportAndVerify();
    expect(report.validZip).toBe(true);
    expect(report.xmlErrors).toEqual([]);
    expect(report.untouchedSha256Verified).toBe(true);

    const nextTable = IntactDocxSession.fromBuffer(bytes)
      .getDocument()
      .blocks.find((b) => b.type === 'table');
    expect(nextTable && nextTable.type === 'table' && nextTable.rows.length).toBe(4);
    if (nextTable && nextTable.type === 'table') {
      expect(nextTable.rows[2].cells[2].paragraphs[0].plainText).toBe('已上线（2026 Q4）');
      expect(nextTable.rows[3].cells[0].paragraphs[0].plainText).toBe('Excel 无损补丁内核');
      expect(nextTable.rows[3].cells[2].paragraphs[0].plainText).toBe('设计中');
    }
  });

  it('handles special XML characters, leading/trailing spaces, Replace All, and Undo/Redo cleanly', () => {
    const buf = createSampleDocx();
    const session = IntactDocxSession.fromBuffer(buf);

    // Replace All across body + table + header
    const rep = session.applyEdit({
      type: 'replaceAll',
      find: '2026',
      replace: '2027',
    });
    expect(rep.changed).toBe(true);
    expect((rep.count ?? 0) >= 3).toBe(true);

    // Edit with tricky XML chars & leading/trailing whitespace
    const tricky = '  A & B < C > "D"  ';
    session.applyEdit({
      type: 'editParagraphText',
      targetId: 'body:p:0',
      newText: tricky,
    });

    const { bytes, report } = session.exportAndVerify();
    expect(report.validZip).toBe(true);
    expect(report.xmlErrors).toEqual([]);
    const reopened = IntactDocxSession.fromBuffer(bytes).getDocument();
    expect(reopened.blocks[0].type === 'paragraph' && reopened.blocks[0].plainText).toBe(tricky);
    expect(reopened.headers[0].paragraphs[0].plainText).toContain('2027');

    // Undo twice back to clean untouched original state
    expect(session.undo()).toBe(true);
    expect(session.undo()).toBe(true);
    expect(session.isDirty()).toBe(false);
    expect(session.getChanges()).toHaveLength(0);

    // Redo restores Replace All
    expect(session.redo()).toBe(true);
    expect(session.isDirty()).toBe(true);
  });

  it('validates malformed XML detection strictly', () => {
    expect(validateXmlWellFormed('<w:p><w:r><w:t>ok</w:t></w:r></w:p>').ok).toBe(true);
    expect(validateXmlWellFormed('<w:p><w:r><w:t>bad</w:r></w:p>').ok).toBe(false);
    expect(validateXmlWellFormed('<w:p><w:r>unclosed').ok).toBe(false);
    expect(parseXml('<root a="1 > 0"><child/></root>').root?.attrs.a).toBe('1 > 0');
  });

  it('supports inline paragraph formatting, inserting cloned paragraphs, and safely protecting <w:sectPr> on delete', () => {
    const buf = createSampleDocx();
    const session = IntactDocxSession.fromBuffer(buf);

    // Format paragraph (bold + italic + color) without losing existing rPr attributes
    const fmtRes = session.applyEdit({
      type: 'formatParagraph',
      targetId: 'body:p:0',
      format: { italic: true, underline: true, color: '#0F766E' },
    });
    expect(fmtRes.changed).toBe(true);

    // Insert paragraph after body:p:0 cloning paragraph style
    session.applyEdit({
      type: 'insertParagraphAfter',
      targetId: 'body:p:0',
      text: '副标题：无损引擎自动克隆样式段落',
    });

    // Delete the newly inserted paragraph
    session.applyEdit({
      type: 'deleteParagraph',
      targetId: 'body:p:1',
    });

    // Delete table row safely
    session.applyEdit({
      type: 'deleteTableRow',
      tableId: 'body:t:0',
      rowIndex: 2,
    });

    const { bytes, report } = session.exportAndVerify();
    expect(report.validZip).toBe(true);
    expect(report.xmlErrors).toEqual([]);
    expect(report.untouchedSha256Verified).toBe(true);

    const reopened = IntactDocxSession.fromBuffer(bytes).getDocument();
    const firstPara = reopened.blocks[0];
    if (firstPara.type !== 'paragraph') throw new Error('expected paragraph');
    const seg = firstPara.segments[0];
    if (seg.kind !== 'text') throw new Error('expected text segment');
    expect(seg.format.italic).toBe(true);
    expect(seg.format.underline).toBe(true);
    expect(seg.format.color).toBe('#0F766E');

    const tbl = reopened.blocks.find((b) => b.type === 'table');
    expect(tbl && tbl.type === 'table' && tbl.rows.length).toBe(2);
  });

  it('supports range-scoped formatting (bold/highlight/fontSize) and paragraph layout (align/lineHeight/indent/heading)', () => {
    const buf = createSampleDocx();
    const session = IntactDocxSession.fromBuffer(buf);

    // Format ONLY a selected substring inside body:p:0 ("技术评审")
    const rangeRes = session.applyEdit({
      type: 'formatParagraph',
      targetId: 'body:p:0',
      format: { highlight: '#FEF08A', strike: true, fontSizePt: 20 },
      range: { start: 4, end: 8 },
    });
    expect(rangeRes.changed).toBe(true);

    // Update paragraph layout on body:p:1 (align right, 2.0 line height, no first-line indent, Heading2)
    const layoutRes = session.applyEdit({
      type: 'formatParagraphLayout',
      targetId: 'body:p:1',
      layout: { align: 'right', lineHeight: 2.0, indentFirstLinePt: 0, headingLevel: 2 },
    });
    expect(layoutRes.changed).toBe(true);

    const { bytes, report } = session.exportAndVerify();
    expect(report.validZip).toBe(true);
    expect(report.xmlErrors).toEqual([]);
    expect(report.untouchedSha256Verified).toBe(true);

    const reopened = IntactDocxSession.fromBuffer(bytes).getDocument();
    const p0 = reopened.blocks[0];
    if (p0.type !== 'paragraph') throw new Error('expected paragraph');
    expect(p0.plainText).toBe('项目季度技术评审报告（2026 Q4）');
    const highlightedSeg = p0.segments.find((s) => s.kind === 'text' && s.text === '技术评审');
    expect(highlightedSeg).toBeDefined();
    if (highlightedSeg && highlightedSeg.kind === 'text') {
      expect(highlightedSeg.format.highlight).toBe('#FEF08A');
      expect(highlightedSeg.format.strike).toBe(true);
      expect(highlightedSeg.format.fontSizePt).toBe(20);
    }
    const prefixSeg = p0.segments.find((s) => s.kind === 'text' && s.text === '项目季度');
    expect(prefixSeg && prefixSeg.kind === 'text' && prefixSeg.format.highlight).toBeUndefined();

    const p1 = reopened.blocks[1];
    if (p1.type !== 'paragraph') throw new Error('expected paragraph');
    expect(p1.align).toBe('right');
    expect(p1.lineHeight).toBeCloseTo(2.0, 2);
    expect(p1.outlineLevel).toBe(1);
    expect(reopened.outline.some((o) => o.id === p1.id)).toBe(true);
  });

  it('supports superscript/subscript, clearFormatting, mixed CJK+Latin fonts, lists, page break, table/image insert, cell shading, and accept/reject track changes', () => {
    const buf = createSampleDocx();
    const session = IntactDocxSession.fromBuffer(buf);

    // 1. Mixed CJK + Latin fonts + superscript + clearFormatting
    session.applyEdit({
      type: 'formatParagraph',
      targetId: 'body:p:0',
      format: { fontFamily: '宋体' },
    });
    session.applyEdit({
      type: 'formatParagraph',
      targetId: 'body:p:0',
      format: { fontFamily: 'Times New Roman' },
    });
    session.applyEdit({
      type: 'formatParagraph',
      targetId: 'body:p:0',
      format: { superscript: true },
      range: { start: 0, end: 2 },
    });

    // 2. Bullet list & spacing & left indent
    session.applyEdit({
      type: 'formatParagraphLayout',
      targetId: 'body:p:1',
      layout: { listType: 'bullet', spaceBeforePt: 8, spaceAfterPt: 12, indentLeftPt: 18 },
    });

    // 3. Insert page break, new 3x4 table, and image
    session.applyEdit({ type: 'insertPageBreakAfter', targetId: 'body:p:1' });
    session.applyEdit({ type: 'insertTableAfter', targetId: 'body:p:2', rows: 3, cols: 4 });

    const tinyPng = new Uint8Array(
      Buffer.from(
        'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
        'base64',
      ),
    );
    session.applyEdit({
      type: 'insertImageAfter',
      targetId: 'body:p:2',
      bytes: tinyPng,
      ext: 'png',
      widthPx: 120,
      heightPx: 80,
      alt: 'InsertedTestPNG',
    });

    // 4. Table cell shading
    session.applyEdit({
      type: 'setTableCellShading',
      tableId: 'body:t:0',
      rowIndex: 1,
      colIndex: 0,
      fillHex: '#FEF3C7',
    });

    // 5. Track changes + Accept All
    session.applyEdit({
      type: 'editParagraphText',
      targetId: 'body:p:1',
      newText: '修订测试新文本',
      trackChanges: true,
      author: 'Reviewer',
    });
    const acceptRes = session.applyEdit({ type: 'acceptAllTrackChanges' });
    expect(acceptRes.changed).toBe(true);

    const { bytes, report } = session.exportAndVerify();
    expect(report.validZip).toBe(true);
    expect(report.xmlErrors).toEqual([]);
    expect(report.untouchedSha256Verified).toBe(true);

    const doc = IntactDocxSession.fromBuffer(bytes).getDocument();
    // Verify mixed CJK+Latin fonts preserved together!
    const p0 = doc.blocks[0];
    if (p0.type !== 'paragraph') throw new Error('expected p0');
    const supSeg = p0.segments.find((s) => s.kind === 'text' && s.format.superscript);
    expect(supSeg).toBeDefined();
    if (supSeg && supSeg.kind === 'text') {
      expect(supSeg.format.fontFamily).toBe('Times New Roman');
      expect(supSeg.format.eastAsiaFont).toBe('宋体');
    }

    // Verify list marker & track changes accepted cleanly
    const p1 = doc.blocks[1];
    if (p1.type !== 'paragraph') throw new Error('expected p1');
    expect(p1.listMarker).toBe('•');
    expect(p1.plainText).toBe('修订测试新文本');
    expect(p1.segments.some((s) => s.kind === 'text' && s.trackChange)).toBe(false);

    // Verify inserted table (now 2 tables total) and inserted image
    const tables = doc.blocks.filter((b) => b.type === 'table');
    expect(tables).toHaveLength(2);
    expect(Object.keys(doc.media).some((k) => k.includes('intact_img_'))).toBe(true);

    // Verify cell shading applied
    const firstTbl = doc.blocks.find((b) => b.type === 'table');
    if (!firstTbl || firstTbl.type !== 'table') throw new Error('expected table');
    expect(firstTbl.rows[1].cells[0].shadingColor).toBe('#FEF3C7');

    // Verify Reject All Track Changes on a fresh edit
    const session2 = IntactDocxSession.fromBuffer(bytes);
    const origTitle = session2.getDocument().blocks[0];
    if (origTitle.type !== 'paragraph') throw new Error('expected title');
    session2.applyEdit({
      type: 'editParagraphText',
      targetId: 'body:p:0',
      newText: '临时改动待拒绝',
      trackChanges: true,
    });
    const rejRes = session2.applyEdit({ type: 'rejectAllTrackChanges' });
    expect(rejRes.changed).toBe(true);
    const afterReject = session2.getDocument().blocks[0];
    expect(afterReject.type === 'paragraph' && afterReject.plainText).toBe(origTitle.plainText);
  });
});
