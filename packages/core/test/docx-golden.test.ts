import { describe, expect, it } from 'vitest';
import { zipSync, unzipSync } from 'fflate';
import {
  createNewDocx,
  createSampleDocx,
  IntactDocxSession,
  sha256Hex,
} from '../src/index.js';

describe('Golden OOXML lossless regression suite (P0 + P1)', () => {
  it('generates and round-trips blank, thesis, and report templates cleanly', () => {
    for (const tpl of ['blank', 'thesis', 'report'] as const) {
      const buf = createNewDocx(tpl);
      const session = IntactDocxSession.fromBuffer(buf, { fileName: `${tpl}.docx` });
      const doc = session.getDocument();
      expect(doc.blocks.length).toBeGreaterThan(0);

      if (tpl === 'thesis') {
        expect(doc.comments).toHaveLength(1);
        expect(doc.comments[0].author).toBe('导师批注');
        // Rich OMML math HTML with fraction, n-ary sum, radical, and superscript
        const mathPara = doc.blocks.find(
          (b) => b.type === 'paragraph' && b.segments.some((s) => s.kind === 'protected' && s.category === 'equation'),
        );
        expect(mathPara).toBeDefined();
        if (mathPara && mathPara.type === 'paragraph') {
          const eq = mathPara.segments.find((s) => s.kind === 'protected' && s.category === 'equation');
          expect(eq && eq.kind === 'protected' && eq.mathHtml).toContain('omml-frac');
          expect(eq && eq.kind === 'protected' && eq.mathHtml).toContain('omml-nary');
          expect(eq && eq.kind === 'protected' && eq.mathHtml).toContain('omml-rad');
        }
        // Academic three-line table borders parsed cleanly
        const tbl = doc.blocks.find((b) => b.type === 'table');
        expect(tbl && tbl.type === 'table' && tbl.borders?.insideV).toBe('none');
      }

      const { report } = session.exportAndVerify();
      expect(report.validZip).toBe(true);
      expect(report.xmlErrors).toEqual([]);
      expect(report.untouchedSha256Verified).toBe(true);
    }
  });

  it('splits paragraphs on Enter and merges seamlessly back on Backspace', () => {
    const session = IntactDocxSession.fromBuffer(createSampleDocx());
    const origCount = session.getDocument().blocks.length;

    // Split Heading1 ("项目季度技术评审报告（2026 Q4）") at offset 4
    const splitRes = session.applyEdit({
      type: 'splitParagraph',
      targetId: 'body:p:0',
      offset: 4,
    });
    expect(splitRes.changed).toBe(true);
    expect(splitRes.focusTargetId).toBe('body:p:1');
    expect(splitRes.focusOffset).toBe(0);

    const afterSplit = session.getDocument();
    expect(afterSplit.blocks.length).toBe(origCount + 1);
    expect(afterSplit.blocks[0].type === 'paragraph' && afterSplit.blocks[0].plainText).toBe('项目季度');
    expect(afterSplit.blocks[1].type === 'paragraph' && afterSplit.blocks[1].plainText).toBe('技术评审报告（2026 Q4）');

    // Merge body:p:1 back into body:p:0
    const mergeRes = session.applyEdit({
      type: 'mergeParagraphWithPrevious',
      targetId: 'body:p:1',
    });
    expect(mergeRes.changed).toBe(true);
    expect(mergeRes.focusTargetId).toBe('body:p:0');
    expect(mergeRes.focusOffset).toBe(4);

    const afterMerge = session.getDocument();
    expect(afterMerge.blocks.length).toBe(origCount);
    expect(afterMerge.blocks[0].type === 'paragraph' && afterMerge.blocks[0].plainText).toBe(
      '项目季度技术评审报告（2026 Q4）',
    );

    const { report } = session.exportAndVerify();
    expect(report.validZip).toBe(true);
    expect(report.xmlErrors).toEqual([]);
    expect(report.untouchedSha256Verified).toBe(true);
  });

  it('inserts/deletes table columns, applies three-line preset, and sets cell vertical alignment', () => {
    const session = IntactDocxSession.fromBuffer(createSampleDocx());

    session.applyEdit({ type: 'insertTableColumn', tableId: 'body:t:0', afterColIndex: 1 });
    let tbl = session.getDocument().blocks.find((b) => b.type === 'table');
    expect(tbl && tbl.type === 'table' && tbl.rows[0].cells.length).toBe(4);

    session.applyEdit({ type: 'deleteTableColumn', tableId: 'body:t:0', colIndex: 2 });
    tbl = session.getDocument().blocks.find((b) => b.type === 'table');
    expect(tbl && tbl.type === 'table' && tbl.rows[0].cells.length).toBe(3);

    session.applyEdit({ type: 'applyTablePreset', tableId: 'body:t:0', preset: 'three-line' });
    session.applyEdit({
      type: 'setTableCellVerticalAlign',
      tableId: 'body:t:0',
      rowIndex: 1,
      colIndex: 0,
      vAlign: 'center',
    });

    const { bytes, report } = session.exportAndVerify();
    expect(report.validZip).toBe(true);
    expect(report.xmlErrors).toEqual([]);
    expect(report.untouchedSha256Verified).toBe(true);

    const reopenedTbl = IntactDocxSession.fromBuffer(bytes)
      .getDocument()
      .blocks.find((b) => b.type === 'table');
    expect(reopenedTbl && reopenedTbl.type === 'table' && reopenedTbl.borders?.insideV).toBe('none');
    expect(reopenedTbl && reopenedTbl.type === 'table' && reopenedTbl.rows[1].cells[0].verticalAlign).toBe(
      'center',
    );
  });

  it('resizes and deletes embedded images, attaches/deletes native Word comments, and inserts hyperlinks', () => {
    const session = IntactDocxSession.fromBuffer(createSampleDocx(), { author: 'Alice' });
    const doc = session.getDocument();
    const imgPara = doc.blocks.find(
      (b) => b.type === 'paragraph' && b.segments.some((s) => s.kind === 'image'),
    );
    expect(imgPara).toBeDefined();
    if (!imgPara || imgPara.type !== 'paragraph') throw new Error('expected image paragraph');
    const imgSeg = imgPara.segments.find((s) => s.kind === 'image');
    if (!imgSeg || imgSeg.kind !== 'image') throw new Error('expected image segment');

    // Resize image
    const resizeRes = session.applyEdit({
      type: 'resizeImage',
      targetId: imgPara.id,
      relId: imgSeg.relId,
      widthPx: 320,
      heightPx: 96,
    });
    expect(resizeRes.changed).toBe(true);
    const resizedImg = session
      .getDocument()
      .blocks.find((b) => b.type === 'paragraph' && b.id === imgPara.id);
    if (resizedImg && resizedImg.type === 'paragraph') {
      const s = resizedImg.segments.find((x) => x.kind === 'image');
      expect(s && s.kind === 'image' && s.widthPx).toBe(320);
    }

    // Add native Word comment to body:p:0
    session.applyEdit({
      type: 'addComment',
      targetId: 'body:p:0',
      text: '标题非常清晰，建议加上版本号',
      author: 'Alice',
    });
    expect(session.getDocument().comments).toHaveLength(1);
    expect(session.getDocument().comments[0].targetParagraphId).toBe('body:p:0');

    // Insert external hyperlink into body:p:1
    session.applyEdit({
      type: 'setHyperlink',
      targetId: 'body:p:1',
      url: 'https://github.com/intact-office',
      linkText: '项目主页',
    });

    // Delete embedded image
    session.applyEdit({
      type: 'deleteImage',
      targetId: imgPara.id,
      relId: imgSeg.relId,
    });

    const { bytes, report } = session.exportAndVerify();
    expect(report.validZip).toBe(true);
    expect(report.xmlErrors).toEqual([]);
    expect(report.untouchedSha256Verified).toBe(true);

    const reopened = IntactDocxSession.fromBuffer(bytes);
    const rDoc = reopened.getDocument();
    expect(rDoc.comments).toHaveLength(1);
    expect(rDoc.comments[0].text).toBe('标题非常清晰，建议加上版本号');
    const p1 = rDoc.blocks[1];
    expect(
      p1.type === 'paragraph' &&
        p1.segments.some((s) => s.kind === 'text' && s.hyperlink === 'https://github.com/intact-office'),
    ).toBe(true);

    // Delete comment cleanly
    reopened.applyEdit({ type: 'deleteComment', commentId: rDoc.comments[0].id });
    expect(reopened.getDocument().comments).toHaveLength(0);
    expect(reopened.exportAndVerify().report.xmlErrors).toEqual([]);
  });

  it('preserves VBA macros (vbaProject.bin) and footnotes byte-for-byte with SHA-256 verification', () => {
    // Inject a realistic binary word/vbaProject.bin and word/footnotes.xml into sample docx
    const baseEntries = unzipSync(createSampleDocx());
    const fakeVba = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 42, 99, 123, 255]);
    const vbaOrigHash = sha256Hex(fakeVba);
    const footnotesXml = new TextEncoder().encode(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnote w:id="1"><w:p><w:r><w:t>参考文献 [1] ECMA-376 Part 1.</w:t></w:r></w:p></w:footnote></w:footnotes>`,
    );

    const macroDoc = zipSync({
      ...baseEntries,
      'word/vbaProject.bin': fakeVba,
      'word/footnotes.xml': footnotesXml,
    });

    const session = IntactDocxSession.fromBuffer(macroDoc, { fileName: 'contract.docm' });
    expect(session.getDocument().compatibility.hasMacros).toBe(true);
    const mislabeled = IntactDocxSession.fromBuffer(macroDoc, { fileName: 'old-copy.docx' });
    expect(mislabeled.getDocument().saveExtension).toBe('docm');
    expect(session.getDocument().footnotes['1']).toBe('参考文献 [1] ECMA-376 Part 1.');

    session.applyEdit({
      type: 'editParagraphText',
      targetId: 'body:p:0',
      newText: '修改后的带宏合同文档',
    });

    const { bytes, report } = session.exportAndVerify();
    expect(report.validZip).toBe(true);
    expect(report.untouchedSha256Verified).toBe(true);

    const outEntries = unzipSync(bytes);
    expect(sha256Hex(outEntries['word/vbaProject.bin'])).toBe(vbaOrigHash);
  });
});
