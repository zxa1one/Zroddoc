import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { createSampleDocx, IntactDocxSession, type ParagraphBlock } from '../src/index.js';

function getDocXml(session: IntactDocxSession): string {
  const { bytes } = session.exportAndVerify();
  return strFromU8(unzipSync(bytes)['word/document.xml']);
}

describe('multi-column layout and section breaks', () => {
  it('parses and surgically patches <w:cols> with count, spacing, separator, and strict schema ordering', () => {
    const entries = unzipSync(createSampleDocx());
    const withGrid = strFromU8(entries['word/document.xml']).replace(
      '</w:sectPr>',
      '<w:docGrid w:type="lines" w:linePitch="312"/></w:sectPr>',
    );
    entries['word/document.xml'] = strToU8(withGrid);
    const session = IntactDocxSession.fromBuffer(zipSync(entries));

    // Switch to 2 columns with separator line
    const r1 = session.applyEdit({
      type: 'updatePageSetup',
      pageSetup: { columnCount: 2, columnSpacePt: 21.25, columnSeparator: true },
    });
    expect(r1.changed).toBe(true);
    expect(session.getDocument().pageSetup.columnCount).toBe(2);
    expect(session.getDocument().pageSetup.columnSpacePt).toBeCloseTo(21.25, 1);
    expect(session.getDocument().pageSetup.columnSeparator).toBe(true);

    const xml2 = getDocXml(session);
    expect(xml2).toContain('<w:cols w:space="425" w:num="2" w:sep="1"/>');
    expect(xml2).toContain('<w:headerReference w:type="default" r:id="rId3"/>');
    expect(xml2).toContain('<w:footerReference w:type="default" r:id="rId4"/>');
    expect(xml2).toContain('<w:docGrid w:type="lines" w:linePitch="312"/>');
    // Schema order: pgMar < cols < docGrid
    expect(xml2.indexOf('<w:pgMar')).toBeLessThan(xml2.indexOf('<w:cols'));
    expect(xml2.indexOf('<w:cols')).toBeLessThan(xml2.indexOf('<w:docGrid'));

    // Switch to 3 columns without separator
    session.applyEdit({
      type: 'updatePageSetup',
      pageSetup: { columnCount: 3, columnSpacePt: 18, columnSeparator: false },
    });
    expect(session.getDocument().pageSetup.columnCount).toBe(3);
    expect(session.getDocument().pageSetup.columnSpacePt).toBeCloseTo(18, 1);
    expect(session.getDocument().pageSetup.columnSeparator).toBeUndefined();
    const xml3 = getDocXml(session);
    expect(xml3).toContain('<w:cols w:space="360" w:num="3"/>');
    expect(xml3).not.toContain('w:sep="1"');

    // Switch back to 1 column (removes w:num and w:sep)
    session.applyEdit({
      type: 'updatePageSetup',
      pageSetup: { columnCount: 1 },
    });
    expect(session.getDocument().pageSetup.columnCount).toBeUndefined();
    expect(session.getDocument().pageSetup.columnSeparator).toBeUndefined();
    expect(getDocXml(session)).not.toContain('w:num=');

    // Undo restores 3 columns, then 2 columns + separator
    expect(session.undo()).toBe(true);
    expect(session.getDocument().pageSetup.columnCount).toBe(3);
    expect(session.undo()).toBe(true);
    expect(session.getDocument().pageSetup.columnCount).toBe(2);
    expect(session.getDocument().pageSetup.columnSeparator).toBe(true);

    // Verify lossless ZIP integrity
    const { report } = session.exportAndVerify();
    expect(report.validZip).toBe(true);
    expect(report.untouchedSha256Verified).toBe(true);
  });

  it('parses w:sep="0" and w:sep="off" as disabled separator', () => {
    const entries = unzipSync(createSampleDocx());
    const xml = strFromU8(entries['word/document.xml']).replace(
      '</w:sectPr>',
      '<w:cols w:num="2" w:space="425" w:sep="off"/></w:sectPr>',
    );
    entries['word/document.xml'] = strToU8(xml);
    const session = IntactDocxSession.fromBuffer(zipSync(entries));
    expect(session.getDocument().pageSetup.columnCount).toBe(2);
    expect(session.getDocument().pageSetup.columnSeparator).toBeUndefined();
  });

  it('inserts next-page and continuous Word section breaks cloning current geometry and supports undo/redo', () => {
    const session = IntactDocxSession.fromBuffer(createSampleDocx());
    session.applyEdit({
      type: 'updatePageSetup',
      pageSetup: { columnCount: 2, columnSpacePt: 21.25 },
    });
    const beforeCount = session.getDocument().blocks.length;

    const rNext = session.applyEdit({
      type: 'insertSectionBreakAfter',
      targetId: 'body:p:1',
      breakType: 'nextPage',
    });
    expect(rNext.changed).toBe(true);
    const afterNext = session.getDocument();
    expect(afterNext.blocks.length).toBe(beforeCount + 1);
    const nextBreakP = afterNext.blocks[2] as ParagraphBlock;
    expect(nextBreakP.hasSectionBreak).toBe(true);
    expect(nextBreakP.sectionBreakNextPage).toBe(true);

    const xmlAfterNext = getDocXml(session);
    expect(xmlAfterNext).toContain('<w:type w:val="nextPage"/>');
    expect(xmlAfterNext).toContain('<w:cols w:space="425" w:num="2"/>');

    const rCont = session.applyEdit({
      type: 'insertSectionBreakAfter',
      targetId: nextBreakP.id,
      breakType: 'continuous',
    });
    expect(rCont.changed).toBe(true);
    const afterCont = session.getDocument();
    const contBreakP = afterCont.blocks[3] as ParagraphBlock;
    expect(contBreakP.hasSectionBreak).toBe(true);
    expect(contBreakP.sectionBreakNextPage).toBeUndefined();

    const { report } = session.exportAndVerify();
    expect(report.validZip).toBe(true);
    expect(report.untouchedSha256Verified).toBe(true);

    // Undo both section breaks cleanly
    expect(session.undo()).toBe(true);
    expect(session.undo()).toBe(true);
    expect(session.getDocument().blocks.length).toBe(beforeCount);
    expect(session.redo()).toBe(true);
    expect((session.getDocument().blocks[2] as ParagraphBlock).sectionBreakNextPage).toBe(true);
  });

  it('rejects inserting section breaks inside table cells or headers/footers', () => {
    const session = IntactDocxSession.fromBuffer(createSampleDocx());
    expect(() =>
      session.applyEdit({
        type: 'insertSectionBreakAfter',
        targetId: 'body:t:0:r:0:c:0:p:0',
        breakType: 'nextPage',
      }),
    ).toThrow(/正文段落/);

    const headerP = session.getDocument().headers[0]?.paragraphs[0];
    if (headerP) {
      expect(() =>
        session.applyEdit({
          type: 'insertSectionBreakAfter',
          targetId: headerP.id,
          breakType: 'continuous',
        }),
      ).toThrow(/正文段落/);
    }
  });
});
