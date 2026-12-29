import { describe, expect, it } from 'vitest';
import { strFromU8, unzipSync } from 'fflate';
import {
  createNewDocx,
  createSampleDocx,
  formatPageNumberValue,
  IntactDocxSession,
} from '../src/index.js';

describe('Word native page numbers and per-section independent layouts', () => {
  it('formats Arabic, upper Roman, and lower Roman page numbers accurately', () => {
    expect(formatPageNumberValue(1, 'decimal')).toBe('1');
    expect(formatPageNumberValue(4, 'upperRoman')).toBe('IV');
    expect(formatPageNumberValue(9, 'lowerRoman')).toBe('ix');
    expect(formatPageNumberValue(14, 'upperRoman')).toBe('XIV');
  });

  it('adds native PAGE/NUMPAGES footer fields on blank documents (creating footer1.xml + rels + content type) and supports undo', () => {
    const session = IntactDocxSession.fromBuffer(createNewDocx('blank'));
    expect(session.getDocument().footers).toHaveLength(0);

    const res = session.applyEdit({
      type: 'configurePageNumbers',
      enabled: true,
      position: 'bottom-center',
      style: 'zh-page-of-total',
      format: 'upperRoman',
      startAt: 1,
      differentFirstPage: true,
    });
    expect(res.changed).toBe(true);

    const doc = session.getDocument();
    expect(doc.pageSetup.pageNumberFormat).toBe('upperRoman');
    expect(doc.pageSetup.pageNumberStart).toBe(1);
    expect(doc.pageSetup.differentFirstPage).toBe(true);
    expect(doc.footers.length).toBeGreaterThanOrEqual(1);
    const pnPara = doc.footers[0].paragraphs.find((p) => p.segments.some((s) => s.kind === 'field'));
    expect(pnPara).toBeDefined();
    expect(pnPara!.segments.some((s) => s.kind === 'field' && s.fieldKind === 'page')).toBe(true);
    expect(pnPara!.segments.some((s) => s.kind === 'field' && s.fieldKind === 'numpages')).toBe(true);

    const { bytes, report } = session.exportAndVerify();
    expect(report.validZip).toBe(true);
    expect(report.untouchedSha256Verified).toBe(true);
    const unzipped = unzipSync(bytes);
    expect(unzipped['word/footer1.xml']).toBeDefined();
    expect(strFromU8(unzipped['word/footer1.xml'])).toContain('PAGE');
    expect(strFromU8(unzipped['word/footer1.xml'])).toContain('NUMPAGES');
    expect(strFromU8(unzipped['word/document.xml'])).toContain('<w:titlePg/>');
    expect(strFromU8(unzipped['word/document.xml'])).toContain('w:fmt="upperRoman"');

    // Undo removes added footer & page number settings cleanly
    expect(session.undo()).toBe(true);
    expect(session.getDocument().footers).toHaveLength(0);
    expect(session.getDocument().pageSetup.differentFirstPage).toBeUndefined();
  });

  it('supports independent per-section orientation, columns, and page number restart across sections', () => {
    const session = IntactDocxSession.fromBuffer(createSampleDocx());
    session.applyEdit({
      type: 'insertSectionBreakAfter',
      targetId: 'body:p:1',
      breakType: 'nextPage',
    });

    const twoSecDoc = session.getDocument();
    expect(twoSecDoc.sections).toHaveLength(2);

    // Configure Section 0: Portrait, 1 column, upper Roman
    session.applyEdit({
      type: 'updatePageSetup',
      sectionIndex: 0,
      pageSetup: { orientation: 'portrait', columnCount: 1, pageNumberFormat: 'upperRoman', pageNumberStart: 1 },
    });
    // Configure Section 1: Landscape, 2 columns with separator, Arabic starting at 1
    session.applyEdit({
      type: 'updatePageSetup',
      sectionIndex: 1,
      pageSetup: {
        orientation: 'landscape',
        columnCount: 2,
        columnSeparator: true,
        pageNumberFormat: 'decimal',
        pageNumberStart: 1,
      },
    });

    const updated = session.getDocument();
    expect(updated.sections[0].pageSetup.orientation).toBe('portrait');
    expect(updated.sections[0].pageSetup.columnCount).toBeUndefined();
    expect(updated.sections[0].pageSetup.pageNumberFormat).toBe('upperRoman');

    expect(updated.sections[1].pageSetup.orientation).toBe('landscape');
    expect(updated.sections[1].pageSetup.columnCount).toBe(2);
    expect(updated.sections[1].pageSetup.columnSeparator).toBe(true);
    expect(updated.sections[1].pageSetup.pageNumberFormat).toBe('decimal');

    const { report } = session.exportAndVerify();
    expect(report.validZip).toBe(true);
    expect(report.untouchedSha256Verified).toBe(true);
  });
});
